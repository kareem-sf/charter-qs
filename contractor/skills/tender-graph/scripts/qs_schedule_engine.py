#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""CharterQS v0.0.1 - Deterministic Primavera P6 (.xer) & MS Project (.xml) schedule reader and fact-gated
schedule-quality assessment (e.g. the DCMA 14-Point checks).

Two layers, by design (strict EITL rule: no default, no guess, no probability):

1. ``parse_xer_file`` / ``parse_msp_xml_file`` (Pass 1, no facts needed) read only what the file states and report
   threshold-free measurements: missing-logic candidates, leads, lags, relationship types, constraint counts by type,
   negative float, invalid dates against the file's data date, missing resources, out-of-sequence progress, logic
   loops, dangling links, and stored dates that contradict zero-lag logic (an unscheduled or stale export).
   Durations and float are kept in the file's own hours; they are converted to working days only with the
   calendar's own day length (``day_hr_cnt``, or a ``clndr_data`` work pattern with the same hours on every
   working day, or MS Project ``MinutesPerDay``). Anything the file does not state stays ``None`` - never 8 h.

2. ``assess_schedule_quality(parsed, cfg)`` (Pass 2) applies an assessment standard the Engineer chose. Every
   threshold (high float / high duration in working days, every percentage or count limit), every definition
   (which constraint types are "hard", whether zero-duration tasks are milestones, whether one open start and one
   open finish are exempt from missing logic) and every unresolved calendar day length is a Fact cited from the
   standard / the file or confirmed by the Engineer. Missing Facts -> ``NeedsEngineer`` (exit 3 in the CLI).
"""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any

from qs_graph_db import GraphEdge, GraphNode

_NON_ASCII_RUN_RE = re.compile(rb"[\x80-\xff]+")
# Core Arabic letters in Windows-1256 (0xC1-0xDA, 0xDB, 0xDD-0xDF, 0xE1, 0xE3-0xE6, 0xEC-0xED; excluding 0xD7 '×' & 0xDC tatweel)
_CP1256_ARABIC_LETTERS = (
    frozenset(range(0xC1, 0xD7))
    | frozenset(range(0xD8, 0xDC))
    | frozenset(range(0xDD, 0xE0))
    | frozenset({0xE1, 0xE3, 0xE4, 0xE5, 0xE6, 0xEC, 0xED})
)
# High-frequency Arabic letter bigrams in Windows-1256 (ال, لا, ية, ات, وا, ان, من, في, عل, را, ما, تا, با, نا, سا, دا, لم)
_CP1256_ARABIC_BIGRAMS = frozenset({
    b"\xc7\xe1", b"\xe1\xc7", b"\xed\xc9", b"\xc7\xca", b"\xe6\xc7",
    b"\xc7\xe4", b"\xe3\xe4", b"\xdd\xed", b"\xda\xe1", b"\xd1\xc7",
    b"\xe3\xc7", b"\xca\xc7", b"\xc8\xc7", b"\xe4\xc7", b"\xd3\xc7",
    b"\xcf\xc7", b"\xe1\xe3",
})
# Lowercase Western European accented letters that are Latin in BOTH cp1252 and cp1256 (never Arabic letters)
_CP1252_STRONG_LATIN = frozenset({0xE0, 0xE2, 0xE7, 0xE8, 0xE9, 0xEA, 0xEB, 0xEE, 0xEF, 0xF4, 0xF9, 0xFB, 0xFC})


def _dec(num: Any) -> Decimal | None:
    """Exact Decimal of a file value, or None when the file does not state it (never a substitute 0)."""
    try:
        if num is None or str(num).strip() == "":
            return None
        d = Decimal(str(num).strip())
        return d if d.is_finite() else None
    except Exception:
        return None


def _hours_to_days(hours: Decimal | None, hours_per_day: Decimal | None) -> Decimal | None:
    """Working days = hours / the calendar's own hours per day. Unknown day length -> None, never 8 h."""
    if hours is None or hours_per_day is None or hours_per_day <= 0:
        return None
    return (hours / hours_per_day).normalize()


def _s(d: Decimal | None) -> str | None:
    return None if d is None else format(d.normalize(), "f")


def _is_ascii_alpha(b: int) -> bool:
    return (0x41 <= b <= 0x5A) or (0x61 <= b <= 0x7A)


def _score_cp1256_vs_cp1252(raw: bytes) -> tuple[int, int]:
    """Deterministic zero-dependency Arabic (cp1256) vs Western (cp1252) byte scorer."""
    n = len(raw)
    ar_score = 0
    eu_score = 0
    for m in _NON_ASCII_RUN_RE.finditer(raw):
        chunk = m.group(0)
        base = m.start()
        clen = len(chunk)
        i = 0
        while i < clen:
            b = chunk[i]
            if b in _CP1256_ARABIC_LETTERS:
                start = i
                while i < clen and chunk[i] in _CP1256_ARABIC_LETTERS:
                    i += 1
                run_len = i - start
                abs_start = base + start
                abs_end = base + i
                touches_ascii = (abs_start > 0 and _is_ascii_alpha(raw[abs_start - 1])) or (
                    abs_end < n and _is_ascii_alpha(raw[abs_end])
                )
                if run_len >= 2:
                    if not touches_ascii:
                        ar_score += run_len * 3
                    elif run_len >= 3:
                        ar_score += run_len * 2
                    else:
                        ar_score += 1
                    for j in range(start, i - 1):
                        bg = chunk[j : j + 2]
                        if bg == b"\xc7\xe1":  # "ال" definite article
                            ar_score += 6
                        elif bg in _CP1256_ARABIC_BIGRAMS:
                            ar_score += 4
                elif touches_ascii:
                    # Isolated high byte inside an ASCII word (e.g., Élévation, Büro, Straße, Cimentación)
                    eu_score += 4
            else:
                if b in _CP1252_STRONG_LATIN:
                    eu_score += 3
                i += 1
    return ar_score, eu_score


def _decode_xer(raw: bytes, encoding: str | None) -> tuple[str, str]:
    """Decode XER bytes. P6 exports are frequently Windows code pages (cp1252 or Arabic cp1256) rather than UTF-8.

    With ``encoding=None`` strict UTF-8 is tried first; on failure, deterministic byte-distribution
    and bigram scoring distinguishes Arabic ``cp1256`` from Western ``cp1252`` before falling back
    to ``latin-1``. Explicit ``encoding=...`` always overrides auto-detection.
    """
    if encoding:
        return raw.decode(encoding), encoding
    try:
        return raw.decode("utf-8-sig"), "utf-8"
    except UnicodeDecodeError:
        pass
    ar_score, eu_score = _score_cp1256_vs_cp1252(raw)
    if ar_score >= 6 and ar_score > eu_score:
        return raw.decode("cp1256"), "cp1256"
    try:
        return raw.decode("cp1252"), "cp1252"
    except UnicodeDecodeError:
        if ar_score > 0:
            return raw.decode("cp1256"), "cp1256"
        # latin-1 maps every byte, so the parse never fails; the caller sees which codec was used.
        return raw.decode("latin-1"), "latin-1"


def _detect_schedule_cycles(
    valid_task_ids: set[str],
    valid_edges: list[tuple[str, str]],
    code_by_id: dict[str, str],
) -> tuple[int, list[str]]:
    """Detect circular dependencies via Kahn topological sort + iterative Tarjan SCC.

    Returns ``(cycle_count, sorted_cyclic_activity_codes)``. Zero recursion — safe for 100k+ tasks.
    """
    if not valid_task_ids or not valid_edges:
        return 0, []

    adj: dict[str, list[str]] = {tid: [] for tid in valid_task_ids}
    in_deg: dict[str, int] = {tid: 0 for tid in valid_task_ids}
    self_loops: set[str] = set()

    for src, dst in valid_edges:
        if src in adj and dst in adj:
            adj[src].append(dst)
            in_deg[dst] += 1
            if src == dst:
                self_loops.add(src)

    # Phase 1: Kahn's topological sort O(V + E)
    queue = [tid for tid, deg in in_deg.items() if deg == 0]
    head = 0
    while head < len(queue):
        u = queue[head]
        head += 1
        for v in adj[u]:
            in_deg[v] -= 1
            if in_deg[v] == 0:
                queue.append(v)

    if head == len(valid_task_ids):
        return 0, []

    # Phase 2: Iterative Tarjan SCC on remaining nodes to isolate genuine cyclic components
    remaining = {tid for tid, deg in in_deg.items() if deg > 0}
    index_counter = 0
    indices: dict[str, int] = {}
    lowlink: dict[str, int] = {}
    on_stack: set[str] = set()
    tarjan_stack: list[str] = []
    cyclic_sccs: list[list[str]] = []

    for start in sorted(remaining):
        if start in indices:
            continue
        call_stack: list[tuple[str, int]] = [(start, 0)]
        indices[start] = lowlink[start] = index_counter
        index_counter += 1
        tarjan_stack.append(start)
        on_stack.add(start)

        while call_stack:
            v, ni = call_stack[-1]
            nbrs = adj[v]
            if ni < len(nbrs):
                call_stack[-1] = (v, ni + 1)
                w = nbrs[ni]
                if w not in remaining:
                    continue
                if w not in indices:
                    indices[w] = lowlink[w] = index_counter
                    index_counter += 1
                    tarjan_stack.append(w)
                    on_stack.add(w)
                    call_stack.append((w, 0))
                elif w in on_stack:
                    if indices[w] < lowlink[v]:
                        lowlink[v] = indices[w]
            else:
                call_stack.pop()
                if call_stack:
                    parent = call_stack[-1][0]
                    if lowlink[v] < lowlink[parent]:
                        lowlink[parent] = lowlink[v]
                if lowlink[v] == indices[v]:
                    scc: list[str] = []
                    while True:
                        w = tarjan_stack.pop()
                        on_stack.remove(w)
                        scc.append(w)
                        if w == v:
                            break
                    if len(scc) > 1 or (len(scc) == 1 and scc[0] in self_loops):
                        cyclic_sccs.append(scc)

    cyclic_codes = sorted({code_by_id.get(tid, tid) for scc in cyclic_sccs for tid in scc})
    return len(cyclic_sccs), cyclic_codes


# P6 constraint tokens that block forward/backward float (DCMA "hard" constraints):
#   CS_MSO  = Start On            CS_MEO  = Finish On
#   CS_MSOB = Start On or Before (SNLT)   CS_MEOB = Finish On or Before (FNLT)
#   CS_MANDSTART / CS_MANDFIN = Mandatory Start / Finish
P6_HARD_CONSTRAINTS = frozenset({"CS_MSO", "CS_MEO", "CS_MSOB", "CS_MEOB", "CS_MANDSTART", "CS_MANDFIN"})
# MS Project ConstraintType: 2=MSO, 3=MFO, 5=SNLT, 7=FNLT (0=ASAP, 1=ALAP, 4=SNET, 6=FNET are soft)
MSP_HARD_CONSTRAINTS = {"2": "CS_MSO", "3": "CS_MEO", "5": "CS_MSOB", "7": "CS_MEOB"}
MSP_SOFT_CONSTRAINTS = {"1": "CS_ALAP", "4": "CS_MSOA", "6": "CS_MEOA"}
# Only these XER tables are materialised; everything else (TASKRSRC, ACTVCODE, UDFVALUE, RSRCRATE, ...) is
# streamed past so a 200 MB enterprise export does not explode into millions of Python dicts.
_XER_TABLES_KEPT = frozenset({"PROJECT", "CALENDAR", "PROJWBS", "TASK", "TASKPRED", "SCHEDOPTIONS"})
_CLNDR_SHIFT_RE = re.compile(r"(s|f)\|(\d{1,2}):(\d{2})\|(s|f)\|(\d{1,2}):(\d{2})")
_CLNDR_DAY_RE = re.compile(r"\(0\|\|([1-7])\(\)\(")


def _clndr_data_day_hours(clndr_data: str) -> dict[int, Decimal]:
    """Working hours per weekday (1 = Sunday ... 7 = Saturday in P6) from a ``clndr_data`` blob.

    Supports both ``s|..|f|..`` and ``f|..|s|..`` shift orders. Days without shifts are non-working and omitted.
    """
    if not clndr_data:
        return {}
    i0 = clndr_data.find("DaysOfWeek")
    if i0 < 0:
        return {}
    ends = [i for i in (clndr_data.find("Exceptions", i0), clndr_data.find("VIEW", i0)) if i > 0]
    body = clndr_data[i0 : min(ends) if ends else len(clndr_data)]
    marks = list(_CLNDR_DAY_RE.finditer(body))
    out: dict[int, Decimal] = {}
    for k, dm in enumerate(marks):
        seg = body[dm.end() : marks[k + 1].start() if k + 1 < len(marks) else len(body)]
        minutes = 0
        for sm in _CLNDR_SHIFT_RE.finditer(seg):
            t1 = int(sm.group(2)) * 60 + int(sm.group(3))
            t2 = int(sm.group(5)) * 60 + int(sm.group(6))
            start, finish = (t1, t2) if sm.group(1) == "s" else (t2, t1)
            if finish <= start:  # shift ending at 00:00 / overnight
                finish += 24 * 60
            minutes += finish - start
        if minutes > 0:
            out[int(dm.group(1))] = Decimal(minutes) / Decimal(60)
    return out


def _calendar_day_length(cal: dict[str, str]) -> tuple[Decimal | None, str, dict[str, str]]:
    """(hours per day, source, per-weekday hours) from the file only.

    ``day_hr_cnt`` is P6's own conversion factor. Without it, the ``clndr_data`` work pattern is used only when
    every working day has the same hours (then the day length is exact); a pattern with unequal days has no single
    day length, so it stays ``None`` and becomes an Engineer question with the per-day hours as evidence.
    """
    hpd = _dec(cal.get("day_hr_cnt"))
    if hpd is not None and hpd > 0:
        return hpd, "CALENDAR.day_hr_cnt", {}
    per_day = _clndr_data_day_hours(cal.get("clndr_data", ""))
    shown = {str(k): format(v.normalize(), "f") for k, v in sorted(per_day.items())}
    if per_day and len(set(per_day.values())) == 1:
        return next(iter(per_day.values())), "CALENDAR.clndr_data (same hours on every working day)", shown
    return None, ("CALENDAR.clndr_data (unequal working days)" if per_day else "not stated in the file"), shown


def _clndr_blob_problems(data: str) -> list[str]:
    """Structural defects that stop a `clndr_data` blob being read exactly (truncated text, no week section)."""
    if not (data or "").strip():
        return []
    depth = 0
    for ch in data:
        depth += ch == "("
        depth -= ch == ")"
    out = []
    if depth != 0:
        out.append(f"unbalanced brackets (depth {depth} at the end: the text is truncated)")
    if "DaysOfWeek()" not in data:
        out.append("no DaysOfWeek() section")
    return out


def _xer_calendar_conflicts(cal: dict[str, str], file: str) -> list[dict[str, Any]]:
    """P6 states a calendar's day / week length twice: as conversion factors (day_hr_cnt, week_hr_cnt) and as the
    work pattern in clndr_data. When the two disagree, both cited values are reported; neither is preferred."""
    per_day = _clndr_data_day_hours(cal.get("clndr_data", ""))
    if not per_day:
        return []
    cid = cal.get("clndr_id", "")
    loc = f"CALENDAR clndr_id={cid}"
    out: list[dict[str, Any]] = []
    dh, wh = _dec(cal.get("day_hr_cnt")), _dec(cal.get("week_hr_cnt"))
    shown = {str(k): format(v.normalize(), "f") for k, v in sorted(per_day.items())}
    if dh is not None and dh > 0 and len(set(per_day.values())) == 1 and next(iter(per_day.values())) != dh:
        # every working day has the same length and it is not the stated day length (an uneven week is no conflict)
        out.append({"kind": "DAY_LENGTH", "stated_hours": _s(dh), "pattern_hours_by_weekday": shown,
                    "stated_source": {"type": "document", "file": file, "locator": f"{loc} day_hr_cnt"},
                    "pattern_source": {"type": "document", "file": file, "locator": f"{loc} clndr_data DaysOfWeek"}})
    week = sum(per_day.values(), Decimal(0))
    if wh is not None and wh > 0 and week != wh:
        out.append({"kind": "WEEK_LENGTH", "stated_hours": _s(wh), "pattern_hours": _s(week),
                    "stated_source": {"type": "document", "file": file, "locator": f"{loc} week_hr_cnt"},
                    "pattern_source": {"type": "document", "file": file, "locator": f"{loc} clndr_data DaysOfWeek"}})
    return out


def _read_xer_tables(raw_text: str) -> tuple[dict[str, list[dict[str, str]]], set[str], bool, list[str]]:
    """Stream XER ``%T/%F/%R`` records.

    Returns (kept tables, task_ids having resource assignments, TASKRSRC present, integrity warnings). A P6 export
    always ends with ``%E``; a missing end marker or a short final record means the file was truncated (e.g. an
    interrupted download / e-mail size limit), so every later metric is unreliable.
    """
    tables: dict[str, list[dict[str, str]]] = {}
    integrity: list[str] = []
    saw_end = False
    short_last = False
    tables_seen: list[str] = []
    rsrc_task_ids: set[str] = set()
    has_taskrsrc = False
    cur_table = ""
    cur_fields: list[str] = []
    keep = False
    rsrc_tid_idx = -1
    for raw_line in raw_text.splitlines():
        if not raw_line:
            continue
        tag = raw_line[:2]
        short_last = False
        if tag == "%E":
            saw_end = True
            continue
        if tag == "%T":
            parts = raw_line.split("\t")
            cur_table = parts[1].strip().upper() if len(parts) >= 2 else ""
            tables_seen.append(cur_table)
            keep = cur_table in _XER_TABLES_KEPT
            if keep:
                tables.setdefault(cur_table, [])
            if cur_table == "TASKRSRC":
                has_taskrsrc = True
            cur_fields = []
            rsrc_tid_idx = -1
        elif tag == "%F" and cur_table:
            cur_fields = [f.strip().lower() for f in raw_line.split("\t")[1:]]
            if cur_table == "TASKRSRC" and "task_id" in cur_fields:
                rsrc_tid_idx = cur_fields.index("task_id")
        elif tag == "%R" and cur_fields:
            short_last = raw_line.count("\t") < len(cur_fields)
            if keep:
                vals = raw_line.split("\t")[1:]
                n_vals = len(vals)
                tables[cur_table].append(
                    {cur_fields[i]: (vals[i].strip() if i < n_vals else "") for i in range(len(cur_fields))}
                )
            elif rsrc_tid_idx >= 0:
                vals = raw_line.split("\t")[1:]
                if rsrc_tid_idx < len(vals) and vals[rsrc_tid_idx].strip():
                    rsrc_task_ids.add(vals[rsrc_tid_idx].strip())
    if not saw_end:
        integrity.append(
            "XER end marker '%E' is missing: the file is truncated or incomplete "
            f"(last table read: {tables_seen[-1] if tables_seen else 'none'}). Logic, resource and DCMA metrics are "
            "unreliable; request a complete re-export before reporting schedule quality."
        )
        if short_last and cur_table in tables and tables[cur_table]:
            tables[cur_table].pop()  # drop the partially written final record
            integrity.append(f"Dropped a partially written final {cur_table} record.")
    return tables, rsrc_task_ids, has_taskrsrc, integrity


def _dt(value: str) -> str:
    """Normalise a P6/MSP timestamp to ``YYYY-MM-DD HH:MM`` for lexical comparison (empty if absent)."""
    v = (value or "").strip().replace("T", " ")
    return v[:16] if len(v) >= 10 else ""


def _invalid_dates(work: list[dict[str, Any]], data_date: str) -> list[dict[str, Any]]:
    """Actuals after the data date, or remaining (forecast) dates before it."""
    invalid: list[dict[str, Any]] = []
    for a in work:
        for k in ("actual_start", "actual_finish"):
            if a.get(k) and a[k] > data_date:
                invalid.append(a)
                break
        else:
            if not a["is_complete"]:
                if not a.get("actual_start") and a.get("forecast_start") and a["forecast_start"] < data_date:
                    invalid.append(a)
                elif a.get("forecast_finish") and a["forecast_finish"] < data_date:
                    invalid.append(a)
    return invalid


def _measure_schedule(
    acts: list[dict[str, Any]],
    rels: list[dict[str, Any]],
    *,
    data_date: str,
    resource_task_ids: set[str] | None,
    cycle_count: int,
    cyclic_activity_ids: list[str],
    broken_links: list[dict[str, str]],
) -> tuple[dict[str, Any], dict[str, Any]]:
    """Threshold-free measurements on the assessment population: incomplete, non-summary, non-LOE activities.

    Nothing here compares against a limit chosen by code: counts, denominators and the exact activity lists are
    reported, and ``assess_schedule_quality`` applies the Engineer's standard to them.
    """
    by_id = {a["internal_id"]: a for a in acts}
    work = [a for a in acts if not a["is_loe_or_summary"]]
    pool = [a for a in work if not a["is_complete"]]

    no_pred = [a for a in pool if a["predecessors_count"] == 0]
    no_succ = [a for a in pool if a["successors_count"] == 0]
    open_start_cands = [a for a in no_pred if a["successors_count"] > 0]
    open_finish_cands = [a for a in no_succ if a["predecessors_count"] > 0]
    orphans = [a for a in pool if a["predecessors_count"] == 0 and a["successors_count"] == 0]
    open_end_ids = {a["internal_id"] for a in no_pred + no_succ}

    live_rels = [
        r for r in rels
        if r.get("task_id") in by_id and r.get("pred_task_id") in by_id and not by_id[r["task_id"]]["is_complete"]
    ]

    def _lag_sign(r: dict[str, Any]) -> Decimal | None:
        # Percentage lags (MS Project LagFormat 19/20) carry their sign in lag_percent, not in hours.
        # A blank lag cell is None (not stated), never 0; the file is then not assessable (fields_not_stated).
        if r.get("lag_percent") not in (None, ""):
            return Decimal(r["lag_percent"])
        return None if r.get("lag_hr_cnt") in (None, "") else Decimal(r["lag_hr_cnt"])

    neg_lag = [r for r in live_rels if (_lag_sign(r) or 0) < 0]
    pos_lag = [r for r in live_rels if (_lag_sign(r) or 0) > 0]
    type_counts: dict[str, int] = {}
    for r in live_rels:
        type_counts[r["pred_type"]] = type_counts.get(r["pred_type"], 0) + 1

    cstr_counts: dict[str, int] = {}
    for a in pool:
        for c in {a["constraint_type"], a["constraint_type2"]} - {""}:
            cstr_counts[c] = cstr_counts.get(c, 0) + 1

    neg_float = [a for a in pool if a["total_float_hours"] is not None and Decimal(a["total_float_hours"]) < 0]
    float_unknown = [a for a in pool if a["total_float_hours"] is None]

    invalid = _invalid_dates(work, data_date) if data_date else []

    no_rsrc: list[dict[str, Any]] | None = None
    if resource_task_ids is not None:
        no_rsrc = [
            a for a in pool
            if not a["is_milestone_by_type"] and a["internal_id"] not in resource_task_ids
            and a["orig_duration_hours"] is not None and Decimal(a["orig_duration_hours"]) > 0
        ]

    # Out-of-sequence progress: a successor has progressed further than its relationship allows.
    oos: list[dict[str, str]] = []
    # Stored dates that contradict zero-lag logic on not-yet-started successors: the file was not rescheduled after
    # its last edit (or constraints override logic). Exact timestamp comparisons, no calendar arithmetic needed.
    logic_date_violations: list[dict[str, str]] = []
    for r in rels:
        p = by_id.get(r.get("pred_task_id", ""))
        s = by_id.get(r.get("task_id", ""))
        if not p or not s:
            continue
        ptype = str(r.get("pred_type", "")).upper()
        if ptype.endswith("FS") and s.get("actual_start") and not p["is_complete"]:
            oos.append({"pred": p["activity_code"], "succ": s["activity_code"], "type": ptype})
        elif ptype.endswith("SS") and s.get("actual_start") and not p.get("actual_start"):
            oos.append({"pred": p["activity_code"], "succ": s["activity_code"], "type": ptype})
        elif ptype.endswith("FF") and s["is_complete"] and not p["is_complete"]:
            oos.append({"pred": p["activity_code"], "succ": s["activity_code"], "type": ptype})
        # A zero OR positive lag can only push the successor later, so these necessary conditions hold for both;
        # a negative (lead) or percentage lag, or a lag the file leaves blank, is not checked here.
        if s.get("actual_start") or r.get("lag_percent") or _lag_sign(r) is None or _lag_sign(r) < 0:
            continue
        p_start = p.get("actual_start") or p.get("forecast_start")
        p_finish = p.get("actual_finish") or p.get("forecast_finish")
        s_start, s_finish = s.get("forecast_start"), s.get("forecast_finish")
        bad = (
            (ptype.endswith("FS") and p_finish and s_start and s_start < p_finish)
            or (ptype.endswith("SS") and p_start and s_start and s_start < p_start)
            or (ptype.endswith("FF") and p_finish and s_finish and s_finish < p_finish)
        )
        if bad:
            logic_date_violations.append({
                "pred": p["activity_code"], "succ": s["activity_code"], "type": ptype,
                "lag_hours": r.get("lag_hr_cnt"),
                "pred_start": p_start or "", "pred_finish": p_finish or "",
                "succ_start": s_start or "", "succ_finish": s_finish or "",
                "succ_constraint": s.get("constraint_type") or "",
            })
    # Relationships that start or end on a summary task (MS Project summary / P6 WBS summary): the summary's dates are
    # rolled up from its children, so logic tied to it is invisible on the children and often double-counts.
    summary_links = []
    for r in rels:
        p, s = by_id.get(r.get("pred_task_id", "")), by_id.get(r.get("task_id", ""))
        if p and s and (p.get("is_summary") or s.get("is_summary")):
            summary_links.append({"pred": p["activity_code"], "succ": s["activity_code"],
                                  "type": str(r.get("pred_type", "")),
                                  "summary_end": "both" if p.get("is_summary") and s.get("is_summary")
                                  else ("predecessor" if p.get("is_summary") else "successor")})

    zero_dur_tasks = [
        a for a in pool
        if not a["is_milestone_by_type"] and a["orig_duration_hours"] is not None and Decimal(a["orig_duration_hours"]) == 0
    ]
    metrics = {
        "population": "incomplete non-summary non-LOE activities",
        "evaluated_activities": len(pool),
        "completed_activities_excluded": len(work) - len(pool),
        "empty_schedule": len(work) == 0,
        "data_date": data_date[:10],
        "total_relationships": len(rels),
        "evaluated_relationships": len(live_rels),
        "open_ends_count": len(open_end_ids),
        "open_start_candidates_count": len(open_start_cands),
        "open_finish_candidates_count": len(open_finish_cands),
        "orphans_count": len(orphans),
        "leads_negative_lag_count": len(neg_lag),
        "positive_lags_count": len(pos_lag),
        "relationship_type_counts": dict(sorted(type_counts.items())),
        "constraint_type_counts": dict(sorted(cstr_counts.items())),
        "negative_float_count": len(neg_float),
        "total_float_not_stated_count": len(float_unknown),
        "zero_duration_task_count": len(zero_dur_tasks),
        "invalid_dates_count": len(invalid) if data_date else None,
        "missing_resources_count": len(no_rsrc) if no_rsrc is not None else None,
        "out_of_sequence_count": len(oos),
        "cycle_count": cycle_count,
        "cyclic_activity_ids": cyclic_activity_ids,
        "broken_links_count": len(broken_links),
        "stored_dates_contradict_logic_count": len(logic_date_violations),
        "summary_task_links_count": len(summary_links),
        "assessment": "NOT_ASSESSED: thresholds and definitions come from the standard the Engineer confirms "
                      "(assess_schedule_quality / tender-brief audit_schedule_health.py).",
    }
    lists = {
        "open_end_activities": [a["activity_code"] for a in pool if a["internal_id"] in open_end_ids],
        "open_start_candidates": [a["activity_code"] for a in open_start_cands],
        "open_finish_candidates": [a["activity_code"] for a in open_finish_cands],
        "orphan_activities": [a["activity_code"] for a in orphans],
        "negative_float_activities": [a["activity_code"] for a in neg_float],
        "invalid_date_activities": [a["activity_code"] for a in invalid],
        "missing_resource_activities": [a["activity_code"] for a in no_rsrc] if no_rsrc is not None else None,
        "zero_duration_tasks": [a["activity_code"] for a in zero_dur_tasks],
        "out_of_sequence_links": oos,
        "stored_dates_contradict_logic": logic_date_violations,
        "summary_task_links": summary_links,
        "negative_lag_links": [
            {"pred": r.get("pred_task_id"), "succ": r.get("task_id"), "type": r.get("pred_type"),
             "lag_hours": r.get("lag_hr_cnt"), "lag_percent": r.get("lag_percent")}
            for r in neg_lag
        ],
    }
    return metrics, lists


def _flag_data_date_before_start(metrics: dict[str, Any], data_date: str, start: str,
                                 dd_src: dict[str, str], start_src: dict[str, str]) -> None:
    """A data date before the project's own stated start is impossible for a progressed update: the status date is
    stale or mistyped. Both cited values are kept; invalid-date counts against that data date are unreliable."""
    if data_date and start and data_date[:16] < start[:16]:
        metrics["data_date_before_project_start"] = {
            "data_date": data_date, "data_date_source": dd_src, "project_start": start, "project_start_source": start_src,
            "note": "An unprogressed baseline may carry an old data date; with progress recorded it is a contradiction."}
    else:
        metrics["data_date_before_project_start"] = None


def status_is_open(a: dict[str, Any]) -> bool:
    """An activity whose status is stated and is not complete (LOE / WBS summaries excluded)."""
    return bool(a["status"]) and not a["is_complete"] and not a["is_loe_or_summary"]


def parse_xer_file(xer_path: Path, encoding: str | None = None) -> dict[str, Any]:
    """Parse a Primavera P6 `.xer` file into WBS, activities, logic links and threshold-free schedule metrics."""
    raw_text, source_encoding = _decode_xer(xer_path.read_bytes(), encoding)
    tables, rsrc_task_ids, has_taskrsrc, integrity_warnings = _read_xer_tables(raw_text)
    del raw_text

    projects = tables.get("PROJECT", [])
    calendars = tables.get("CALENDAR", [])
    wbs_rows = tables.get("PROJWBS", [])
    tasks = tables.get("TASK", [])
    preds = tables.get("TASKPRED", [])
    sched_opts = (tables.get("SCHEDOPTIONS") or [None])[0]
    proj0 = projects[0] if projects else {}

    hours_per_day_by_cal: dict[str, Decimal | None] = {}
    calendar_summary: list[dict[str, Any]] = []
    for cal in calendars:
        cid = cal.get("clndr_id", "")
        if not cid:
            continue
        hpd, src, per_day = _calendar_day_length(cal)
        conflicts = _xer_calendar_conflicts(cal, xer_path.name)
        if any(c["kind"] == "DAY_LENGTH" for c in conflicts):
            hpd, src = None, "DOCUMENT_CONFLICT: day_hr_cnt contradicts the clndr_data work pattern"
        hours_per_day_by_cal[cid] = hpd
        calendar_summary.append({
            "clndr_id": cid, "name": cal.get("clndr_name", ""), "hours_per_day": _s(hpd), "source": src,
            "working_day_hours": per_day, "locator": f"{xer_path.name} - CALENDAR clndr_id={cid}",
            "conversion_conflicts": conflicts, "read_problems": _clndr_blob_problems(cal.get("clndr_data", "")),
            "_pattern": {str(k): _s(v) for k, v in sorted(_clndr_data_day_hours(cal.get("clndr_data", "")).items())},
            "_exception_days": sorted(set(re.findall(r"d\|(\d+)", cal.get("clndr_data", "")))),
        })
    default_cal = proj0.get("clndr_id") or next((c.get("clndr_id", "") for c in calendars if c.get("default_flag") == "Y"), "")

    wbs_by_id: dict[str, dict[str, str]] = {w.get("wbs_id", ""): w for w in wbs_rows if w.get("wbs_id")}

    def _wbs_path(wid: str) -> str:
        chain: list[str] = []
        seen: set[str] = set()
        cur = wid
        while cur and cur in wbs_by_id and cur not in seen:
            seen.add(cur)
            w = wbs_by_id[cur]
            chain.append(w.get("wbs_name") or w.get("wbs_short_name") or cur)
            cur = w.get("parent_wbs_id", "")
        return " > ".join(reversed(chain))

    task_by_id: dict[str, dict[str, str]] = {t.get("task_id", ""): t for t in tasks if t.get("task_id")}
    valid_task_ids: set[str] = set(task_by_id)
    pred_cnt: dict[str, int] = {}
    succ_cnt: dict[str, int] = {}
    valid_edges: list[tuple[str, str]] = []
    broken_links: list[dict[str, str]] = []
    valid_rels: list[dict[str, Any]] = []

    # P6 schedule option "Calendar for scheduling relationship lag". Without SCHEDOPTIONS the file does not say which
    # calendar converts lag hours to days, so lag days stay None (lag signs and hours are still exact).
    lag_basis = (sched_opts or {}).get("sched_calendar_on_relationship_lag", "").strip() or None

    def _lag_hpd(pred_id: str, succ_id: str) -> Decimal | None:
        if lag_basis is None:
            return None
        low = lag_basis.lower()
        if "24" in low:
            return Decimal("24")
        if "successor" in low:
            cid = task_by_id.get(succ_id, {}).get("clndr_id", "")
        elif "projdefault" in low or "project" in low:
            cid = default_cal
        else:
            cid = task_by_id.get(pred_id, {}).get("clndr_id", "")
        return hours_per_day_by_cal.get(cid)

    unknown_type_links: list[dict[str, str]] = []
    # Blank / absent cells that change a DCMA count are never filled with a P6 default; they are listed here and
    # make the schedule NOT_ASSESSABLE (integrity issue "fields_not_stated") until a corrected export is supplied.
    not_stated: dict[str, list[str]] = {}
    for pr in preds:
        succ_id = pr.get("task_id", "")
        pred_id = pr.get("pred_task_id", "")
        ptype = (pr.get("pred_type") or "").strip().upper() or "NOT_STATED"
        pr["pred_type"] = ptype
        lag_h = _dec(pr.get("lag_hr_cnt"))
        pr["lag_hr_cnt"] = _s(lag_h) if lag_h is not None else None
        if lag_h is None:
            not_stated.setdefault("TASKPRED.lag_hr_cnt", []).append(
                f"task_pred_id={pr.get('task_pred_id', '')} ({pred_id}->{succ_id})")
        pr["lag_days"] = _s(_hours_to_days(lag_h, _lag_hpd(pred_id, succ_id)))
        if ptype == "NOT_STATED":
            unknown_type_links.append({"pred": pred_id, "succ": succ_id})
        if not succ_id or not pred_id or succ_id not in valid_task_ids or pred_id not in valid_task_ids:
            broken_links.append({"pred": pred_id, "succ": succ_id, "type": ptype})
            continue
        pred_cnt[succ_id] = pred_cnt.get(succ_id, 0) + 1
        succ_cnt[pred_id] = succ_cnt.get(pred_id, 0) + 1
        valid_edges.append((pred_id, succ_id))
        valid_rels.append(pr)

    crit_thr_hr = _dec(proj0.get("critical_drtn_hr_cnt"))
    longest_path = "drivpath" in (proj0.get("critical_path_type") or "").lower()
    # P6 stores the data date in PROJECT.last_recalc_date. next_data_date is a different field (the next planned
    # update), so it is never used in its place: without last_recalc_date the file states no data date.
    data_date = _dt(proj0.get("last_recalc_date") or "")

    activities: list[dict[str, Any]] = []
    code_by_id: dict[str, str] = {}
    for t in tasks:
        tid = t.get("task_id", "")
        tcode = t.get("task_code") or tid
        if tid:
            code_by_id[tid] = tcode
        ttype = (t.get("task_type") or "").strip() or "NOT_STATED"
        if ttype == "NOT_STATED":
            not_stated.setdefault("TASK.task_type", []).append(tcode)
        cal_id = t.get("clndr_id", "")
        hpd = hours_per_day_by_cal.get(cal_id)

        orig_h = _dec(t.get("target_drtn_hr_cnt"))
        rem_h = _dec(t.get("remain_drtn_hr_cnt"))
        tf_h = _dec(t.get("total_float_hr_cnt"))
        status = (t.get("status_code") or "").strip()
        act_start = _dt(t.get("act_start_date", ""))
        act_finish = _dt(t.get("act_end_date", ""))
        if not status:  # never read as TK_NotStart; never inferred from other columns
            not_stated.setdefault("TASK.status_code", []).append(tcode)
        if orig_h is None:
            not_stated.setdefault("TASK.target_drtn_hr_cnt", []).append(tcode)
        is_complete = status == "TK_Complete"

        if is_complete:
            is_critical = False
        elif longest_path:
            is_critical = (t.get("driving_path_flag") or "").upper() == "Y"
        else:
            is_critical = tf_h is not None and crit_thr_hr is not None and tf_h <= crit_thr_hr

        start_dt = (t.get("act_start_date") or t.get("early_start_date") or t.get("target_start_date") or "")[:10]
        finish_dt = (t.get("act_end_date") or t.get("early_end_date") or t.get("target_end_date") or "")[:10]

        activities.append({
            "internal_id": tid,
            "activity_code": tcode,
            "activity_name": t.get("task_name") or tcode,
            "task_type": ttype,
            "status": status,
            "calendar_id": cal_id,
            "hours_per_day": _s(hpd),
            "wbs_path": _wbs_path(t.get("wbs_id", "")),
            "orig_duration_hours": _s(orig_h),
            "rem_duration_hours": _s(rem_h),
            "total_float_hours": _s(tf_h),
            "orig_duration_days": _s(_hours_to_days(orig_h, hpd)),
            "rem_duration_days": _s(_hours_to_days(rem_h, hpd)),
            "total_float_days": _s(_hours_to_days(tf_h, hpd)),
            "is_critical": is_critical,
            "is_complete": is_complete,
            "is_milestone_by_type": ttype in ("TT_Mile", "TT_FinMile"),
            "is_milestone": ttype in ("TT_Mile", "TT_FinMile"),
            "is_loe_or_summary": ttype in ("TT_LOE", "TT_WBS"),
            "is_summary": ttype == "TT_WBS",
            "constraint_type": (t.get("cstr_type") or "").strip().upper(),
            "constraint_type2": (t.get("cstr_type2") or "").strip().upper(),
            "start_date": start_dt,
            "finish_date": finish_dt,
            "actual_start": act_start,
            "actual_finish": act_finish,
            # P6 forecast = remaining dates (restart / reend). Early dates are a different field, never substituted.
            "forecast_start": _dt(t.get("restart_date") or ""),
            "forecast_finish": _dt(t.get("reend_date") or ""),
            "predecessors_count": pred_cnt.get(tid, 0),
            "successors_count": succ_cnt.get(tid, 0),
        })

    # Remaining (forecast) dates only feed the invalid-date and stored-date checks: when any open activity lacks
    # them, those checks are reported as not measurable (early / target dates are never substituted).
    forecast_missing: dict[str, list[str]] = {}
    for a in activities:
        if status_is_open(a) and not a["actual_start"] and not a["forecast_start"]:
            forecast_missing.setdefault("TASK.restart_date", []).append(a["activity_code"])
        if status_is_open(a) and not a["forecast_finish"]:
            forecast_missing.setdefault("TASK.reend_date", []).append(a["activity_code"])
    cycle_count, cyclic_activity_ids = _detect_schedule_cycles(valid_task_ids, valid_edges, code_by_id)
    metrics, lists = _measure_schedule(
        activities,
        valid_rels,
        data_date=data_date,
        resource_task_ids=rsrc_task_ids if has_taskrsrc else None,
        cycle_count=cycle_count,
        cyclic_activity_ids=cyclic_activity_ids,
        broken_links=broken_links,
    )
    metrics["lag_calendar_basis"] = lag_basis
    metrics["relationship_type_not_stated_count"] = len(unknown_type_links)
    metrics["fields_not_stated"] = not_stated
    metrics["fields_not_stated_count"] = sum(len(v) for v in not_stated.values())
    metrics["forecast_dates_not_stated"] = forecast_missing
    if forecast_missing:
        metrics["invalid_dates_count"] = None
        metrics["invalid_dates_note"] = ("Remaining dates (restart_date / reend_date) are blank for "
                                         f"{sum(len(v) for v in forecast_missing.values())} open activities: "
                                         "invalid dates cannot be measured.")
    metrics["file_integrity_ok"] = not integrity_warnings
    metrics["calendar_conflicts_count"] = sum(len(c["conversion_conflicts"]) for c in calendar_summary)
    metrics["calendars_unreadable"] = [c["clndr_id"] for c in calendar_summary if c["read_problems"]]
    _flag_data_date_before_start(metrics, data_date, _dt(proj0.get("plan_start_date") or ""),
                                 {"type": "document", "file": xer_path.name, "locator": "PROJECT last_recalc_date"},
                                 {"type": "document", "file": xer_path.name, "locator": "PROJECT plan_start_date"})
    if crit_thr_hr is None and not longest_path:
        metrics["critical_definition"] = "not stated in the file (PROJECT.critical_drtn_hr_cnt absent): no activity flagged"
    else:
        metrics["critical_definition"] = (
            "P6 longest path (driving_path_flag)" if longest_path
            else f"total float <= {_s(crit_thr_hr)} h (PROJECT.critical_drtn_hr_cnt)"
        )
    used_cals = {a["calendar_id"] for a in activities if not a["is_loe_or_summary"] and not a["is_complete"]}
    metrics["calendars_without_stated_day_length"] = sorted(
        c for c in used_cals if hours_per_day_by_cal.get(c) is None
    )

    milestones = [a for a in activities if a["is_milestone"] and not a["is_loe_or_summary"]]
    all_starts = sorted(a["start_date"] for a in activities if a["start_date"])
    all_finishes = sorted(a["finish_date"] for a in activities if a["finish_date"])
    proj_code = proj0.get("proj_short_name", xer_path.stem) if projects else xer_path.stem
    return {
        "format": "PRIMAVERA_XER",
        "file_name": xer_path.name,
        "source_encoding": source_encoding,
        "integrity_warnings": integrity_warnings,
        "project_code": proj_code,
        "projects": [p.get("proj_short_name", "") for p in projects],
        "data_date": data_date[:10],
        "project_start": all_starts[0] if all_starts else "",
        "project_finish": all_finishes[-1] if all_finishes else "",
        "total_activities": len(activities),
        "milestones_count": len(milestones),
        "critical_activities_count": sum(1 for a in activities if a["is_critical"] and not a["is_loe_or_summary"]),
        "calendars": calendar_summary,
        "milestones": milestones,
        "activities": activities,
        "relationships": preds,
        **lists,
        "cyclic_activities": cyclic_activity_ids,
        "broken_links": broken_links,
        "relationships_type_not_stated": unknown_type_links,
        "dcma_14_health": metrics,
    }


def _txt_root(root: ET.Element, ns: str, tag: str) -> str:
    child = root.find(f"{ns}{tag}")
    return (child.text or "").strip() if child is not None and child.text else ""


_ISO_DUR_RE = re.compile(
    r"\s*(-?)P(?:(\d+(?:\.\d+)?)D)?(?:T(?:(\d+(?:\.\d+)?)H)?(?:(\d+(?:\.\d+)?)M)?(?:(\d+(?:\.\d+)?)S)?)?\s*"
)


def _msp_time_minutes(v: str) -> int | None:
    m = re.fullmatch(r"\s*(\d{1,2}):(\d{2})(?::(\d{2}))?\s*", v or "")
    return int(m.group(1)) * 60 + int(m.group(2)) if m else None


def _msp_calendars(root: ET.Element, ns: str) -> dict[str, dict[str, Any]]:
    """Weekly working minutes per MSPDI calendar (DayType 1 = Sunday .. 7 = Saturday), base calendars resolved.

    A WeekDay with DayWorking 0 is non-working; FromTime == ToTime == 00:00 is a 24-hour day; a weekday a derived
    calendar does not list is inherited from its BaseCalendarUID. Exceptions (DayType 0) are counted, not applied."""
    raw: dict[str, dict[str, Any]] = {}
    cals_el = root.find(f"{ns}Calendars")
    for c in (cals_el.findall(f"{ns}Calendar") if cals_el is not None else []):
        uid = (c.findtext(f"{ns}UID") or "").strip()
        days: dict[int, int] = {}
        exc = 0
        for wd in c.findall(f"{ns}WeekDays/{ns}WeekDay"):
            dt = (wd.findtext(f"{ns}DayType") or "").strip()
            if dt == "0":
                exc += 1
                continue
            if not dt.isdigit():
                continue
            if (wd.findtext(f"{ns}DayWorking") or "").strip() != "1":
                days[int(dt)] = 0
                continue
            tot = 0
            for wt in wd.findall(f"{ns}WorkingTimes/{ns}WorkingTime"):
                a = _msp_time_minutes(wt.findtext(f"{ns}FromTime") or "")
                b = _msp_time_minutes(wt.findtext(f"{ns}ToTime") or "")
                if a is None or b is None:
                    continue
                tot += (b - a) if b > a else (24 * 60 - a + b)
            days[int(dt)] = tot
        raw[uid] = {"uid": uid, "name": (c.findtext(f"{ns}Name") or "").strip(),
                    "base": (c.findtext(f"{ns}BaseCalendarUID") or "").strip(), "days": days, "exceptions": exc}
    out: dict[str, dict[str, Any]] = {}
    for uid, c in raw.items():
        days, seen, cur = dict(c["days"]), {uid}, c
        while len(days) < 7 and cur.get("base") in raw and cur["base"] not in seen:
            seen.add(cur["base"])
            cur = raw[cur["base"]]
            for k, v in cur["days"].items():
                days.setdefault(k, v)
        out[uid] = {**c, "days": days}
    return out


def parse_msp_xml_file(xml_path: Path) -> dict[str, Any]:
    """Parse a Microsoft Project `.xml` (MSPDI) schedule into activities, links and threshold-free metrics."""
    tree = ET.parse(str(xml_path))
    root = tree.getroot()
    ns = ""
    if root.tag.startswith("{"):
        ns = root.tag.split("}")[0] + "}"
    if root.tag[len(ns):] != "Project" or root.find(f"{ns}Tasks") is None:
        raise ValueError(
            f"'{xml_path.name}' is not a Microsoft Project XML (MSPDI) schedule (root <{root.tag[len(ns):]}>, no <Tasks>)."
        )

    def _txt(el: ET.Element | None, tag: str) -> str:
        if el is None:
            return ""
        child = el.find(f"{ns}{tag}")
        return (child.text or "").strip() if child is not None and child.text else ""

    # Project working day length from the file's own <MinutesPerDay>; absent -> unknown, never an assumed 8 h.
    mpd = _dec(_txt_root(root, ns, "MinutesPerDay"))
    hours_per_day = (mpd / Decimal("60")) if mpd is not None and mpd > 0 else None

    def _iso_hours(dur_s: str) -> Decimal | None:
        """ISO-8601 work duration (PT80H0M0S) in hours. A day component needs the day length to become hours."""
        m_t = _ISO_DUR_RE.fullmatch(dur_s or "")
        if not dur_s or not m_t or not any(m_t.groups()[1:]):
            return None
        sign, d, h, mi, s = m_t.groups()
        hours = (Decimal(h or 0) + Decimal(mi or 0) / Decimal(60) + Decimal(s or 0) / Decimal(3600))
        if d:
            if hours_per_day is None:
                return None
            hours += Decimal(d) * hours_per_day
        return -hours if sign else hours

    tasks_el = root.find(f"{ns}Tasks")
    activities: list[dict[str, Any]] = []
    preds: list[dict[str, Any]] = []
    # Data date = the status date only. CurrentDate is the date the file was opened / saved, not a status date;
    # substituting it would flag every activity before that day as an invalid date.
    status_date = _dt(_txt_root(root, ns, "StatusDate"))
    ptype_map = {"0": "PR_FF", "1": "PR_FS", "2": "PR_SF", "3": "PR_SS"}

    msp_not_stated: dict[str, list[str]] = {}
    if tasks_el is not None:
        for tel in tasks_el.findall(f"{ns}Task"):
            uid = _txt(tel, "UID")
            name = _txt(tel, "Name")
            if not uid or uid == "0" or not name or _txt(tel, "IsNull") == "1":
                continue
            is_sum = _txt(tel, "Summary") == "1"
            is_mile = _txt(tel, "Milestone") == "1"
            dur_h = _iso_hours(_txt(tel, "Duration"))
            if dur_h is None and not is_sum:
                msp_not_stated.setdefault("Task.Duration", []).append(f"A-{uid}")
            rem_raw = _txt(tel, "RemainingDuration")
            rem_h = _iso_hours(rem_raw) if rem_raw else None
            cstr = _txt(tel, "ConstraintType")
            pct = _txt(tel, "PercentComplete")
            act_start = _dt(_txt(tel, "ActualStart"))
            act_finish = _dt(_txt(tel, "ActualFinish"))
            is_complete = pct == "100" or bool(act_finish)
            slack_raw = _dec(_txt(tel, "TotalSlack"))
            # MSPDI TotalSlack is in tenths of a minute: hours = value / 600 (exact, no day length needed).
            tf_h = slack_raw / Decimal("600") if slack_raw is not None else None

            for pl in tel.findall(f"{ns}PredecessorLink"):
                p_uid = _txt(pl, "PredecessorUID")
                ltype = _txt(pl, "Type")
                lag_raw = _dec(_txt(pl, "LinkLag"))
                lag_fmt = _txt(pl, "LagFormat")
                rel: dict[str, Any] = {"task_id": uid, "pred_task_id": p_uid,
                                       "pred_type": ptype_map.get(ltype, "NOT_STATED" if not ltype else f"UNKNOWN_{ltype}")}
                if lag_raw is None:  # LinkLag absent: not stated, never 0
                    msp_not_stated.setdefault("PredecessorLink.LinkLag", []).append(f"{p_uid}->{uid}")
                    rel.update({"lag_hr_cnt": None, "lag_days": None})
                elif lag_fmt in ("19", "20"):
                    # Percentage lag (LinkLag = percent x 10 of the predecessor duration): kept as an unconverted flag.
                    rel.update({"lag_hr_cnt": "0", "lag_days": None, "lag_percent": _s(lag_raw / Decimal("10"))})
                else:
                    # MS Project LinkLag is in tenths of a minute.
                    lag_h = lag_raw / Decimal("600")
                    rel.update({"lag_hr_cnt": _s(lag_h), "lag_days": _s(_hours_to_days(lag_h, hours_per_day))})
                preds.append(rel)

            activities.append({
                "internal_id": uid,
                "activity_code": f"A-{uid}",
                "activity_name": name,
                "task_type": "TT_WBS" if is_sum else ("TT_Mile" if is_mile else "TT_Task"),
                "status": "TK_Complete" if is_complete else ("TK_Active" if act_start else "TK_NotStart"),
                "calendar_id": "PROJECT",
                "hours_per_day": _s(hours_per_day),
                "wbs_path": _txt(tel, "WBS") or _txt(tel, "OutlineNumber"),
                "orig_duration_hours": _s(dur_h),
                "rem_duration_hours": _s(rem_h),
                "total_float_hours": _s(tf_h),
                "orig_duration_days": _s(_hours_to_days(dur_h, hours_per_day)),
                "rem_duration_days": _s(_hours_to_days(rem_h, hours_per_day)),
                "total_float_days": _s(_hours_to_days(tf_h, hours_per_day)),
                "is_critical": _txt(tel, "Critical") == "1" and not is_complete,
                "is_complete": is_complete,
                "is_milestone_by_type": is_mile and not is_sum,
                "is_milestone": is_mile and not is_sum,
                "is_loe_or_summary": is_sum,
                "is_summary": is_sum,
                "work_calendar_uid": _txt(tel, "CalendarUID"),
                "constraint_type": MSP_HARD_CONSTRAINTS.get(cstr) or MSP_SOFT_CONSTRAINTS.get(cstr, ""),
                "constraint_type2": "",
                "start_date": _txt(tel, "Start")[:10],
                "finish_date": _txt(tel, "Finish")[:10],
                "actual_start": act_start,
                "actual_finish": act_finish,
                "forecast_start": "" if act_start else _dt(_txt(tel, "Start")),
                "forecast_finish": "" if is_complete else _dt(_txt(tel, "Finish")),
                "predecessors_count": 0,
                "successors_count": 0,
            })

    # Resource assignments: MSPDI lists every task's assignment; ResourceUID -65535 is MS Project's "no resource"
    # placeholder. Without an <Assignments> element the file says nothing about resources (not measurable).
    assign_el = root.find(f"{ns}Assignments")
    msp_rsrc_task_ids: set[str] | None = None
    if assign_el is not None:
        res_el = root.find(f"{ns}Resources")
        real_res = {(r.findtext(f"{ns}UID") or "").strip() for r in (res_el.findall(f"{ns}Resource") if res_el is not None else [])
                    if (r.findtext(f"{ns}UID") or "").strip() not in ("", "0")}
        msp_rsrc_task_ids = {
            (a.findtext(f"{ns}TaskUID") or "").strip() for a in assign_el.findall(f"{ns}Assignment")
            if (a.findtext(f"{ns}ResourceUID") or "").strip() in real_res
        }

    # Calendars against the file's own conversion factors (MinutesPerDay / MinutesPerWeek). A contradiction is shown
    # with both cited values; MS Project itself converts days with MinutesPerDay, so the factor is not replaced.
    msp_cals = _msp_calendars(root, ns)
    proj_cal = _txt_root(root, ns, "CalendarUID")
    mpw = _dec(_txt_root(root, ns, "MinutesPerWeek"))
    used_uids: dict[str, int] = {}
    for a in activities:
        if a["is_loe_or_summary"]:
            continue
        cu = a.get("work_calendar_uid") or ""
        cu = proj_cal if cu in ("", "-1") else cu
        a["work_calendar_uid"] = cu
        used_uids[cu] = used_uids.get(cu, 0) + 1
    msp_cal_summary: list[dict[str, Any]] = []
    msp_conflicts = 0
    day_names = {1: "Sun", 2: "Mon", 3: "Tue", 4: "Wed", 5: "Thu", 6: "Fri", 7: "Sat"}
    for uid, n_used in sorted(used_uids.items()):
        c = msp_cals.get(uid)
        loc = f"<Calendar> UID={uid}"
        if c is None:
            msp_cal_summary.append({"calendar_uid": uid, "activities": n_used, "read_problems": ["calendar not in the file"],
                                    "conversion_conflicts": []})
            continue
        work = {d: m for d, m in sorted(c["days"].items()) if m > 0}
        conflicts: list[dict[str, Any]] = []
        if mpd is not None and work and len(set(work.values())) == 1 and next(iter(work.values())) != mpd:
            conflicts.append({"kind": "DAY_LENGTH", "stated_minutes": _s(mpd),
                              "pattern_minutes_by_weekday": {day_names[d]: m for d, m in work.items()},
                              "stated_source": {"type": "document", "file": xml_path.name, "locator": "<MinutesPerDay>"},
                              "pattern_source": {"type": "document", "file": xml_path.name, "locator": loc}})
        if mpw is not None and len(c["days"]) == 7 and Decimal(sum(c["days"].values())) != mpw:
            conflicts.append({"kind": "WEEK_LENGTH", "stated_minutes": _s(mpw),
                              "pattern_minutes": sum(c["days"].values()),
                              "working_days": [day_names[d] for d in work],
                              "stated_source": {"type": "document", "file": xml_path.name, "locator": "<MinutesPerWeek>"},
                              "pattern_source": {"type": "document", "file": xml_path.name, "locator": loc}})
        msp_conflicts += len(conflicts)
        msp_cal_summary.append({"calendar_uid": uid, "name": c["name"], "activities": n_used,
                                "working_minutes_by_weekday": {day_names[d]: m for d, m in sorted(c["days"].items())},
                                "exceptions": c["exceptions"], "is_project_calendar": uid == proj_cal,
                                "read_problems": [] if len(c["days"]) == 7 else
                                [f"weekdays {sorted(set(range(1, 8)) - set(c['days']))} not stated (no base calendar)"],
                                "conversion_conflicts": conflicts})

    valid_task_ids: set[str] = {a["internal_id"] for a in activities if a["internal_id"]}
    code_by_id: dict[str, str] = {a["internal_id"]: a["activity_code"] for a in activities if a["internal_id"]}
    pred_cnt: dict[str, int] = {}
    succ_cnt: dict[str, int] = {}
    valid_edges: list[tuple[str, str]] = []
    valid_rels: list[dict[str, Any]] = []
    broken_links: list[dict[str, str]] = []
    for pr in preds:
        succ_id = pr.get("task_id", "")
        pred_id = pr.get("pred_task_id", "")
        ptype = pr.get("pred_type", "NOT_STATED")
        if not succ_id or not pred_id or succ_id not in valid_task_ids or pred_id not in valid_task_ids:
            broken_links.append({"pred": pred_id, "succ": succ_id, "type": ptype})
            continue
        pred_cnt[succ_id] = pred_cnt.get(succ_id, 0) + 1
        succ_cnt[pred_id] = succ_cnt.get(pred_id, 0) + 1
        valid_edges.append((pred_id, succ_id))
        valid_rels.append(pr)

    for a in activities:
        a["predecessors_count"] = pred_cnt.get(a["internal_id"], 0)
        a["successors_count"] = succ_cnt.get(a["internal_id"], 0)

    cycle_count, cyclic_activity_ids = _detect_schedule_cycles(valid_task_ids, valid_edges, code_by_id)
    metrics, lists = _measure_schedule(
        activities,
        valid_rels,
        data_date=status_date,
        resource_task_ids=msp_rsrc_task_ids,
        cycle_count=cycle_count,
        cyclic_activity_ids=cyclic_activity_ids,
        broken_links=broken_links,
    )
    metrics["percent_lag_links_count"] = sum(1 for p in preds if p.get("lag_percent"))
    metrics["relationship_type_not_stated_count"] = sum(1 for p in preds if not p["pred_type"].startswith("PR_"))
    metrics["fields_not_stated"] = msp_not_stated
    metrics["fields_not_stated_count"] = sum(len(v) for v in msp_not_stated.values())
    metrics["critical_definition"] = "MS Project <Critical> flag"
    metrics["lag_calendar_basis"] = "project MinutesPerDay" if hours_per_day is not None else None
    metrics["file_integrity_ok"] = True
    metrics["calendars_without_stated_day_length"] = [] if hours_per_day is not None else ["PROJECT"]
    metrics["calendar_conflicts_count"] = msp_conflicts
    if msp_rsrc_task_ids is None:
        metrics["missing_resources_note"] = "The file has no <Assignments> element: resources are not measurable."
    work = [a for a in activities if not a["is_loe_or_summary"]]
    all_s = sorted(a["start_date"] for a in work if a["start_date"])
    all_f = sorted(a["finish_date"] for a in work if a["finish_date"])
    proj_start_stated = _dt(_txt_root(root, ns, "StartDate"))
    _flag_data_date_before_start(metrics, status_date, proj_start_stated,
                                 {"type": "document", "file": xml_path.name, "locator": "<StatusDate>"},
                                 {"type": "document", "file": xml_path.name, "locator": "<StartDate>"})

    return {
        "format": "MS_PROJECT_XML",
        "file_name": xml_path.name,
        "integrity_warnings": [],
        "project_code": _txt(root, "Name") or xml_path.stem,
        "projects": [_txt(root, "Name") or xml_path.stem],
        "data_date": status_date[:10],
        "project_start": all_s[0] if all_s else "",
        "project_finish": all_f[-1] if all_f else "",
        "total_activities": len(activities),
        "milestones_count": sum(1 for a in work if a["is_milestone"]),
        "critical_activities_count": sum(1 for a in work if a["is_critical"]),
        "calendars": [{
            "clndr_id": "PROJECT", "name": "Project <MinutesPerDay>", "hours_per_day": _s(hours_per_day),
            "source": "Project.MinutesPerDay" if hours_per_day is not None else "not stated in the file",
            "working_day_hours": {}, "locator": f"{xml_path.name} - <MinutesPerDay>",
            "conversion_conflicts": [c for cal in msp_cal_summary for c in cal["conversion_conflicts"]
                                     if c["kind"] == "DAY_LENGTH"],
        }],
        "work_calendars": msp_cal_summary,
        "milestones": [a for a in work if a["is_milestone"]],
        "activities": activities,
        "relationships": preds,
        **lists,
        "cyclic_activities": cyclic_activity_ids,
        "broken_links": broken_links,
        "dcma_14_health": metrics,
    }


def parse_schedule_file(sched_path: Path) -> dict[str, Any]:
    return parse_xer_file(sched_path) if sched_path.suffix.lower() == ".xer" else parse_msp_xml_file(sched_path)


# --------------------------------------------------------------------------------------------------------------------
# Pass 2: fact-gated assessment against the standard the Engineer confirmed
# --------------------------------------------------------------------------------------------------------------------

# (fact key, kind, English question, Arabic question). Thresholds in working days are converted with each
# activity's own calendar day length; percentage limits are compared exactly (count * 100 vs limit * denominator).
ASSESSMENT_THRESHOLDS: tuple[tuple[str, str, str, str], ...] = (
    ("thresholds.high_float_working_days", "decimal",
     "Under the confirmed standard, above how many working days of total float is an activity 'high float'?",
     "وفق المعيار المعتمد، ما عدد أيام العمل التي إذا تجاوزها الفائض الكلي يُعدّ النشاط ذا فائض مرتفع؟"),
    ("thresholds.high_duration_working_days", "decimal",
     "Under the confirmed standard, above how many working days is an activity's original duration 'high duration'?",
     "وفق المعيار المعتمد، ما عدد أيام العمل التي إذا تجاوزتها المدة الأصلية يُعدّ النشاط طويل المدة؟"),
    ("thresholds.missing_logic_max_pct", "percent",
     "What is the maximum percentage of activities with missing logic that the confirmed standard allows?",
     "ما الحد الأقصى المسموح به لنسبة الأنشطة ناقصة العلاقات وفق المعيار المعتمد؟"),
    ("thresholds.leads_max_count", "int",
     "How many leads (negative lags) does the confirmed standard allow?",
     "ما عدد العلاقات ذات التأخير السالب (Leads) المسموح به وفق المعيار المعتمد؟"),
    ("thresholds.lags_max_pct", "percent",
     "What is the maximum percentage of relationships with a positive lag that the confirmed standard allows?",
     "ما الحد الأقصى لنسبة العلاقات ذات التأخير الموجب (Lags) وفق المعيار المعتمد؟"),
    ("thresholds.fs_relationships_min_pct", "percent",
     "What is the minimum percentage of Finish-to-Start relationships that the confirmed standard requires?",
     "ما الحد الأدنى لنسبة علاقات النهاية-بداية (FS) وفق المعيار المعتمد؟"),
    ("thresholds.hard_constraints_max_pct", "percent",
     "What is the maximum percentage of activities with hard constraints that the confirmed standard allows?",
     "ما الحد الأقصى لنسبة الأنشطة ذات القيود الصارمة وفق المعيار المعتمد؟"),
    ("thresholds.high_float_max_pct", "percent",
     "What is the maximum percentage of high-float activities that the confirmed standard allows?",
     "ما الحد الأقصى لنسبة الأنشطة ذات الفائض المرتفع وفق المعيار المعتمد؟"),
    ("thresholds.negative_float_max_count", "int",
     "How many activities with negative float does the confirmed standard allow?",
     "ما عدد الأنشطة ذات الفائض السالب المسموح به وفق المعيار المعتمد؟"),
    ("thresholds.high_duration_max_pct", "percent",
     "What is the maximum percentage of high-duration activities that the confirmed standard allows?",
     "ما الحد الأقصى لنسبة الأنشطة طويلة المدة وفق المعيار المعتمد؟"),
    ("thresholds.invalid_dates_max_count", "int",
     "How many activities with invalid dates (actuals after, or forecasts before, the data date) does the standard allow?",
     "ما عدد الأنشطة ذات التواريخ غير الصحيحة المسموح به وفق المعيار المعتمد؟"),
    ("thresholds.missing_resources_max_pct", "percent",
     "What is the maximum percentage of activities without resources that the confirmed standard allows?",
     "ما الحد الأقصى لنسبة الأنشطة غير المحمّلة بالموارد وفق المعيار المعتمد؟"),
)


def _pct_ok(count: int, den: int, limit: Decimal, *, minimum: bool = False) -> bool:
    """Exact rational comparison of count / den (in %) against the limit; an empty population passes vacuously."""
    if den == 0:
        return True
    lhs, rhs = Decimal(count) * 100, limit * Decimal(den)
    return lhs >= rhs if minimum else lhs <= rhs


def _pct(count: int, den: int) -> str | None:
    return None if den == 0 else _s(Decimal(count) * 100 / Decimal(den))


def _schedule_integrity(m: dict[str, Any]) -> dict[str, Any]:
    return {
        "logic_loops": m["cycle_count"], "dangling_links": m["broken_links_count"],
        "empty_schedule": m["empty_schedule"],
        "file_truncated": not m["file_integrity_ok"],
        "stored_dates_contradict_logic": m["stored_dates_contradict_logic_count"],
        "relationship_type_not_stated": m["relationship_type_not_stated_count"],
        # blank cells that change a count (status, type, duration, lag, forecast dates): never defaulted
        "fields_not_stated": m.get("fields_not_stated_count", 0),
    }


def assess_schedule_quality(parsed: dict[str, Any], cfg: dict[str, Any]) -> dict[str, Any]:
    """Apply the Engineer-confirmed assessment standard to a parsed schedule.

    Raises ``qs_eitl.NeedsEngineer`` listing every missing Fact (standard, definitions, thresholds, and the day length
    of every calendar used by the population that the file does not state). Returns per-check results with the
    provenance ledger. A check passes only on exact comparison against its sourced limit.
    """
    from qs_eitl import FactBook, Question

    f = parsed["file_name"]
    m = parsed["dcma_14_health"]
    integrity = _schedule_integrity(m)
    integrity_issues = [k for k, v in integrity.items() if v]
    if integrity_issues:
        # No standard can be applied to a file whose logic or dates cannot be trusted; no question is worth asking yet.
        return {
            "file_name": f, "overall": "NOT_ASSESSABLE", "failed_checks": [], "not_measurable_checks": [],
            "integrity_issues": integrity_issues, "integrity": integrity, "checks": [],
            "fields_not_stated": m.get("fields_not_stated", {}),
            "action": "Request a complete, rescheduled export that is free of loops and dangling links and states "
                      "every field listed under fields_not_stated, then re-run.",
            "provenance": [],
        }
    fb = FactBook(cfg)
    fb.get("assessment_standard", Question(
        "assessment_standard", "Every threshold and definition below comes from one published standard or company procedure.",
        f"Which schedule assessment standard applies to '{f}' (cite the document, edition and clause)?",
        f"ما معيار تقييم جودة البرنامج الزمني الذي ينطبق على '{f}' (اذكر الوثيقة والإصدار والبند)؟"), kind="text")
    file_cstr = sorted(m["constraint_type_counts"])
    hard_types = fb.get("definitions.hard_constraint_types", Question(
        "definitions.hard_constraint_types", "Decides which constraints count as hard.",
        f"Which constraint types does the confirmed standard treat as hard? Types present in the file: {file_cstr}",
        f"ما أنواع القيود التي يعدّها المعيار المعتمد قيوداً صارمة؟ الأنواع الموجودة في الملف: {file_cstr}"), kind="text")
    zero_is_mile = fb.get("definitions.zero_duration_task_is_milestone", Question(
        "definitions.zero_duration_task_is_milestone",
        f"{m['zero_duration_task_count']} task-type activities have zero duration; this decides "
        "whether they enter the high-float and high-duration checks.",
        "Does the confirmed standard treat a zero-duration task (not typed as a milestone) as a milestone?",
        "هل يعدّ المعيار المعتمد النشاط ذا المدة الصفرية (غير المصنّف كمعلم) معلماً زمنياً؟"), kind="bool")
    exempt_ends = fb.get("definitions.exempt_one_open_start_and_one_open_finish", Question(
        "definitions.exempt_one_open_start_and_one_open_finish",
        "Decides whether the project start and finish count as missing logic.",
        "Does the confirmed standard exempt the single project start (no predecessor) and the single project finish "
        "(no successor) from the missing-logic count?",
        "هل يستثني المعيار المعتمد نشاط بداية المشروع ونشاط نهايته من عدّ الأنشطة ناقصة العلاقات؟"), kind="bool")
    thr: dict[str, Any] = {}
    for key, kind, en, ar in ASSESSMENT_THRESHOLDS:
        thr[key.split(".", 1)[1]] = fb.get(key, Question(key, "A limit of the confirmed standard.", en, ar), kind=kind,
                                         minimum=Decimal("0") if kind == "decimal" else None)

    acts = [a for a in parsed["activities"] if not a["is_loe_or_summary"] and not a["is_complete"]]
    cal_hpd: dict[str, Decimal] = {}
    day_conflicts: dict[str, list[dict[str, Any]]] = {}
    for c in parsed["calendars"]:
        dl = [x for x in c.get("conversion_conflicts") or [] if x["kind"] == "DAY_LENGTH"]
        if dl:
            day_conflicts[c["clndr_id"]] = dl  # the file states two day lengths: never pick one
        elif c["hours_per_day"] is not None:
            cal_hpd[c["clndr_id"]] = Decimal(c["hours_per_day"])
    for cid in sorted({a["calendar_id"] or "" for a in acts} - set(cal_hpd)):
        cinfo = next((c for c in parsed["calendars"] if c["clndr_id"] == cid), None)
        evidence = (cinfo or {}).get("working_day_hours") or "no work pattern in the file"
        cname = (cinfo or {}).get("name") or ""
        cands: list[dict[str, Any]] = []
        for x in day_conflicts.get(cid, []):
            if "stated_hours" in x:
                stated = Decimal(x["stated_hours"])
                pattern = Decimal(next(iter(x["pattern_hours_by_weekday"].values())))
            else:
                stated = Decimal(x["stated_minutes"]) / Decimal(60)
                pattern = Decimal(next(iter(x["pattern_minutes_by_weekday"].values()))) / Decimal(60)
            cands += [{"value": _s(stated), "source": x["stated_source"]}, {"value": _s(pattern), "source": x["pattern_source"]}]
            evidence = f"stated day length {_s(stated)} h vs work pattern {_s(pattern)} h per working day"
        q_hpd = Question(
            f"calendar_hours_per_day.{cid or 'UNASSIGNED'}",
            "Converts this calendar's hours to working days for the day-based thresholds.",
            f"The file does not state one day length for calendar '{cid}' ({cname}); working hours by "
            f"weekday in the file: {evidence}. How many hours make one working day on this calendar?",
            f"لا يحدد الملف طول يوم العمل للتقويم '{cid}'؛ ساعات العمل حسب أيام الأسبوع في الملف: {evidence}. "
            "كم ساعة تساوي يوم عمل واحد في هذا التقويم؟")
        v = fb.get(f"calendar_hours_per_day.{cid or 'UNASSIGNED'}", q_hpd, kind="decimal", minimum=Decimal("0"),
                   candidates=cands)
        if v is not None and v == 0:
            fb._miss(q_hpd, "must be greater than zero hours", None)  # qs_eitl has no exclusive minimum (see B2 log)
        elif v is not None:
            cal_hpd[cid] = v
    ddp = m.get("data_date_before_project_start")
    n_actual = sum(1 for a in parsed["activities"] if a.get("actual_start") or a.get("actual_finish"))
    if ddp and n_actual:
        fb.get("facts.data_date", Question(
            "facts.data_date", f"the file's data date {ddp['data_date']} is before its own project start "
            f"{ddp['project_start']} although {n_actual} activities carry actual dates",
            f"'{f}' records progress but its data date ({ddp['data_date']}) is before the project start "
            f"({ddp['project_start']}). What is the true data date of this update?",
            f"الملف '{f}' يسجل تقدمًا لكن تاريخ البيانات ({ddp['data_date']}) قبل بداية المشروع ({ddp['project_start']}). "
            "ما تاريخ البيانات الصحيح لهذا التحديث؟",
            [{"value": ddp["data_date"], "source": ddp["data_date_source"]},
             {"value": ddp["project_start"], "source": ddp["project_start_source"]}], "DECISIVE"), kind="text")
    fb.require_complete()
    confirmed_dd = next((u["value"] for u in fb.ledger() if u["field"] == "facts.data_date"), None)
    if confirmed_dd:
        work_all = [a for a in parsed["activities"] if not a["is_loe_or_summary"]]
        m = {**m, "invalid_dates_count": len(_invalid_dates(work_all, _dt(confirmed_dd))),
             "invalid_dates_note": f"measured against the confirmed data date {confirmed_dd}"}

    hard_set = {str(x).strip().upper() for x in (hard_types if isinstance(hard_types, list) else str(hard_types).split(","))
                if str(x).strip()}
    pool = acts
    normal = [a for a in pool if not a["is_milestone_by_type"]
              and not (zero_is_mile and a["orig_duration_hours"] is not None and Decimal(a["orig_duration_hours"]) == 0)]
    n_pool, n_normal = len(pool), len(normal)

    def _over_days(a: dict[str, Any], field: str, days: Decimal) -> bool | None:
        if a[field] is None:
            return None
        return Decimal(a[field]) > days * cal_hpd[a["calendar_id"] or ""]

    high_float = [a["activity_code"] for a in normal if _over_days(a, "total_float_hours", thr["high_float_working_days"])]
    high_dur = [a["activity_code"] for a in normal if _over_days(a, "orig_duration_hours", thr["high_duration_working_days"])]
    float_unknown = [a["activity_code"] for a in normal if a["total_float_hours"] is None]
    hard = [a["activity_code"] for a in pool if {a["constraint_type"], a["constraint_type2"]} & hard_set]
    missing_logic = list(parsed["open_end_activities"])
    exempted: list[str] = []
    if exempt_ends:
        # The exempt start / finish is identified by the file when there is exactly one candidate; with several
        # candidates the Engineer names it (options = the candidates, cited to the file). The engine never picks.
        for key, label_en, label_ar in (
            ("open_start_candidates", "project start", "بداية المشروع"),
            ("open_finish_candidates", "project finish", "نهاية المشروع"),
        ):
            cands = parsed[key]
            if len(cands) == 1:
                exempted.append(cands[0])
            elif len(cands) > 1:
                fk = f"definitions.{key.replace('open_', '').replace('_candidates', '')}_activity"
                pick = fb.get(fk, Question(
                    fk, "Only the single project start / finish is exempt from missing logic.",
                    f"Several activities in '{f}' have no {'predecessor' if 'start' in key else 'successor'}: which one is the "
                    f"{label_en}?", f"توجد عدة أنشطة في '{f}' يمكن أن تكون {label_ar}: أيها هو {label_ar}؟"),
                    kind="enum", choices=cands,
                    candidates=[{"value": c, "source": {"type": "document", "file": f, "locator": f"Activity {c}"}} for c in cands])
                if pick is not None:
                    exempted.append(pick)
        fb.require_complete()
        missing_logic = [c for c in missing_logic if c not in exempted]
    n_links = m["evaluated_relationships"]
    fs = sum(v for k, v in m["relationship_type_counts"].items() if k.endswith("FS"))
    missing_rsrc = parsed["missing_resource_activities"]
    rsrc_den = sum(1 for a in normal if a["orig_duration_hours"] is not None and Decimal(a["orig_duration_hours"]) > 0)

    checks = [
        {"check": "missing_logic", "count": len(missing_logic), "denominator": n_pool, "pct": _pct(len(missing_logic), n_pool),
         "limit_pct_max": _s(thr["missing_logic_max_pct"]), "pass": _pct_ok(len(missing_logic), n_pool, thr["missing_logic_max_pct"]),
         "activities": missing_logic, "exempted_as_project_start_or_finish": exempted,
         "note": None if not exempt_ends or len(exempted) == 2 else
         "Exemption applies only where the file has exactly one open start / one open finish candidate; "
         f"candidates: starts {parsed['open_start_candidates']}, finishes {parsed['open_finish_candidates']}."},
        {"check": "leads", "count": m["leads_negative_lag_count"], "limit_count_max": thr["leads_max_count"],
         "pass": m["leads_negative_lag_count"] <= thr["leads_max_count"]},
        {"check": "lags", "count": m["positive_lags_count"], "denominator": n_links, "pct": _pct(m["positive_lags_count"], n_links),
         "limit_pct_max": _s(thr["lags_max_pct"]), "pass": _pct_ok(m["positive_lags_count"], n_links, thr["lags_max_pct"])},
        {"check": "fs_relationships", "count": fs, "denominator": n_links, "pct": _pct(fs, n_links),
         "limit_pct_min": _s(thr["fs_relationships_min_pct"]),
         "pass": _pct_ok(fs, n_links, thr["fs_relationships_min_pct"], minimum=True)},
        {"check": "hard_constraints", "count": len(hard), "denominator": n_pool, "pct": _pct(len(hard), n_pool),
         "limit_pct_max": _s(thr["hard_constraints_max_pct"]), "hard_constraint_types": sorted(hard_set),
         "pass": _pct_ok(len(hard), n_pool, thr["hard_constraints_max_pct"]), "activities": hard},
        {"check": "high_float", "count": len(high_float), "denominator": n_normal, "pct": _pct(len(high_float), n_normal),
         "threshold_working_days": _s(thr["high_float_working_days"]), "limit_pct_max": _s(thr["high_float_max_pct"]),
         "pass": None if float_unknown else _pct_ok(len(high_float), n_normal, thr["high_float_max_pct"]),
         "activities": high_float, "total_float_not_stated": float_unknown},
        {"check": "negative_float", "count": m["negative_float_count"], "limit_count_max": thr["negative_float_max_count"],
         "pass": m["negative_float_count"] <= thr["negative_float_max_count"],
         "activities": parsed["negative_float_activities"]},
        {"check": "high_duration", "count": len(high_dur), "denominator": n_normal, "pct": _pct(len(high_dur), n_normal),
         "threshold_working_days": _s(thr["high_duration_working_days"]), "limit_pct_max": _s(thr["high_duration_max_pct"]),
         "pass": _pct_ok(len(high_dur), n_normal, thr["high_duration_max_pct"]), "activities": high_dur},
        {"check": "invalid_dates", "count": m["invalid_dates_count"], "limit_count_max": thr["invalid_dates_max_count"],
         "pass": None if m["invalid_dates_count"] is None else m["invalid_dates_count"] <= thr["invalid_dates_max_count"],
         "note": None if m["invalid_dates_count"] is not None else
         (m.get("invalid_dates_note") or "The file states no data date.")},
        {"check": "missing_resources",
         "count": None if missing_rsrc is None else sum(1 for c in missing_rsrc if c in {a["activity_code"] for a in normal}),
         "denominator": rsrc_den, "limit_pct_max": _s(thr["missing_resources_max_pct"]),
         "pass": None if missing_rsrc is None else _pct_ok(
             sum(1 for c in missing_rsrc if c in {a["activity_code"] for a in normal}), rsrc_den, thr["missing_resources_max_pct"]),
         "note": None if missing_rsrc is not None else "The file has no resource assignment table (TASKRSRC): not measurable."},
    ]
    not_measurable = [c["check"] for c in checks if c["pass"] is None]
    failed = [c["check"] for c in checks if c["pass"] is False]
    # A measured failure is definitive. PASS needs every check measured; otherwise the result is NOT_ASSESSABLE.
    if failed:
        overall = "FAIL"
    elif not_measurable:
        overall = "NOT_ASSESSABLE"
    else:
        overall = "PASS"
    return {
        "file_name": f,
        "overall": overall,
        "failed_checks": failed,
        "not_measurable_checks": not_measurable,
        "integrity_issues": integrity_issues,
        "integrity": integrity,
        "checks": checks,
        "population": {"evaluated_activities": n_pool, "non_milestone_activities": n_normal, "evaluated_relationships": n_links},
        "provenance": fb.ledger(),
    }


def probe_schedule_structure(sched_path: Path) -> dict[str, Any]:
    """Pass-1 compact schedule X-ray for Primavera `.xer` or MS Project `.xml` (threshold-free)."""
    parsed = parse_schedule_file(sched_path)
    return {
        "file_name": parsed["file_name"],
        "format": parsed["format"],
        "project_code": parsed["project_code"],
        "projects": parsed.get("projects", []),
        "data_date": parsed.get("data_date", ""),
        "project_start": parsed["project_start"],
        "project_finish": parsed["project_finish"],
        "total_activities": parsed["total_activities"],
        "milestones_count": parsed["milestones_count"],
        "critical_activities_count": parsed["critical_activities_count"],
        "calendars": [{k: v for k, v in c.items() if not k.startswith("_")} for c in parsed.get("calendars", [])],
        "work_calendars": parsed.get("work_calendars", []),
        "dcma_14_health": parsed["dcma_14_health"],
        "integrity_warnings": parsed.get("integrity_warnings", []),
        "open_start_candidates": parsed.get("open_start_candidates", []),
        "open_finish_candidates": parsed.get("open_finish_candidates", []),
        "zero_duration_tasks": parsed.get("zero_duration_tasks", []),
        "out_of_sequence_links": parsed.get("out_of_sequence_links", []),
        "stored_dates_contradict_logic": parsed.get("stored_dates_contradict_logic", []),
        "summary_task_links": parsed.get("summary_task_links", []),
        "milestones_preview": parsed["milestones"][:15],
        "milestones_preview_truncated": len(parsed["milestones"]) > 15,
    }


_ACT_FIELDS = ("activity_name", "task_type", "calendar_id", "work_calendar_uid", "orig_duration_hours",
               "constraint_type", "constraint_type2")


def compare_schedule_updates(earlier_path: Path, later_path: Path) -> dict[str, Any]:
    """Threshold-free comparison of two programmes of the same project (Pass 1 evidence for windows / claims).

    Reports what changed between the files - activities added / deleted / edited, recorded actual dates that were
    re-written, removed or back-dated into a period the earlier update already reported, calendars, and logic - and
    whether the later file's own stored dates still respect its logic. Nothing is judged: each change is cited to
    both files so the Engineer decides whether it is progress, a revision, or a manipulation to be explained.
    """
    a, b = parse_schedule_file(earlier_path), parse_schedule_file(later_path)
    fa, fbn = a["file_name"], b["file_name"]
    dda, ddb = a["dcma_14_health"].get("data_date") or a.get("data_date", ""), b.get("data_date", "")
    acts_a = {x["activity_code"]: x for x in a["activities"]}
    acts_b = {x["activity_code"]: x for x in b["activities"]}
    added = sorted(set(acts_b) - set(acts_a))
    deleted = sorted(set(acts_a) - set(acts_b))
    edited: list[dict[str, Any]] = []
    actual_changes: list[dict[str, Any]] = []
    full_dd_a = next((x for x in (a["dcma_14_health"].get("data_date"),) if x), "")
    for code in sorted(set(acts_a) & set(acts_b)):
        xa, xb = acts_a[code], acts_b[code]
        diff = {k: {"earlier": xa.get(k), "later": xb.get(k)} for k in _ACT_FIELDS
                if k in xa and k in xb and (xa.get(k) or "") != (xb.get(k) or "")}
        if diff:
            edited.append({"activity": code, "changes": diff})
        for k in ("actual_start", "actual_finish"):
            va, vb = xa.get(k) or "", xb.get(k) or ""
            if va and vb and va != vb:
                actual_changes.append({"activity": code, "field": k, "kind": "RECORDED_ACTUAL_REWRITTEN",
                                       "earlier": va, "later": vb})
            elif va and not vb:
                actual_changes.append({"activity": code, "field": k, "kind": "RECORDED_ACTUAL_REMOVED",
                                       "earlier": va, "later": ""})
            elif vb and not va and full_dd_a and vb[:10] < full_dd_a[:10]:
                actual_changes.append({"activity": code, "field": k, "kind": "BACKDATED_INTO_REPORTED_PERIOD",
                                       "earlier": "", "later": vb, "earlier_data_date": full_dd_a[:10]})
        if xa.get("is_complete") and not xb.get("is_complete"):
            actual_changes.append({"activity": code, "field": "status", "kind": "COMPLETION_REVERSED",
                                   "earlier": xa.get("status"), "later": xb.get("status")})

    def _rels(p: dict[str, Any]) -> dict[tuple[str, str, str], str | None]:
        code = {x["internal_id"]: x["activity_code"] for x in p["activities"]}
        out: dict[tuple[str, str, str], str | None] = {}
        for r in p["relationships"]:
            pc, sc = code.get(r.get("pred_task_id", "")), code.get(r.get("task_id", ""))
            if pc and sc:
                out[(pc, sc, str(r.get("pred_type")))] = r.get("lag_percent") and f"{r['lag_percent']}%" or r.get("lag_hr_cnt")
        return out

    ra, rb = _rels(a), _rels(b)
    pairs_a = {(k[0], k[1]): k[2] for k in ra}
    pairs_b = {(k[0], k[1]): k[2] for k in rb}
    logic = {
        "added": [{"pred": k[0], "succ": k[1], "type": k[2], "lag_hours": rb[k]} for k in sorted(set(rb) - set(ra))
                  if (k[0], k[1]) not in pairs_a],
        "removed": [{"pred": k[0], "succ": k[1], "type": k[2], "lag_hours": ra[k]} for k in sorted(set(ra) - set(rb))
                    if (k[0], k[1]) not in pairs_b],
        "type_changed": [{"pred": p_, "succ": s_, "earlier": pairs_a[(p_, s_)], "later": pairs_b[(p_, s_)]}
                         for (p_, s_) in sorted(set(pairs_a) & set(pairs_b)) if pairs_a[(p_, s_)] != pairs_b[(p_, s_)]],
        "lag_changed": [{"pred": k[0], "succ": k[1], "type": k[2], "earlier": ra[k], "later": rb[k]}
                        for k in sorted(set(ra) & set(rb)) if (ra[k] or "") != (rb[k] or "")],
    }
    cal_changes: list[dict[str, Any]] = []
    ca = {c.get("clndr_id") or c.get("calendar_uid"): c for c in a.get("calendars", []) + a.get("work_calendars", [])}
    cb = {c.get("clndr_id") or c.get("calendar_uid"): c for c in b.get("calendars", []) + b.get("work_calendars", [])}
    for cid in sorted(set(ca) | set(cb)):
        x, y = ca.get(cid), cb.get(cid)
        if x is None or y is None:
            cal_changes.append({"calendar": cid, "change": "ADDED" if x is None else "DELETED"})
            continue
        d = {}
        for k in ("hours_per_day", "_pattern", "working_minutes_by_weekday", "exceptions"):
            if k in x and k in y and x[k] != y[k]:
                d[k.lstrip("_")] = {"earlier": x[k], "later": y[k]}
        ex_a, ex_b = set(x.get("_exception_days") or []), set(y.get("_exception_days") or [])
        if ex_a != ex_b:
            def iso(v: set[str]) -> list[str]:
                return sorted((date(1899, 12, 30) + timedelta(days=int(n))).isoformat() for n in v)
            d["exceptions_added"], d["exceptions_removed"] = iso(ex_b - ex_a), iso(ex_a - ex_b)
        if d:
            cal_changes.append({"calendar": cid, "name": y.get("name"), "change": "EDITED", **d})
    mb = b["dcma_14_health"]
    order_ok = bool(dda and ddb and dda[:10] < ddb[:10])
    return {
        "earlier": {"file": fa, "project": a.get("project_code"), "data_date": dda},
        "later": {"file": fbn, "project": b.get("project_code"), "data_date": ddb},
        "data_dates_in_order": order_ok,
        "summary": {"activities_added": len(added), "activities_deleted": len(deleted),
                    "activities_edited": len(edited), "recorded_actuals_changed": len(actual_changes),
                    "relationships_added": len(logic["added"]), "relationships_removed": len(logic["removed"]),
                    "relationship_types_changed": len(logic["type_changed"]),
                    "relationship_lags_changed": len(logic["lag_changed"]), "calendars_changed": len(cal_changes)},
        "activities_added": added, "activities_deleted": deleted, "activities_edited": edited,
        "recorded_actuals_changed": actual_changes, "logic_changes": logic, "calendar_changes": cal_changes,
        "later_file_self_consistency": {
            "stored_dates_contradict_logic_count": mb["stored_dates_contradict_logic_count"],
            "stored_dates_contradict_logic": b.get("stored_dates_contradict_logic", []),
            "invalid_dates_count": mb.get("invalid_dates_count"),
            "note": "Necessary-condition check on the later file's own stored dates; the claims CPM engine "
                    "(delay-analysis-tia --compare-updates) re-schedules a P6 file and compares every stored date.",
        },
        "source": {"earlier": {"type": "document", "file": fa, "locator": "whole file"},
                   "later": {"type": "document", "file": fbn, "locator": "whole file"}},
    }


def schedule_to_graph_entities(
    sched_path: Path, *, rev_code: str, discipline: str = "Project Controls & Planning"
) -> tuple[dict[str, Any], list[GraphNode], list[GraphEdge]]:
    """Convert Primavera `.xer` or MS Project `.xml` into `SCHEDULE_ACTIVITY` nodes and `PRECEDES_ACTIVITY` edges."""
    parsed = parse_schedule_file(sched_path)
    nodes: list[GraphNode] = []
    edges: list[GraphEdge] = []
    id_map: dict[str, str] = {}

    # Flags only from threshold-free facts of the file itself (no standard applied here).
    bad_codes = (
        set(parsed["negative_float_activities"])
        | set(parsed.get("orphan_activities", []))
        | set(parsed.get("cyclic_activities", []))
        | set(parsed.get("invalid_date_activities", []))
    )

    for act in parsed["activities"]:
        if act["is_loe_or_summary"]:
            continue
        nid = f"SCHED:{sched_path.stem}:{act['activity_code']}"
        id_map[act["internal_id"]] = nid
        dur = f"{act['orig_duration_days']}d" if act["orig_duration_days"] is not None else f"{act['orig_duration_hours']}h"
        tfl = (f"{act['total_float_days']}d" if act["total_float_days"] is not None
               else (f"{act['total_float_hours']}h" if act["total_float_hours"] is not None else "not stated"))
        body_parts = [
            f"[{act['wbs_path'] or parsed['project_code']}] {act['activity_name']}",
            f"Duration: {dur} | Start: {act['start_date']} | Finish: {act['finish_date']}",
            f"Total Float: {tfl} | Critical: {act['is_critical']} | Milestone: {act['is_milestone']}",
        ]
        if act["constraint_type"]:
            body_parts.append(f"Constraint: {act['constraint_type']}")
        nodes.append(
            GraphNode(
                node_id=nid,
                node_type="SCHEDULE_ACTIVITY",
                title=f"{act['activity_code']}: {act['activity_name']}",
                body=" | ".join(body_parts),
                discipline=discipline,
                zone_or_building=act["wbs_path"],
                tracking_stage="VERIFIED",
                first_seen_rev=rev_code,
                last_modified_rev=rev_code,
                quantity=act["orig_duration_days"] if act["orig_duration_days"] is not None else act["orig_duration_hours"],
                unit="days" if act["orig_duration_days"] is not None else "hours",
                confidence_mode="EXTRACTED_CODE",
                status_flag="RFI_CONFLICT" if act["activity_code"] in bad_codes else "OK",
                source_file=sched_path.name,
                source_locator=f"Activity {act['activity_code']}",
                metadata=act,
            )
        )

    # P6 can hold two relationship types between the same pair (e.g. FS + FF with lag); the graph keys edges on
    # (source, target, type), so parallel links are merged into one edge whose reason lists every relationship.
    merged: dict[tuple[str, str], list[str]] = {}
    for rel in parsed["relationships"]:
        src = id_map.get(rel.get("pred_task_id", ""))
        dst = id_map.get(rel.get("task_id", ""))
        if src and dst:
            if rel.get("lag_percent"):
                lag_txt = f"{rel['lag_percent']}%"
            elif rel.get("lag_days") is not None:
                lag_txt = f"{rel['lag_days']}d"
            else:
                lag_txt = f"{rel['lag_hr_cnt']}h" if rel.get('lag_hr_cnt') not in (None, '') else 'lag not stated'
            merged.setdefault((src, dst), []).append(f"{rel.get('pred_type')} (Lag: {lag_txt})")
    for (src, dst), reasons in merged.items():
        edges.append(
            GraphEdge(
                source_id=src,
                target_id=dst,
                edge_type="PRECEDES_ACTIVITY",
                reason=" + ".join(reasons),
                source_locator=sched_path.name,
            )
        )

    return parsed, nodes, edges
