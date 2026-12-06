#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""CharterQS v0.0.1 — Deterministic Primavera P6 (.xer) & MS Project (.xml) Schedule Engine & DCMA 14-Point Auditor.

Zero external dependencies, zero hardcoded activity-name assumptions:
- Parses native Primavera P6 `.xer` tab-delimited relational tables (`PROJECT`, `PROJWBS`, `CALENDAR`, `TASK`, `TASKPRED`)
  and Microsoft Project `.xml` (`Tasks`, `PredecessorLink`).
- Computes DCMA 14-Point Schedule Assessment metrics deterministically on the DCMA population (incomplete,
  non-summary, non-LOE activities): Missing Logic, Leads, Lags, Non-FS Relationships, Hard Constraints
  (MSO/MFO/SNLT/FNLT/Mandatory, primary or secondary), High Float > 44d, Negative Float, High Duration > 44d,
  Invalid Dates vs. data date, Missing Resources, plus out-of-sequence progress and logic loops.
- Honours each P6 calendar's day length (`day_hr_cnt`, else derived from `clndr_data`), the project's
  relationship-lag calendar option and its critical-path definition.
- Emits structured `GraphNode` (`SCHEDULE_ACTIVITY`) and `GraphEdge` (`PRECEDES_ACTIVITY`) records for `TenderGraphDB`.
"""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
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


def _dec_div(num: Any, den: Decimal = Decimal("8")) -> Decimal:
    try:
        if num is None or str(num).strip() == "":
            return Decimal("0")
        return (Decimal(str(num).strip()) / den).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    except Exception:
        return Decimal("0")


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


def _clndr_data_hours_per_day(clndr_data: str) -> Decimal | None:
    """Average working hours per working weekday from a P6 ``clndr_data`` blob (both ``s|..|f|..`` and ``f|..|s|..``)."""
    if not clndr_data:
        return None
    i0 = clndr_data.find("DaysOfWeek")
    if i0 < 0:
        return None
    ends = [i for i in (clndr_data.find("Exceptions", i0), clndr_data.find("VIEW", i0)) if i > 0]
    body = clndr_data[i0 : min(ends) if ends else len(clndr_data)]
    marks = list(_CLNDR_DAY_RE.finditer(body))
    day_hours: list[Decimal] = []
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
            day_hours.append(Decimal(minutes) / Decimal(60))
    if not day_hours:
        return None
    return (sum(day_hours) / Decimal(len(day_hours))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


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


def _compute_dcma(
    acts: list[dict[str, Any]],
    rels: list[dict[str, Any]],
    *,
    data_date: str,
    resource_task_ids: set[str] | None,
    cycle_count: int,
    cyclic_activity_ids: list[str],
    broken_links: list[dict[str, str]],
) -> tuple[dict[str, Any], dict[str, list[str]]]:
    """DCMA 14-Point metrics on the DCMA population: incomplete, non-summary, non-LOE activities.

    ``acts`` items need: internal_id, activity_code, is_milestone, is_loe_or_summary, is_complete, total_float_days,
    orig_duration_days, constraint_type, constraint_type2, predecessors_count, successors_count, start/finish dates,
    actual_start, actual_finish. Relationship metrics (leads, lags, types) are counted on links whose successor is
    incomplete (links between two completed activities can no longer drive the forecast).
    """
    by_id = {a["internal_id"]: a for a in acts}
    work = [a for a in acts if not a["is_loe_or_summary"]]
    pool = [a for a in work if not a["is_complete"]]
    normal = [a for a in pool if not a["is_milestone"]]
    n_eval = max(1, len(pool))
    empty_schedule = len(work) == 0

    no_pred = [a for a in pool if a["predecessors_count"] == 0]
    no_succ = [a for a in pool if a["successors_count"] == 0]
    # Exempt only the single project start (an open start that drives successors) and the single project finish
    # (an open finish that is driven by predecessors). An orphan with neither link is never exempt.
    start_cands = sorted(
        [a for a in no_pred if a["successors_count"] > 0],
        key=lambda a: (0 if a["is_milestone"] else 1, a["start_date"] or "9999-99-99"),
    )
    finish_cands = sorted(
        [a for a in no_succ if a["predecessors_count"] > 0],
        key=lambda a: (1 if a["is_milestone"] else 0, a["finish_date"] or ""),
        reverse=True,
    )
    exempt = {c[0]["internal_id"] for c in (start_cands, finish_cands) if c}
    missing_ids = {a["internal_id"] for a in no_pred + no_succ} - exempt

    live_rels = [
        r for r in rels
        if r.get("task_id") in by_id and r.get("pred_task_id") in by_id and not by_id[r["task_id"]]["is_complete"]
    ]
    n_links = max(1, len(live_rels))
    def _lag_sign(r: dict[str, Any]) -> Decimal:
        # Percentage lags (MS Project LagFormat 19/20) carry their sign in lag_percent, not in lag_days.
        return Decimal(r["lag_percent"]) if r.get("lag_percent") else Decimal(r["lag_days"])

    neg_lag = [r for r in live_rels if _lag_sign(r) < 0]
    pos_lag = [r for r in live_rels if _lag_sign(r) > 0]
    fs_links = [r for r in live_rels if str(r.get("pred_type", "")).upper().endswith("FS")]

    hard = [a for a in pool if a["constraint_type"] in P6_HARD_CONSTRAINTS or a.get("constraint_type2", "") in P6_HARD_CONSTRAINTS]
    tf = lambda a: Decimal(a["total_float_days"]) if a["total_float_days"] is not None else None  # noqa: E731
    neg_float = [a for a in pool if tf(a) is not None and tf(a) < 0]
    high_float = [a for a in normal if tf(a) is not None and tf(a) > Decimal("44")]
    high_dur = [a for a in normal if Decimal(a["orig_duration_days"]) > Decimal("44")]

    invalid: list[dict[str, Any]] = []
    if data_date:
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

    no_rsrc: list[dict[str, Any]] | None = None
    if resource_task_ids is not None:
        no_rsrc = [a for a in normal if a["internal_id"] not in resource_task_ids and Decimal(a["orig_duration_days"]) > 0]

    # Out-of-sequence progress: a successor has progressed further than its relationship allows.
    oos: list[dict[str, str]] = []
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

    pct = lambda n, d: round(100.0 * n / d, 2)  # noqa: E731
    health = {
        "dcma_population": "incomplete non-summary non-LOE activities",
        "evaluated_activities": len(pool),
        "completed_activities_excluded": len(work) - len(pool),
        "empty_schedule": empty_schedule,
        "data_date": data_date[:10],
        "total_relationships": len(rels),
        "evaluated_relationships": len(live_rels),
        "missing_logic_count": len(missing_ids),
        "missing_logic_pct": pct(len(missing_ids), n_eval),
        "leads_negative_lag_count": len(neg_lag),
        "leads_pct": pct(len(neg_lag), n_links),
        "positive_lags_count": len(pos_lag),
        "positive_lags_pct": pct(len(pos_lag), n_links),
        "fs_relationship_pct": pct(len(fs_links), n_links),
        "hard_constraints_count": len(hard),
        "hard_constraints_pct": pct(len(hard), n_eval),
        "high_float_gt_44d_count": len(high_float),
        "high_float_pct": pct(len(high_float), max(1, len(normal))),
        "negative_float_count": len(neg_float),
        "high_duration_gt_44d_count": len(high_dur),
        "high_duration_pct": pct(len(high_dur), max(1, len(normal))),
        "invalid_dates_count": len(invalid) if data_date else None,
        "missing_resources_count": len(no_rsrc) if no_rsrc is not None else None,
        "out_of_sequence_count": len(oos),
        "cycle_count": cycle_count,
        "cyclic_activity_ids": cyclic_activity_ids[:25],
        "broken_links_count": len(broken_links),
        "dcma_compliant": (
            not empty_schedule
            and cycle_count == 0
            and len(broken_links) == 0
            and len(neg_lag) == 0
            and len(neg_float) == 0
            and len(invalid) == 0
            and (100.0 * len(missing_ids) / n_eval) <= 5.0
            and (100.0 * len(hard) / n_eval) <= 5.0
        ),
    }
    lists = {
        "negative_float_activities": [a["activity_code"] for a in neg_float],
        "missing_logic_activities": [a["activity_code"] for a in pool if a["internal_id"] in missing_ids],
        "hard_constraint_activities": [a["activity_code"] for a in hard],
        "invalid_date_activities": [a["activity_code"] for a in invalid],
        "out_of_sequence_links": oos[:200],
        "negative_lag_links": [
            {"pred": r.get("pred_task_id"), "succ": r.get("task_id"), "type": r.get("pred_type"), "lag_days": r["lag_days"]}
            for r in neg_lag
        ],
    }
    return health, lists


def parse_xer_file(xer_path: Path, encoding: str | None = None) -> dict[str, Any]:
    """Parse Primavera P6 `.xer` file into structured WBS, Activities, Logic Links, and DCMA 14-Point Health."""
    raw_text, source_encoding = _decode_xer(xer_path.read_bytes(), encoding)
    tables, rsrc_task_ids, has_taskrsrc, integrity_warnings = _read_xer_tables(raw_text)
    del raw_text

    projects = tables.get("PROJECT", [])
    calendars = tables.get("CALENDAR", [])
    wbs_rows = tables.get("PROJWBS", [])
    tasks = tables.get("TASK", [])
    preds = tables.get("TASKPRED", [])
    sched_opts = (tables.get("SCHEDOPTIONS") or [{}])[0]
    proj0 = projects[0] if projects else {}

    # Calendar day length: day_hr_cnt when exported, else derived from the clndr_data work pattern, else 8 h.
    hours_per_day_by_cal: dict[str, Decimal] = {}
    calendar_summary: list[dict[str, str]] = []
    for cal in calendars:
        cid = cal.get("clndr_id", "")
        src = "day_hr_cnt"
        try:
            hpd = Decimal(cal.get("day_hr_cnt") or "0")
        except Exception:
            hpd = Decimal("0")
        if hpd <= 0:
            derived = _clndr_data_hours_per_day(cal.get("clndr_data", ""))
            hpd, src = (derived, "clndr_data") if derived and derived > 0 else (Decimal("8"), "default_8h")
        if cid:
            hours_per_day_by_cal[cid] = hpd
            calendar_summary.append({"clndr_id": cid, "name": cal.get("clndr_name", ""), "hours_per_day": str(hpd), "source": src})
    default_cal = proj0.get("clndr_id") or next((c.get("clndr_id", "") for c in calendars if c.get("default_flag") == "Y"), "")

    wbs_by_id: dict[str, dict[str, str]] = {w.get("wbs_id", ""): w for w in wbs_rows if w.get("wbs_id")}

    def _wbs_path(wid: str) -> str:
        chain: list[str] = []
        seen: set[str] = set()
        cur = wid
        while cur and cur in wbs_by_id and cur not in seen:
            seen.add(cur)
            w = wbs_by_id[cur]
            nm = w.get("wbs_name") or w.get("wbs_short_name") or cur
            chain.append(nm)
            cur = w.get("parent_wbs_id", "")
        return " > ".join(reversed(chain))

    task_by_id: dict[str, dict[str, str]] = {t.get("task_id", ""): t for t in tasks if t.get("task_id")}
    valid_task_ids: set[str] = set(task_by_id)
    pred_cnt: dict[str, int] = {}
    succ_cnt: dict[str, int] = {}
    valid_edges: list[tuple[str, str]] = []
    broken_links: list[dict[str, str]] = []
    valid_rels: list[dict[str, Any]] = []

    # P6 schedule option "Calendar for scheduling relationship lag" (predecessor is the P6 default).
    lag_basis = (sched_opts.get("sched_calendar_on_relationship_lag") or "rcal_Predecessor").strip()

    def _lag_hpd(pred_id: str, succ_id: str) -> Decimal:
        low = lag_basis.lower()
        if "24" in low:
            return Decimal("24")
        if "successor" in low:
            cid = task_by_id.get(succ_id, {}).get("clndr_id", "")
        elif "projdefault" in low or "project" in low:
            cid = default_cal
        else:
            cid = task_by_id.get(pred_id, {}).get("clndr_id", "")
        return hours_per_day_by_cal.get(cid, Decimal("8"))

    for pr in preds:
        succ_id = pr.get("task_id", "")
        pred_id = pr.get("pred_task_id", "")
        ptype = (pr.get("pred_type") or "PR_FS").strip().upper()
        pr["pred_type"] = ptype
        pr["lag_days"] = str(_dec_div(pr.get("lag_hr_cnt"), _lag_hpd(pred_id, succ_id)))
        if not succ_id or not pred_id or succ_id not in valid_task_ids or pred_id not in valid_task_ids:
            broken_links.append({"pred": pred_id, "succ": succ_id, "type": ptype})
            continue
        pred_cnt[succ_id] = pred_cnt.get(succ_id, 0) + 1
        succ_cnt[pred_id] = succ_cnt.get(pred_id, 0) + 1
        valid_edges.append((pred_id, succ_id))
        valid_rels.append(pr)

    # Project critical-path definition: total float <= critical_drtn_hr_cnt, or the P6 longest path.
    try:
        crit_thr_hr = Decimal(proj0.get("critical_drtn_hr_cnt") or "0")
    except Exception:
        crit_thr_hr = Decimal("0")
    longest_path = "drivpath" in (proj0.get("critical_path_type") or "").lower()
    data_date = _dt(proj0.get("last_recalc_date") or proj0.get("next_data_date") or "")

    activities: list[dict[str, Any]] = []
    code_by_id: dict[str, str] = {}
    for t in tasks:
        tid = t.get("task_id", "")
        tcode = t.get("task_code") or tid
        if tid:
            code_by_id[tid] = tcode
        tname = t.get("task_name") or tcode
        ttype = (t.get("task_type") or "TT_Task").strip()
        hpd = hours_per_day_by_cal.get(t.get("clndr_id", ""), Decimal("8"))

        orig_dur_d = _dec_div(t.get("target_drtn_hr_cnt"), hpd)
        rem_dur_d = _dec_div(t.get("remain_drtn_hr_cnt") or t.get("target_drtn_hr_cnt"), hpd)
        tf_raw = (t.get("total_float_hr_cnt") or "").strip()
        total_float_d = _dec_div(tf_raw, hpd) if tf_raw != "" else None
        status = (t.get("status_code") or "").strip()
        act_start = _dt(t.get("act_start_date", ""))
        act_finish = _dt(t.get("act_end_date", ""))
        is_complete = status == "TK_Complete" or (not status and bool(act_finish))

        if is_complete:
            is_critical = False
        elif longest_path:
            is_critical = (t.get("driving_path_flag") or "").upper() == "Y"
        else:
            try:
                is_critical = tf_raw != "" and Decimal(tf_raw) <= crit_thr_hr
            except Exception:
                is_critical = False

        start_dt = (t.get("act_start_date") or t.get("early_start_date") or t.get("target_start_date") or "")[:10]
        finish_dt = (t.get("act_end_date") or t.get("early_end_date") or t.get("target_end_date") or "")[:10]
        is_milestone = ttype in ("TT_Mile", "TT_FinMile") or orig_dur_d == Decimal("0")

        activities.append({
            "internal_id": tid,
            "activity_code": tcode,
            "activity_name": tname,
            "task_type": ttype,
            "status": status,
            "wbs_path": _wbs_path(t.get("wbs_id", "")),
            "orig_duration_days": str(orig_dur_d),
            "rem_duration_days": str(rem_dur_d),
            "total_float_days": str(total_float_d) if total_float_d is not None else None,
            "is_critical": is_critical,
            "is_complete": is_complete,
            "is_milestone": is_milestone,
            "is_loe_or_summary": ttype in ("TT_LOE", "TT_WBS"),
            "constraint_type": (t.get("cstr_type") or "").strip().upper(),
            "constraint_type2": (t.get("cstr_type2") or "").strip().upper(),
            "start_date": start_dt,
            "finish_date": finish_dt,
            "actual_start": act_start,
            "actual_finish": act_finish,
            "forecast_start": _dt(t.get("restart_date") or t.get("early_start_date") or ""),
            "forecast_finish": _dt(t.get("reend_date") or t.get("early_end_date") or ""),
            "predecessors_count": pred_cnt.get(tid, 0),
            "successors_count": succ_cnt.get(tid, 0),
        })

    cycle_count, cyclic_activity_ids = _detect_schedule_cycles(valid_task_ids, valid_edges, code_by_id)
    dcma_health, lists = _compute_dcma(
        activities,
        valid_rels,
        data_date=data_date,
        resource_task_ids=rsrc_task_ids if has_taskrsrc else None,
        cycle_count=cycle_count,
        cyclic_activity_ids=cyclic_activity_ids,
        broken_links=broken_links,
    )
    dcma_health["lag_calendar_basis"] = lag_basis
    dcma_health["file_integrity_ok"] = not integrity_warnings
    if integrity_warnings:
        dcma_health["dcma_compliant"] = False
    dcma_health["critical_definition"] = (
        "P6 longest path (driving_path_flag)" if longest_path else f"total float <= {crit_thr_hr} h (PROJECT.critical_drtn_hr_cnt)"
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
        "negative_lag_links": lists["negative_lag_links"],
        "negative_float_activities": lists["negative_float_activities"],
        "missing_logic_activities": lists["missing_logic_activities"],
        "hard_constraint_activities": lists["hard_constraint_activities"],
        "invalid_date_activities": lists["invalid_date_activities"],
        "out_of_sequence_links": lists["out_of_sequence_links"],
        "cyclic_activities": cyclic_activity_ids,
        "broken_links": broken_links,
        "dcma_14_health": dcma_health,
    }


def _txt_root(root: ET.Element, ns: str, tag: str) -> str:
    child = root.find(f"{ns}{tag}")
    return (child.text or "").strip() if child is not None and child.text else ""


def parse_msp_xml_file(xml_path: Path) -> dict[str, Any]:
    """Parse Microsoft Project `.xml` schedule into structured Activities, Links & DCMA Health."""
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

    # Project-level working day length (MS Project default: 480 minutes = 8 h).
    try:
        _mpd = Decimal(_txt_root(root, ns, "MinutesPerDay") or "480")
        hours_per_day = _mpd / Decimal("60") if _mpd > Decimal("0") else Decimal("8")
    except Exception:
        hours_per_day = Decimal("8")

    def _parse_iso_dur_days(dur_s: str) -> Decimal:
        # ISO-8601 work duration, e.g. PT80H0M0S or PT7H30M0S -> hours / working hours per day.
        m_t = re.fullmatch(r"\s*-?P(?:(\d+(?:\.\d+)?)D)?(?:T(?:(\d+(?:\.\d+)?)H)?(?:(\d+(?:\.\d+)?)M)?(?:(\d+(?:\.\d+)?)S)?)?\s*", dur_s or "")
        if not m_t or not any(m_t.groups()):
            return Decimal("0")
        d, h, mi, s = (Decimal(g) if g else Decimal("0") for g in m_t.groups())
        hours = h + mi / Decimal("60") + s / Decimal("3600")
        days = d + (hours / hours_per_day)
        return days.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    tasks_el = root.find(f"{ns}Tasks")
    activities: list[dict[str, Any]] = []
    preds: list[dict[str, str]] = []
    status_date = _dt(_txt_root(root, ns, "StatusDate") or _txt_root(root, ns, "CurrentDate"))
    ptype_map = {"0": "PR_FF", "1": "PR_FS", "2": "PR_SF", "3": "PR_SS"}

    if tasks_el is not None:
        for tel in tasks_el.findall(f"{ns}Task"):
            uid = _txt(tel, "UID")
            name = _txt(tel, "Name")
            if not uid or uid == "0" or not name or _txt(tel, "IsNull") == "1":
                continue
            is_sum = _txt(tel, "Summary") == "1"
            is_mile = _txt(tel, "Milestone") == "1"
            dur_d = _parse_iso_dur_days(_txt(tel, "Duration"))
            if dur_d == Decimal("0") and not is_sum:
                is_mile = True
            crit = _txt(tel, "Critical") == "1"
            cstr = _txt(tel, "ConstraintType")
            pct = _txt(tel, "PercentComplete")
            act_start = _dt(_txt(tel, "ActualStart"))
            act_finish = _dt(_txt(tel, "ActualFinish"))
            is_complete = pct == "100" or bool(act_finish)
            slack_raw = _txt(tel, "TotalSlack")
            try:
                # MSPDI TotalSlack is in tenths of a minute (4800 = one 8 h day).
                tf_days = (Decimal(slack_raw) / Decimal("600") / hours_per_day).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP) if slack_raw else None
            except Exception:
                tf_days = None

            for pl in tel.findall(f"{ns}PredecessorLink"):
                p_uid = _txt(pl, "PredecessorUID")
                ltype = _txt(pl, "Type") or "1"
                lag_raw = _txt(pl, "LinkLag") or "0"
                lag_fmt = _txt(pl, "LagFormat")
                if lag_fmt in ("19", "20"):
                    # Percentage lag (LinkLag = percent x 10 of the predecessor duration): kept as an unconverted flag.
                    lag_hr = "0"
                    lag_pct = str(Decimal(lag_raw) / Decimal("10"))
                else:
                    # MS Project LinkLag is in tenths of a minute (4800 = 1 standard 8h day).
                    lag_hr = str(Decimal(lag_raw) / Decimal("600"))
                    lag_pct = ""
                rel = {
                    "task_id": uid, "pred_task_id": p_uid, "pred_type": ptype_map.get(ltype, "PR_FS"),
                    "lag_hr_cnt": lag_hr, "lag_days": str(_dec_div(lag_hr, hours_per_day)),
                }
                if lag_pct:
                    rel["lag_percent"] = lag_pct
                preds.append(rel)

            activities.append({
                "internal_id": uid,
                "activity_code": f"A-{uid}",
                "activity_name": name,
                "task_type": "TT_WBS" if is_sum else ("TT_Mile" if is_mile else "TT_Task"),
                "status": "TK_Complete" if is_complete else ("TK_Active" if act_start else "TK_NotStart"),
                "wbs_path": _txt(tel, "WBS") or _txt(tel, "OutlineNumber"),
                "orig_duration_days": str(dur_d),
                "rem_duration_days": str(_parse_iso_dur_days(_txt(tel, "RemainingDuration")) if _txt(tel, "RemainingDuration") else dur_d),
                "total_float_days": str(tf_days) if tf_days is not None else ("0.00" if crit else None),
                "is_critical": crit and not is_complete,
                "is_complete": is_complete,
                "is_milestone": is_mile and not is_sum,
                "is_loe_or_summary": is_sum,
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
        ptype = pr.get("pred_type", "PR_FS")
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
    dcma_health, lists = _compute_dcma(
        activities,
        valid_rels,
        data_date=status_date,
        resource_task_ids=None,
        cycle_count=cycle_count,
        cyclic_activity_ids=cyclic_activity_ids,
        broken_links=broken_links,
    )
    dcma_health["percent_lag_links_count"] = sum(1 for p in preds if p.get("lag_percent"))
    dcma_health["critical_definition"] = "MS Project <Critical> flag"
    work = [a for a in activities if not a["is_loe_or_summary"]]
    all_s = sorted(a["start_date"] for a in work if a["start_date"])
    all_f = sorted(a["finish_date"] for a in work if a["finish_date"])

    return {
        "format": "MS_PROJECT_XML",
        "file_name": xml_path.name,
        "project_code": _txt(root, "Name") or xml_path.stem,
        "projects": [_txt(root, "Name") or xml_path.stem],
        "data_date": status_date[:10],
        "project_start": all_s[0] if all_s else "",
        "project_finish": all_f[-1] if all_f else "",
        "total_activities": len(activities),
        "milestones_count": sum(1 for a in work if a["is_milestone"]),
        "critical_activities_count": sum(1 for a in work if a["is_critical"]),
        "calendars": [],
        "milestones": [a for a in work if a["is_milestone"]],
        "activities": activities,
        "relationships": preds,
        "negative_lag_links": lists["negative_lag_links"],
        "negative_float_activities": lists["negative_float_activities"],
        "missing_logic_activities": lists["missing_logic_activities"],
        "hard_constraint_activities": lists["hard_constraint_activities"],
        "invalid_date_activities": lists["invalid_date_activities"],
        "out_of_sequence_links": lists["out_of_sequence_links"],
        "cyclic_activities": cyclic_activity_ids,
        "broken_links": broken_links,
        "dcma_14_health": dcma_health,
    }


def probe_schedule_structure(sched_path: Path) -> dict[str, Any]:
    """Pass-1 compact schedule X-ray for Primavera `.xer` or MS Project `.xml`."""
    parsed = parse_xer_file(sched_path) if sched_path.suffix.lower() == ".xer" else parse_msp_xml_file(sched_path)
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
        "calendars": parsed.get("calendars", [])[:40],
        "dcma_14_health": parsed["dcma_14_health"],
        "integrity_warnings": parsed.get("integrity_warnings", []),
        "hard_constraint_activities": parsed.get("hard_constraint_activities", [])[:25],
        "out_of_sequence_links": parsed.get("out_of_sequence_links", [])[:25],
        "milestones_preview": parsed["milestones"][:15],
    }


def schedule_to_graph_entities(
    sched_path: Path, discipline: str = "Project Controls & Planning", rev_code: str = "REV-00"
) -> tuple[dict[str, Any], list[GraphNode], list[GraphEdge]]:
    """Convert Primavera `.xer` or MS Project `.xml` into `SCHEDULE_ACTIVITY` nodes and `PRECEDES_ACTIVITY` edges."""
    parsed = parse_xer_file(sched_path) if sched_path.suffix.lower() == ".xer" else parse_msp_xml_file(sched_path)
    nodes: list[GraphNode] = []
    edges: list[GraphEdge] = []
    id_map: dict[str, str] = {}

    bad_codes = (
        set(parsed["negative_float_activities"])
        | set(parsed["missing_logic_activities"])
        | set(parsed["hard_constraint_activities"])
        | set(parsed.get("cyclic_activities", []))
        | set(parsed.get("invalid_date_activities", []))
    )

    for act in parsed["activities"]:
        if act["is_loe_or_summary"]:
            continue
        nid = f"SCHED:{sched_path.stem}:{act['activity_code']}"
        id_map[act["internal_id"]] = nid
        has_flag = act["activity_code"] in bad_codes
        body_parts = [
            f"[{act['wbs_path'] or parsed['project_code']}] {act['activity_name']}",
            f"Duration: {act['orig_duration_days']}d | Start: {act['start_date']} | Finish: {act['finish_date']}",
            f"Total Float: {act['total_float_days']}d | Critical: {act['is_critical']} | Milestone: {act['is_milestone']}",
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
                quantity=act["orig_duration_days"],
                unit="days",
                confidence_mode="EXTRACTED_CODE",
                status_flag="RFI_CONFLICT" if has_flag else "OK",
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
            lag_d = Decimal(rel["lag_days"]) if rel.get("lag_days") else _dec_div(rel.get("lag_hr_cnt"), Decimal("8"))
            lag_txt = f"{rel['lag_percent']}%" if rel.get("lag_percent") else f"{lag_d}d"
            merged.setdefault((src, dst), []).append(f"{rel.get('pred_type', 'PR_FS')} (Lag: {lag_txt})")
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
