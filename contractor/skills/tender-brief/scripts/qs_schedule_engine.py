#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""CharterQS v0.0.1 — Deterministic Primavera P6 (.xer) & MS Project (.xml) Schedule Engine & DCMA 14-Point Auditor.

Zero external dependencies, zero hardcoded activity-name assumptions:
- Parses native Primavera P6 `.xer` tab-delimited relational tables (`PROJECT`, `PROJWBS`, `CALENDAR`, `TASK`, `TASKPRED`)
  and Microsoft Project `.xml` (`Tasks`, `PredecessorLink`).
- Computes DCMA 14-Point Schedule Assessment metrics deterministically (Missing Logic, Negative Lags/Leads,
  Positive Lags, Non-FS Relationships, Hard Constraints, High Float > 44d, Negative Float, High Duration > 44d).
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


def parse_xer_file(xer_path: Path, encoding: str | None = None) -> dict[str, Any]:
    """Parse Primavera P6 `.xer` file into structured WBS, Activities, Logic Links, and DCMA 14-Point Health."""
    raw_text, source_encoding = _decode_xer(xer_path.read_bytes(), encoding)
    tables: dict[str, list[dict[str, str]]] = {}
    cur_table = ""
    cur_fields: list[str] = []

    for raw_line in raw_text.splitlines():
        if not raw_line:
            continue
        parts = raw_line.split("\t")
        rec_type = parts[0].strip()
        if rec_type == "%T" and len(parts) >= 2:
            cur_table = parts[1].strip().upper()
            tables.setdefault(cur_table, [])
            cur_fields = []
        elif rec_type == "%F" and cur_table:
            cur_fields = [f.strip().lower() for f in parts[1:]]
        elif rec_type == "%R" and cur_table and cur_fields:
            vals = parts[1:]
            row_dict = {
                cur_fields[i]: (vals[i].strip() if i < len(vals) else "")
                for i in range(len(cur_fields))
            }
            tables[cur_table].append(row_dict)

    projects = tables.get("PROJECT", [])
    calendars = tables.get("CALENDAR", [])
    wbs_rows = tables.get("PROJWBS", [])
    tasks = tables.get("TASK", [])
    preds = tables.get("TASKPRED", [])

    hours_per_day_by_cal: dict[str, Decimal] = {}
    for cal in calendars:
        cid = cal.get("clndr_id", "")
        try:
            hpd = Decimal(cal.get("day_hr_cnt") or "8")
            if hpd <= Decimal("0"):
                hpd = Decimal("8")
        except Exception:
            hpd = Decimal("8")
        if cid:
            hours_per_day_by_cal[cid] = hpd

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

    valid_task_ids: set[str] = {t.get("task_id", "") for t in tasks if t.get("task_id")}
    pred_by_task: dict[str, list[dict[str, str]]] = {}
    succ_by_task: dict[str, list[dict[str, str]]] = {}
    valid_edges: list[tuple[str, str]] = []
    broken_links: list[dict[str, str]] = []
    for pr in preds:
        succ_id = pr.get("task_id", "")
        pred_id = pr.get("pred_task_id", "")
        ptype = (pr.get("pred_type") or "PR_FS").strip().upper()
        if not succ_id or not pred_id or succ_id not in valid_task_ids or pred_id not in valid_task_ids:
            broken_links.append({"pred": pred_id, "succ": succ_id, "type": ptype})
            continue
        pred_by_task.setdefault(succ_id, []).append(pr)
        succ_by_task.setdefault(pred_id, []).append(pr)
        valid_edges.append((pred_id, succ_id))

    activities: list[dict[str, Any]] = []
    normal_tasks: list[dict[str, Any]] = []
    milestones: list[dict[str, Any]] = []
    hours_per_day_by_task: dict[str, Decimal] = {}
    code_by_id: dict[str, str] = {}

    for t in tasks:
        tid = t.get("task_id", "")
        tcode = t.get("task_code") or tid
        if tid:
            code_by_id[tid] = tcode
        tname = t.get("task_name") or tcode
        ttype = (t.get("task_type") or "TT_Task").strip()
        cal_id = t.get("clndr_id", "")
        hpd = hours_per_day_by_cal.get(cal_id, Decimal("8"))
        hours_per_day_by_task[tid] = hpd

        orig_dur_d = _dec_div(t.get("target_drtn_hr_cnt"), hpd)
        rem_dur_d = _dec_div(t.get("remain_drtn_hr_cnt") or t.get("target_drtn_hr_cnt"), hpd)
        tf_raw = t.get("total_float_hr_cnt")
        total_float_d = _dec_div(tf_raw, hpd) if (tf_raw is not None and str(tf_raw).strip() != "") else None

        cstr_type = (t.get("cstr_type") or "").strip()
        start_dt = (t.get("act_start_date") or t.get("early_start_date") or t.get("target_start_date") or "")[:10]
        finish_dt = (t.get("act_end_date") or t.get("early_end_date") or t.get("target_end_date") or "")[:10]
        wbs_crumb = _wbs_path(t.get("wbs_id", ""))

        is_milestone = ttype in ("TT_Mile", "TT_FinMile") or orig_dur_d == Decimal("0")
        is_loe_or_wbs = ttype in ("TT_LOE", "TT_WBS")

        act = {
            "internal_id": tid,
            "activity_code": tcode,
            "activity_name": tname,
            "task_type": ttype,
            "wbs_path": wbs_crumb,
            "orig_duration_days": str(orig_dur_d),
            "rem_duration_days": str(rem_dur_d),
            "total_float_days": str(total_float_d) if total_float_d is not None else None,
            "is_critical": bool(total_float_d is not None and total_float_d <= Decimal("0")),
            "is_milestone": is_milestone,
            "is_loe_or_summary": is_loe_or_wbs,
            "constraint_type": cstr_type,
            "start_date": start_dt,
            "finish_date": finish_dt,
            "predecessors_count": len(pred_by_task.get(tid, [])),
            "successors_count": len(succ_by_task.get(tid, [])),
        }
        activities.append(act)
        if is_milestone and not is_loe_or_wbs:
            milestones.append(act)
        elif not is_loe_or_wbs:
            normal_tasks.append(act)

    # Compute DCMA 14-Point Schedule Quality Assessment
    eval_pool = normal_tasks + milestones
    empty_schedule = len(eval_pool) == 0
    n_eval = max(1, len(eval_pool))
    cycle_count, cyclic_activity_ids = _detect_schedule_cycles(valid_task_ids, valid_edges, code_by_id)

    # Open ends: exempt the single project Start milestone/activity and single project Finish milestone/activity
    open_start = sorted(
        [a for a in eval_pool if a["predecessors_count"] == 0],
        key=lambda a: (0 if a["is_milestone"] else 1, a["start_date"] or "9999-99-99"),
    )
    # Sort open_finish so latest-finishing milestone comes first
    open_finish = sorted(
        [a for a in eval_pool if a["successors_count"] == 0],
        key=lambda a: (1 if a["is_milestone"] else 0, a["finish_date"] or ""),
        reverse=True,
    )
    excess_open_starts = open_start[1:] if len(open_start) > 1 else []
    excess_open_finishes = open_finish[1:] if len(open_finish) > 1 else []
    true_missing_logic_ids = {a["internal_id"] for a in (excess_open_starts + excess_open_finishes)}

    neg_lag_links: list[dict[str, Any]] = []
    pos_lag_links: list[dict[str, Any]] = []
    fs_count = 0
    for pr in preds:
        ptype = (pr.get("pred_type") or "PR_FS").strip().upper()
        if ptype.endswith("FS"):
            fs_count += 1
        # P6 measures lag on the successor's calendar, so convert hours with that calendar's day length.
        lag_d = _dec_div(pr.get("lag_hr_cnt"), hours_per_day_by_task.get(pr.get("task_id", ""), Decimal("8")))
        pr["lag_days"] = str(lag_d)
        if lag_d < Decimal("0"):
            neg_lag_links.append({"pred": pr.get("pred_task_id"), "succ": pr.get("task_id"), "type": ptype, "lag_days": str(lag_d)})
        elif lag_d > Decimal("0"):
            pos_lag_links.append({"pred": pr.get("pred_task_id"), "succ": pr.get("task_id"), "type": ptype, "lag_days": str(lag_d)})

    hard_cstr_tokens = {"CS_MEO", "CS_MSO", "CS_MANDFIN", "CS_MANDSTART"}
    hard_cstr_acts = [a for a in eval_pool if a["constraint_type"].upper() in hard_cstr_tokens]
    neg_float_acts = [a for a in eval_pool if a["total_float_days"] is not None and Decimal(a["total_float_days"]) < Decimal("0")]
    high_float_acts = [a for a in normal_tasks if a["total_float_days"] is not None and Decimal(a["total_float_days"]) > Decimal("44")]
    high_dur_acts = [a for a in normal_tasks if Decimal(a["orig_duration_days"]) > Decimal("44")]

    all_starts = sorted(a["start_date"] for a in activities if a["start_date"])
    all_finishes = sorted(a["finish_date"] for a in activities if a["finish_date"])
    proj_start = all_starts[0] if all_starts else ""
    proj_finish = all_finishes[-1] if all_finishes else ""

    n_links = max(1, len(preds))
    dcma_health = {
        "evaluated_activities": len(eval_pool),
        "empty_schedule": empty_schedule,
        "total_relationships": len(preds),
        "missing_logic_count": len(true_missing_logic_ids),
        "missing_logic_pct": round(100.0 * len(true_missing_logic_ids) / n_eval, 2),
        "leads_negative_lag_count": len(neg_lag_links),
        "leads_pct": round(100.0 * len(neg_lag_links) / n_links, 2),
        "positive_lags_count": len(pos_lag_links),
        "positive_lags_pct": round(100.0 * len(pos_lag_links) / n_links, 2),
        "fs_relationship_pct": round(100.0 * fs_count / n_links, 2),
        "hard_constraints_count": len(hard_cstr_acts),
        "hard_constraints_pct": round(100.0 * len(hard_cstr_acts) / n_eval, 2),
        "high_float_gt_44d_count": len(high_float_acts),
        "negative_float_count": len(neg_float_acts),
        "high_duration_gt_44d_count": len(high_dur_acts),
        "cycle_count": cycle_count,
        "cyclic_activity_ids": cyclic_activity_ids[:25],
        "broken_links_count": len(broken_links),
        "dcma_compliant": (
            not empty_schedule
            and cycle_count == 0
            and len(broken_links) == 0
            and len(neg_lag_links) == 0
            and len(neg_float_acts) == 0
            and (100.0 * len(true_missing_logic_ids) / n_eval) <= 5.0
            and (100.0 * len(hard_cstr_acts) / n_eval) <= 5.0
        ),
    }

    proj_code = projects[0].get("proj_short_name", xer_path.stem) if projects else xer_path.stem
    return {
        "format": "PRIMAVERA_XER",
        "file_name": xer_path.name,
        "source_encoding": source_encoding,
        "project_code": proj_code,
        "project_start": proj_start,
        "project_finish": proj_finish,
        "total_activities": len(activities),
        "milestones_count": len(milestones),
        "critical_activities_count": sum(1 for a in eval_pool if a["is_critical"]),
        "milestones": milestones,
        "activities": activities,
        "relationships": preds,
        "negative_lag_links": neg_lag_links,
        "negative_float_activities": [a["activity_code"] for a in neg_float_acts],
        "missing_logic_activities": [a["activity_code"] for a in eval_pool if a["internal_id"] in true_missing_logic_ids],
        "hard_constraint_activities": [a["activity_code"] for a in hard_cstr_acts],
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

    def _txt(el: ET.Element | None, tag: str) -> str:
        if el is None:
            return ""
        child = el.find(f"{ns}{tag}")
        return (child.text or "").strip() if child is not None else ""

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
    pred_cnt: dict[str, int] = {}
    succ_cnt: dict[str, int] = {}
    # Project-level working day length (MS Project default: 480 minutes = 8 h).
    try:
        _mpd = Decimal(_txt_root(root, ns, "MinutesPerDay") or "480")
        hours_per_day = _mpd / Decimal("60") if _mpd > Decimal("0") else Decimal("8")
    except Exception:
        hours_per_day = Decimal("8")

    if tasks_el is not None:
        for tel in tasks_el.findall(f"{ns}Task"):
            uid = _txt(tel, "UID")
            name = _txt(tel, "Name")
            if not uid or uid == "0" or not name:
                continue
            is_sum = _txt(tel, "Summary") == "1"
            is_mile = _txt(tel, "Milestone") == "1"
            dur_d = _parse_iso_dur_days(_txt(tel, "Duration"))
            if dur_d == Decimal("0") and not is_sum:
                is_mile = True
            crit = _txt(tel, "Critical") == "1"
            cstr = _txt(tel, "ConstraintType")  # 0=ASAP, 2=MSO, 3=MFO
            start_d = _txt(tel, "Start")[:10]
            fin_d = _txt(tel, "Finish")[:10]
            wbs = _txt(tel, "WBS") or _txt(tel, "OutlineNumber")

            for pl in tel.findall(f"{ns}PredecessorLink"):
                p_uid = _txt(pl, "PredecessorUID")
                ltype = _txt(pl, "Type")  # 1=FS, 0=FF, 2=SF, 3=SS
                lag_tenths_min = _txt(pl, "LinkLag") or "0"
                # MS Project LinkLag is in tenths of a minute (4800 = 1 standard 8h day)
                lag_hr = str(Decimal(lag_tenths_min) / Decimal("600"))
                ptype_map = {"0": "PR_FF", "1": "PR_FS", "2": "PR_SF", "3": "PR_SS"}
                preds.append({
                    "task_id": uid, "pred_task_id": p_uid, "pred_type": ptype_map.get(ltype, "PR_FS"),
                    "lag_hr_cnt": lag_hr, "lag_days": str(_dec_div(lag_hr, hours_per_day)),
                })

            activities.append({
                "internal_id": uid,
                "activity_code": f"A-{uid}",
                "activity_name": name,
                "task_type": "TT_WBS" if is_sum else ("TT_Mile" if is_mile else "TT_Task"),
                "wbs_path": wbs,
                "orig_duration_days": str(dur_d),
                "rem_duration_days": str(dur_d),
                "total_float_days": "0.00" if crit else None,
                "is_critical": crit,
                "is_milestone": is_mile and not is_sum,
                "is_loe_or_summary": is_sum,
                "constraint_type": "CS_MSO" if cstr in ("2", "3") else "",
                "start_date": start_d,
                "finish_date": fin_d,
                "predecessors_count": 0,
                "successors_count": 0,
            })

    valid_task_ids: set[str] = {a["internal_id"] for a in activities if a["internal_id"]}
    code_by_id: dict[str, str] = {a["internal_id"]: a["activity_code"] for a in activities if a["internal_id"]}
    valid_edges: list[tuple[str, str]] = []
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

    for a in activities:
        a["predecessors_count"] = pred_cnt.get(a["internal_id"], 0)
        a["successors_count"] = succ_cnt.get(a["internal_id"], 0)

    eval_pool = [a for a in activities if not a["is_loe_or_summary"]]
    empty_schedule = len(eval_pool) == 0
    n_eval = max(1, len(eval_pool))
    cycle_count, cyclic_activity_ids = _detect_schedule_cycles(valid_task_ids, valid_edges, code_by_id)
    open_s = sorted(
        [a for a in eval_pool if a["predecessors_count"] == 0],
        key=lambda a: (0 if a["is_milestone"] else 1, a["start_date"] or "9999-99-99"),
    )
    open_f = sorted(
        [a for a in eval_pool if a["successors_count"] == 0],
        key=lambda a: (1 if a["is_milestone"] else 0, a["finish_date"] or ""),
        reverse=True,
    )
    miss_ids = {a["internal_id"] for a in (open_s[1:] + open_f[1:])}
    neg_lags = [p for p in preds if Decimal(p["lag_hr_cnt"]) < Decimal("0")]
    hard_c = [a for a in eval_pool if a["constraint_type"]]
    all_s = sorted(a["start_date"] for a in eval_pool if a["start_date"])
    all_f = sorted(a["finish_date"] for a in eval_pool if a["finish_date"])

    return {
        "format": "MS_PROJECT_XML",
        "file_name": xml_path.name,
        "project_code": _txt(root, "Name") or xml_path.stem,
        "project_start": all_s[0] if all_s else "",
        "project_finish": all_f[-1] if all_f else "",
        "total_activities": len(activities),
        "milestones_count": sum(1 for a in eval_pool if a["is_milestone"]),
        "critical_activities_count": sum(1 for a in eval_pool if a["is_critical"]),
        "milestones": [a for a in eval_pool if a["is_milestone"]],
        "activities": activities,
        "relationships": preds,
        "negative_lag_links": neg_lags,
        "negative_float_activities": [],
        "missing_logic_activities": [a["activity_code"] for a in eval_pool if a["internal_id"] in miss_ids],
        "hard_constraint_activities": [a["activity_code"] for a in hard_c],
        "cyclic_activities": cyclic_activity_ids,
        "broken_links": broken_links,
        "dcma_14_health": {
            "evaluated_activities": len(eval_pool),
            "empty_schedule": empty_schedule,
            "total_relationships": len(preds),
            "missing_logic_count": len(miss_ids),
            "missing_logic_pct": round(100.0 * len(miss_ids) / n_eval, 2),
            "leads_negative_lag_count": len(neg_lags),
            "hard_constraints_count": len(hard_c),
            "hard_constraints_pct": round(100.0 * len(hard_c) / n_eval, 2),
            "cycle_count": cycle_count,
            "cyclic_activity_ids": cyclic_activity_ids[:25],
            "broken_links_count": len(broken_links),
            "dcma_compliant": (
                not empty_schedule
                and cycle_count == 0
                and len(broken_links) == 0
                and len(neg_lags) == 0
                and (100.0 * len(miss_ids) / n_eval) <= 5.0
                and (100.0 * len(hard_c) / n_eval) <= 5.0
            ),
        },
    }


def probe_schedule_structure(sched_path: Path) -> dict[str, Any]:
    """Pass-1 compact schedule X-ray for Primavera `.xer` or MS Project `.xml`."""
    parsed = parse_xer_file(sched_path) if sched_path.suffix.lower() == ".xer" else parse_msp_xml_file(sched_path)
    return {
        "file_name": parsed["file_name"],
        "format": parsed["format"],
        "project_code": parsed["project_code"],
        "project_start": parsed["project_start"],
        "project_finish": parsed["project_finish"],
        "total_activities": parsed["total_activities"],
        "milestones_count": parsed["milestones_count"],
        "critical_activities_count": parsed["critical_activities_count"],
        "dcma_14_health": parsed["dcma_14_health"],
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

    for rel in parsed["relationships"]:
        src = id_map.get(rel.get("pred_task_id", ""))
        dst = id_map.get(rel.get("task_id", ""))
        if src and dst:
            lag_d = Decimal(rel["lag_days"]) if rel.get("lag_days") else _dec_div(rel.get("lag_hr_cnt"), Decimal("8"))
            edges.append(
                GraphEdge(
                    source_id=src,
                    target_id=dst,
                    edge_type="PRECEDES_ACTIVITY",
                    reason=f"{rel.get('pred_type', 'PR_FS')} (Lag: {lag_d}d)",
                    source_locator=sched_path.name,
                )
            )

    return parsed, nodes, edges
