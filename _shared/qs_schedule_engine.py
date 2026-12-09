#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""CharterQS Deterministic Primavera P6 (.xer) & MS Project (.xml) Schedule Engine & DCMA 14-Point Auditor.

Zero external dependencies, zero hardcoded activity-name assumptions:
- Parses native Primavera P6 `.xer` tab-delimited relational tables (`PROJECT`, `PROJWBS`, `CALENDAR`, `TASK`, `TASKPRED`)
  including European/locale decimal-comma numbers (`"160,0"`, `"-16,0"`), multi-project files, and codepage auto-detection.
- Parses Microsoft Project `.xml` (`<Project>`, `Tasks`, `PredecessorLink`, `<TotalSlack>`, `P2W` week durations, `<IsNull>`, `<Active>`).
- Computes DCMA 14-Point Schedule Assessment metrics deterministically across both formats with full schema parity.
- Emits structured `GraphNode` (`SCHEDULE_ACTIVITY`) and `GraphEdge` (`PRECEDES_ACTIVITY`) records for `TenderGraphDB`.
"""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any

from qs_graph_db import GraphEdge, GraphNode

_NON_ASCII_RUN_RE = re.compile(rb"[\x80-\xff]+")
# Core Arabic letters in Windows-1256 (0xC1-0xDA, 0xDB, 0xDD-0xDF, 0xE1, 0xE3-0xE6, 0xEC-0xED)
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
# Bytes unused or punctuation in cp1256 Arabic words that appear heavily in Russian Cyrillic cp1251 lowercase (0xE0..0xFF)
_CP1251_CYRILLIC_ONLY_LOW = frozenset({0xE0, 0xE2, 0xE7, 0xE8, 0xE9, 0xEA, 0xEB, 0xEE, 0xEF, 0xF0, 0xF1, 0xF2, 0xF3, 0xF4, 0xF5, 0xF6, 0xF7, 0xF8, 0xF9, 0xFB, 0xFC, 0xFD, 0xFE, 0xFF})
# Lowercase Western European accented letters that are Latin in BOTH cp1252 and cp1256 (never Arabic letters)
_CP1252_STRONG_LATIN = frozenset({0xE0, 0xE2, 0xE7, 0xE8, 0xE9, 0xEA, 0xEB, 0xEE, 0xEF, 0xF4, 0xF9, 0xFB, 0xFC})
# Turkish cp1254 specific high bytes embedded inside ASCII Latin words (ğ=0xF0, Ğ=0xD0, ı=0xFD, İ=0xDD, ş=0xFE, Ş=0xDE)
_CP1254_TURKISH_BYTES = frozenset({0xD0, 0xDD, 0xDE, 0xF0, 0xFD, 0xFE})


def _parse_xer_decimal(raw_val: Any) -> Decimal | None:
    """Parse Primavera `.xer` numeric string handling European/locale decimal commas (`"160,0"`, `"-16,0"`)."""
    if raw_val is None:
        return None
    s = str(raw_val).strip()
    if not s:
        return None
    # Handle locale decimal comma ("160,0", "-40,5") vs thousands+decimal ("1.250,50" or "1,250.50")
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        if s.count(",") == 1:
            s = s.replace(",", ".")
        else:
            s = s.replace(",", "")
    try:
        d = Decimal(s)
        return d if d.is_finite() else None
    except InvalidOperation:
        return None


def _dec_div(num: Any, den: Decimal = Decimal("8")) -> Decimal:
    d_num = _parse_xer_decimal(num)
    if d_num is None or den == Decimal("0"):
        return Decimal("0")
    return (d_num / den).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def _is_ascii_alpha(b: int) -> bool:
    return (0x41 <= b <= 0x5A) or (0x61 <= b <= 0x7A)


def _detect_codepage(raw: bytes) -> str:
    """Deterministic zero-dependency Arabic (`cp1256`) vs Cyrillic (`cp1251`) vs Turkish (`cp1254`) vs Western (`cp1252`) scorer."""
    n = len(raw)
    ar_score = 0
    ar_bigrams = 0
    eu_score = 0
    tr_score = 0
    cyr_only_in_runs = 0
    long_non_ascii_runs = 0

    for m in _NON_ASCII_RUN_RE.finditer(raw):
        chunk = m.group(0)
        base = m.start()
        clen = len(chunk)
        touches_ascii = (base > 0 and _is_ascii_alpha(raw[base - 1])) or (
            base + clen < n and _is_ascii_alpha(raw[base + clen])
        )
        if clen >= 3 and not touches_ascii:
            long_non_ascii_runs += 1
            cyr_hits = sum(1 for b in chunk if b in _CP1251_CYRILLIC_ONLY_LOW)
            if cyr_hits > 0:
                cyr_only_in_runs += cyr_hits * 4

        if touches_ascii and clen <= 2:
            if any(b in _CP1254_TURKISH_BYTES for b in chunk):
                tr_score += 6
            if any(b in _CP1252_STRONG_LATIN for b in chunk):
                eu_score += 5
            continue

        i = 0
        while i < clen:
            b = chunk[i]
            if b in _CP1256_ARABIC_LETTERS:
                start = i
                while i < clen and chunk[i] in _CP1256_ARABIC_LETTERS:
                    i += 1
                run_len = i - start
                if run_len >= 2 and not touches_ascii:
                    ar_score += run_len * 2
                    for j in range(start, i - 1):
                        bg = chunk[j : j + 2]
                        if bg == b"\xc7\xe1":
                            ar_score += 8
                            ar_bigrams += 1
                        elif bg in _CP1256_ARABIC_BIGRAMS:
                            ar_score += 5
                            ar_bigrams += 1
            else:
                if b in _CP1252_STRONG_LATIN:
                    eu_score += 3
                i += 1

    # Russian Cyrillic words are pure non-ASCII runs packed with 0xE0/0xE2/0xE8/0xEE/0xF0..0xFF (absent from cp1256 Arabic letters)
    if long_non_ascii_runs > 0 and cyr_only_in_runs > ar_bigrams * 8 and cyr_only_in_runs >= 12:
        return "cp1251"
    if tr_score >= 6 and tr_score > eu_score and ar_bigrams == 0:
        return "cp1254"
    if ar_score >= 8 and ar_score > eu_score and (ar_bigrams >= 1 or cyr_only_in_runs == 0):
        return "cp1256"
    return "cp1252"


def _decode_xer(raw: bytes, encoding: str | None) -> tuple[str, str]:
    """Decode XER bytes trying strict UTF-8 first, then auto-scored Windows code pages."""
    if encoding:
        return raw.decode(encoding), encoding
    try:
        return raw.decode("utf-8-sig"), "utf-8"
    except UnicodeDecodeError:
        pass
    chosen = _detect_codepage(raw)
    for codec in (chosen, "cp1252", "cp1256", "cp1254", "cp1251"):
        try:
            return raw.decode(codec), codec
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1"), "latin-1"


def _detect_schedule_cycles(
    valid_task_ids: set[str],
    valid_edges: list[tuple[str, str]],
    code_by_id: dict[str, str],
) -> tuple[int, list[str]]:
    """Detect circular dependencies via Kahn topological sort + iterative Tarjan SCC (O(V + E), zero recursion)."""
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

    multi_project = len({p.get("proj_id", "") for p in projects if p.get("proj_id")}) > 1
    proj_short_by_id = {p.get("proj_id", ""): (p.get("proj_short_name") or p.get("proj_id", "")) for p in projects}

    hours_per_day_by_cal: dict[str, Decimal] = {}
    for cal in calendars:
        cid = cal.get("clndr_id", "")
        hpd = _parse_xer_decimal(cal.get("day_hr_cnt"))
        if hpd is None or hpd <= Decimal("0"):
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
    loe_or_wbs_ids: set[str] = {
        t.get("task_id", "")
        for t in tasks
        if t.get("task_id") and (t.get("task_type") or "").strip() in ("TT_LOE", "TT_WBS")
    }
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
        if succ_id not in loe_or_wbs_ids and pred_id not in loe_or_wbs_ids:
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
        raw_code = t.get("task_code") or tid
        pid = t.get("proj_id", "")
        tcode = f"{proj_short_by_id.get(pid, pid)}:{raw_code}" if (multi_project and pid) else raw_code
        if tid:
            code_by_id[tid] = tcode
        tname = t.get("task_name") or raw_code
        ttype = (t.get("task_type") or "TT_Task").strip()
        status_code = (t.get("status_code") or "").strip().upper()
        is_completed = status_code == "TK_COMPLETE"
        cal_id = t.get("clndr_id", "")
        hpd = hours_per_day_by_cal.get(cal_id, Decimal("8"))
        hours_per_day_by_task[tid] = hpd

        orig_dur_d = _dec_div(t.get("target_drtn_hr_cnt"), hpd)
        rem_dur_d = _dec_div(t.get("remain_drtn_hr_cnt") or t.get("target_drtn_hr_cnt"), hpd)
        tf_raw = t.get("total_float_hr_cnt")
        total_float_d = _dec_div(tf_raw, hpd) if (_parse_xer_decimal(tf_raw) is not None) else None

        cstr_type = (t.get("cstr_type") or "").strip()
        start_dt = (t.get("act_start_date") or t.get("early_start_date") or t.get("target_start_date") or "")[:10]
        finish_dt = (t.get("act_end_date") or t.get("early_end_date") or t.get("target_end_date") or "")[:10]
        wbs_crumb = _wbs_path(t.get("wbs_id", ""))

        is_milestone = ttype in ("TT_Mile", "TT_FinMile") or orig_dur_d == Decimal("0")
        is_loe_or_wbs = ttype in ("TT_LOE", "TT_WBS")

        act = {
            "internal_id": tid,
            "proj_id": pid,
            "activity_code": tcode,
            "activity_name": tname,
            "task_type": ttype,
            "status_code": status_code,
            "is_completed": is_completed,
            "wbs_path": wbs_crumb,
            "orig_duration_days": str(orig_dur_d),
            "rem_duration_days": str(rem_dur_d),
            "total_float_days": str(total_float_d) if total_float_d is not None else None,
            "is_critical": bool(not is_completed and total_float_d is not None and total_float_d <= Decimal("0")),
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

    # DCMA 14-Point evaluates incomplete tasks (falling back to all non-LOE tasks if 100% of tasks are marked complete)
    all_non_loe = normal_tasks + milestones
    incomplete_pool = [a for a in all_non_loe if not a["is_completed"]]
    eval_pool = incomplete_pool if incomplete_pool else all_non_loe
    incomplete_normal = [a for a in normal_tasks if not a["is_completed"]] or normal_tasks

    empty_schedule = len(eval_pool) == 0
    n_eval = max(1, len(eval_pool))
    cycle_count, cyclic_activity_ids = _detect_schedule_cycles(valid_task_ids, valid_edges, code_by_id)

    # Open ends per project scope: exempt 1 Start and 1 Finish per project in the .xer
    proj_buckets: dict[str, list[dict[str, Any]]] = {}
    for a in eval_pool:
        proj_buckets.setdefault(a.get("proj_id", ""), []).append(a)

    true_missing_logic_ids: set[str] = set()
    for p_acts in proj_buckets.values():
        open_start = sorted(
            [a for a in p_acts if a["predecessors_count"] == 0],
            key=lambda a: (0 if a["is_milestone"] else 1, a["start_date"] or "9999-99-99"),
        )
        open_finish = sorted(
            [a for a in p_acts if a["successors_count"] == 0],
            key=lambda a: (1 if a["is_milestone"] else 0, a["finish_date"] or ""),
            reverse=True,
        )
        for a in (open_start[1:] if len(open_start) > 1 else []) + (open_finish[1:] if len(open_finish) > 1 else []):
            true_missing_logic_ids.add(a["internal_id"])

    neg_lag_links: list[dict[str, Any]] = []
    pos_lag_links: list[dict[str, Any]] = []
    fs_count = 0
    for pr in preds:
        ptype = (pr.get("pred_type") or "PR_FS").strip().upper()
        if ptype.endswith("FS"):
            fs_count += 1
        lag_d = _dec_div(pr.get("lag_hr_cnt"), hours_per_day_by_task.get(pr.get("task_id", ""), Decimal("8")))
        pr["lag_days"] = str(lag_d)
        if lag_d < Decimal("0"):
            neg_lag_links.append({"pred": pr.get("pred_task_id"), "succ": pr.get("task_id"), "type": ptype, "lag_days": str(lag_d)})
        elif lag_d > Decimal("0"):
            pos_lag_links.append({"pred": pr.get("pred_task_id"), "succ": pr.get("task_id"), "type": ptype, "lag_days": str(lag_d)})

    hard_cstr_tokens = {"CS_MEO", "CS_MSO", "CS_MANDFIN", "CS_MANDSTART"}
    hard_cstr_acts = [a for a in eval_pool if a["constraint_type"].upper() in hard_cstr_tokens]
    neg_float_acts = [a for a in eval_pool if a["total_float_days"] is not None and Decimal(a["total_float_days"]) < Decimal("0")]
    high_float_acts = [a for a in incomplete_normal if a["total_float_days"] is not None and Decimal(a["total_float_days"]) > Decimal("44")]
    high_dur_acts = [a for a in incomplete_normal if Decimal(a["rem_duration_days"]) > Decimal("44")]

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
        "cyclic_activity_ids": cyclic_activity_ids,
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


def is_msp_project_xml(xml_path: Path) -> bool:
    """Quick streaming root-element check so non-schedule XML files (LandXML, Civil3D, ifcXML) are never misclassified."""
    try:
        for _event, elem in ET.iterparse(str(xml_path), events=("start",)):
            local_tag = elem.tag.split("}")[-1] if "}" in elem.tag else elem.tag
            return local_tag == "Project"
    except Exception:
        return False
    return False


def parse_msp_xml_file(xml_path: Path) -> dict[str, Any]:
    """Parse Microsoft Project `.xml` schedule into structured Activities, Links & Full DCMA-14 Health."""
    tree = ET.parse(str(xml_path))
    root = tree.getroot()
    ns = ""
    local_root = root.tag
    if root.tag.startswith("{"):
        ns = root.tag.split("}")[0] + "}"
        local_root = root.tag.split("}", 1)[1]
    if local_root != "Project":
        raise ValueError(f"[NOT_MSP_PROJECT_XML] XML root tag is <{local_root}>, expected Microsoft Project <Project>.")

    def _txt(el: ET.Element | None, tag: str) -> str:
        if el is None:
            return ""
        child = el.find(f"{ns}{tag}")
        return (child.text or "").strip() if child is not None else ""

    try:
        _mpd = Decimal(_txt_root(root, ns, "MinutesPerDay") or "480")
        hours_per_day = _mpd / Decimal("60") if _mpd > Decimal("0") else Decimal("8")
    except Exception:
        hours_per_day = Decimal("8")

    def _parse_iso_dur_days(dur_s: str) -> Decimal:
        # Supports optional negative sign, weeks (W), days (D), hours (H), minutes (M), seconds (S)
        m_t = re.fullmatch(
            r"\s*(-)?P(?:(\d+(?:\.\d+)?)W)?(?:(\d+(?:\.\d+)?)D)?(?:T(?:(\d+(?:\.\d+)?)H)?(?:(\d+(?:\.\d+)?)M)?(?:(\d+(?:\.\d+)?)S)?)?\s*",
            dur_s or "",
        )
        if not m_t or not any(m_t.groups()[1:]):
            return Decimal("0")
        sign = Decimal("-1") if m_t.group(1) else Decimal("1")
        w, d, h, mi, s = (Decimal(g) if g else Decimal("0") for g in m_t.groups()[1:])
        hours = h + mi / Decimal("60") + s / Decimal("3600")
        days = sign * (w * Decimal("5") + d + (hours / hours_per_day))
        return days.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    tasks_el = root.find(f"{ns}Tasks")
    activities: list[dict[str, Any]] = []
    preds: list[dict[str, str]] = []
    pred_cnt: dict[str, int] = {}
    succ_cnt: dict[str, int] = {}
    summary_uids: set[str] = set()

    if tasks_el is not None:
        for tel in tasks_el.findall(f"{ns}Task"):
            if _txt(tel, "IsNull") == "1" or _txt(tel, "Active") == "0":
                continue
            uid = _txt(tel, "UID")
            name = _txt(tel, "Name")
            if not uid or uid == "0" or not name:
                continue
            is_sum = _txt(tel, "Summary") == "1"
            if is_sum:
                summary_uids.add(uid)
            is_mile = _txt(tel, "Milestone") == "1"
            dur_d = _parse_iso_dur_days(_txt(tel, "Duration"))
            rem_raw = _txt(tel, "RemainingDuration")
            rem_d = _parse_iso_dur_days(rem_raw) if rem_raw else dur_d
            if dur_d == Decimal("0") and not is_sum:
                is_mile = True

            ts_raw = _txt(tel, "TotalSlack")
            tf_days: Decimal | None = None
            if ts_raw:
                ts_dec = _parse_xer_decimal(ts_raw)
                if ts_dec is not None:
                    # MS Project TotalSlack is in tenths of a minute (4800 = 1 standard 8h day)
                    tf_days = (ts_dec / (hours_per_day * Decimal("600"))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

            pct_comp = _parse_xer_decimal(_txt(tel, "PercentComplete") or "0") or Decimal("0")
            is_completed = (pct_comp >= Decimal("100")) or bool(_txt(tel, "ActualFinish"))
            crit = (not is_completed) and ((_txt(tel, "Critical") == "1") or (tf_days is not None and tf_days <= Decimal("0")))
            if tf_days is None and _txt(tel, "Critical") == "1":
                tf_days = Decimal("0.00")

            cstr = _txt(tel, "ConstraintType")  # 0=ASAP, 2=MSO, 3=MFO
            cstr_mapped = "CS_MSO" if cstr == "2" else ("CS_MEO" if cstr == "3" else "")
            start_d = _txt(tel, "Start")[:10]
            fin_d = _txt(tel, "Finish")[:10]
            wbs = _txt(tel, "WBS") or _txt(tel, "OutlineNumber")

            for pl in tel.findall(f"{ns}PredecessorLink"):
                p_uid = _txt(pl, "PredecessorUID")
                ltype = _txt(pl, "Type")  # 1=FS, 0=FF, 2=SF, 3=SS
                lag_tenths_min = _parse_xer_decimal(_txt(pl, "LinkLag") or "0") or Decimal("0")
                lag_fmt = _txt(pl, "LagFormat")
                if lag_fmt in ("19", "51"):  # percentage lag
                    lag_days_val = (dur_d * lag_tenths_min / Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
                    lag_hr = str(lag_days_val * hours_per_day)
                elif lag_fmt in ("9", "10", "37", "38"):  # elapsed 24h days
                    lag_hr = str(lag_tenths_min / Decimal("600"))
                    lag_days_val = _dec_div(lag_hr, Decimal("24"))
                else:
                    lag_hr = str(lag_tenths_min / Decimal("600"))
                    lag_days_val = _dec_div(lag_hr, hours_per_day)
                ptype_map = {"0": "PR_FF", "1": "PR_FS", "2": "PR_SF", "3": "PR_SS"}
                preds.append({
                    "task_id": uid,
                    "pred_task_id": p_uid,
                    "pred_type": ptype_map.get(ltype, "PR_FS"),
                    "lag_hr_cnt": lag_hr,
                    "lag_days": str(lag_days_val),
                })

            activities.append({
                "internal_id": uid,
                "activity_code": f"A-{uid}",
                "activity_name": name,
                "task_type": "TT_WBS" if is_sum else ("TT_Mile" if is_mile else "TT_Task"),
                "wbs_path": wbs,
                "orig_duration_days": str(dur_d),
                "rem_duration_days": str(rem_d),
                "total_float_days": str(tf_days) if tf_days is not None else None,
                "is_critical": crit,
                "is_completed": is_completed,
                "is_milestone": is_mile and not is_sum,
                "is_loe_or_summary": is_sum,
                "constraint_type": cstr_mapped,
                "start_date": start_d,
                "finish_date": fin_d,
                "predecessors_count": 0,
                "successors_count": 0,
            })

    valid_task_ids: set[str] = {a["internal_id"] for a in activities if a["internal_id"]}
    code_by_id: dict[str, str] = {a["internal_id"]: a["activity_code"] for a in activities if a["internal_id"]}
    valid_edges: list[tuple[str, str]] = []
    broken_links: list[dict[str, str]] = []
    fs_count = 0
    neg_lags: list[dict[str, Any]] = []
    pos_lags: list[dict[str, Any]] = []

    for pr in preds:
        succ_id = pr.get("task_id", "")
        pred_id = pr.get("pred_task_id", "")
        ptype = pr.get("pred_type", "PR_FS")
        if ptype.endswith("FS"):
            fs_count += 1
        lag_d = Decimal(pr["lag_days"])
        if lag_d < Decimal("0"):
            neg_lags.append({"pred": pred_id, "succ": succ_id, "type": ptype, "lag_days": str(lag_d)})
        elif lag_d > Decimal("0"):
            pos_lags.append({"pred": pred_id, "succ": succ_id, "type": ptype, "lag_days": str(lag_d)})
        if not succ_id or not pred_id or succ_id not in valid_task_ids or pred_id not in valid_task_ids:
            broken_links.append({"pred": pred_id, "succ": succ_id, "type": ptype})
            continue
        if succ_id not in summary_uids and pred_id not in summary_uids:
            pred_cnt[succ_id] = pred_cnt.get(succ_id, 0) + 1
            succ_cnt[pred_id] = succ_cnt.get(pred_id, 0) + 1
        valid_edges.append((pred_id, succ_id))

    for a in activities:
        a["predecessors_count"] = pred_cnt.get(a["internal_id"], 0)
        a["successors_count"] = succ_cnt.get(a["internal_id"], 0)

    all_non_summary = [a for a in activities if not a["is_loe_or_summary"]]
    incomplete_pool = [a for a in all_non_summary if not a.get("is_completed", False)]
    eval_pool = incomplete_pool if incomplete_pool else all_non_summary
    normal_tasks = [a for a in eval_pool if not a["is_milestone"]]
    empty_schedule = len(all_non_summary) == 0
    n_eval = max(1, len(eval_pool))
    n_links = max(1, len(preds))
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
    hard_c = [a for a in eval_pool if a["constraint_type"]]
    neg_float_acts = [a for a in eval_pool if a["total_float_days"] is not None and Decimal(a["total_float_days"]) < Decimal("0")]
    high_float_acts = [a for a in normal_tasks if a["total_float_days"] is not None and Decimal(a["total_float_days"]) > Decimal("44")]
    high_dur_acts = [a for a in normal_tasks if Decimal(a["rem_duration_days"]) > Decimal("44")]
    all_s = sorted(a["start_date"] for a in all_non_summary if a["start_date"])
    all_f = sorted(a["finish_date"] for a in all_non_summary if a["finish_date"])

    return {
        "format": "MS_PROJECT_XML",
        "file_name": xml_path.name,
        "project_code": _txt(root, "Name") or xml_path.stem,
        "project_start": all_s[0] if all_s else "",
        "project_finish": all_f[-1] if all_f else "",
        "total_activities": len(activities),
        "milestones_count": sum(1 for a in all_non_summary if a["is_milestone"]),
        "critical_activities_count": sum(1 for a in eval_pool if a["is_critical"]),
        "milestones": [a for a in all_non_summary if a["is_milestone"]],
        "activities": activities,
        "relationships": preds,
        "negative_lag_links": neg_lags,
        "negative_float_activities": [a["activity_code"] for a in neg_float_acts],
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
            "leads_pct": round(100.0 * len(neg_lags) / n_links, 2),
            "positive_lags_count": len(pos_lags),
            "positive_lags_pct": round(100.0 * len(pos_lags) / n_links, 2),
            "fs_relationship_pct": round(100.0 * fs_count / n_links, 2),
            "hard_constraints_count": len(hard_c),
            "hard_constraints_pct": round(100.0 * len(hard_c) / n_eval, 2),
            "high_float_gt_44d_count": len(high_float_acts),
            "negative_float_count": len(neg_float_acts),
            "high_duration_gt_44d_count": len(high_dur_acts),
            "cycle_count": cycle_count,
            "cyclic_activity_ids": cyclic_activity_ids,
            "broken_links_count": len(broken_links),
            "dcma_compliant": (
                not empty_schedule
                and cycle_count == 0
                and len(broken_links) == 0
                and len(neg_lags) == 0
                and len(neg_float_acts) == 0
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
        tf_disp = f"{act['total_float_days']}d" if act["total_float_days"] is not None else "N/A"
        body_parts = [
            f"[{act['wbs_path'] or parsed['project_code']}] {act['activity_name']}",
            f"Duration: {act['orig_duration_days']}d | Start: {act['start_date']} | Finish: {act['finish_date']}",
            f"Total Float: {tf_disp} | Critical: {act['is_critical']} | Milestone: {act['is_milestone']}",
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
