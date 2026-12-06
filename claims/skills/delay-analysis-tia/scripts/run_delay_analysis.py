#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""CharterQS Time Impact Analysis (TIA) on a Primavera P6 `.xer` programme.

Pass 1 (`--probe`): schedules the unimpacted network with the calendar-aware CPM engine, proves it
reproduces the early/late dates and total float that P6 stored in the same file, and lists calendars,
scheduling options, candidate key dates (finish milestones / open ends) and the longest path.

Pass 2 (`--contract-json`): inserts each agent-written, citation-backed delay fragnet into the network,
reschedules, and reports the delay to the Engineer-chosen key activity individually and cumulatively, in
calendar days and in working days of that activity's calendar. Results go to `TIA_Report.xlsx` with live
date-difference formulas reconciled through LibreOffice.

Exit codes: 3 = Zero-Assumption gate (missing / unknown input), 4 = agent contract required,
5 = unimpacted network does not reproduce P6 or workbook reconciliation mismatch.
"""

from __future__ import annotations

import argparse
import copy
import json
import sys
from datetime import datetime
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment

sys.path.insert(0, str(Path(__file__).resolve().parent))
from qs_commercial_xlsx import q2, reconcile_cells  # noqa: E402
from qs_cpm_engine import (  # noqa: E402
    Activity,
    Link,
    Network,
    ScheduleError,
    compare_with_p6,
    critical_path,
    fmt_dt,
    load_network,
    schedule,
)
from qs_excel_engine import FILL_ALERT, FILL_INPUT, FILL_NAVY, FONT_HEADER, auto_fit_columns  # noqa: E402


class GateError(ValueError):
    pass


def _gate(cond: bool, msg: str) -> None:
    if not cond:
        raise GateError(f"[ZERO_ASSUMPTION_GATE] {msg}")


def _by_code(net: Network) -> dict[str, Activity]:
    return {a.code: a for a in net.acts.values()}


def probe(xer: Path, overrides: dict[str, str] | None) -> dict[str, Any]:
    net = load_network(xer, option_overrides=overrides)
    summ = schedule(net)
    cmp_ = compare_with_p6(net)
    has_succ = {ln.pred for ln in net.links}
    candidates = [
        {"code": a.code, "name": a.name, "type": a.task_type, "early_finish": fmt_dt(a.ef),
         "total_float_hr": round(a.total_float_min / 60, 2) if a.total_float_min is not None else None}
        for a in net.acts.values()
        if a.is_finish_milestone or (a.task_id not in has_succ and not a.is_level_of_effort)
    ]
    cals = [{"clndr_id": c.clndr_id, "name": c.name, "hours_per_day": c.hours_per_day,
             "weekly_working_minutes": {str(d): sum(e - s for s, e in p) for d, p in c.week.items()},
             "exceptions": len(c.exceptions)} for c in {id(c): c for c in net.calendars.values()}.values()]
    return {
        "file": xer.name, "project": net.project.get("proj_short_name"), "schedule": summ,
        "p6_reproduction": cmp_, "scheduling_options": {k: net.options.get(k) for k in (
            "sched_calendar_on_relationship_lag", "sched_float_type", "sched_use_project_end_date_for_float",
            "sched_retained_logic", "sched_progress_override")},
        "calendars": cals, "key_date_candidates": sorted(candidates, key=lambda x: x["early_finish"])[-40:],
        "longest_path_zero_float": critical_path(net)[:200],
    }


def _apply_fragnet(net: Network, frag: dict[str, Any]) -> None:
    codes = _by_code(net)
    eid = str(frag.get("event_id") or "")
    _gate(bool(eid), "each fragnet needs an event_id.")
    _gate(bool(str(frag.get("citation") or "").strip()), f"fragnet {eid} needs a citation (notice, instruction, record).")
    for i, fa in enumerate(frag.get("activities") or []):
        code = str(fa.get("code") or "")
        _gate(code and code not in codes, f"fragnet {eid} activity code '{code}' is empty or already exists.")
        cal = net.calendars.get(str(fa.get("calendar_id")))
        _gate(cal is not None, f"fragnet {eid} activity {code}: calendar_id '{fa.get('calendar_id')}' is not in the XER.")
        _gate("duration_hours" in fa, f"fragnet {eid} activity {code}: duration_hours is required.")
        mins = int(round(float(Decimal(str(fa["duration_hours"])) * 60)))
        tid = f"FRAG::{eid}::{i}"
        act = Activity(task_id=tid, code=code, name=str(fa.get("name") or code), cal=cal,
                       task_type="TT_Mile" if mins == 0 else "TT_Task", status="TK_NotStart",
                       remaining_min=mins, original_min=mins)
        net.acts[tid] = act
        codes[code] = act
    for ln in frag.get("links") or []:
        p, s = codes.get(str(ln.get("pred"))), codes.get(str(ln.get("succ")))
        _gate(p is not None and s is not None, f"fragnet {eid} link {ln.get('pred')} -> {ln.get('succ')} references an unknown activity code.")
        kind = str(ln.get("type") or "").upper()
        _gate(kind in ("FS", "SS", "FF", "SF"), f"fragnet {eid} link type must be FS/SS/FF/SF.")
        _gate("lag_hours" in ln, f"fragnet {eid} link {ln.get('pred')} -> {ln.get('succ')}: lag_hours is required (0 if none).")
        net.links.append(Link(p.task_id, s.task_id, kind, int(round(float(Decimal(str(ln["lag_hours"])) * 60)))))


def _key_finish(net: Network, key_code: str) -> Activity:
    a = _by_code(net).get(key_code)
    _gate(a is not None, f"key_activity_code '{key_code}' is not in the programme.")
    return a


def run_tia(xer: Path, contract: dict[str, Any]) -> dict[str, Any]:
    overrides = contract.get("scheduling_options") or None
    key = str(contract.get("key_activity_code") or "")
    _gate(bool(key), "key_activity_code is required (the contract completion / sectional completion activity).")
    frags = contract.get("fragnets") or []
    _gate(bool(frags), "at least one fragnet is required.")

    base = load_network(xer, option_overrides=overrides)
    schedule(base)
    repro = compare_with_p6(base)
    base_key = _key_finish(base, key)
    scenarios: list[dict[str, Any]] = []

    def run(name: str, chosen: list[dict[str, Any]]) -> dict[str, Any]:
        net = load_network(xer, option_overrides=overrides)
        for f in chosen:
            _apply_fragnet(net, f)
        schedule(net)
        k = _key_finish(net, key)
        wd_min = k.cal.work_between(base_key.ef, k.ef)
        return {
            "scenario": name, "fragnets": [f["event_id"] for f in chosen],
            "key_early_finish": fmt_dt(k.ef), "key_early_finish_dt": k.ef,
            "delay_calendar_days": q2(Decimal(int((k.ef - base_key.ef).total_seconds())) / Decimal(86400)),
            "delay_working_days": q2(Decimal(wd_min) / Decimal(int(round(k.cal.hours_per_day * 60)))),
            "delay_working_hours": q2(Decimal(wd_min) / Decimal(60)),
            "key_total_float_hr": q2(Decimal(k.total_float_min) / Decimal(60)) if k.total_float_min is not None else None,
            "critical_fragnet_activities": [a.code for a in net.acts.values() if a.task_id.startswith("FRAG::")
                                            and a.total_float_min is not None and a.total_float_min <= 0],
            "citations": [f.get("citation") for f in chosen],
        }

    if len(frags) > 1:
        for f in frags:
            scenarios.append(run(f"Individual: {f.get('event_id')}", [f]))
    scenarios.append(run("Cumulative: all fragnets", frags))
    return {"key_activity": {"code": key, "name": base_key.name, "unimpacted_early_finish": fmt_dt(base_key.ef),
                             "unimpacted_dt": base_key.ef, "calendar": base_key.cal.name,
                             "hours_per_day": base_key.cal.hours_per_day},
            "p6_reproduction": repro, "scenarios": scenarios}


def write_report(out: Path, res: dict[str, Any], contract: dict[str, Any], xer_name: str) -> list[tuple[str, str, Decimal]]:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "TIA_Summary"
    ws.append(["Programme", xer_name])
    ws.append(["Key activity", f"{res['key_activity']['code']} {res['key_activity']['name']}"])
    ws.append(["Unimpacted early finish", res["key_activity"]["unimpacted_dt"]])
    ws["B3"].number_format = "yyyy-mm-dd hh:mm"
    ws.append(["P6 reproduction (mismatched values / checked)",
               f"{res['p6_reproduction']['mismatched_values']} / {res['p6_reproduction']['values_checked']}"])
    ws.append([])
    hdr = ["Scenario", "Fragnets", "Impacted early finish", "Delay (calendar days)", "Delay (working days, engine)",
           "Delay (working hours, engine)", "Critical fragnet activities", "Citations"]
    ws.append(hdr)
    for c in range(1, len(hdr) + 1):
        ws.cell(6, c).font = FONT_HEADER
        ws.cell(6, c).fill = FILL_NAVY
    expected: list[tuple[str, str, Decimal]] = []
    for i, sc in enumerate(res["scenarios"], start=7):
        ws.cell(i, 1, sc["scenario"])
        ws.cell(i, 2, ", ".join(sc["fragnets"]))
        ws.cell(i, 3, sc["key_early_finish_dt"]).number_format = "yyyy-mm-dd hh:mm"
        ws.cell(i, 4, f"=ROUND(C{i}-$B$3,2)")
        ws.cell(i, 5, float(sc["delay_working_days"]))
        ws.cell(i, 6, float(sc["delay_working_hours"]))
        ws.cell(i, 7, ", ".join(sc["critical_fragnet_activities"]))
        ws.cell(i, 8, " | ".join(str(c) for c in sc["citations"])).alignment = Alignment(wrap_text=True)
        if sc["delay_working_hours"] > 0:
            for c in (4, 5, 6):
                ws.cell(i, c).fill = FILL_ALERT
        expected.append(("TIA_Summary", f"D{i}", sc["delay_calendar_days"]))
    auto_fit_columns(ws)

    fl = wb.create_sheet("Fragnet_Log")
    fl.append(["Event", "Description", "Citation", "Activity", "Name", "Calendar", "Duration (h)", "Links"])
    for c in range(1, 9):
        fl.cell(1, c).font = FONT_HEADER
        fl.cell(1, c).fill = FILL_NAVY
    for f in contract.get("fragnets") or []:
        links = "; ".join(f"{ln['pred']} {ln['type']} {ln['succ']} lag {ln['lag_hours']}h" for ln in f.get("links") or [])
        for a in f.get("activities") or []:
            fl.append([f.get("event_id"), f.get("description", ""), f.get("citation", ""), a.get("code"), a.get("name"),
                       a.get("calendar_id"), float(Decimal(str(a.get("duration_hours")))), links])
            fl.cell(fl.max_row, 7).fill = FILL_INPUT
    auto_fit_columns(fl)
    wb.save(str(out))
    return expected


def main() -> None:
    ap = argparse.ArgumentParser(description="Time Impact Analysis on a P6 XER with a verified CPM engine.")
    ap.add_argument("--xer", required=True)
    ap.add_argument("--probe", action="store_true")
    ap.add_argument("--contract-json")
    ap.add_argument("--options-json", help="Scheduling options when the XER has no SCHEDOPTIONS table (probe only).")
    ap.add_argument("--out-xlsx", default="TIA_Report.xlsx")
    args = ap.parse_args()
    xer = Path(args.xer)
    try:
        if args.probe:
            ov = json.loads(Path(args.options_json).read_text(encoding="utf-8")) if args.options_json else None
            print(json.dumps(probe(xer, ov), ensure_ascii=False, indent=2, default=str))
            return
        if not args.contract_json:
            print("[AGENT_SCHEMA_REQUIRED] Run --probe, choose the key activity, write cited fragnets, pass --contract-json.",
                  file=sys.stderr)
            sys.exit(4)
        contract = json.loads(Path(args.contract_json).read_text(encoding="utf-8-sig"))
        res = run_tia(xer, contract)
    except (GateError, ScheduleError) as exc:
        print(str(exc), file=sys.stderr)
        sys.exit(3)

    repro = res["p6_reproduction"]
    accept = contract.get("accept_unreproduced_baseline_citation")
    if repro["mismatched_values"] and not accept:
        print(json.dumps({"status": "UNIMPACTED_BASELINE_NOT_REPRODUCED", "p6_reproduction": repro,
                          "eitl_next_question": "The engine does not reproduce the dates P6 stored in this programme, so a TIA "
                          "on it would not be defensible. A) Re-export the XER after scheduling in P6  B) Run the TIA in P6 "
                          "and use CharterQS only to document it  C) Proceed anyway with the Engineer's written acceptance"},
                         ensure_ascii=False, indent=2, default=str))
        sys.exit(5)
    out = Path(args.out_xlsx)
    expected = write_report(out, res, contract, xer.name)
    rec = reconcile_cells(out, expected)
    for sc in res["scenarios"]:
        sc.pop("key_early_finish_dt", None)
    res["key_activity"].pop("unimpacted_dt", None)
    status = "ok" if rec["status"] in ("ok", "NOT_VERIFIED") else "RECONCILIATION_MISMATCH"
    print(json.dumps({"status": status, "report_xlsx": str(out), **res, "formula_verification": rec,
                      "eitl_next_question": "Confirm the delay events are excusable and the key date is the contractual "
                      "completion date. A) Excusable and compensable  B) Excusable, not compensable  C) Review causation first"},
                     ensure_ascii=False, indent=2, default=str))
    if status != "ok":
        sys.exit(5)


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
