#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""CharterQS contractual notice and time-bar tracker.

Every period, trigger, day-count basis, working calendar and consequence comes from the agent-written
`NoticeContract` with a clause citation (for example "not later than 30 days after the Contractor became
aware"). Nothing is defaulted: there is no built-in "28 days". The engine:
- computes each deadline (calendar days, or working days on a cited weekend pattern and holiday list),
- classifies each event/rule pair as ON_TIME, LATE (TIME_BARRED when the clause is a condition precedent),
  OUTSTANDING (days remaining at the as-of date), OVERDUE, or TRIGGER_NOT_YET_OCCURRED,
- writes `Notice_Register.xlsx` with live date formulas (WORKDAY.INTL for working days) reconciled in LibreOffice.

Exit codes: 3 = Zero-Assumption gate, 4 = no contract, 5 = reconciliation mismatch.
"""

from __future__ import annotations

import argparse
import json
import sys
from datetime import date, timedelta
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment

sys.path.insert(0, str(Path(__file__).resolve().parent))
from qs_commercial_xlsx import excel_serial, reconcile_cells  # noqa: E402
from qs_excel_engine import FILL_ALERT, FILL_INPUT, FILL_NAVY, FONT_HEADER, auto_fit_columns  # noqa: E402

UNITS = {"CALENDAR_DAYS", "WORKING_DAYS"}


class GateError(ValueError):
    pass


def _gate(cond: bool, msg: str) -> None:
    if not cond:
        raise GateError(f"[ZERO_ASSUMPTION_GATE] {msg}")


def _date(v: Any, where: str) -> date:
    try:
        return date.fromisoformat(str(v))
    except (TypeError, ValueError):
        raise GateError(f"[ZERO_ASSUMPTION_GATE] {where} must be an ISO date (YYYY-MM-DD), got {v!r}.") from None


def add_working_days(start: date, n: int, weekend: set[int], holidays: set[date]) -> date:
    """Same convention as Excel WORKDAY.INTL: the start day is not counted; returns the n-th working day after it."""
    d = start
    step = 1 if n >= 0 else -1
    left = abs(n)
    while left:
        d += timedelta(days=step)
        if d.isoweekday() not in weekend and d not in holidays:
            left -= 1
    return d


def evaluate(cfg: dict[str, Any]) -> dict[str, Any]:
    as_of = _date(cfg.get("as_of_date"), "as_of_date")
    cals: dict[str, dict[str, Any]] = {}
    for cid, c in (cfg.get("calendars") or {}).items():
        _gate(bool(str(c.get("citation") or "").strip()), f"calendar '{cid}' needs a citation for its weekend and holidays.")
        wk = {int(x) for x in (c.get("weekend_isoweekdays") or [])}
        _gate(wk <= set(range(1, 8)) and len(wk) < 7, f"calendar '{cid}': weekend_isoweekdays must be ISO weekdays 1-7.")
        cals[cid] = {"weekend": wk, "holidays": {_date(h, f"calendar '{cid}' holiday") for h in (c.get("holidays") or [])},
                     "citation": c["citation"]}
    rules = {}
    for r in cfg.get("rules") or []:
        rid = str(r.get("rule_id") or "")
        _gate(bool(rid) and rid not in rules, f"rule_id '{rid}' missing or duplicated.")
        _gate(bool(str(r.get("citation") or "").strip()), f"rule {rid} needs a clause citation.")
        _gate(bool(str(r.get("trigger") or "").strip()), f"rule {rid} needs a trigger (an event date field name).")
        _gate("period" in r, f"rule {rid}: period is required (no default notice period exists).")
        unit = str(r.get("unit") or "")
        _gate(unit in UNITS, f"rule {rid}: unit must be one of {sorted(UNITS)}.")
        if unit == "WORKING_DAYS":
            _gate(str(r.get("calendar") or "") in cals, f"rule {rid}: WORKING_DAYS needs a cited calendar.")
        _gate("condition_precedent" in r, f"rule {rid}: state condition_precedent true/false from the clause wording.")
        rules[rid] = r
    _gate(bool(rules), "at least one rule is required.")
    subs = {}
    for s in cfg.get("submissions") or []:
        key = (str(s.get("event_id")), str(s.get("rule_id")))
        _gate(key[1] in rules, f"submission for unknown rule '{key[1]}'.")
        _gate(bool(str(s.get("citation") or "").strip()), f"submission {key} needs a citation (transmittal, letter ref).")
        subs[key] = (_date(s.get("date"), f"submission {key} date"), str(s["citation"]))
    rows = []
    for ev in cfg.get("events") or []:
        eid = str(ev.get("event_id") or "")
        _gate(bool(eid), "each event needs an event_id.")
        _gate(bool(str(ev.get("citation") or "").strip()), f"event {eid} needs a citation for its dates.")
        dates = ev.get("dates") or {}
        for rid, r in rules.items():
            trig_name = str(r["trigger"])
            applies = [str(x) for x in (r.get("applies_to_events") or [])]
            if applies and eid not in applies:
                continue
            period = int(Decimal(str(r["period"])))
            row = {"event_id": eid, "event": str(ev.get("description") or ""), "rule_id": rid,
                   "rule": str(r.get("description") or ""), "trigger": trig_name, "period": period, "unit": r["unit"],
                   "calendar": str(r.get("calendar") or ""), "condition_precedent": bool(r["condition_precedent"]),
                   "consequence": str(r.get("consequence") or ""), "citation": str(r["citation"]),
                   "event_citation": str(ev["citation"])}
            if trig_name not in dates or not dates[trig_name]:
                row.update(trigger_date=None, deadline=None, submitted=None, status="TRIGGER_NOT_YET_OCCURRED", days_late=None,
                           days_remaining=None)
                rows.append(row)
                continue
            t = _date(dates[trig_name], f"event {eid} {trig_name}")
            if r["unit"] == "CALENDAR_DAYS":
                deadline = t + timedelta(days=period)
            else:
                c = cals[str(r["calendar"])]
                deadline = add_working_days(t, period, c["weekend"], c["holidays"])
            sub = subs.get((eid, rid))
            row.update(trigger_date=t, deadline=deadline, submitted=sub[0] if sub else None,
                       submission_citation=sub[1] if sub else "")
            if sub:
                late = (sub[0] - deadline).days
                row["days_late"] = late
                row["days_remaining"] = None
                row["status"] = "ON_TIME" if late <= 0 else ("TIME_BARRED" if row["condition_precedent"] else "LATE")
            else:
                rem = (deadline - as_of).days
                row["days_late"] = None
                row["days_remaining"] = rem
                row["status"] = (f"OUTSTANDING" if rem >= 0 else
                                 ("TIME_BARRED" if row["condition_precedent"] else "OVERDUE"))
            rows.append(row)
    _gate(bool(rows), "no event/rule pairs to evaluate.")
    return {"as_of_date": as_of, "rows": rows, "calendars": cals}


def _weekend_mask(weekend: set[int]) -> str:
    return "".join("1" if d in weekend else "0" for d in range(1, 8))


def write_register(out: Path, res: dict[str, Any]) -> list[tuple[str, str, Decimal]]:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Notice_Register"
    hdr = ["Event", "Rule", "Trigger", "Trigger date", "Period", "Unit", "Deadline", "Submitted", "Days late",
           "Days remaining at as-of", "Status", "Condition precedent", "Consequence", "Clause citation", "Event / submission citation"]
    ws.append(hdr)
    for c in range(1, len(hdr) + 1):
        ws.cell(1, c).font = FONT_HEADER
        ws.cell(1, c).fill = FILL_NAVY
    ws["Q1"], ws["R1"] = "As-of date", res["as_of_date"]
    ws["R1"].number_format = "yyyy-mm-dd"
    hol = wb.create_sheet("Holidays")
    hol.append(["Calendar", "Holiday"])
    hol_ranges: dict[str, str] = {}
    for cid, c in res["calendars"].items():
        first = hol.max_row + 1
        for h in sorted(c["holidays"]):
            hol.append([cid, h])
            hol.cell(hol.max_row, 2).number_format = "yyyy-mm-dd"
        last = hol.max_row
        hol_ranges[cid] = f"Holidays!$B${first}:$B${last}" if last >= first else ""
    expected: list[tuple[str, str, Decimal]] = []
    for r in res["rows"]:
        ws.append([r["event_id"], f"{r['rule_id']} {r['rule']}", r["trigger"], r["trigger_date"], r["period"], r["unit"],
                   None, r["submitted"], None, None, r["status"], "YES" if r["condition_precedent"] else "NO",
                   r["consequence"], r["citation"], f"{r['event_citation']} {r.get('submission_citation', '')}".strip()])
        i = ws.max_row
        for col in ("D", "H"):
            ws[f"{col}{i}"].number_format = "yyyy-mm-dd"
        ws[f"E{i}"].fill = FILL_INPUT
        if r["trigger_date"] is not None:
            if r["unit"] == "CALENDAR_DAYS":
                ws[f"G{i}"] = f"=D{i}+E{i}"
            else:
                c = res["calendars"][r["calendar"]]
                hr = hol_ranges.get(r["calendar"])
                ws[f"G{i}"] = (f'=WORKDAY.INTL(D{i},E{i},"{_weekend_mask(c["weekend"])}"' + (f",{hr})" if hr else ")"))
            ws[f"G{i}"].number_format = "yyyy-mm-dd"
            expected.append(("Notice_Register", f"G{i}", excel_serial(r["deadline"])))
            if r["submitted"] is not None:
                ws[f"I{i}"] = f"=H{i}-G{i}"
                expected.append(("Notice_Register", f"I{i}", Decimal(r["days_late"])))
            else:
                ws[f"J{i}"] = f"=G{i}-$R$1"
                expected.append(("Notice_Register", f"J{i}", Decimal(r["days_remaining"])))
        if r["status"] in ("TIME_BARRED", "OVERDUE", "LATE"):
            ws[f"K{i}"].fill = FILL_ALERT
        ws[f"M{i}"].alignment = Alignment(wrap_text=True)
    auto_fit_columns(ws)
    auto_fit_columns(hol)
    wb.save(str(out))
    return expected


def main() -> None:
    ap = argparse.ArgumentParser(description="Contractual notice deadlines and time bars with cited periods.")
    ap.add_argument("--config-json")
    ap.add_argument("--out", default="Notice_Register.xlsx")
    args = ap.parse_args()
    if not args.config_json:
        print("[AGENT_SCHEMA_REQUIRED] Write a NoticeContract from the contract's notice clauses and pass --config-json.",
              file=sys.stderr)
        sys.exit(4)
    cfg = json.loads(Path(args.config_json).read_text(encoding="utf-8-sig"))
    try:
        res = evaluate(cfg)
    except GateError as exc:
        print(str(exc), file=sys.stderr)
        sys.exit(3)
    out = Path(args.out)
    expected = write_register(out, res)
    rec = reconcile_cells(out, expected)
    status = "ok" if rec["status"] in ("ok", "NOT_VERIFIED") else "RECONCILIATION_MISMATCH"
    urgent = sorted((r for r in res["rows"] if r["status"] == "OUTSTANDING"), key=lambda r: r["days_remaining"])
    barred = [r for r in res["rows"] if r["status"] == "TIME_BARRED"]
    out_rows = [{k: (v.isoformat() if isinstance(v, date) else v) for k, v in r.items()} for r in res["rows"]]
    print(json.dumps({
        "status": status, "as_of_date": res["as_of_date"].isoformat(), "register_xlsx": str(out), "rows": out_rows,
        "time_barred": [f"{r['event_id']} / {r['rule_id']}" for r in barred],
        "next_deadline": ({"event_id": urgent[0]["event_id"], "rule_id": urgent[0]["rule_id"],
                           "deadline": urgent[0]["deadline"].isoformat(), "days_remaining": urgent[0]["days_remaining"]}
                          if urgent else None),
        "formula_verification": rec,
        "eitl_next_question": (f"{urgent[0]['event_id']} needs a {urgent[0]['rule_id']} submission by "
                               f"{urgent[0]['deadline'].isoformat()}. A) Draft the notice now  B) The notice was already "
                               "sent (give date and reference)  C) The event is not a claim event") if urgent else "",
    }, ensure_ascii=False, indent=2))
    if status != "ok":
        sys.exit(5)


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
