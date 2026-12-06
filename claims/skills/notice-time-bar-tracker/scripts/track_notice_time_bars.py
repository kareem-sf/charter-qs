#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""CharterQS contractual notice and time-bar tracker.

Every value is a Fact (`qs_eitl`: cited from the contract or confirmed by the Engineer): the as-of date, each
clause's period, unit (calendar or working days), day-count convention (is the trigger day day 1?), rollover of a
deadline that falls on a non-working day, condition-precedent wording, the events it governs, each working
calendar's weekend and holidays, every trigger date (or the fact that it has NOT_YET_OCCURRED) and every submission
(a dated record, or the fact that it was NOT_SUBMITTED). An absent record is never read as "not happened" or
"not sent", and there is no built-in "28 days". A missing Fact stops the run with exit 3 and one question.

The engine classifies each event/rule pair as ON_TIME, LATE (TIME_BARRED when the clause is a condition
precedent), OUTSTANDING (days remaining at the as-of date), OVERDUE, or TRIGGER_NOT_YET_OCCURRED, and writes
`Notice_Register.xlsx` with live date formulas (WORKDAY.INTL for working days and rollover) reconciled in
LibreOffice, plus a `Provenance` sheet.

Exit codes: 3 = NEEDS_ENGINEER / Zero-Assumption gate, 4 = no contract, 5 = reconciliation mismatch.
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
from qs_eitl import FactBook, NeedsEngineer, Question, emit_needs_engineer  # noqa: E402
from qs_excel_engine import FILL_ALERT, FILL_INPUT, FILL_NAVY, FONT_HEADER, auto_fit_columns  # noqa: E402

UNITS = ("CALENDAR_DAYS", "WORKING_DAYS")
DAY_COUNT = ("TRIGGER_DAY_EXCLUDED", "TRIGGER_DAY_INCLUDED")
ROLLOVER = ("NO_ROLLOVER", "NEXT_WORKING_DAY", "PREVIOUS_WORKING_DAY")
NOT_YET = "NOT_YET_OCCURRED"
NOT_SUBMITTED = "NOT_SUBMITTED"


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


def _fact(fb: FactBook, obj: Any, key: str, field: str, why: str, en: str, ar: str, **kw: Any) -> Any:
    sub = FactBook({key: obj.get(key)} if isinstance(obj, dict) and obj.get(key) is not None else {})
    v = sub.get(key, Question(field, why, en, ar), **kw)
    fb.used.extend(sub.used)
    fb.missing.extend(sub.missing)
    return v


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


def _is_working(d: date, cal: dict[str, Any]) -> bool:
    return d.isoweekday() not in cal["weekend"] and d not in cal["holidays"]


def _calendar(fb: FactBook, cid: str, c: Any) -> dict[str, Any] | None:
    wk = _fact(fb, c, "weekend_isoweekdays", f"calendars.{cid}.weekend_isoweekdays", "decides which days are working days",
               f"Which weekdays are non-working on calendar '{cid}' (ISO 1=Mon .. 7=Sun)?",
               f"ما أيام العطلة الأسبوعية في التقويم '{cid}' (1=الاثنين .. 7=الأحد)؟", kind="text")
    hol = _fact(fb, c, "holidays", f"calendars.{cid}.holidays", "decides which days are working days",
                f"Which dated holidays apply on calendar '{cid}' (an empty list if the contract names none)?",
                f"ما العطل الرسمية المؤرخة في التقويم '{cid}' (قائمة فارغة إن لم يذكر العقد أيًا منها)؟", kind="text")
    if wk is None or hol is None:
        return None
    _gate(isinstance(wk, list) and {int(x) for x in wk} <= set(range(1, 8)) and len(set(wk)) < 7,
          f"calendar '{cid}': weekend_isoweekdays must be a list of ISO weekdays 1-7.")
    _gate(isinstance(hol, list), f"calendar '{cid}': holidays must be a list of ISO dates.")
    return {"weekend": {int(x) for x in wk}, "holidays": {_date(h, f"calendar '{cid}' holiday") for h in hol}}


def evaluate(cfg: dict[str, Any]) -> tuple[dict[str, Any], FactBook]:
    fb = FactBook(cfg)
    as_of_raw = fb.get("as_of_date", Question(
        "as_of_date", "outstanding notices are measured to it",
        "At which date is the register stated (normally today, as confirmed by you)?",
        "في أي تاريخ يُعدّ السجل (عادة اليوم، بتأكيدك)؟"), kind="text")
    cals: dict[str, dict[str, Any]] = {}
    for cid, c in (cfg.get("calendars") or {}).items():
        cal = _calendar(fb, cid, c)
        if cal is not None:
            cals[cid] = cal
    rules: dict[str, dict[str, Any]] = {}
    events = cfg.get("events") or []
    event_ids = [str(e.get("event_id") or "") for e in events]
    _gate(all(event_ids) and len(set(event_ids)) == len(event_ids), "each event needs a unique event_id.")
    for r in cfg.get("rules") or []:
        rid = str(r.get("rule_id") or "")
        _gate(bool(rid) and rid not in rules, f"rule_id '{rid}' missing or duplicated.")
        _gate(bool(str(r.get("trigger") or "").strip()), f"rule {rid} needs a trigger (an event date field name).")
        f = {"rule_id": rid, "trigger": str(r["trigger"]), "description": str(r.get("description") or ""),
             "consequence": str(r.get("consequence") or "")}
        tag = f"rules[{rid}]"
        f["period"] = _fact(fb, r, "period", f"{tag}.period", "the notice period is written in the clause",
                            f"What notice period does clause {rid} state?", f"ما مهلة الإشعار التي يحددها البند {rid}؟",
                            kind="int", minimum=Decimal(0))
        f["unit"] = _fact(fb, r, "unit", f"{tag}.unit", "calendar or working days changes the deadline",
                          f"Is the period in clause {rid} counted in calendar days or working days?",
                          f"هل تُحسب مهلة البند {rid} بالأيام التقويمية أم بأيام العمل؟", kind="enum", choices=UNITS)
        f["day_count"] = _fact(fb, r, "day_count", f"{tag}.day_count", "whether the trigger day counts moves the deadline",
                               f"Under clause {rid} (or the contract's interpretation clause), is the trigger day itself "
                               "counted as day 1?", f"وفق البند {rid} (أو بند التفسير)، هل يُحتسب يوم الحدث نفسه اليوم الأول؟",
                               kind="enum", choices=DAY_COUNT)
        f["condition_precedent"] = _fact(fb, r, "condition_precedent", f"{tag}.condition_precedent",
                                         "a late notice is time-barred only if the clause makes it a condition precedent",
                                         f"Does clause {rid} make the notice a condition precedent (late = barred)?",
                                         f"هل يجعل البند {rid} الإشعار شرطًا مسبقًا (التأخير = سقوط الحق)؟", kind="bool")
        f["applies_to_events"] = _fact(fb, r, "applies_to_events", f"{tag}.applies_to_events",
                                       "which events the clause governs", f"Which events does clause {rid} apply to?",
                                       f"على أي أحداث ينطبق البند {rid}؟", kind="text")
        if f["unit"] == "WORKING_DAYS":
            f["calendar"] = _fact(fb, r, "calendar", f"{tag}.calendar", "working days need a calendar",
                                  f"Which working calendar counts the days under clause {rid}?",
                                  f"ما تقويم العمل الذي تُحسب عليه أيام البند {rid}؟", kind="enum", choices=sorted(cfg.get("calendars") or {}))
            f["rollover"] = "NO_ROLLOVER"
        elif f["unit"] == "CALENDAR_DAYS":
            f["rollover"] = _fact(fb, r, "rollover", f"{tag}.rollover",
                                  "a deadline on a non-working day may move under the contract",
                                  f"If the clause {rid} deadline falls on a non-working day, does it move?",
                                  f"إذا وقع موعد البند {rid} في يوم عطلة، هل ينتقل؟", kind="enum", choices=ROLLOVER)
            if f["rollover"] in ("NEXT_WORKING_DAY", "PREVIOUS_WORKING_DAY"):
                f["calendar"] = _fact(fb, r, "calendar", f"{tag}.calendar", "rollover needs a working calendar",
                                      f"Which calendar defines non-working days for the clause {rid} rollover?",
                                      f"ما التقويم الذي يحدد أيام العطلة لترحيل موعد البند {rid}؟", kind="enum",
                                      choices=sorted(cfg.get("calendars") or {}))
            else:
                f["calendar"] = ""
        rules[rid] = f
    _gate(bool(rules), "at least one rule is required.")
    subs = {}
    for s in cfg.get("submissions") or []:
        key = (str(s.get("event_id")), str(s.get("rule_id")))
        _gate(key[1] in rules and key[0] in event_ids, f"submission for unknown event/rule {key}.")
        subs[key] = s
    rows = []
    trig_cache: dict[tuple[str, str], Any] = {}
    for ev in events:
        eid = str(ev["event_id"])
        dates = ev.get("dates") or {}
        for rid, f in rules.items():
            ap = f["applies_to_events"]
            if ap is None:
                continue
            _gate(ap == "ALL" or isinstance(ap, list), f"rule {rid}: applies_to_events must be \"ALL\" or a list of event ids.")
            if ap != "ALL" and eid not in [str(x) for x in ap]:
                continue
            tkey = (eid, f["trigger"])
            if tkey not in trig_cache:  # one question per trigger date, however many clauses run from it
                trig_cache[tkey] = _fact(fb, dates, f["trigger"], f"events[{eid}].dates.{f['trigger']}",
                                         "the deadline runs from it; an absent record is not proof it has not happened",
                                         f"For event {eid}, on what date did '{f['trigger']}' occur (or has it not yet "
                                         "occurred)?", f"للحدث {eid}، في أي تاريخ وقع '{f['trigger']}' (أم لم يقع بعد)؟",
                                         kind="text")
            trig = trig_cache[tkey]
            sub = _fact(fb, subs.get((eid, rid)) or {}, "date", f"submissions[{eid}|{rid}].date",
                        "an absent record is not proof the notice was not sent",
                        f"Was the clause {rid} submission for event {eid} sent? If so, on what date and under which reference?",
                        f"هل أُرسل إشعار البند {rid} للحدث {eid}؟ إن نعم، في أي تاريخ وبأي مرجع؟", kind="text")
            if trig is None or f["period"] is None or f["unit"] is None or f["day_count"] is None \
                    or f["condition_precedent"] is None or f.get("rollover") is None or f.get("calendar") is None:
                continue
            rows.append({"event_id": eid, "event": str(ev.get("description") or ""), "rule": f, "trigger_raw": trig,
                         "sub_raw": sub})
    fb.require_complete()
    as_of = _date(as_of_raw, "as_of_date")
    out_rows = []
    for x in rows:
        f = x["rule"]
        row = {"event_id": x["event_id"], "event": x["event"], "rule_id": f["rule_id"], "rule": f["description"],
               "trigger": f["trigger"], "period": f["period"], "unit": f["unit"], "day_count": f["day_count"],
               "rollover": f["rollover"], "calendar": f["calendar"], "condition_precedent": f["condition_precedent"],
               "consequence": f["consequence"]}
        sub = x["sub_raw"]
        if x["trigger_raw"] == NOT_YET:
            _gate(sub == NOT_SUBMITTED, f"{x['event_id']}/{f['rule_id']}: a submission is recorded for a trigger "
                  "that has not occurred; one of the two facts is wrong.")
            row.update(trigger_date=None, deadline=None, submitted=None, status="TRIGGER_NOT_YET_OCCURRED",
                       days_late=None, days_remaining=None)
            out_rows.append(row)
            continue
        t = _date(x["trigger_raw"], f"event {x['event_id']} {f['trigger']}")
        n = f["period"] - (1 if f["day_count"] == "TRIGGER_DAY_INCLUDED" else 0)
        if f["unit"] == "CALENDAR_DAYS":
            deadline = t + timedelta(days=n)
            if f["rollover"] != "NO_ROLLOVER":
                c = cals[f["calendar"]]
                step = 1 if f["rollover"] == "NEXT_WORKING_DAY" else -1
                while not _is_working(deadline, c):
                    deadline += timedelta(days=step)
        else:
            c = cals[f["calendar"]]
            base = t - timedelta(days=1) if f["day_count"] == "TRIGGER_DAY_INCLUDED" else t
            deadline = add_working_days(base, f["period"], c["weekend"], c["holidays"])
        row.update(trigger_date=t, deadline=deadline)
        if sub != NOT_SUBMITTED:
            sd = _date(sub, f"submission {x['event_id']}/{f['rule_id']} date")
            late = (sd - deadline).days
            row.update(submitted=sd, days_late=late, days_remaining=None,
                       status="ON_TIME" if late <= 0 else ("TIME_BARRED" if f["condition_precedent"] else "LATE"))
        else:
            rem = (deadline - as_of).days
            row.update(submitted=None, days_late=None, days_remaining=rem,
                       status="OUTSTANDING" if rem >= 0 else ("TIME_BARRED" if f["condition_precedent"] else "OVERDUE"))
        out_rows.append(row)
    _gate(bool(out_rows), "no event/rule pairs to evaluate.")
    return {"as_of_date": as_of, "rows": out_rows, "calendars": cals}, fb


def _weekend_mask(weekend: set[int]) -> str:
    return "".join("1" if d in weekend else "0" for d in range(1, 8))


def _deadline_formula(i: int, r: dict[str, Any], res: dict[str, Any], hol_ranges: dict[str, str]) -> str:
    inc = r["day_count"] == "TRIGGER_DAY_INCLUDED"
    if r["unit"] == "WORKING_DAYS" or r["rollover"] != "NO_ROLLOVER":
        c = res["calendars"][r["calendar"]]
        hr = hol_ranges.get(r["calendar"])
        tail = f',"{_weekend_mask(c["weekend"])}"' + (f",{hr})" if hr else ")")
        if r["unit"] == "WORKING_DAYS":
            return f"=WORKDAY.INTL(D{i}{'-1' if inc else ''},E{i}{tail}"
        raw = f"D{i}+E{i}{'-1' if inc else ''}"
        if r["rollover"] == "NEXT_WORKING_DAY":
            return f"=WORKDAY.INTL({raw}-1,1{tail}"
        return f"=WORKDAY.INTL({raw}+1,-1{tail}"
    return f"=D{i}+E{i}{'-1' if inc else ''}"


def write_register(out: Path, res: dict[str, Any], ledger: list[dict[str, Any]]) -> list[tuple[str, str, Decimal]]:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Notice_Register"
    hdr = ["Event", "Rule", "Trigger", "Trigger date", "Period", "Unit", "Deadline", "Submitted", "Days late",
           "Days remaining at as-of", "Status", "Condition precedent", "Consequence", "Day count", "Rollover"]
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
                   r["consequence"], r["day_count"], r["rollover"]])
        i = ws.max_row
        for col in ("D", "H"):
            ws[f"{col}{i}"].number_format = "yyyy-mm-dd"
        ws[f"E{i}"].fill = FILL_INPUT
        if r["trigger_date"] is not None:
            ws[f"G{i}"] = _deadline_formula(i, r, res, hol_ranges)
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
    pv = wb.create_sheet("Provenance")
    pv.append(["Fact", "Value", "Source type", "File / Question", "Locator / Answer"])
    for c in range(1, 6):
        pv.cell(1, c).font = FONT_HEADER
        pv.cell(1, c).fill = FILL_NAVY
    for e in ledger:
        src = e["source"]
        pv.append([e["field"], e["value"], src.get("type"), src.get("file") or src.get("question"),
                   src.get("locator") or src.get("answer")])
    auto_fit_columns(pv)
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
        res, fb = evaluate(cfg)
    except NeedsEngineer as err:
        emit_needs_engineer(err, language=cfg.get("language"))
        return
    except GateError as exc:
        print(str(exc), file=sys.stderr)
        sys.exit(3)
    out = Path(args.out)
    expected = write_register(out, res, fb.ledger())
    rec = reconcile_cells(out, expected, 0)  # dates and whole days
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
        "provenance": fb.ledger(),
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
