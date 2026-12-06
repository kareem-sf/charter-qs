#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""CharterQS programme slippage monitor for a Lender's Technical Advisor / Project Monitor.

Compares the key dates and float of two programme updates, in either of two ways:

1. Programme files (`--previous` and `--current`, Primavera P6 `.xer` or MS Project `.xml`), read with the read-only
   CharterQS schedule engine. Each key date names an activity code (a Fact: the contract's key-date list, the facility
   agreement's milestone schedule, or the Engineer; the engine proposes the files' milestones as cited options but never
   picks). A date is read only from the file's own fields: the actual date, else the forecast (P6 remaining dates /
   MSP dates of unstarted tasks). Early, target and baseline dates are never substituted; a missing date is asked.
2. Reported key dates (`updates` in the contract), for monitoring reports that print the dates in tables or text: every
   date is a cited Fact; different statements of the same date are a DOCUMENT_CONFLICT the engine asks about.

Slippage is in calendar days (date arithmetic); float is reported in the file's own working days. The engine flags:
slippage, float erosion and negative float, key activities missing or renamed between updates, actual dates rewritten
between updates, actual dates after the data date, a data date that did not advance, and variance to cited
contractual key dates. Output: a live-formula workbook reconciled in LibreOffice.

Exit codes: 2 = programme file unreadable, 3 = NEEDS_ENGINEER / structural gate, 4 = no contract supplied,
5 = LibreOffice reconciliation mismatch.
"""

from __future__ import annotations

import argparse
import json
import sys
from datetime import date
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent))
from qs_commercial_xlsx import excel_serial, reconcile_cells  # noqa: E402
from qs_eitl import FactBook, NeedsEngineer, emit_needs_engineer  # noqa: E402
from qs_excel_engine import auto_fit_columns  # noqa: E402
from qs_party_facts import (GateError, cited, dec, fact_source, gate, mark_input, parse_date, src_text,  # noqa: E402
                            style_header, write_flags, write_provenance)
from qs_schedule_engine import parse_schedule_file  # noqa: E402

ROLE = "lender"


def _loc(fname: str, code: str, field: str) -> dict[str, Any]:
    return {"type": "document", "file": fname, "locator": f"TASK {code} {field}"}


def _file_date(fb: FactBook, kd: dict[str, Any], sched: dict[str, Any], code: str, which: str, name: str,
               tag: str) -> tuple[date | None, dict[str, Any] | None, dict[str, Any] | None]:
    a = next((x for x in sched["activities"] if x["activity_code"] == code), None)
    if a is None:
        return None, None, None
    act = a["actual_finish"] if which == "FINISH" else a["actual_start"]
    fc = a["forecast_finish"] if which == "FINISH" else a["forecast_start"]
    if act:
        return parse_date(act, f"{code} actual"), a, _loc(sched["file_name"], code, f"actual {which.lower()}")
    if fc:
        return parse_date(fc, f"{code} forecast"), a, _loc(sched["file_name"], code, f"forecast {which.lower()}")
    v = cited(fb, kd, f"{tag}_date", f"key_dates[{name}].{tag}_date",
              f"{sched['file_name']} states neither an actual nor a forecast {which.lower()} for {code} (remaining dates "
              "blank). Supply a re-scheduled export or the date the report states.",
              f"لا يذكر الملف {sched['file_name']} تاريخًا فعليًا أو متوقعًا للنشاط {code}. يرجى تقديم نسخة محدثة أو "
              "التاريخ الوارد في التقرير.", kind="text", impact="DECISIVE")
    return (parse_date(v, f"{name} {tag}") if v else None), a, fact_source(kd, f"{tag}_date")


def from_files(cfg: dict[str, Any], prev: dict[str, Any], cur: dict[str, Any]) -> dict[str, Any]:
    fb = FactBook(cfg)
    flags: list[dict[str, Any]] = []
    for s in (prev, cur):
        gate(bool(s.get("data_date")), f"{s['file_name']} states no data date: the updates cannot be ordered.")
    dd_prev, dd_cur = parse_date(prev["data_date"], "previous data date"), parse_date(cur["data_date"], "current data date")
    if dd_cur <= dd_prev:
        flags.append({"flag": "DATA_DATE_NOT_ADVANCED", "subject": "updates",
                      "detail": f"current data date {dd_cur} is not after previous {dd_prev}"})
    kds = cfg.get("key_dates") or []
    if not kds:
        cands = [{"value": m["activity_code"], "source": _loc(cur["file_name"], m["activity_code"], f"'{m['activity_name']}' (milestone)")}
                 for m in cur.get("milestones") or []][:12]
        cited(fb, {}, "key_dates", "key_dates", "Which activities are the key dates the lender monitors (contract key "
              "dates / facility milestone schedule)? The current update's milestones are listed as options.",
              "ما الأنشطة التي تمثل التواريخ الرئيسية التي يراقبها الممول؟", kind="text", impact="DECISIVE",
              candidates=cands)
        fb.require_complete()
    prev_codes = {a["activity_code"]: a for a in prev["activities"]}
    cur_codes = {a["activity_code"]: a for a in cur["activities"]}
    rows = []
    for kd in kds:
        name = str(kd.get("name") or "")
        gate(bool(name), "every key date needs a 'name'.")
        code = cited(fb, kd, "activity_code", f"key_dates[{name}].activity_code",
                     f"Which activity code is the key date '{name}'?", f"ما رمز النشاط للتاريخ الرئيسي '{name}'؟",
                     kind="text", impact="DECISIVE",
                     candidates=[{"value": m["activity_code"], "source": _loc(cur["file_name"], m["activity_code"],
                                                                             f"'{m['activity_name']}'")}
                                 for m in cur.get("milestones") or [] if any(
                                     w.lower() in m["activity_name"].lower() for w in name.split() if len(w) > 3)][:8])
        which = cited(fb, kd, "field", f"key_dates[{name}].field", f"Is '{name}' the START or the FINISH of its activity?",
                      f"هل '{name}' هو بداية النشاط أم نهايته؟", kind="enum", choices=["START", "FINISH"], impact="DECISIVE")
        contract = cited(fb, kd, "contract_date", f"key_dates[{name}].contract_date",
                         f"What contractual date applies to '{name}'?", f"ما التاريخ التعاقدي للتاريخ الرئيسي '{name}'؟",
                         kind="text", impact="MATERIAL") if "contract_date" in kd else None
        if code is None or which is None:
            continue
        if code not in cur_codes:
            same = [a for a in cur["activities"] if prev_codes.get(code) and a["activity_name"] == prev_codes[code]["activity_name"]]
            cited(fb, kd, "current_activity_code", f"key_dates[{name}].current_activity_code",
                  f"Key activity {code} is not in the current update {cur['file_name']} (deleted or re-coded). Which "
                  "current activity carries this key date?", f"النشاط {code} غير موجود في التحديث الحالي. ما النشاط البديل؟",
                  kind="text", impact="DECISIVE",
                  candidates=[{"value": a["activity_code"], "source": _loc(cur["file_name"], a["activity_code"], "same name")}
                              for a in same])
            flags.append({"flag": "KEY_ACTIVITY_MISSING_IN_CURRENT", "subject": name, "detail": f"{code} not in {cur['file_name']}"})
            if "current_activity_code" not in kd:
                continue
        cur_code = str((kd.get("current_activity_code") or {}).get("value") or code) if code not in cur_codes else code
        if code not in prev_codes:
            flags.append({"flag": "KEY_ACTIVITY_NEW_IN_CURRENT", "subject": name,
                          "detail": f"{code} is not in {prev['file_name']}: no previous date to compare"})
            continue
        d_prev, a_prev, s_prev = _file_date(fb, kd, prev, code, which, name, "previous")
        d_cur, a_cur, s_cur = _file_date(fb, kd, cur, cur_code, which, name, "current")
        rows.append({"name": name, "code": code, "cur_code": cur_code, "which": which, "prev": d_prev, "cur": d_cur,
                     "a_prev": a_prev, "a_cur": a_cur, "s_prev": s_prev, "s_cur": s_cur,
                     "contract": parse_date(contract, f"{name} contract date") if contract else None})
    fb.require_complete()
    for r in rows:
        ap, ac = r["a_prev"], r["a_cur"]
        if ap["activity_name"] != ac["activity_name"]:
            flags.append({"flag": "KEY_ACTIVITY_RENAMED", "subject": r["name"],
                          "detail": f"{r['code']}: '{ap['activity_name']}' -> '{ac['activity_name']}'"})
        for fld in ("actual_start", "actual_finish"):
            if ap[fld] and ac[fld] and ap[fld][:10] != ac[fld][:10]:
                flags.append({"flag": "ACTUAL_DATE_REWRITTEN", "subject": r["name"],
                              "detail": f"{r['code']} {fld} {ap[fld][:10]} in previous update, {ac[fld][:10]} in current"})
            if ap[fld] and not ac[fld]:
                flags.append({"flag": "ACTUAL_DATE_REMOVED", "subject": r["name"],
                              "detail": f"{r['code']} {fld} {ap[fld][:10]} in previous update is blank in current"})
            if ac[fld] and parse_date(ac[fld], fld) > dd_cur:
                flags.append({"flag": "ACTUAL_AFTER_DATA_DATE", "subject": r["name"],
                              "detail": f"{r['code']} {fld} {ac[fld][:10]} is after the data date {dd_cur}"})
        if r["s_cur"] and "forecast" in str(r["s_cur"].get("locator", "")) and r["cur"] and r["cur"] < dd_cur:
            flags.append({"flag": "FORECAST_BEFORE_DATA_DATE", "subject": r["name"],
                          "detail": f"{r['cur_code']} forecast {r['which'].lower()} {r['cur']} is before the data date "
                                    f"{dd_cur} with no actual date: the update was not progressed / rescheduled"})
        r["tf_prev"], r["tf_cur"] = dec(ap["total_float_days"]), dec(ac["total_float_days"])
        if ap["hours_per_day"] != ac["hours_per_day"]:
            flags.append({"flag": "CALENDAR_CHANGED", "subject": r["name"],
                          "detail": f"day length {ap['hours_per_day']} h -> {ac['hours_per_day']} h: float days not comparable"})
    return {"fb": fb, "flags": flags, "rows": rows, "dd_prev": dd_prev, "dd_cur": dd_cur,
            "labels": (prev["file_name"], cur["file_name"]), "mode": "PROGRAMME_FILES",
            "activity_counts": (len(prev_codes), len(cur_codes), len(set(prev_codes) - set(cur_codes)),
                                len(set(cur_codes) - set(prev_codes)))}


def from_reports(cfg: dict[str, Any]) -> dict[str, Any]:
    fb = FactBook(cfg)
    flags: list[dict[str, Any]] = []
    ups = cfg.get("updates") or []
    gate(len(ups) == 2, "reported mode needs exactly two updates: previous, then current.")
    labels = [str(u.get("label") or f"update {i + 1}") for i, u in enumerate(ups)]
    dds = [cited(fb, u, "data_date", f"updates[{lb}].data_date", f"What is the data date (status date) of '{lb}'?",
                 f"ما تاريخ البيانات للتحديث '{lb}'؟", kind="text", impact="MATERIAL") for u, lb in zip(ups, labels)]
    kds = cfg.get("key_dates") or []
    gate(bool(kds), "no key dates to compare.")
    rows = []
    for kd in kds:
        name = str(kd.get("name") or "")
        gate(bool(name), "every key date needs a 'name'.")
        vals = []
        for u, lb in zip(ups, labels):
            v = cited(fb, u.get("dates") or {}, name, f"updates[{lb}].dates.{name}",
                      f"What date does '{lb}' give for '{name}'?", f"ما التاريخ الذي يذكره '{lb}' لـ '{name}'؟",
                      kind="text", impact="DECISIVE")
            vals.append((parse_date(v, f"{lb} {name}") if v else None, fact_source(u.get("dates") or {}, name)))
        contract = cited(fb, kd, "contract_date", f"key_dates[{name}].contract_date",
                         f"What contractual / baseline date applies to '{name}'?", f"ما التاريخ التعاقدي لـ '{name}'؟",
                         kind="text", impact="MATERIAL") if "contract_date" in kd else None
        rows.append({"name": name, "code": "", "cur_code": "", "which": "", "prev": vals[0][0], "cur": vals[1][0],
                     "s_prev": vals[0][1], "s_cur": vals[1][1], "tf_prev": None, "tf_cur": None,
                     "contract": parse_date(contract, f"{name} contract date") if contract else None})
    fb.require_complete()
    dd_prev, dd_cur = parse_date(dds[0], "previous data date"), parse_date(dds[1], "current data date")
    if dd_cur <= dd_prev:
        flags.append({"flag": "DATA_DATE_NOT_ADVANCED", "subject": "updates",
                      "detail": f"'{labels[1]}' data date {dd_cur} is not after '{labels[0]}' {dd_prev}"})
    return {"fb": fb, "flags": flags, "rows": rows, "dd_prev": dd_prev, "dd_cur": dd_cur, "labels": tuple(labels),
            "mode": "REPORTED_KEY_DATES", "activity_counts": None}


def finish(res: dict[str, Any]) -> None:
    for r in res["rows"]:
        r["slip"] = (r["cur"] - r["prev"]).days
        r["to_contract"] = (r["cur"] - r["contract"]).days if r["contract"] else None
        if r["slip"] > 0:
            res["flags"].append({"flag": "KEY_DATE_SLIPPED", "subject": r["name"],
                                 "detail": f"{r['prev']} -> {r['cur']} (+{r['slip']} calendar days)", "source": r["s_cur"]})
        elif r["slip"] < 0:
            res["flags"].append({"flag": "KEY_DATE_RECOVERED", "subject": r["name"],
                                 "detail": f"{r['prev']} -> {r['cur']} ({r['slip']} calendar days)", "source": r["s_cur"]})
        if r["to_contract"] is not None and r["to_contract"] > 0:
            res["flags"].append({"flag": "LATE_AGAINST_CONTRACT_DATE", "subject": r["name"],
                                 "detail": f"{r['cur']} is {r['to_contract']} calendar days after {r['contract']}"})
        if r["tf_prev"] is not None and r["tf_cur"] is not None:
            r["tf_change"] = r["tf_cur"] - r["tf_prev"]
            if r["tf_change"] < 0:
                res["flags"].append({"flag": "FLOAT_ERODED", "subject": r["name"],
                                     "detail": f"total float {r['tf_prev']} -> {r['tf_cur']} working days"})
            if r["tf_cur"] < 0:
                res["flags"].append({"flag": "NEGATIVE_FLOAT", "subject": r["name"],
                                     "detail": f"total float {r['tf_cur']} working days in the current update"})


def write_workbook(out: Path, res: dict[str, Any]) -> list[tuple[str, str, Decimal]]:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Key_Dates"
    lp, lc = res["labels"]
    hdr = ["Key date", "Activity", "Start / finish", f"Previous ({lp})", f"Current ({lc})", "Slip (calendar days)",
           "Contract date", "Current vs contract (days)", "Float prev (working d)", "Float current (working d)",
           "Float change", "Citation (current)"]
    ws.append(hdr)
    style_header(ws, len(hdr), ROLE)
    exp: list[tuple[str, str, Decimal]] = []
    for r in res["rows"]:
        n = ws.max_row + 1
        ws.append([r["name"], r["cur_code"], r["which"], r["prev"], r["cur"], f"=E{n}-D{n}", r["contract"],
                   f"=E{n}-G{n}" if r["contract"] else None,
                   float(r["tf_prev"]) if r["tf_prev"] is not None else None,
                   float(r["tf_cur"]) if r["tf_cur"] is not None else None,
                   f"=J{n}-I{n}" if r["tf_prev"] is not None and r["tf_cur"] is not None else None,
                   src_text(r["s_cur"]) if r["s_cur"] else ""])
        for c in (4, 5, 7):
            ws.cell(n, c).number_format = "yyyy-mm-dd"
            mark_input(ws.cell(n, c))
        exp += [("Key_Dates", f"D{n}", excel_serial(r["prev"])), ("Key_Dates", f"E{n}", excel_serial(r["cur"])),
                ("Key_Dates", f"F{n}", Decimal(r["slip"]))]
        if r["contract"]:
            exp.append(("Key_Dates", f"H{n}", Decimal(r["to_contract"])))
        if r.get("tf_change") is not None:
            exp.append(("Key_Dates", f"K{n}", r["tf_change"]))
    ws.append([])
    ws.append(["Data date", "", "", res["dd_prev"], res["dd_cur"], None])
    ws.cell(ws.max_row, 6).value = f"=E{ws.max_row}-D{ws.max_row}"
    for c in (4, 5):
        ws.cell(ws.max_row, c).number_format = "yyyy-mm-dd"
    exp.append(("Key_Dates", f"F{ws.max_row}", Decimal((res["dd_cur"] - res["dd_prev"]).days)))
    auto_fit_columns(ws)
    write_flags(wb, res["flags"], ROLE)
    write_provenance(wb, res["fb"].ledger(), ROLE)
    wb.save(str(out))
    return exp


def main() -> None:
    ap = argparse.ArgumentParser(description="Key-date slippage and float erosion between two programme updates.")
    ap.add_argument("--previous", help="previous update (.xer / .xml); omit for reported key dates")
    ap.add_argument("--current", help="current update (.xer / .xml)")
    ap.add_argument("--config-json")
    ap.add_argument("--out", default="Programme_Slippage.xlsx")
    args = ap.parse_args()
    if not args.config_json:
        print("[AGENT_SCHEMA_REQUIRED] Write a SlippageContract (see SKILL.md) and pass --config-json.", file=sys.stderr)
        sys.exit(4)
    cfg = json.loads(Path(args.config_json).read_text(encoding="utf-8-sig"))
    try:
        if args.previous or args.current:
            gate(bool(args.previous and args.current), "give both --previous and --current programme files.")
            try:
                prev = parse_schedule_file(Path(args.previous))
                cur = parse_schedule_file(Path(args.current))
            except (OSError, ValueError, UnicodeDecodeError) as exc:
                print(f"[UNREADABLE_PROGRAMME] {exc}", file=sys.stderr)
                sys.exit(2)
            res = from_files(cfg, prev, cur)
        else:
            res = from_reports(cfg)
        finish(res)
    except NeedsEngineer as err:
        emit_needs_engineer(err, language=cfg.get("language"))
        return
    except GateError as exc:
        print(str(exc), file=sys.stderr)
        sys.exit(3)
    out = Path(args.out)
    exp = write_workbook(out, res)
    rec = reconcile_cells(out, exp, 0)
    status = "ok" if rec["status"] in ("ok", "NOT_VERIFIED") else "RECONCILIATION_MISMATCH"
    ac = res["activity_counts"]
    print(json.dumps({
        "status": status, "mode": res["mode"], "workbook": str(out), "updates": list(res["labels"]),
        "data_dates": [res["dd_prev"].isoformat(), res["dd_cur"].isoformat()],
        "activity_counts": {"previous": ac[0], "current": ac[1], "deleted": ac[2], "added": ac[3]} if ac else None,
        "key_dates": [{"name": r["name"], "activity": r["cur_code"], "previous": r["prev"].isoformat(),
                       "current": r["cur"].isoformat(), "slip_calendar_days": r["slip"],
                       "contract_date": r["contract"].isoformat() if r["contract"] else None,
                       "current_vs_contract_days": r["to_contract"],
                       "float_previous_working_days": str(r["tf_prev"]) if r["tf_prev"] is not None else None,
                       "float_current_working_days": str(r["tf_cur"]) if r["tf_cur"] is not None else None}
                      for r in res["rows"]],
        "flags": res["flags"], "formula_verification": rec, "provenance": res["fb"].ledger()},
        ensure_ascii=False, indent=2, default=str))
    if status != "ok":
        sys.exit(5)


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
