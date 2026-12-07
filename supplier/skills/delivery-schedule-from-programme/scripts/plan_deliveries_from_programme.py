#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""CharterQS delivery schedule from programme: required-on-site and latest order dates for supplied materials.

Reads a Primavera P6 `.xer` or MS Project `.xml` programme with the read-only CharterQS schedule engine
(`qs_schedule_engine.parse_schedule_file`) and, for each material, works back from the date the activity that needs it
starts (or finishes):

    required on site = need date - site buffer        latest order = required on site - transit - lead time - approval

Every link is a Fact (`qs_eitl`): which activity needs the material (the engine may propose activities whose names
match the material, each cited to its TASK row, but never picks one), whether it is needed at the start or the finish,
the buffer, transit, lead time and approval periods (cited to the quotation, the RFQ, the specification's submittal
clause or confirmed by the Engineer). Dates come only from the programme's own forecast fields (P6 remaining dates /
MSP Start-Finish of unstarted tasks): when the file does not state them the engine asks instead of using early,
target or baseline dates. Periods are calendar days (weeks x 7); working-day periods need the Engineer's calendar-day
equivalent. Output: a live-formula workbook reconciled in LibreOffice, with flags for orders already late and for
materials whose activity has already started.

Exit codes: 2 = programme file unreadable, 3 = NEEDS_ENGINEER / structural gate, 4 = no contract supplied,
5 = LibreOffice reconciliation mismatch.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from datetime import date, timedelta
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent))
from qs_commercial_xlsx import excel_serial, reconcile_cells  # noqa: E402
from qs_eitl import FactBook, NeedsEngineer  # noqa: E402
from qs_excel_engine import auto_fit_columns  # noqa: E402
from qs_party_facts import (CalendarGap, Ctx, GateError, ask_calendar_gap, cited, emit, forecast_statements,  # noqa: E402
                            gate, xer_task_dates,
                            mark_input, parse_date, read_calendar, style_header, wd_latest_start, write_flags,
                            write_holidays, write_provenance, xl_wd_latest)
from qs_schedule_engine import parse_schedule_file  # noqa: E402

ROLE = "supplier"
WORD = re.compile(r"[A-Za-z؀-ۿ]{4,}")


def _candidates(item: str, acts: list[dict[str, Any]], fname: str) -> list[dict[str, Any]]:
    """Activities whose names share a word (4+ letters) with the material: proposals only, each cited."""
    words = {w.lower() for w in WORD.findall(item)}
    out = []
    for a in acts:
        if a["is_loe_or_summary"]:
            continue
        hit = words & {w.lower() for w in WORD.findall(a["activity_name"])}
        if hit:
            out.append((len(hit), a))
    out.sort(key=lambda t: -t[0])
    return [{"value": a["activity_code"], "source": {"type": "document", "file": fname,
                                                     "locator": f"TASK {a['activity_code']} '{a['activity_name']}'"}}
            for _, a in out[:6]]


STEPS = (("buf", "site buffer"), ("transit", "transit"), ("lead", "lead time"), ("appr", "approval"))


def _period(fb: FactBook, cfg: dict[str, Any], m: dict[str, Any], key: str, item: str, en: str, ar: str,
            cals: dict[str, Any]) -> dict[str, Any] | None:
    """A period as {n, unit, cal}: calendar days, weeks (x 7) or working days on a cited working calendar."""
    spec = m.get(key)
    if isinstance(spec, dict) and "unit" in spec:
        n = cited(fb, spec, "value", f"materials[{item}].{key}.value", en, ar, kind="int", impact="MATERIAL",
                  minimum=Decimal(0))
        unit = cited(fb, spec, "unit", f"materials[{item}].{key}.unit",
                     f"Is the {key.replace('_', ' ')} for {item} stated in calendar days, weeks or working days?",
                     f"هل مدة {key} للبند {item} بالأيام التقويمية أم بالأسابيع أم بأيام العمل؟", kind="enum",
                     choices=["CALENDAR_DAYS", "WEEKS", "WORKING_DAYS"], impact="MATERIAL")
        if n is None or unit is None:
            return None
        if unit != "WORKING_DAYS":
            return {"n": n * 7 if unit == "WEEKS" else n, "unit": unit, "cal": None, "stated": n}
        cname = cited(fb, spec, "calendar", f"materials[{item}].{key}.calendar",
                      f"{item}: {n} working days - on which working calendar (supplier's, site's; cited) are they counted?",
                      f"{item}: {n} يوم عمل - وفق أي تقويم عمل تُعد؟", kind="text", impact="MATERIAL")
        if cname is None:
            return None
        cal = cals.get(str(cname)) or read_calendar(fb, cfg.get("calendars"), str(cname), f"materials[{item}].{key}")
        if cal is None:
            return None
        cals[str(cname)] = cal
        return {"n": n, "unit": unit, "cal": cal, "stated": n}
    v = cited(fb, m, key, f"materials[{item}].{key}", en, ar, kind="int", impact="MATERIAL", minimum=Decimal(0))
    return None if v is None else {"n": v, "unit": "CALENDAR_DAYS", "cal": None, "stated": v}


def _back(d: date, per: dict[str, Any]) -> date:
    """Latest date from which the period still ends on or before `d` (calendar days, or working days)."""
    return wd_latest_start(d, per["n"], per["cal"]) if per["cal"] else d - timedelta(days=per["n"])


def compute(cfg: dict[str, Any], sched: dict[str, Any], ctx: Ctx | None = None) -> dict[str, Any]:
    ctx = ctx or Ctx()
    fb = FactBook(cfg)
    flags = ctx.flags
    fname = sched["file_name"]
    acts = sched["activities"]
    by_code = {a["activity_code"]: a for a in acts}
    gate(bool(sched.get("data_date")), f"{fname} states no data date (P6 last_recalc_date / MSP StatusDate): the "
                                       "order dates cannot be compared with 'today' of the programme.")
    data_date = parse_date(sched["data_date"], "data date")
    mats = cfg.get("materials") or []
    gate(bool(mats), "no materials to schedule.")
    cals: dict[str, Any] = {}
    rows = []
    for m in mats:
        item = str(m.get("item") or "")
        gate(bool(item), "every material needs an 'item' label.")
        code = cited(fb, m, "activity_code", f"materials[{item}].activity_code",
                     f"Which programme activity first needs '{item}' on site?",
                     f"ما نشاط البرنامج الزمني الذي يحتاج '{item}' في الموقع أولًا؟", kind="text", impact="DECISIVE",
                     candidates=_candidates(item, acts, fname))
        need = cited(fb, m, "need", f"materials[{item}].need",
                     f"Is '{item}' needed by the START or by the FINISH of its activity?",
                     f"هل يلزم '{item}' عند بداية النشاط أم عند نهايته؟", kind="enum", choices=["START", "FINISH"],
                     impact="DECISIVE")
        r = {"m": m, "item": item, "code": code, "need": need, "activity": None, "need_date": None,
             "buf": _period(fb, cfg, m, "site_buffer_days", item,
                            f"How many days before it is needed must '{item}' be on site?",
                            f"قبل كم يومًا من الحاجة يجب أن يصل '{item}' إلى الموقع؟", cals),
             "transit": _period(fb, cfg, m, "transit_days", item, f"How many days of transit does '{item}' need?",
                                f"كم يومًا يستغرق نقل '{item}'؟", cals),
             "lead": _period(fb, cfg, m, "lead_time", item, f"What manufacturing / supply lead time is stated for '{item}'?",
                             f"ما مدة التصنيع أو التوريد المذكورة للبند '{item}'؟", cals),
             "appr": _period(fb, cfg, m, "approval_days", item,
                             f"How many days does the submittal / approval of '{item}' take before ordering?",
                             f"كم يومًا يستغرق اعتماد '{item}' قبل الطلب؟", cals)}
        rows.append(r)
        if code is None or need is None:
            continue
        a = by_code.get(str(code))
        gate(a is not None, f"activity '{code}' (for {item}) is not in {fname}.")
        r["activity"] = a
        started = bool(a["actual_start"]) if need == "START" else bool(a["actual_finish"])
        if started:
            flags.append({"flag": "ACTIVITY_ALREADY_PAST_NEED_POINT", "subject": item,
                          "detail": f"{a['activity_code']} has an actual {need.lower()} "
                                    f"({a['actual_start'] if need == 'START' else a['actual_finish']}): the material "
                                    "should already be on site",
                          "source": {"type": "document", "file": fname, "locator": f"TASK {a['activity_code']}"}})
            continue
        fld = "forecast_start" if need == "START" else "forecast_finish"
        stm = forecast_statements((sched.get("_raw_dates") or {}).get(a["activity_code"]) or {}, need, fname,
                                  a["activity_code"])
        if not stm and a[fld]:
            stm = [{"value": a[fld][:10], "source": {"type": "document", "file": fname,
                                                    "locator": f"TASK {a['activity_code']} {fld}"}}]
        given = m.get("need_date") if isinstance(m.get("need_date"), dict) else {}
        v = cited(fb, {"d": {"statements": stm, **({"ruling": given["ruling"]} if "ruling" in given else {})}}, "d",
                  f"materials[{item}].need_date", f"{fname} states different forecast {need.lower()} dates for "
                  f"{a['activity_code']}. Which governs?", f"يذكر الملف تواريخ متوقعة مختلفة للنشاط {a['activity_code']}.",
                  kind="text", impact="DECISIVE") if stm else cited(fb, m, "need_date", f"materials[{item}].need_date",
                            f"{fname} states no forecast {need.lower()} for {a['activity_code']} (P6 remaining date / "
                            "MSP date of an unstarted task). Supply a re-scheduled export, or the date the Engineer "
                            "confirms.", f"لا يذكر الملف تاريخ {need} المتوقع للنشاط {a['activity_code']}.",
                            kind="text", impact="DECISIVE")
        if not v:
            continue
        r["need_date"] = parse_date(v, f"{a['activity_code']} forecast {need.lower()}")
        d = r["need_date"]
        try:
            for key, label in STEPS:  # work back one step at a time; a pending period leaves the rest blank
                if r[key] is None:
                    break
                d = _back(d, r[key])
                r[f"{key}_date"] = d
        except CalendarGap as gap:
            ask_calendar_gap(fb, gap)
            continue
        if "appr_date" not in r:
            continue
        r["ros"], r["order_by"] = r["buf_date"], r["appr_date"]
        r["days_left"] = (r["order_by"] - data_date).days
        if r["days_left"] < 0:
            flags.append({"flag": "ORDER_DATE_ALREADY_PASSED", "subject": item,
                          "detail": f"latest order date {r['order_by']} is {-r['days_left']} calendar days before the "
                                    f"programme data date {data_date}; total float of {a['activity_code']} in the file: "
                                    f"{a['total_float_days']} working days",
                          "source": {"type": "document", "file": fname, "locator": f"TASK {a['activity_code']}"}})
    res = {"fb": fb, "flags": flags, "rows": rows, "data_date": data_date, "file": fname, "calendars": cals}
    ctx.result = res
    fb.require_complete()
    return res


def write_workbook(out: Path, res: dict[str, Any], pending: list[dict[str, Any]] | None = None
                   ) -> list[tuple[str, str, Decimal]]:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Deliveries"
    hol = write_holidays(wb, res.get("calendars") or {}, ROLE)
    hdr = ["Material", "Activity", "Activity name", "Need point", "Need date (programme)", "Site buffer", "Transit",
           "Lead time", "Approval", "Required on site", "Leave works / supplier by", "Production must start by",
           "Latest order date", "Data date", "Days left to order", "Total float (working d, file)", "Citation"]
    ws.append(hdr)
    style_header(ws, len(hdr), ROLE)
    exp: list[tuple[str, str, Decimal]] = []
    for r in res["rows"]:
        a = r["activity"]
        n = ws.max_row + 1
        per = [f"{r[k]['stated']} {r[k]['unit'].lower()}" + (f" ({r[k]['cal']['name']})" if r[k]["cal"] else "")
               if r[k] else "PENDING" for k, _ in STEPS]
        ws.append([r["item"], a["activity_code"] if a else "PENDING", a["activity_name"] if a else "", r["need"] or "PENDING",
                   r["need_date"] or ("already past" if a and r["need"] else "PENDING"), *per])
        prev = f"E{n}"
        for col, (key, _) in zip((10, 11, 12, 13), STEPS):
            if f"{key}_date" not in r:
                ws.cell(n, col).value = "PENDING" if r["need_date"] else None
                break
            p = r[key]
            expr = xl_wd_latest(prev, p["n"], p["cal"], hol.get(p["cal"]["name"])) if p["cal"] else f"{prev}-{p['n']}"
            ws.cell(n, col).value = "=" + expr
            ws.cell(n, col).number_format = "yyyy-mm-dd"
            exp.append(("Deliveries", f"{ws.cell(n, col).column_letter}{n}", excel_serial(r[f"{key}_date"])))
            prev = f"{ws.cell(n, col).column_letter}{n}"
        ws.cell(n, 14).value = res["data_date"]
        ws.cell(n, 14).number_format = "yyyy-mm-dd"
        ws.cell(n, 5).number_format = "yyyy-mm-dd"
        if r.get("order_by"):
            ws.cell(n, 15).value = f"=M{n}-N{n}"
            exp.append(("Deliveries", f"O{n}", Decimal(r["days_left"])))
        ws.cell(n, 16).value = a["total_float_days"] if a else None
        ws.cell(n, 17).value = f"[{res['file']} - TASK {a['activity_code']}]" if a else ""
        for c in (5, 14):
            mark_input(ws.cell(n, c))
    auto_fit_columns(ws)
    write_flags(wb, res["flags"], ROLE)
    write_provenance(wb, res["fb"].ledger(), ROLE)
    if pending:
        pw = wb.create_sheet("Pending", 0)
        pw.append(["PROVISIONAL - cells marked PENDING wait for these answers", "Impact", "Question"])
        style_header(pw, 3, ROLE)
        for m in pending:
            pw.append([m["field"], m["question"].get("impact"), m["question"].get("question_en")])
        auto_fit_columns(pw)
    wb.save(str(out))
    return exp


def _summary(res: dict[str, Any]) -> list[dict[str, Any]]:
    iso = lambda d: d.isoformat() if d else None  # noqa: E731
    return [{"item": r["item"], "activity": r["activity"]["activity_code"] if r["activity"] else None, "need": r["need"],
             "need_date": iso(r.get("need_date")), "required_on_site": iso(r.get("buf_date")),
             "leave_supplier_by": iso(r.get("transit_date")), "production_start_by": iso(r.get("lead_date")),
             "latest_order_date": iso(r.get("appr_date")), "days_left_to_order": r.get("days_left"),
             "activity_total_float_working_days": r["activity"]["total_float_days"] if r["activity"] else None}
            for r in res["rows"]]


def main() -> None:
    ap = argparse.ArgumentParser(description="Required-on-site and latest order dates from a P6 / MS Project programme.")
    ap.add_argument("--schedule", required=True, help="Primavera .xer or MS Project .xml")
    ap.add_argument("--config-json")
    ap.add_argument("--out", default="Delivery_Schedule.xlsx")
    args = ap.parse_args()
    if not args.config_json:
        print("[AGENT_SCHEMA_REQUIRED] Write a DeliveryScheduleContract (see SKILL.md) and pass --config-json.",
              file=sys.stderr)
        sys.exit(4)
    cfg = json.loads(Path(args.config_json).read_text(encoding="utf-8-sig"))
    try:
        sched = parse_schedule_file(Path(args.schedule))
    except (OSError, ValueError, UnicodeDecodeError) as exc:
        print(f"[UNREADABLE_PROGRAMME] {args.schedule}: {exc}", file=sys.stderr)
        sys.exit(2)
    ctx = Ctx()
    out = Path(args.out)
    try:
        sched["_raw_dates"] = xer_task_dates(args.schedule)
        res = compute(cfg, sched, ctx)
    except NeedsEngineer as err:
        prov = None
        if ctx.result is not None:
            prov_out = out.with_name(out.stem + "_PROVISIONAL" + out.suffix)
            write_workbook(prov_out, ctx.result, pending=err.missing)
            prov = {"status": "PROVISIONAL", "workbook": str(prov_out), "deliveries": _summary(ctx.result)}
        emit(err, cfg, ctx, provisional=prov)
        return
    except GateError as exc:
        print(str(exc), file=sys.stderr)
        sys.exit(3)
    exp = write_workbook(out, res)
    rec = reconcile_cells(out, exp, 0)
    status = "ok" if rec["status"] in ("ok", "NOT_VERIFIED") else "RECONCILIATION_MISMATCH"
    print(json.dumps({
        "status": status, "workbook": str(out), "programme": res["file"], "data_date": res["data_date"].isoformat(),
        "deliveries": _summary(res),
        "flags": res["flags"], "formula_verification": rec, "provenance": res["fb"].ledger()},
        ensure_ascii=False, indent=2, default=str))
    if status != "ok":
        sys.exit(5)


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
