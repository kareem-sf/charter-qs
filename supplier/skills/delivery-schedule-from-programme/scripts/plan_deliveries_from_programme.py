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
from qs_eitl import FactBook, NeedsEngineer, emit_needs_engineer  # noqa: E402
from qs_excel_engine import auto_fit_columns  # noqa: E402
from qs_party_facts import (GateError, cited, gate, mark_input, parse_date, src_text, style_header,  # noqa: E402
                            write_flags, write_provenance)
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


def _days(fb: FactBook, m: dict[str, Any], key: str, item: str, en: str, ar: str) -> int | None:
    spec = m.get(key)
    if isinstance(spec, dict) and "unit" in spec:
        n = cited(fb, spec, "value", f"materials[{item}].{key}.value", en, ar, impact="MATERIAL", minimum=Decimal(0))
        unit = cited(fb, spec, "unit", f"materials[{item}].{key}.unit",
                     f"Is the {key.replace('_', ' ')} for {item} stated in calendar days, weeks or working days?",
                     f"هل مدة {key} للبند {item} بالأيام التقويمية أم بالأسابيع أم بأيام العمل؟", kind="enum",
                     choices=["CALENDAR_DAYS", "WEEKS", "WORKING_DAYS"], impact="MATERIAL")
        if n is None or unit is None:
            return None
        if unit == "WORKING_DAYS":
            return cited(fb, spec, "calendar_days_equivalent", f"materials[{item}].{key}.calendar_days_equivalent",
                         f"{item}: {n} working days - how many calendar days is that on the stated working calendar?",
                         f"{item}: {n} يوم عمل - كم يومًا تقويميًا يعادل ذلك وفق تقويم العمل المعتمد؟", kind="int",
                         impact="MATERIAL", minimum=Decimal(0))
        return int(n * 7) if unit == "WEEKS" else int(n)
    v = cited(fb, m, key, f"materials[{item}].{key}", en, ar, kind="int", impact="MATERIAL", minimum=Decimal(0))
    return v


def compute(cfg: dict[str, Any], sched: dict[str, Any]) -> dict[str, Any]:
    fb = FactBook(cfg)
    flags: list[dict[str, Any]] = []
    fname = sched["file_name"]
    acts = sched["activities"]
    by_code = {a["activity_code"]: a for a in acts}
    gate(bool(sched.get("data_date")), f"{fname} states no data date (P6 last_recalc_date / MSP StatusDate): the "
                                       "order dates cannot be compared with 'today' of the programme.")
    data_date = parse_date(sched["data_date"], "data date")
    mats = cfg.get("materials") or []
    gate(bool(mats), "no materials to schedule.")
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
        buf = _days(fb, m, "site_buffer_days", item, f"How many calendar days before it is needed must '{item}' be on site?",
                    f"قبل كم يومًا تقويميًا من الحاجة يجب أن يصل '{item}' إلى الموقع؟")
        transit = _days(fb, m, "transit_days", item, f"How many calendar days of transit does '{item}' need?",
                        f"كم يومًا تقويميًا يستغرق نقل '{item}'؟")
        lead = _days(fb, m, "lead_time", item, f"What manufacturing / supply lead time is stated for '{item}'?",
                     f"ما مدة التصنيع أو التوريد المذكورة للبند '{item}'؟")
        appr = _days(fb, m, "approval_days", item,
                     f"How many calendar days does the submittal / approval of '{item}' take before ordering?",
                     f"كم يومًا تقويميًا يستغرق اعتماد '{item}' قبل الطلب؟")
        rows.append({"m": m, "item": item, "code": code, "need": need, "buf": buf, "transit": transit, "lead": lead,
                     "appr": appr})
    fb.require_complete()
    for r in rows:
        a = by_code.get(str(r["code"]))
        gate(a is not None, f"activity '{r['code']}' (for {r['item']}) is not in {fname}.")
        r["activity"] = a
        started = bool(a["actual_start"]) if r["need"] == "START" else bool(a["actual_finish"])
        if started:
            r["need_date"] = None
            flags.append({"flag": "ACTIVITY_ALREADY_PAST_NEED_POINT", "subject": r["item"],
                          "detail": f"{a['activity_code']} has an actual {r['need'].lower()} "
                                    f"({a['actual_start'] if r['need'] == 'START' else a['actual_finish']}): the material "
                                    "should already be on site",
                          "source": {"type": "document", "file": fname, "locator": f"TASK {a['activity_code']}"}})
            continue
        fld = "forecast_start" if r["need"] == "START" else "forecast_finish"
        if not a[fld]:
            v = cited(fb, r["m"], "need_date", f"materials[{r['item']}].need_date",
                  f"{fname} states no forecast {r['need'].lower()} for {a['activity_code']} (P6 remaining date / MSP "
                  "date of an unstarted task). Supply a re-scheduled export, or the date the Engineer confirms.",
                  f"لا يذكر الملف تاريخ {r['need']} المتوقع للنشاط {a['activity_code']}. يرجى تقديم نسخة محدثة أو "
                  "التاريخ الذي يؤكده المهندس.", kind="text", impact="DECISIVE")
            if v is None:
                continue
        r["need_date"] = parse_date(a[fld] or v, f"{a['activity_code']} {fld}")
        r["ros"] = r["need_date"] - timedelta(days=r["buf"])
        r["order_by"] = r["ros"] - timedelta(days=r["transit"] + r["lead"] + r["appr"])
        r["days_left"] = (r["order_by"] - data_date).days
        if r["days_left"] < 0:
            flags.append({"flag": "ORDER_DATE_ALREADY_PASSED", "subject": r["item"],
                          "detail": f"latest order date {r['order_by']} is {-r['days_left']} calendar days before the "
                                    f"programme data date {data_date}; total float of {a['activity_code']} in the file: "
                                    f"{a['total_float_days']} working days",
                          "source": {"type": "document", "file": fname, "locator": f"TASK {a['activity_code']}"}})
    fb.require_complete()
    return {"fb": fb, "flags": flags, "rows": rows, "data_date": data_date, "file": fname}


def write_workbook(out: Path, res: dict[str, Any]) -> list[tuple[str, str, Decimal]]:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Deliveries"
    hdr = ["Material", "Activity", "Activity name", "Need point", "Need date (programme)", "Site buffer (d)",
           "Transit (d)", "Lead time (d)", "Approval (d)", "Required on site", "Latest order date", "Data date",
           "Days left to order", "Total float (working d, file)", "Citation"]
    ws.append(hdr)
    style_header(ws, len(hdr), ROLE)
    exp: list[tuple[str, str, Decimal]] = []
    for r in res["rows"]:
        a = r["activity"]
        if r.get("need_date") is None:
            ws.append([r["item"], a["activity_code"], a["activity_name"], r["need"], "already past", None, None, None,
                       None, None, None, res["data_date"], None, a["total_float_days"], f"[{res['file']} - TASK {a['activity_code']}]"])
            continue
        n = ws.max_row + 1
        ws.append([r["item"], a["activity_code"], a["activity_name"], r["need"], r["need_date"], r["buf"], r["transit"],
                   r["lead"], r["appr"], f"=E{n}-F{n}", f"=J{n}-G{n}-H{n}-I{n}", res["data_date"], f"=K{n}-L{n}",
                   a["total_float_days"], f"[{res['file']} - TASK {a['activity_code']}]"])
        for c in (5, 6, 7, 8, 9, 12):
            mark_input(ws.cell(n, c))
        for c in (5, 10, 11, 12):
            ws.cell(n, c).number_format = "yyyy-mm-dd"
        exp += [("Deliveries", f"J{n}", excel_serial(r["ros"])), ("Deliveries", f"K{n}", excel_serial(r["order_by"])),
                ("Deliveries", f"M{n}", Decimal(r["days_left"]))]
    auto_fit_columns(ws)
    write_flags(wb, res["flags"], ROLE)
    write_provenance(wb, res["fb"].ledger(), ROLE)
    wb.save(str(out))
    return exp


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
    try:
        res = compute(cfg, sched)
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
    print(json.dumps({
        "status": status, "workbook": str(out), "programme": res["file"], "data_date": res["data_date"].isoformat(),
        "deliveries": [{"item": r["item"], "activity": r["activity"]["activity_code"], "need": r["need"],
                        "need_date": r["need_date"].isoformat() if r.get("need_date") else None,
                        "required_on_site": r["ros"].isoformat() if r.get("need_date") else None,
                        "latest_order_date": r["order_by"].isoformat() if r.get("need_date") else None,
                        "days_left_to_order": r.get("days_left"),
                        "activity_total_float_working_days": r["activity"]["total_float_days"]} for r in res["rows"]],
        "flags": res["flags"], "formula_verification": rec, "provenance": res["fb"].ledger()},
        ensure_ascii=False, indent=2, default=str))
    if status != "ok":
        sys.exit(5)


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
