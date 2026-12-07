"""Supplier and Lender packs, round 4: behaviours the round-4 real-document evaluation exposed, locked synthetically.

Each config is small and synthetic; no engine sees a file, project or clause name in code. Hand checks are in comments.
"""

from __future__ import annotations

import json
from pathlib import Path

import openpyxl

from test_supplier_lender_packs import CTC, DS, DV, PA, PS, SQ, F, _xer, dv_cfg, eng, pa_cfg, run, sq_cfg


# ------------------------------------------------------------------ shared helper
def test_old_stated_form_is_refused_and_statements_corroborate(tmp_path: Path) -> None:
    cfg = pa_cfg()
    cfg["currency"] = {"stated": [F("USD")]}
    code, out = run(PA, cfg, tmp_path, name="old")
    assert code == 3 and "statements" in out.get("stderr", "")
    cfg = pa_cfg()
    cfg["currency"] = {"statements": [F("USD", "p.1"), F("USD", "p.9")]}
    code, out = run(PA, cfg, tmp_path, name="agree")
    assert code == 0
    roles = [e.get("role") for e in out["provenance"] if e["field"] == "currency"]
    assert sorted(roles, key=str) == [None, "corroborating"]


def test_pending_rounding_does_not_hide_flags(tmp_path: Path) -> None:
    cfg = pa_cfg()
    del cfg["rounding"]
    cfg["elements"][0]["current_index"] = {"value": "85.3", "source": F("x")["source"], "provisional": True}
    code, out = run(PA, cfg, tmp_path)
    assert code == 3 and out["ask_now"]["field"] == "rounding.element_term"
    kinds = {f.get("flag") for f in out["findings_so_far"]}
    assert "PROVISIONAL_INDEX" in kinds
    partial = next(f for f in out["findings_so_far"] if f["kind"] == "partial_result")
    assert partial["term Labor (before the pending rounding answer)"].startswith("0.34200")  # 0.34 x 85.3 / 84.8
    # the money rounding (PRESENTATION) is held back while MATERIAL questions are pending
    assert "rounding.adjustment" in out["confirmation_table"]["held_back_presentation"]
    assert [r["field"] for r in out["confirmation_table"]["rows"]] == ["rounding.element_term", "rounding.factor"]


def test_printed_parts_catch_an_error_smaller_than_half_a_printed_unit(tmp_path: Path) -> None:
    cfg = pa_cfg()
    # printed Labor term 0.34201 instead of 0.34200: the computed factor still rounds to the printed 1.02720, but the
    # printed terms now add to 1.02721 - the document's own arithmetic is inconsistent by 0.00001.
    cfg["printed"]["terms"]["Labor"] = F("0.34201")
    code, out = run(PA, cfg, tmp_path)
    assert code == 3
    fields = [m["field"] for m in out["missing"]]
    assert "printed_resolution.factor.parts" in fields and "printed_resolution.term.Labor" in fields
    parts = next(f for f in out["findings_so_far"] if f.get("check") == "factor.parts")
    assert parts["difference"] == "0.00001" and parts["within_rounding_of_parts"] is True


def test_index_currency_is_converted_at_each_index_date(tmp_path: Path, recalc_status: str) -> None:
    cfg = {"currency": F("USD"), "currency_decimals": F(2), "formula_source": F("cl 13.8"),
           "coefficient_basis": F("FRACTION"), "fixed_coefficient": F("0.1"),
           "index_dates": {"base_date_rule": F("bid"), "current_date_rule": F("period")},
           "rounding": {k: F("NONE") for k in ("element_term", "factor")} | {"adjustment": F({"decimals": 2, "mode": "ROUND_HALF_UP"})},
           "late_completion": {"after_time_for_completion": F(False)}, "dead_band": {"applies": F(False)},
           "index_conversion_rule": F("each index at the rate of its own date"),
           "elements": [{"name": "Oil", "coefficient": F("0.9"), "index_source": F("Brent"), "index_currency": F("EUR"),
                         "base_index": F("100"), "current_index": F("110")}],
           "period": {"value_of_work": F("1000")}}
    code, out = run(PA, cfg, tmp_path, name="ask")
    assert code == 3 and out["ask_now"]["field"].startswith("elements[Oil].fx.") and out["ask_now"]["impact"] == "DECISIVE"
    cfg["elements"][0]["fx"] = {k: {"rate": F(r), "direction": F("PAYMENT_PER_INDEX_UNIT"), "rate_date": F(d)}
                                for k, r, d in (("base_index", "2.0", "2026-01-01"), ("current_index", "2.2", "2026-06-01"))}
    code, out = run(PA, cfg, tmp_path, name="ok")
    # Pn = 0.1 + 0.9 x (110 x 2.2) / (100 x 2.0) = 0.1 + 0.9 x 1.21 = 1.189 -> 1000 x 0.189 = 189.00
    assert code == 0 and out["pn"] == "1.189" and out["adjustment"] == "189.00"
    assert out["formula_verification"]["status"] == recalc_status


# ------------------------------------------------------------------ supplier quotation
def _sq_round4() -> dict:
    cfg = sq_cfg()
    cfg.pop("printed")
    cfg["taxes"][0].pop("printed_amount")
    cfg["terms"]["delivery_term"] = {"rule_set": F("INCOTERMS_2020"), "term": F("FCA"), "named_place": F("works")}
    cfg["taxes"][0]["base"] = F("EACH_LINE")
    cfg["lines"].append({"ref": "C2", "rfq_quantity": F("3"), "rfq_unit": F("ea"), "price_unit": F("each"),
                         "unit_price": F("10.333"), "rounding": F({"decimals": 2, "mode": "ROUND_HALF_UP"}),
                         "expiry_date": F("2025-09-30"), "required_on_site": F("2025-07-16"),
                         "lead_time": {"value": F(10), "unit": F("WORKING_DAYS"), "from": F("order"),
                                       "calendar": F("supplier")}})
    cfg["rfq"]["order_date"] = F("2025-07-02")
    cfg["calendars"] = {"supplier": {"working_weekdays": F(["MON", "TUE", "WED", "THU", "FRI"]),
                                     "holidays": F({"from": "2025-01-01", "to": "2025-12-31", "dates": ["2025-07-04"]}),
                                     "count_from": F("DAY_AFTER_EVENT")}}
    return cfg


def test_delivery_responsibilities_are_one_table_question_and_quote_is_provisional(tmp_path: Path) -> None:
    code, out = run(SQ, _sq_round4(), tmp_path)
    q = out["ask_now"]
    assert code == 3 and q["field"] == "terms.delivery_term.responsibilities"
    assert "| main_carriage | BUYER |" in q["question_en"] and "| export_clearance | SELLER |" in q["question_en"]
    assert q["options"][0]["source"]["file"] == "ICC Incoterms 2020"
    # the quotation is still computed: per-line tax, totals, working-day arrival; nothing pending is filled
    prov = out["provisional"]
    assert prov["status"] == "PROVISIONAL" and prov["quotation_total"] == "7590.92"
    assert prov["taxes"][0]["per_line"] == {"C1": "702.71", "C2": "3.32"}  # round(6560 x 10.712%), round(31.00 x 10.712%)
    # 2 Jul + 10 working days, Mon-Fri, 4 Jul a holiday, counted from the next day: 3, 7-11, 14-17 -> 17 Jul
    assert [ln["arrival"] for ln in prov["lines"]] == [None, "2025-07-17"]
    assert "LEAD_TIME_MISSES_REQUIRED_DATE" in {f.get("flag") for f in out["findings_so_far"]}
    wb = openpyxl.load_workbook(prov["workbook"])
    assert wb.sheetnames[0] == "Pending" and wb["Terms"]["B10"].value == "PENDING"


def test_confirmed_allocation_that_varies_the_rule_is_flagged(tmp_path: Path, recalc_status: str) -> None:
    cfg = _sq_round4()
    cfg["terms"]["delivery_term"]["responsibilities"] = {"value": {
        "main_carriage": "BUYER", "insurance": "NO_OBLIGATION", "export_clearance": "SELLER", "import_clearance": "BUYER",
        "unloading_at_destination": "SELLER", "risk_transfer_point": "loaded on the buyer's truck"},
        "source": eng("rule table, but the supplier unloads")}
    cfg["terms"]["delivery_term"]["quotation_wording"] = {"main_carriage": F("SELLER", "p.2 'freight prepaid'")}
    code, out = run(SQ, cfg, tmp_path)
    flags = {f["flag"] for f in out["flags"]}
    assert code == 0 and {"DELIVERY_TERM_ALLOCATION_VARIES_RULE", "QUOTATION_WORDING_CONTRADICTS_DELIVERY_ALLOCATION",
                          "LEAD_TIME_MISSES_REQUIRED_DATE"} <= flags
    assert out["formula_verification"]["status"] == recalc_status  # WORKDAY.INTL with the holiday range


def test_working_days_past_the_holiday_list_are_asked(tmp_path: Path) -> None:
    cfg = _sq_round4()
    cfg["calendars"]["supplier"]["holidays"] = F({"from": "2025-01-01", "to": "2025-07-10", "dates": ["2025-07-04"]})
    cfg["terms"]["delivery_term"]["responsibilities"] = {"value": {k: "BUYER" for k in (
        "main_carriage", "insurance", "export_clearance", "import_clearance", "unloading_at_destination")}
        | {"risk_transfer_point": "x"}, "source": eng("x")}
    code, out = run(SQ, cfg, tmp_path)
    assert code == 3 and out["ask_now"]["field"] == "calendars[supplier].holidays"


# ------------------------------------------------------------------ delivery schedule (working days back from need)
def test_delivery_works_back_in_working_days(tmp_path: Path, recalc_status: str) -> None:
    cur = _xer(tmp_path / "u1.xer", "2026-02-01 00:00", [
        (1, 1, 9, "A100", "Piling", "TT_Task", "TK_Complete", 80, 0, 0, "2026-01-02 08:00", "2026-01-20 17:00", "", ""),
        (2, 1, 9, "M900", "Completion", "TT_FinMile", "TK_NotStart", 0, 0, 8, "", "", "2026-03-16 17:00", "2026-03-16 17:00")])
    mat = {"materials": [{"item": "Steel", "activity_code": F("M900"), "need": F("FINISH"), "site_buffer_days": F(0),
                          "transit_days": F(0), "approval_days": F(0),
                          "lead_time": {"value": F(5), "unit": F("WORKING_DAYS"), "calendar": F("works")}}],
           "calendars": {"works": {"working_weekdays": F(["MON", "TUE", "WED", "THU", "FRI"]),
                                   "holidays": F({"from": "2026-01-01", "to": "2026-12-31", "dates": ["2026-03-13"]}),
                                   "count_from": F("DAY_AFTER_EVENT")}}}
    code, out = run(DS, mat, tmp_path, ["--schedule", str(tmp_path / "u1.xer")])
    # need Mon 16 Mar; 5 working days ending 16 Mar with Fri 13 Mar a holiday: 16, 12, 11, 10, 9 -> order by Sun 8 Mar
    assert code == 0 and out["deliveries"][0]["latest_order_date"] == "2026-03-08"
    assert out["formula_verification"]["status"] == recalc_status


# ------------------------------------------------------------------ slippage: name / WBS matching, MSP baselines
def test_recoded_key_activity_matched_by_name_and_ambiguity_asked(tmp_path: Path) -> None:
    rows = lambda code, fin: [  # noqa: E731
        (1, 1, 9, "A100", "Piling", "TT_Task", "TK_Complete", 80, 0, 0, "2026-01-02 08:00", "2026-01-20 17:00", "", ""),
        (2, 1, 9, code, "Completion", "TT_FinMile", "TK_NotStart", 0, 0, 8, "", "", fin, fin)]
    prev = _xer(tmp_path / "p.xer", "2026-01-01 00:00", rows("M900", "2026-03-02 17:00"))
    cur = _xer(tmp_path / "c.xer", "2026-02-01 00:00", rows("MS-900", "2026-03-09 17:00"))
    cfg = {"key_dates": [{"name": "Completion", "activity_code": F("M900"), "field": F("FINISH")}]}
    code, out = run(PS, cfg, tmp_path, ["--previous", str(prev), "--current", str(cur)])
    assert code == 0 and out["key_dates"][0]["activity"] == "MS-900" and out["key_dates"][0]["slip_calendar_days"] == 7
    assert "KEY_ACTIVITY_RECODED" in {f["flag"] for f in out["flags"]}
    both = rows("MS-900", "2026-03-09 17:00") + [(3, 1, 9, "M900", "Completion review", "TT_Task", "TK_NotStart", 8, 8, 0,
                                                   "", "", "2026-03-10 08:00", "2026-03-10 17:00")]
    cur2 = _xer(tmp_path / "c2.xer", "2026-02-01 00:00", both)
    code, out = run(PS, cfg, tmp_path, ["--previous", str(prev), "--current", str(cur2)], name="amb")
    assert code == 3 and out["ask_now"]["field"] == "key_dates[Completion].current_activity_code"
    assert {o["value"] for o in out["ask_now"]["options"]} == {"M900", "MS-900"}


def test_msp_baseline_in_file_is_read(tmp_path: Path, recalc_status: str) -> None:
    def msp(path: Path, status: str, finish: str) -> Path:
        path.write_text(f"""<?xml version="1.0"?><Project xmlns="http://schemas.microsoft.com/project">
<StatusDate>{status}T08:00:00</StatusDate><MinutesPerDay>480</MinutesPerDay><Tasks>
<Task><UID>1</UID><ID>1</ID><Name>Handover</Name><Milestone>1</Milestone><Start>{finish}T17:00:00</Start>
<Finish>{finish}T17:00:00</Finish><Duration>PT0H0M0S</Duration><TotalSlack>0</TotalSlack>
<Baseline><Number>0</Number><Start>2026-05-01T17:00:00</Start><Finish>2026-05-01T17:00:00</Finish></Baseline>
</Task></Tasks></Project>""", encoding="utf-8")
        return path
    prev, cur = msp(tmp_path / "p.xml", "2026-03-01", "2026-05-04"), msp(tmp_path / "c.xml", "2026-04-01", "2026-05-11")
    cfg = {"key_dates": [{"name": "Handover", "activity_code": F("A-1"), "field": F("FINISH")}]}
    code, out = run(PS, cfg, tmp_path, ["--previous", str(prev), "--current", str(cur)])
    assert code == 0, out
    kd = out["key_dates"][0]
    assert kd["slip_calendar_days"] == 7 and kd["current_vs_baselines_days"] == {"0": 10}
    assert "LATE_AGAINST_BASELINE" in {f["flag"] for f in out["flags"]}
    assert out["formula_verification"]["status"] == recalc_status


# ------------------------------------------------------------------ drawdown: soft-cost invoices funded before
def test_invoices_funded_in_earlier_draws_are_not_funded_twice(tmp_path: Path) -> None:
    cfg = dv_cfg()
    cfg["invoices"] = [{"id": "INV-7", "vendor": "Acme Design", "number": "1042", "amount": F("12000.00")},
                       {"id": "INV-9", "vendor": "Acme  design", "number": "1042", "amount": F("12000.00")},
                       {"id": "INV-8", "vendor": "Survey Co", "number": "77", "amount": F("5000.00")}]
    cfg["facility"]["invoices_funded_previously"] = F([{"id": "INV-8", "amount": "2000.00", "draw": "DR-4"}])
    cfg["request"]["lines"].append({"id": "2", "category": F("SOFT_COST"), "amount": F("29000.00"),
                                    "supported_by": ["INV-7", "INV-9", "INV-8"]})
    code, out = run(DV, cfg, tmp_path)
    assert code == 3 and out["ask_now"]["field"] == "invoices[INV-9].same_as.INV-7"
    flags = {f.get("flag") for f in out["findings_so_far"]}
    assert {"POSSIBLE_DUPLICATE_INVOICE", "INVOICE_PARTLY_FUNDED"} <= flags
    assert out["provisional"]["invoices_left_to_fund"]["INV-8"] == "3000.00"
    cfg["invoices"][1]["same_as"] = {"INV-7": {"value": True, "source": eng("same invoice, scanned twice")}}
    code, out = run(DV, cfg, tmp_path, name="ok")
    # support = 12000 (INV-7) + 0 (INV-9 is INV-7) + 3000 (INV-8 less 2000 funded in DR-4) = 15000
    line = next(ln for ln in out["lines"] if ln["id"] == "2")
    assert code == 0 and line["support"] == "15000.00" and line["unsupported"] == "14000.00"
    assert "LINE_EXCEEDS_SUPPORT" in {f["flag"] for f in out["flags"]}


# ------------------------------------------------------------------ cost to complete: month-on-month movement
def test_month_on_month_movement(tmp_path: Path) -> None:
    cfg = {"currency": F("USD"), "currency_decimals": F(0),
           "lines": [{"code": "10", "name": "Civil", "budget": F("1000"), "incurred": F("700"), "cost_to_complete": F("400")},
                     {"code": "20", "name": "Systems", "budget": F("500"), "incurred": F("90"), "cost_to_complete": F("410")}],
           "contingency": {"remaining": F("60"), "definition": F("budget contingency less changes")},
           "previous_report": {"label": F("May report"), "contingency_remaining": F("100"),
                               "lines": {"10": {"budget": F("1000"), "incurred": F("500"), "cost_to_complete": F("150")},
                                         "20": {"budget": F("450"), "incurred": F("100"), "cost_to_complete": F("350")},
                                         "30": {"budget": F("50"), "incurred": F("0"), "cost_to_complete": F("50")}}}}
    code, out = run(CTC, cfg, tmp_path)
    assert code == 0, out
    flags = {(f["flag"], f["subject"]) for f in out["flags"]}
    assert {("SPENT_MORE_THAN_PREVIOUS_COST_TO_COMPLETE", "10"), ("FORECAST_INCREASED", "10"),
            ("INCURRED_DECREASED", "20"), ("BUDGET_CHANGED", "20"), ("LINE_REMOVED_SINCE_PREVIOUS", "30"),
            ("CONTINGENCY_DRAWN_THIS_PERIOD", "contingency")} <= flags
    mv = {m["code"]: m for m in out["movement_since_previous"]}
    assert mv["10"]["incurred"] == "200" and mv["10"]["forecast"] == "450" and mv["CONTINGENCY_REMAINING"]["contingency"] == "-40"
    assert json.dumps(out)  # serialisable


# ------------------------------------------------------------------ generalisation fixes (round-4 real documents)
def test_trigger_and_excess_thresholds_can_differ_and_value_is_a_product(tmp_path: Path, recalc_status: str) -> None:
    cfg = {"currency": F("USD"), "currency_decimals": F(2), "formula_source": F("MPA formula"),
           "coefficient_basis": F("FRACTION"), "fixed_coefficient": F("0"),
           "index_dates": {"base_date_rule": F("month before letting"), "current_date_rule": F("month of placement")},
           "rounding": {"element_term": F("NONE"), "factor": F("NONE"), "adjustment": F({"decimals": 2, "mode": "ROUND_HALF_UP"})},
           "late_completion": {"after_time_for_completion": F(False)},
           "dead_band": {"applies": F(True), "threshold_pct": F("10.1"), "mode": F("EXCESS_ONLY"), "excess_over_pct": F("10.0")},
           "elements": [{"name": "Binder", "coefficient": F("1"), "index_source": F("index"), "base_index": F("645"),
                         "current_index": F("715")}],
           "period": {"value_of_work": {"product_of": [{"label": "tons", "fact": F("1712.32")}, {"label": "Pb", "fact": F("0.041")},
                                                       {"label": "LI", "fact": F("645")}]}},
           "printed": {"adjustment": F("386.13")}}
    code, out = run(PA, cfg, tmp_path)
    # 1712.32 x 0.041 x 645 x (70/645 - 0.100) = 70.20512 x (70 - 64.5) = 386.13
    assert code == 0 and out["adjustment"] == "386.13" and out["formula_verification"]["status"] == recalc_status
    cfg["elements"][0]["current_index"] = F("710.145")  # exactly +10.1 %: inclusive or exclusive is asked, never assumed
    cfg.pop("printed")
    code, out = run(PA, cfg, tmp_path, name="eq")
    assert code == 3 and out["ask_now"]["field"] == "dead_band.trigger_inclusive"


def test_tax_per_unit_differs_from_tax_per_line_by_a_cent(tmp_path: Path) -> None:
    cfg = sq_cfg()
    cfg.pop("printed")
    ln = cfg["lines"][0]
    ln.update({"rfq_quantity": F("2"), "rfq_unit": F("each"), "price_unit": F("each"), "unit_price": F("415335.99"),
               "printed_tax": {"tax": F("68945.78")}})
    cfg["taxes"][0].update({"rate_pct": F("8.3"), "base": F("EACH_UNIT")})
    cfg["taxes"][0].pop("printed_amount")
    code, out = run(SQ, cfg, tmp_path)
    # per unit round(415,335.99 x 8.3%) = 34,472.89, x 2 = 68,945.78; on the line round(830,671.98 x 8.3%) = 68,945.77
    assert code == 0 and out["taxes"][0]["amount"] == "68945.78"
    cfg["taxes"][0]["base"] = F("EACH_LINE")
    code, out = run(SQ, cfg, tmp_path, name="line")
    assert code == 3 and out["ask_now"]["field"] == "printed_resolution.tax.tax.C1"


def test_stated_rounding_bounds_subtotal_checks_and_stated_movement(tmp_path: Path) -> None:
    cfg = {"currency": F("USD m"), "currency_decimals": F(1),
           "lines": [{"code": c, "budget": F(b), "incurred": F(i), "forecast_final": F(e)} for c, b, i, e in
                     (("10", "791.8", "599.0", "801.5"), ("20", "333.8", "338.0", "440.9"))],
           "printed_totals": {"incurred": F("937.1"), "budget": F("1125.5")},
           "contingency": {"remaining": F("25.7"), "definition": F("SCC 90")},
           "previous_report": {"label": F("Jan"), "lines": {"10": {"incurred": F("576.2")}, "20": {"incurred": F("336.3")}},
                               "printed_totals": {"incurred": F("912.4")}, "printed_movement": {"incurred": F("24.6")}}}
    code, out = run(CTC, cfg, tmp_path)
    # lines add to 1125.6 / 937.0 against printed 1125.5 / 937.1; movement 937.1 - 912.4 = 24.7 against stated 24.6
    assert code == 3 and {m["field"] for m in out["missing"]} == {"printed_resolution.total.budget",
                                                                 "printed_resolution.total.incurred",
                                                                 "printed_resolution.movement.incurred"}
    cfg["stated_rounding_unit"] = F("0.1", "p.82 'rounded to the first decimal ... totals may not equal line item sums'")
    code, out = run(CTC, cfg, tmp_path, name="ok")
    st = {c["check"]: c["status"] for c in out["printed_checks"]}
    assert code == 0 and st["total.budget"] == "WITHIN_STATED_ROUNDING" and st["movement.incurred"] == "WITHIN_STATED_ROUNDING"
    cfg["printed_totals"]["budget"] = F("1125.9")  # 0.3 off with 2 lines: beyond 3 x 0.05, still asked
    code, out = run(CTC, cfg, tmp_path, name="far")
    assert code == 3 and out["ask_now"]["field"] == "printed_resolution.total.budget"


def test_report_sentence_about_its_own_slip_is_checked(tmp_path: Path) -> None:
    cfg = {"key_dates": [{"name": "RSD"}],
           "updates": [{"label": "Aug", "data_date": F("2021-08-31"), "dates": {"RSD": F("2022-05-20")}},
                       {"label": "Sep", "data_date": F("2021-09-30"), "dates": {"RSD": F("2022-05-20")},
                        "stated_change": {"RSD": F("-3", "'a decrease of three days from the prior report'")},
                        "float_days": {"RSD": F("59")}}]}
    code, out = run(PS, cfg, tmp_path)
    assert code == 3 and out["ask_now"]["field"] == "printed_resolution.stated_change.RSD"


# ------------------------------------------------------------------ independent audit findings (round 4)
def _xer_early(path: Path, data_date: str, reend: str, early_end: str) -> Path:
    lines = ["ERMHDR\t8.0", "%T\tPROJECT", "%F\tproj_id\tproj_short_name\tclndr_id\tlast_recalc_date",
             f"%R\t1\tFIX\t9\t{data_date}", "%T\tCALENDAR", "%F\tclndr_id\tclndr_name\tday_hr_cnt", "%R\t9\tStd\t8",
             "%T\tTASK", "%F\ttask_id\tproj_id\tclndr_id\ttask_code\ttask_name\ttask_type\tstatus_code\ttarget_drtn_hr_cnt"
             "\tremain_drtn_hr_cnt\ttotal_float_hr_cnt\tact_start_date\tact_end_date\trestart_date\treend_date"
             "\tearly_start_date\tearly_end_date",
             f"%R\t2\t1\t9\tM900\tCompletion\tTT_FinMile\tTK_NotStart\t0\t0\t8\t\t\t{reend}\t{reend}\t{early_end}\t{early_end}",
             "%E"]
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return path


def test_every_date_field_the_file_states_is_read(tmp_path: Path) -> None:
    prev = _xer_early(tmp_path / "p.xer", "2026-01-01 00:00", "", "2026-03-02 17:00")  # remaining dates blank
    cur = _xer_early(tmp_path / "c.xer", "2026-02-01 00:00", "2026-03-09 17:00", "2026-03-09 17:00")
    cfg = {"key_dates": [{"name": "Completion", "activity_code": F("M900"), "field": F("FINISH")}]}
    code, out = run(PS, cfg, tmp_path, ["--previous", str(prev), "--current", str(cur)])
    assert code == 0 and out["key_dates"][0]["slip_calendar_days"] == 7  # early finish cited, nothing asked
    loc = [e["source"]["locator"] for e in out["provenance"] if e["field"] == "key_dates[Completion].previous_date"]
    assert loc == ["TASK M900 early_end_date"]
    cur2 = _xer_early(tmp_path / "c2.xer", "2026-02-01 00:00", "2026-03-09 17:00", "2026-03-11 17:00")
    code, out = run(PS, cfg, tmp_path, ["--previous", str(prev), "--current", str(cur2)], name="x")
    assert code == 3 and out["ask_now"]["field"] == "key_dates[Completion].current_date"
    assert {o["value"] for o in out["ask_now"]["options"]} == {"2026-03-09", "2026-03-11"}


def test_certificate_flagged_as_funded_no_longer_supports_the_line(tmp_path: Path) -> None:
    cfg = dv_cfg()
    cfg["request"]["lines"][0]["supported_by"] = ["C3", "C5", "C6"]
    cfg["request"]["lines"][0]["amount"] = F("808546.83")
    code, out = run(DV, cfg, tmp_path)
    line = out["lines"][0]
    # C3 (331,195.39) was funded by an earlier draw: support is C5 + C6 only = 477,351.44
    assert code == 0 and line["support"] == "477351.44" and line["unsupported"] == "331195.39"
    assert {"CERTIFICATE_ALREADY_FUNDED", "LINE_EXCEEDS_SUPPORT"} <= {f["flag"] for f in out["flags"]}


def test_every_printed_total_is_re_added_committed_and_subtotals(tmp_path: Path) -> None:
    cfg = {"currency": F("USD"), "currency_decimals": F(0),
           "lines": [{"code": c, "budget": F(b), "committed": F(m), "incurred": F(i), "cost_to_complete": F(t)}
                     for c, b, m, i, t in (("10", "500", "400", "300", "200"), ("20", "300", "250", "100", "200"),
                                           ("80", "100", "90", "60", "40"))],
           "printed_totals": {"committed": F("750")},  # lines add to 740
           "printed_subtotals": [{"label": "Construction (10-20)", "lines": ["10", "20"], "committed": F("650")}],
           "contingency": {"remaining": F("10"), "definition": F("x")}}
    code, out = run(CTC, cfg, tmp_path)
    fields = {m["field"] for m in out["missing"]}
    assert code == 3 and fields == {"printed_resolution.total.committed"}  # subtotal 650 = 400 + 250 matches


def test_a_leftover_ruling_does_not_decide_a_new_mismatch(tmp_path: Path) -> None:
    cfg = pa_cfg()
    cfg["printed"]["adjustment"] = F("480000")
    code, out = run(PA, cfg, tmp_path, name="a")
    cfg["printed_resolution"] = {"adjustment": {"value": "INPUTS", "source": eng("typo"),
                                                "decided": out["missing"][0]["record_ruling_as"]["decided"]}}
    code, out = run(PA, cfg, tmp_path, name="b")
    assert code == 0
    cfg["printed"]["adjustment"] = F("418000")  # a different printed figure: the old ruling must not apply
    code, out = run(PA, cfg, tmp_path, name="c")
    assert code == 3 and out["ask_now"]["field"] == "printed_resolution.adjustment"
    assert "asked again" in out["ask_now"]["question_en"]
    # the same for a statements ruling: it applies only to the statements it decided
    cfg = pa_cfg()
    el = cfg["elements"][4]
    el["base_index"] = {"statements": [el["base_index"], F("328.6", "bulletin")],
                        "ruling": {"value": "328.8", "source": eng("table governs"), "decided": ["328.8", "328.6"]}}
    code, out = run(PA, cfg, tmp_path, name="d")
    assert code == 0
    el["base_index"]["statements"].append(F("329.0", "addendum"))
    code, out = run(PA, cfg, tmp_path, name="e")
    assert code == 3 and out["ask_now"]["field"] == "elements[Steel].base_index"
