"""Supplier and Lender role packs: regression tests locking behaviour the round-03 real-document cases exposed.

Figures come from public documents evaluated in evals/agentic/rounds/round-03/C4.md:
- ADB "Price Adjustment: Guidance Note on Procurement" (2023) Appendix 2 C (motorway, US$): the worked adjustment;
- a BLT ready-mix quotation to the City of San Luis, AZ (2025): printed total whose label contradicts its figure;
- City of Madison payment certificates 8766-05 / 8766-06 (2025) for the drawdown chain;
- the SFMTA Central Subway PMOC monitoring report (July 2020) Table 3 subtotal that is not the sum of its lines.
Every config here is small and synthetic in shape; the engines never see a file or project name in code.
"""

from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent
PA = "supplier/skills/price-escalation-calculator/scripts/compute_price_adjustment.py"
SQ = "supplier/skills/supplier-quote-builder/scripts/build_supplier_quotation.py"
DS = "supplier/skills/delivery-schedule-from-programme/scripts/plan_deliveries_from_programme.py"
DV = "lender/skills/drawdown-verification/scripts/verify_drawdown.py"
CTC = "lender/skills/cost-to-complete-and-contingency-adequacy/scripts/assess_cost_to_complete.py"
PS = "lender/skills/programme-slippage-monitor/scripts/monitor_programme_slippage.py"


def doc(loc: str, f: str = "doc.pdf") -> dict:
    return {"type": "document", "file": f, "locator": loc}


def eng(answer: str) -> dict:
    return {"type": "engineer", "question": "q", "answer": answer, "confirmed_at": "2026-12-06T00:00:00Z"}


def F(v, loc: str = "p.1") -> dict:  # noqa: N802
    return {"value": v, "source": doc(loc)}


def run(rel: str, cfg: dict, tmp: Path, extra: list[str] | None = None, name: str = "c") -> tuple[int, dict]:
    p = tmp / f"{name}.json"
    p.write_text(json.dumps(cfg, ensure_ascii=False), encoding="utf-8")
    proc = subprocess.run([sys.executable, str(REPO_ROOT / rel), "--config-json", str(p), "--out", str(tmp / f"{name}.xlsx"),
                           *(extra or [])], capture_output=True, text=True, encoding="utf-8", errors="replace")
    try:
        out = json.loads(proc.stdout)
    except json.JSONDecodeError:
        out = {"stderr": proc.stderr}
    return proc.returncode, out


# ------------------------------------------------------------------ price adjustment
ADB = [("Labor", "0.3400", "84.8", "85.3", "0.34200"), ("Aggregates", "0.0425", "98.1", "117.7", "0.05099"),
       ("Bitumen", "0.0425", "102.9", "113.5", "0.04688"), ("Fuel", "0.0850", "282.1", "283.4", "0.08539"),
       ("Steel", "0.0850", "328.8", "362.5", "0.09371"), ("GalvSteel", "0.0850", "330.1", "363.4", "0.09357"),
       ("Cement", "0.0850", "259.5", "243.2", "0.07966"), ("Timber", "0.0850", "128.1", "128.1", "0.08500")]


def pa_cfg() -> dict:
    return {
        "currency": F("USD"), "currency_decimals": F(2), "formula_source": F("GCC 13.8"),
        "coefficient_basis": F("FRACTION"), "fixed_coefficient": F("0.1500"),
        "index_dates": {"base_date_rule": F("28 days before bid"), "current_date_rule": F("49 days before period end")},
        "rounding": {"element_term": {"value": {"decimals": 5, "mode": "ROUND_HALF_UP"}, "source": eng("5 dp")},
                     "factor": {"value": "NONE", "source": eng("none")},
                     "adjustment": {"value": {"decimals": 2, "mode": "ROUND_HALF_UP"}, "source": eng("cent")}},
        "late_completion": {"after_time_for_completion": {"value": False, "source": eng("no")}},
        "dead_band": {"applies": F(False)},
        "elements": [{"name": n, "coefficient": F(c), "index_source": F("series"), "base_index": F(b), "current_index": F(cu)}
                     for n, c, b, cu, _ in ADB],
        "period": {"cumulative_value": F("175000000"), "previous_value": F("160000000")},
        "printed": {"terms": {n: F(t) for n, *_, t in ADB}, "factor": F("1.02720"), "adjustment": F("408000")},
    }


def test_price_adjustment_reproduces_published_example(tmp_path: Path, recalc_status: str) -> None:
    code, out = run(PA, pa_cfg(), tmp_path)
    assert code == 0, out
    assert out["adjustment"] == "408000.00" and out["factor_as_tabulated"] == "1.02720"
    assert all(c["status"] == "MATCHES_PRINTED" for c in out["printed_checks"])
    assert out["formula_verification"]["status"] == recalc_status


def test_price_adjustment_asks_for_rounding_and_conflict_first(tmp_path: Path) -> None:
    cfg = pa_cfg()
    del cfg["rounding"]
    code, out = run(PA, cfg, tmp_path, name="r")
    assert code == 3 and out["ask_now"]["field"] == "rounding.element_term"
    el = cfg["elements"][4]
    el["base_index"] = {"statements": [el["base_index"], {"value": "328.6", "source": doc("bulletin", "b.pdf")}]}
    code, out = run(PA, cfg, tmp_path, name="c")
    assert code == 3 and out["ask_now"]["field"] == "elements[Steel].base_index"
    assert {o["value"] for o in out["ask_now"]["options"]} == {"328.8", "328.6"}


def test_price_adjustment_refuses_coefficients_not_adding_to_one(tmp_path: Path) -> None:
    cfg = pa_cfg()
    cfg["elements"][7]["coefficient"] = F("0.0805")
    code, out = run(PA, cfg, tmp_path)
    assert code == 3 and out["ask_now"]["field"] == "coefficients_sum"


def test_price_adjustment_printed_mismatch_and_late_rule(tmp_path: Path) -> None:
    cfg = pa_cfg()
    cfg["printed"]["adjustment"] = F("480000")
    code, out = run(PA, cfg, tmp_path, name="p")
    assert code == 3 and out["ask_now"]["field"] == "printed_resolution.adjustment"
    # the ruling records the exact mismatch it decided (the envelope says what to record)
    cfg["printed_resolution"] = {"adjustment": {"value": "INPUTS", "source": eng("inputs"),
                                                **{"decided": out["missing"][0]["record_ruling_as"]["decided"]}}}
    code, out = run(PA, cfg, tmp_path, name="p2")
    assert code == 0 and out["adjustment"] == "408000.00"
    cfg = pa_cfg()
    cfg.pop("printed")
    cfg["late_completion"] = {"after_time_for_completion": {"value": True, "source": eng("yes")},
                              "rule": F("LOWER_OF_EACH_INDEX")}
    for e in cfg["elements"]:
        e["index_at_time_for_completion"] = e["base_index"]
    code, out = run(PA, cfg, tmp_path, name="l")
    # lower of each index: every element at its base except cement (current 243.2 < 259.5):
    # Pn = 1 - 0.0850 + round5(0.0850 x 243.2 / 259.5) = 0.99466 -> 15,000,000 x -0.00534
    assert code == 0 and out["adjustment"] == "-80100.00"


# ------------------------------------------------------------------ supplier quotation
def sq_cfg() -> dict:
    resp = F({"main_carriage": "SELLER", "insurance": "SELLER", "export_clearance": "NOT_APPLICABLE",
              "import_clearance": "NOT_APPLICABLE", "unloading_at_destination": "SELLER",
              "risk_transfer_point": "at discharge"})  # one cited matrix, one question when missing
    return {
        "quotation": {"currency": F("USD"), "currency_decimals": F(2), "quote_date": F("2025-07-08")},
        "rfq": {"currency": F("USD")},
        "lines": [{"ref": "C1", "rfq_quantity": F("40.00"), "rfq_unit": F("Per Cubic Yard"),
                   "price_unit": F("Per Cubic Yard"), "unit_price": F("164.00"),
                   "rounding": F({"decimals": 2, "mode": "ROUND_HALF_UP"}), "expiry_date": F("2025-09-30")}],
        "charges": [{"name": "fuel", "amount": F("293.89")}],
        "taxes": [{"name": "tax", "rate_pct": F("10.712"), "base": {"value": "LINES", "source": eng("lines")},
                   "rounding": {"value": {"decimals": 2, "mode": "ROUND_HALF_UP"}, "source": eng("cent")},
                   "printed_amount": F("702.71")}],
        "terms": {"delivery_term": {"rule_set": F("DELIVERED_TO_SITE"), "term": F("Delivered"), "named_place": F("site"),
                                    "responsibilities": resp},
                  "payment_terms": F("net 30"), "price_basis": F("SUBJECT_TO_CHANGE_WITHOUT_NOTICE")},
        "printed": {"total": {"value": "7556.60", "includes": ["LINES"], "source": doc("total label excl. tax")}},
    }


def test_quote_printed_total_label_contradiction_is_asked(tmp_path: Path, recalc_status: str) -> None:
    code, out = run(SQ, sq_cfg(), tmp_path)
    assert code == 3 and out["ask_now"]["field"] == "printed_resolution.total"
    assert "LINES + CHARGES + TAXES" in out["ask_now"]["question_en"]
    cfg = sq_cfg()
    cfg["printed_resolution"] = {"total": {"value": "INPUTS", "source": eng("label wrong"),
                                           "decided": {"printed": "7556.60", "computed": "6560.00"}}}
    code, out = run(SQ, cfg, tmp_path, name="ok")
    assert code == 0 and out["quotation_total"] == "7556.60" and out["taxes"][0]["amount"] == "702.71"
    assert {f["flag"] for f in out["flags"]} >= {"PRICE_NOT_FIRM", "PRINTED_TOTAL_LABEL_CONTRADICTS_FIGURE"}
    assert out["formula_verification"]["status"] == recalc_status


def test_quote_tax_base_is_asked_not_reverse_engineered(tmp_path: Path) -> None:
    cfg = sq_cfg()
    del cfg["taxes"][0]["base"]
    cfg["printed_resolution"] = {"total": {"value": "INPUTS", "source": eng("x"),
                                           "decided": {"printed": "7556.60", "computed": "6560.00"}}}
    code, out = run(SQ, cfg, tmp_path)
    assert code == 3 and out["ask_now"]["field"] == "taxes[tax].base"


def test_quote_units_definitional_ambiguous_and_cross_dimension(tmp_path: Path) -> None:
    cfg = sq_cfg()
    cfg.pop("printed")
    cfg["taxes"][0].pop("printed_amount")  # the quantity changes below, so the printed tax no longer applies
    ln = cfg["lines"][0]
    ln["rfq_unit"] = F("m3")
    code, out = run(SQ, cfg, tmp_path, name="def")
    assert code == 0
    assert out["lines"][0]["conversion_basis"] == "DEFINITIONAL"
    assert out["lines"][0]["factor"].startswith("1.30795061931439")  # 1 m3 / 0.764554857984 m3 per yd3
    ln["rfq_unit"], ln["price_unit"] = F("tonne"), F("Per Ton")
    code, out = run(SQ, cfg, tmp_path, name="amb")
    assert code == 3 and out["ask_now"]["field"] == "lines[C1].price_unit_meaning"
    ln["price_unit"] = F("kg")
    ln["rfq_unit"] = F("m3")
    code, out = run(SQ, cfg, tmp_path, name="dim")
    assert code == 3 and out["ask_now"]["field"] == "lines[C1].conversion.factor"
    ln["price_unit"] = F("Per Cubic Yard")
    ln["conversion"] = {"basis": F("DEFINITIONAL"), "factor": F("1.31")}
    code, out = run(SQ, cfg, tmp_path, name="cf")
    assert code == 3 and len({o["value"] for o in out["ask_now"]["options"]}) == 2


# ------------------------------------------------------------------ drawdown verification
def dv_cfg() -> dict:
    def cert(cid, seq, g, r, p, n):
        return {"id": cid, "sequence": F(seq), "gross_to_date": F(g), "retention_to_date": F(r),
                "previous_certified": F(p), "net_due": F(n), "deductions_complete": F(True)}
    return {
        "currency": F("USD"), "currency_decimals": F(2),
        "facility": {"commitment": F("3200000.00"), "drawn_to_date": F("1361431.62"),
                     "certificates_funded_previously": F('["C3"]')},
        "request": {"number": F("DR-5"), "lines": [{"id": "1", "category": F("HARD_COST"), "amount": F("477351.44"),
                                                    "supported_by": ["C5", "C6"]}]},
        "certificates": [cert("C3", 3, "1071556.36", "53577.84", "686783.13", "331195.39"),
                         cert("C5", 5, "1662171.25", "76943.27", "1361431.62", "223796.36"),
                         cert("C6", 6, "1915726.33", "76943.27", "1585227.98", "253555.08")],
        "in_balance": {"applies": F(True), "definition": F("undrawn + equity >= ctc"), "cost_to_complete": F("1238947.66"),
                       "undrawn_equity": F("0"), "other_committed_sources": F("0")},
    }


def test_drawdown_supported_and_flags(tmp_path: Path, recalc_status: str) -> None:
    code, out = run(DV, dv_cfg(), tmp_path)
    assert code == 0 and out["supported_total"] == "477351.44" and out["in_balance"]["surplus"] == "122269.28"
    assert out["formula_verification"]["status"] == recalc_status
    cfg = dv_cfg()
    cfg["request"]["lines"][0]["supported_by"] = ["C3", "C5", "C6"]
    cfg["request"]["lines"][0]["amount"] = F("808546.83")
    code, out = run(DV, cfg, tmp_path, name="af")
    assert code == 0 and {"CERTIFICATE_ALREADY_FUNDED", "NOT_IN_BALANCE"} <= {f["flag"] for f in out["flags"]}
    cfg = dv_cfg()
    cfg["request"]["lines"][0]["amount"] = F("554294.71")  # retention not deducted
    code, out = run(DV, cfg, tmp_path, name="gross")
    assert code == 0 and "LINE_EXCEEDS_SUPPORT" in {f["flag"] for f in out["flags"]}


def test_drawdown_certificate_typo_and_missing_deductions_are_asked(tmp_path: Path) -> None:
    cfg = dv_cfg()
    cfg["certificates"][2]["net_due"] = F("253555.80")
    code, out = run(DV, cfg, tmp_path)
    assert code == 3 and out["ask_now"]["field"] == "printed_resolution.certificate.C6.net_due"
    cfg = dv_cfg()
    del cfg["certificates"][2]["deductions_complete"]
    code, out = run(DV, cfg, tmp_path, name="d")
    assert code == 3 and out["ask_now"]["field"] == "certificates[C6].deductions_complete"


# ------------------------------------------------------------------ cost to complete
def ctc_cfg() -> dict:
    rows = [("A", "1191368392", "1162562644", "69672639"), ("B", "32246321", "30648969", "1597352"),
            ("C", "16800000", "11929247", "4870753"), ("D", "331002618", "313093966", "16550230")]
    return {"currency": F("USD"), "currency_decimals": F(0),
            "lines": [{"code": c, "budget": F(b), "incurred": F(i), "cost_to_complete": F(t)} for c, b, i, t in rows],
            "printed_totals": {"incurred": F("1525846545"), "forecast_final": F("1610925800")},
            "contingency": {"remaining": {"statements": [F("-34852324", "table 1"), F("-17239743", "table 3")]},
                            "definition": F("approved less changes")},
            "risk_register": [{"id": "R1", "basis": F("possible"), "exposure": F("41570000")},
                              {"id": "R2", "basis": F("possible"), "exposure": F("11830000")}],
            "adequacy": {"exposure_basis": F("possible"), "minimum_contingency": F("25000000")},
            "funding": {"committed_funding": F("1578300"), "multiplier": F("1000")}}


def test_ctc_conflict_first_then_subtotal_then_flags(tmp_path: Path, recalc_status: str) -> None:
    code, out = run(CTC, ctc_cfg(), tmp_path)
    assert code == 3 and out["ask_now"]["field"] == "contingency.remaining" and len(out["ask_now"]["options"]) == 2
    cfg = ctc_cfg()
    cfg["contingency"]["remaining"] = {"value": "-34852324", "source": eng("table 1")}
    code, out = run(CTC, cfg, tmp_path, name="s")
    assert code == 3 and out["ask_now"]["field"] == "printed_resolution.total.incurred"
    cfg["printed_resolution"] = {"total.incurred": {"value": "INPUTS", "source": eng("lines govern"),
                                                    "decided": {"printed": "1525846545", "computed": "1518234826"}}}
    code, out = run(CTC, cfg, tmp_path, name="ok")
    assert code == 0 and out["funding_gap"] == "-32625800" and out["headroom"] == "-88252324"
    assert {"CONTINGENCY_BELOW_REQUIRED_MINIMUM", "FUNDING_GAP", "CONTINGENCY_BELOW_RISK_EXPOSURE"} <= {
        f["flag"] for f in out["flags"]}
    assert out["formula_verification"]["status"] == recalc_status


# ------------------------------------------------------------------ programme files (synthetic XER)
def _xer(path: Path, data_date: str, tasks: list[tuple]) -> Path:
    lines = ["ERMHDR\t8.0", "%T\tPROJECT", "%F\tproj_id\tproj_short_name\tclndr_id\tlast_recalc_date",
             f"%R\t1\tFIX\t9\t{data_date}", "%T\tCALENDAR", "%F\tclndr_id\tclndr_name\tday_hr_cnt", "%R\t9\tStd\t8",
             "%T\tTASK", "%F\ttask_id\tproj_id\tclndr_id\ttask_code\ttask_name\ttask_type\tstatus_code\ttarget_drtn_hr_cnt"
             "\tremain_drtn_hr_cnt\ttotal_float_hr_cnt\tact_start_date\tact_end_date\trestart_date\treend_date"]
    for t in tasks:
        lines.append("%R\t" + "\t".join(str(x) for x in t))
    lines += ["%T\tTASKPRED", "%F\ttask_pred_id\ttask_id\tpred_task_id\tproj_id\tpred_proj_id\tpred_type\tlag_hr_cnt",
              "%R\t1\t2\t1\t1\t1\tPR_FS\t0", "%E"]
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return path


def test_slippage_files_and_delivery_dates(tmp_path: Path, recalc_status: str) -> None:
    prev = _xer(tmp_path / "u0.xer", "2026-01-01 00:00", [
        (1, 1, 9, "A100", "Piling", "TT_Task", "TK_Active", 80, 40, 16, "2026-01-01 08:00", "", "", "2026-01-12 17:00"),
        (2, 1, 9, "M900", "Completion", "TT_FinMile", "TK_NotStart", 0, 0, 8, "", "", "2026-03-02 17:00", "2026-03-02 17:00")])
    cur = _xer(tmp_path / "u1.xer", "2026-02-01 00:00", [
        (1, 1, 9, "A100", "Piling works", "TT_Task", "TK_Complete", 80, 0, 0, "2026-01-02 08:00", "2026-01-20 17:00", "", ""),
        (2, 1, 9, "M900", "Completion", "TT_FinMile", "TK_NotStart", 0, 0, -40, "", "", "2026-03-16 17:00", "2026-03-16 17:00")])
    cfg = {"key_dates": [{"name": "Completion", "activity_code": F("M900"), "field": F("FINISH"), "contract_date": F("2026-03-01")},
                         {"name": "Piling start", "activity_code": F("A100"), "field": F("START")}]}
    code, out = run(PS, cfg, tmp_path, ["--previous", str(prev), "--current", str(cur)])
    assert code == 0, out
    kd = {k["name"]: k for k in out["key_dates"]}
    assert kd["Completion"]["slip_calendar_days"] == 14 and kd["Completion"]["current_vs_contract_days"] == 15
    assert kd["Completion"]["float_current_working_days"] == "-5"
    flags = {f["flag"] for f in out["flags"]}
    assert {"ACTUAL_DATE_REWRITTEN", "KEY_ACTIVITY_RENAMED", "NEGATIVE_FLOAT", "FLOAT_ERODED"} <= flags
    assert out["formula_verification"]["status"] == recalc_status
    code, out = run(PS, {}, tmp_path, ["--previous", str(prev), "--current", str(cur)], name="nokd")
    assert code == 3 and out["ask_now"]["field"] == "key_dates" and out["ask_now"]["options"][0]["value"] == "M900"
    mat = {"materials": [{"item": "Completion certificate steel", "need": F("FINISH"), "site_buffer_days": F(7),
                          "transit_days": F(3), "lead_time": {"value": F("4"), "unit": F("WEEKS")},
                          "approval_days": F(14)}]}
    code, out = run(DS, mat, tmp_path, ["--schedule", str(cur)], name="ds0")
    assert code == 3 and out["ask_now"]["options"][0]["value"] == "M900"
    mat["materials"][0]["activity_code"] = F("M900")
    code, out = run(DS, mat, tmp_path, ["--schedule", str(cur)], name="ds")
    assert code == 0 and out["deliveries"][0]["latest_order_date"] == "2026-01-23"  # 16 Mar - 7 - 3 - 28 - 14
    assert "ORDER_DATE_ALREADY_PASSED" in {f["flag"] for f in out["flags"]}


def test_slippage_reported_dates_conflict_asked_first(tmp_path: Path) -> None:
    cfg = {"key_dates": [{"name": "RSD"}],
           "updates": [{"label": "May", "data_date": F("2020-05-31"), "dates": {"RSD": F("2021-12-28")}},
                       {"label": "June", "data_date": F("2020-06-30"),
                        "dates": {"RSD": {"statements": [F("2021-12-29", "table"), F("2021-12-30", "text")]}}}]}
    code, out = run(PS, cfg, tmp_path)
    assert code == 3 and out["ask_now"]["field"] == "updates[June].dates.RSD"
    cfg["updates"][1]["dates"]["RSD"] = F("2021-12-29")
    code, out = run(PS, cfg, tmp_path, name="ok")
    assert code == 0 and out["key_dates"][0]["slip_calendar_days"] == 1


@pytest.mark.parametrize("rel", [PA, SQ, DV, CTC, PS])
def test_no_contract_is_exit_4(rel: str) -> None:
    proc = subprocess.run([sys.executable, str(REPO_ROOT / rel)], capture_output=True, text=True, encoding="utf-8")
    assert proc.returncode == 4


def test_new_role_packs_registered() -> None:
    market = json.loads((REPO_ROOT / ".claude-plugin" / "marketplace.json").read_text(encoding="utf-8"))
    sources = {p["source"] for p in market["plugins"]}
    assert {"./supplier", "./lender"} <= sources
    for role in ("supplier", "lender"):
        for m in (f"{role}/plugin.json", f"{role}/.claude-plugin/plugin.json", f"{role}/gemini-extension.json"):
            assert (REPO_ROOT / m).exists(), m
