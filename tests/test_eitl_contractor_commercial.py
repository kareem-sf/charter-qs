"""EITL behaviour of the contractor commercial engines (commercial-closer, bid-leveler, dry-cost-builder).

Every Fact the result depends on is removed one at a time: the engine must stop with exit 3 and its single
`ask_now` question must name exactly that Fact. Nothing may be computed from a default.
"""

from __future__ import annotations

import copy
import json
import subprocess
import sys
from decimal import ROUND_HALF_UP, Decimal
from fractions import Fraction
from pathlib import Path

import openpyxl
import pytest

REPO = Path(__file__).resolve().parents[1]
CLOSER = REPO / "contractor/skills/commercial-closer/scripts/close_tender_and_writeback.py"


def doc(value, locator="Appendix to Tender", file="Tender.pdf"):
    return {"value": value, "source": {"type": "document", "file": file, "locator": locator}}


def eng(value, question="Engineer confirmation"):
    return {"value": value, "source": {"type": "engineer", "question": question, "answer": str(value),
                                       "confirmed_at": "2026-12-06T10:00:00Z"}}


def _items() -> list[dict]:
    return [
        {"master_boq_id": "M1", "item_code": "01", "description": "Concrete", "discipline": "Civil", "unit": "m3",
         "quantity": "10", "dry_unit_rate": "250.00", "row_kind": "MEASURED_ITEM"},
        {"master_boq_id": "M2", "item_code": "02", "description": "Rebar", "discipline": "Civil", "unit": "t",
         "quantity": "7", "dry_unit_rate": "3100.00", "row_kind": "MEASURED_ITEM"},
        {"master_boq_id": "M3", "item_code": "03", "description": "Ductwork", "discipline": "MEP", "unit": "m2",
         "quantity": "13.131", "dry_unit_rate": "87.17", "row_kind": "MEASURED_ITEM"},
        {"master_boq_id": "R1", "item_code": "04", "description": "Extra excavation", "discipline": "Civil",
         "unit": "m3", "dry_unit_rate": "18.40", "row_kind": "RATE_ONLY"},
        {"master_boq_id": "PS1", "item_code": "05", "description": "PS for testing", "row_kind": "PROVISIONAL_SUM",
         "dry_amount": "5000"},
    ]


def closer_cfg() -> dict:
    return {
        "dry_cost_items": doc(_items(), "Dry_Cost sheet", "Master_Dry_Cost_Workbook.xlsx"),
        "duration_months": doc(4, "Clause 8.2 Time for Completion"),
        "preliminaries": eng([{"code": "P-01", "description": "Site engineer", "unit": "month", "quantity": "4",
                               "unit_rate": "6000"}], "Preliminaries build-up?"),
        "risk_contingency_pct": eng("2.5"),
        "risk_base": eng("dry_plus_preliminaries"),
        "ohp_markup_pct": eng("8"),
        "ohp_base": eng("cost_incl_financing"),
        "markup_spread_method": eng("discipline_weights"),
        "discipline_markup_weights": eng({"Civil": "1", "MEP": "1.2"}),
        "cashflow_terms": {
            "progress_profile_pct": doc(["15", "35", "35", "15"], "Programme rev B, cash-flow forecast"),
            "cost_payment_lag_months": eng(1),
            "risk_contingency_in_cost_outflow": eng(True),
            "preliminaries_outflow_profile": eng("uniform_over_duration"),
            "provisional_sums_in_cashflow": eng("included_on_progress_profile"),
            "advance_payment_pct": doc("10", "Clause 14.2"),
            "advance_payment_base": doc("tender_sum_incl_ps", "Clause 14.2"),
            "advance_payment_month": doc(0, "Clause 14.2"),
            "advance_recovery_pct_of_certificate": doc("25", "Clause 14.2"),
            "advance_recovery_starts_after_certified_pct": doc("10", "Clause 14.2"),
            "retention_pct": doc("5", "Clause 14.3(c)"),
            "retention_limit_pct_of_tender_sum": doc("no_limit", "Clause 14.3(c)"),
            "retention_release_schedule": doc([{"months_after_completion": 0, "pct_of_retention": "50"},
                                               {"months_after_completion": 3, "pct_of_retention": "50"}], "Clause 14.9"),
            "payment_lag_months": doc(1, "Clause 14.7"),
            "annual_cost_of_capital_pct": eng("12"),
            "interest_method": eng("nominal_annual_div_12_simple"),
        },
        "rate_rounding_decimals": doc(2, "Form of Tender note 3"),
        "rate_rounding_mode": doc("ROUND_HALF_UP", "Form of Tender note 3"),
        "amount_rounding_mode": doc("ROUND_HALF_UP", "Bill column F =ROUND(D*E,2)"),
        "amount_rounding_decimals": doc(2, "Bill column F =ROUND(D*E,2)"),
        "rounding_drift_policy": eng("report_variance"),
    }


CLOSER_FACTS = [
    "dry_cost_items", "duration_months", "preliminaries", "risk_contingency_pct", "risk_base", "ohp_markup_pct",
    "ohp_base", "markup_spread_method", "discipline_markup_weights", "cashflow_terms.progress_profile_pct",
    "cashflow_terms.cost_payment_lag_months", "cashflow_terms.risk_contingency_in_cost_outflow",
    "cashflow_terms.preliminaries_outflow_profile", "cashflow_terms.provisional_sums_in_cashflow",
    "cashflow_terms.advance_payment_pct", "cashflow_terms.advance_payment_base",
    "cashflow_terms.advance_payment_month", "cashflow_terms.advance_recovery_pct_of_certificate",
    "cashflow_terms.advance_recovery_starts_after_certified_pct", "cashflow_terms.retention_pct",
    "cashflow_terms.retention_limit_pct_of_tender_sum", "cashflow_terms.retention_release_schedule",
    "cashflow_terms.payment_lag_months", "cashflow_terms.annual_cost_of_capital_pct",
    "cashflow_terms.interest_method", "rate_rounding_decimals", "rate_rounding_mode", "amount_rounding_mode",
    "amount_rounding_decimals", "rounding_drift_policy",
]


def _drop(cfg: dict, path: str) -> dict:
    out = copy.deepcopy(cfg)
    cur = out
    parts = path.split(".")
    for p in parts[:-1]:
        cur = cur[p]
    del cur[parts[-1]]
    return out


def _run(script: Path, cfg: dict, tmp: Path, *extra: str) -> subprocess.CompletedProcess:
    p = tmp / "cfg.json"
    p.write_text(json.dumps(cfg), encoding="utf-8")
    return subprocess.run([sys.executable, str(script), "--config-json", str(p), *extra],
                          capture_output=True, text=True, encoding="utf-8")


def test_closer_full_fact_set_runs_and_ledger_covers_every_fact(tmp_path: Path, recalc_status: str) -> None:
    proc = _run(CLOSER, closer_cfg(), tmp_path, "--out-settlement", str(tmp_path / "s.xlsx"))
    assert proc.returncode == 0, proc.stdout + proc.stderr
    res = json.loads(proc.stdout)
    assert {e["field"] for e in res["fact_ledger"]} == set(CLOSER_FACTS)
    assert res["settlement_formula_verification"]["status"] == recalc_status
    wb = openpyxl.load_workbook(tmp_path / "s.xlsx")
    prov = wb["Provenance"]
    assert prov["A1"].value == "Fact" and prov.max_row == len(CLOSER_FACTS) + 1
    assert prov["A1"].fill.fgColor.rgb.endswith("0E1B2C")


@pytest.mark.parametrize("fact", CLOSER_FACTS)
def test_closer_each_missing_fact_stops_with_one_question_naming_it(tmp_path: Path, fact: str) -> None:
    proc = _run(CLOSER, _drop(closer_cfg(), fact), tmp_path, "--out-settlement", str(tmp_path / "s.xlsx"))
    assert proc.returncode == 3, proc.stdout + proc.stderr
    env = json.loads(proc.stdout)
    assert env["status"] == "NEEDS_ENGINEER"
    assert env["ask_now"]["field"] == fact
    assert env["missing_count"] == 1
    assert env["ask_now"]["question_en"] and env["ask_now"]["question_ar"]
    assert not (tmp_path / "s.xlsx").exists()


def test_closer_bare_value_and_unsourced_fact_are_refused(tmp_path: Path) -> None:
    cfg = closer_cfg()
    cfg["ohp_markup_pct"] = "8"  # bare value: no provenance
    proc = _run(CLOSER, cfg, tmp_path, "--out-settlement", str(tmp_path / "s.xlsx"))
    env = json.loads(proc.stdout)
    assert proc.returncode == 3 and env["ask_now"]["field"] == "ohp_markup_pct"
    assert "without provenance" in env["missing"][0]["reason"]
    cfg["ohp_markup_pct"] = {"value": "8", "source": {"type": "industry_norm"}}
    env = json.loads(_run(CLOSER, cfg, tmp_path, "--out-settlement", str(tmp_path / "s.xlsx")).stdout)
    assert "not allowed" in env["missing"][0]["reason"]


def test_closer_progress_profile_must_add_up_to_100_and_match_duration(tmp_path: Path) -> None:
    cfg = closer_cfg()
    cfg["cashflow_terms"]["progress_profile_pct"] = doc(["20", "30", "30", "15"])
    env = json.loads(_run(CLOSER, cfg, tmp_path, "--out-settlement", str(tmp_path / "s.xlsx")).stdout)
    assert env["ask_now"]["field"] == "cashflow_terms.progress_profile_pct"


def test_closer_blank_line_values_are_asked_not_zeroed(tmp_path: Path) -> None:
    cfg = closer_cfg()
    items = _items()
    del items[4]["dry_amount"]
    items[2]["discipline"] = ""
    cfg["dry_cost_items"] = doc(items, "Dry_Cost sheet", "Master_Dry_Cost_Workbook.xlsx")
    env = json.loads(_run(CLOSER, cfg, tmp_path, "--out-settlement", str(tmp_path / "s.xlsx")).stdout)
    fields = [m["field"] for m in env["missing"]]
    assert "dry_cost_items[PS1].dry_amount" in fields and "dry_cost_items[M3].discipline" in fields
    # a discipline without a weight is asked, never weighted 1.0
    cfg = closer_cfg()
    cfg["discipline_markup_weights"] = eng({"Civil": "1"})
    env = json.loads(_run(CLOSER, cfg, tmp_path, "--out-settlement", str(tmp_path / "s.xlsx")).stdout)
    assert env["ask_now"]["field"] == "discipline_markup_weights" and "MEP" in env["missing"][0]["reason"]


def test_closer_percentage_line_needs_the_documented_rule(tmp_path: Path) -> None:
    cfg = closer_cfg()
    items = _items()
    items.append({"master_boq_id": "PC1", "description": "Attendance on nominated sub-contractor", "unit": "%",
                  "quantity": "40000", "dry_unit_rate": "5", "row_kind": "MEASURED_ITEM", "discipline": "Civil",
                  "anomalies": ["PERCENTAGE_OF_BASE_ITEM"]})
    cfg["dry_cost_items"] = doc(items, "Dry_Cost sheet", "Master_Dry_Cost_Workbook.xlsx")
    env = json.loads(_run(CLOSER, cfg, tmp_path, "--out-settlement", str(tmp_path / "s.xlsx")).stdout)
    assert env["ask_now"]["field"] == "percentage_extension_rule"
    cfg["percentage_extension_rule"] = doc("qty_x_rate_div_100", "Bill 1 page 4 item 9 '40,000 @ 5% = 2,000'")
    res = json.loads(_run(CLOSER, cfg, tmp_path, "--out-settlement", str(tmp_path / "s.xlsx")).stdout)
    assert Decimal(res["measured_dry_cost"]) == Decimal("2500") + Decimal("21700") + Decimal("13.131") * Decimal("87.17") + Decimal("2000")


def _oracle_closer(cfg: dict) -> tuple[Decimal, Decimal]:
    """Independent re-implementation with Fractions (not the engine's code) of the stated cash-flow model."""
    ct = cfg["cashflow_terms"]
    v = lambda x: Fraction(str(x["value"]))  # noqa: E731

    def r2(x: Fraction) -> Fraction:
        return Fraction((Decimal(x.numerator) / Decimal(x.denominator)).quantize(Decimal("0.01"), ROUND_HALF_UP))

    items = cfg["dry_cost_items"]["value"]
    dry = sum(Fraction(i["quantity"]) * Fraction(i["dry_unit_rate"]) for i in items if i["row_kind"] == "MEASURED_ITEM")
    ps = sum(Fraction(i["dry_amount"]) for i in items if i["row_kind"] == "PROVISIONAL_SUM")
    pre = sum(Fraction(p["quantity"]) * Fraction(p["unit_rate"]) for p in cfg["preliminaries"]["value"])
    c0 = dry + pre
    risk = r2(c0 * v(cfg["risk_contingency_pct"]) / 100)
    prof = [Fraction(x) for x in ct["progress_profile_pct"]["value"]]
    dur, lag, clag = len(prof), int(ct["payment_lag_months"]["value"]), int(ct["cost_payment_lag_months"]["value"])

    def financing(T: Fraction) -> Fraction:
        flows: dict[int, Fraction] = {}
        add = lambda m, x: flows.__setitem__(m, flows.get(m, 0) + x)  # noqa: E731
        for m in range(1, dur + 1):
            add(m + clag, -((dry + ps + risk) * prof[m - 1] / 100 + pre / dur))
        base = T + ps
        adv = r2(base * v(ct["advance_payment_pct"]) / 100)
        add(0, adv)
        cum = rec_tot = held = Fraction(0)
        for m in range(1, dur + 1):
            g = base - cum if m == dur else r2(base * prof[m - 1] / 100)
            cum += g
            rec = min(r2(g * Fraction(25, 100)), adv - rec_tot) if cum > base * Fraction(10, 100) else Fraction(0)
            if m == dur:
                rec = adv - rec_tot
            rec_tot += rec
            ret = r2(g * Fraction(5, 100))
            held += ret
            add(m + lag, g - rec - ret)
        half = r2(held / 2)
        add(dur + lag, half)
        add(dur + 3 + lag, held - half)
        bal = fin = Fraction(0)
        for m in range(0, max(flows) + 1):
            bal += flows.get(m, 0)
            if bal < 0:
                fin += r2(-bal * Fraction(12, 100) / 12)
        return fin

    T = Fraction(0)
    for _ in range(100):
        fin = financing(T)
        ohp = r2((c0 + risk + fin) * Fraction(8, 100))
        nxt = r2(c0 + risk + fin + ohp)
        if nxt == T:
            break
        T = nxt
    return Decimal(T.numerator) / Decimal(T.denominator), Decimal(fin.numerator) / Decimal(fin.denominator)


def test_closer_matches_independent_cashflow_oracle(tmp_path: Path) -> None:
    cfg = closer_cfg()
    res = json.loads(_run(CLOSER, cfg, tmp_path, "--out-settlement", str(tmp_path / "s.xlsx")).stdout)
    target, fin = _oracle_closer(cfg)
    assert Decimal(res["target_measured_selling_sum"]) == target
    assert Decimal(res["net_financing_cost"]) == fin
    assert Decimal(res["final_tender_sum_excl_vat"]) == Decimal(res["rounded_measured_selling_sum"]) + Decimal("5000")


# ---------------------------------------------------------------------------------------------------------------
# bid-leveler
# ---------------------------------------------------------------------------------------------------------------
LEVELER = REPO / "contractor/skills/bid-leveler/scripts/audit_and_level_bids.py"


def _run_in(script: Path, cfg: dict, tmp: Path, *extra: str) -> subprocess.CompletedProcess:
    p = tmp / "in.json"
    p.write_text(json.dumps(cfg), encoding="utf-8")
    return subprocess.run([sys.executable, str(script), "--input-json", str(p), *extra],
                          capture_output=True, text=True, encoding="utf-8")


def leveler_cfg() -> dict:
    def bidder(name: str, ccy: str, quoted: list, **extra) -> dict:
        b = {"name": name, "currency": doc(ccy, "cover page", f"{name}.pdf"),
             "prices_include_vat": doc(False, "price basis", f"{name}.pdf"),
             "confirmed_exclusions_loading": eng("0"), "confirmed_financing_loading": eng("0"),
             "quote_units_match_boq": doc(True, "unit column", f"{name}.pdf"), "quoted_items": quoted}
        b.update(extra)
        return b

    return {
        "package_code": "WP-23",
        "base_currency": doc("SAR", "Form of Tender, tender currency"),
        "plug_rate_strategy": eng("MAX_PEER"),
        "boq_items": [{"master_boq_id": "X1", "description": "FCU", "unit": "Nr", "quantity": "8"},
                      {"master_boq_id": "X2", "description": "Duct", "unit": "kg", "quantity": "1500"}],
        "bidders": [
            bidder("Local", "SAR", [{"master_boq_id": "X1", "raw_rate": "4100"}]),
            bidder("Euro", "EUR", [{"master_boq_id": "X1", "raw_rate": "1000"}, {"master_boq_id": "X2", "raw_rate": "8"}],
                   fx_to_base=doc("4.05", "Treasury hedge sheet 2026-12-01", "FX.xlsx"),
                   prices_include_vat=doc(True, "price basis", "Euro.pdf"), vat_rate_pct=doc("20", "price basis", "Euro.pdf")),
            # A second priced peer on X2, so the confirmed peer plug rule (MAX_PEER) applies to Local's gap.
            bidder("Gulf", "SAR", [{"master_boq_id": "X1", "raw_rate": "4300"}, {"master_boq_id": "X2", "raw_rate": "20"}]),
        ],
    }


LEVELER_FACTS = [
    ("base_currency", "base_currency"), ("plug_rate_strategy", "plug_rate_strategy"),
    ("bidders.0.currency", "bidders[Local].currency"), ("bidders.1.fx_to_base", "bidders[Euro].fx_to_base"),
    ("bidders.1.prices_include_vat", "bidders[Euro].prices_include_vat"), ("bidders.1.vat_rate_pct", "bidders[Euro].vat_rate_pct"),
    ("bidders.0.confirmed_exclusions_loading", "bidders[Local].confirmed_exclusions_loading"),
    ("bidders.0.confirmed_financing_loading", "bidders[Local].confirmed_financing_loading"),
    ("bidders.1.quote_units_match_boq", "bidders[Euro].quote_units_match_boq"),
]


def _drop_any(cfg: dict, path: str) -> dict:
    out = copy.deepcopy(cfg)
    cur = out
    parts = path.split(".")
    for p in parts[:-1]:
        cur = cur[int(p)] if isinstance(cur, list) else cur[p]
    del cur[parts[-1]]
    return out


def test_leveler_full_facts_normalise_exactly(tmp_path: Path) -> None:
    proc = _run_in(LEVELER, leveler_cfg(), tmp_path, "--out", str(tmp_path / "l.xlsx"))
    assert proc.returncode == 0, proc.stdout + proc.stderr
    res = json.loads(proc.stdout)
    # Euro X1: 1000 / 1.20 * 4.05 = 3375 exactly; Local X2 unpriced -> MAX_PEER = Euro X2 = 8 / 1.2 * 4.05 = 27
    euro = next(r for r in res["leveled_ranking"] if r["bidder"] == "Euro")
    assert Decimal(euro["base_with_plugs"]) == Decimal("8") * Decimal("3375") + Decimal("1500") * Decimal("27")
    assert len(res["plugged_items_log"]) == 1
    assert res["plugged_items_log"][0]["bidder"] == "Local" and Decimal(res["plugged_items_log"][0]["plugged_rate"]) == 27
    assert res["rate_outliers_flagged"].startswith("NOT_EVALUATED")
    assert {e["field"] for e in res["fact_ledger"]} >= {f for _, f in LEVELER_FACTS}


@pytest.mark.parametrize("path,field", LEVELER_FACTS)
def test_leveler_each_missing_fact_stops_with_one_question_naming_it(tmp_path: Path, path: str, field: str) -> None:
    proc = _run_in(LEVELER, _drop_any(leveler_cfg(), path), tmp_path, "--out", str(tmp_path / "l.xlsx"))
    assert proc.returncode == 3, proc.stdout + proc.stderr
    env = json.loads(proc.stdout)
    assert env["ask_now"]["field"] == field and env["missing_count"] == 1


def test_leveler_non_numeric_rate_unit_change_and_outlier_threshold(tmp_path: Path) -> None:
    cfg = leveler_cfg()
    cfg["bidders"][0]["quoted_items"].append({"master_boq_id": "X2", "raw_rate": "Incl.", "quoted_unit": "kg"})
    env = json.loads(_run_in(LEVELER, cfg, tmp_path, "--out", str(tmp_path / "l.xlsx")).stdout)
    assert env["ask_now"]["field"] == "bidders[Local].quoted_items[X2].line_status"
    cfg["bidders"][0]["quoted_items"][-1]["line_status"] = doc("included_elsewhere", "note 4", "Local.pdf")
    cfg["bidders"][0]["quoted_items"][0]["quoted_unit"] = "set"  # priced per set of 2, not per Nr
    env = json.loads(_run_in(LEVELER, cfg, tmp_path, "--out", str(tmp_path / "l.xlsx")).stdout)
    assert env["ask_now"]["field"] == "bidders[Local].quoted_items[X1].unit_conversion_divisor"
    cfg["bidders"][0]["quoted_items"][0]["unit_conversion_divisor"] = eng("2", "How many Nr in one set?")
    cfg["outlier_flag_threshold_pct"] = eng("25", "Flag rates more than what % from the median?")
    res = json.loads(_run_in(LEVELER, cfg, tmp_path, "--out", str(tmp_path / "l.xlsx")).stdout)
    assert res["plugged_items_log"] == [] and res["unit_differences_flagged"][0]["quoted_unit"] == "set"
    assert isinstance(res["rate_outliers_flagged"], list)


def test_leveler_exact_quantity_and_arithmetic_flags(tmp_path: Path) -> None:
    cfg = leveler_cfg()
    cfg["bidders"][0]["quoted_items"][0].update({"quoted_qty": "8.0001", "printed_amount": "32800.00"})
    res = json.loads(_run_in(LEVELER, cfg, tmp_path, "--out", str(tmp_path / "l.xlsx")).stdout)
    assert res["quantity_tampering_caught"][0]["tampered_quoted_qty"] == "8.0001"  # no 0.0001 tolerance
    assert Decimal(res["bidder_arithmetic_errors_caught"][0]["delta"]) == Decimal("-0.41")


# ---------------------------------------------------------------------------------------------------------------
# dry-cost-builder
# ---------------------------------------------------------------------------------------------------------------
DRY = REPO / "contractor/skills/dry-cost-builder/scripts/build_dry_cost_workbook.py"
DRY_KEYS = ["material_net", "wastage_pct", "gang_daily_cost", "gang_daily_output", "plant_unit_rate", "specific_other_rate"]


def dry_cfg() -> dict:
    fp = {"master_boq_id": "M1", "description": "Blockwork", "unit": "m2", "quantity": "120", "cost_route": "FIRST_PRINCIPLES",
          "material_net": doc("55", "Supplier quote Q-12 line 3", "Q-12.pdf"), "wastage_pct": eng("5"),
          "gang_daily_cost": eng("900"), "gang_daily_output": eng("30"), "plant_unit_rate": eng("4"),
          "specific_other_rate": eng("0")}
    sub = {"master_boq_id": "M2", "description": "Ductwork", "unit": "kg", "quantity": "1500", "cost_route": "SUBCONTRACT",
           "unit_rate": doc("27", "Commercial_Leveling, Euro net rate", "Bid_Comparison.xlsx")}
    return {"boq_cost_items": [fp, sub]}


def test_dry_cost_exact_rate_and_full_ranking(tmp_path: Path) -> None:
    proc = _run_in(DRY, dry_cfg(), tmp_path, "--out", str(tmp_path / "d.xlsx"))
    assert proc.returncode == 0, proc.stdout + proc.stderr
    res = json.loads(proc.stdout)
    # 55 * 1.05 + 900 / 30 + 4 + 0 = 91.75 per m2, exact
    assert Decimal(res["grand_total_dry_cost"]) == Decimal("120") * Decimal("91.75") + Decimal("1500") * Decimal("27")
    assert res["pareto_cutoff_pct"] is None and res["pareto_drivers_count"] == 2
    assert "Provenance" in openpyxl.load_workbook(tmp_path / "d.xlsx").sheetnames


@pytest.mark.parametrize("key", DRY_KEYS + ["quantity", "unit", "cost_route"])
def test_dry_cost_each_missing_input_stops_with_one_question_naming_it(tmp_path: Path, key: str) -> None:
    cfg = dry_cfg()
    del cfg["boq_cost_items"][0][key]
    proc = _run_in(DRY, cfg, tmp_path, "--out", str(tmp_path / "d.xlsx"))
    assert proc.returncode == 3, proc.stdout + proc.stderr
    env = json.loads(proc.stdout)
    assert env["ask_now"]["field"] == f"boq_cost_items[M1].{key}" and env["missing_count"] == 1


def test_dry_cost_bare_component_needs_a_rate_card_source(tmp_path: Path) -> None:
    cfg = dry_cfg()
    cfg["boq_cost_items"][0]["wastage_pct"] = "5"
    env = json.loads(_run_in(DRY, cfg, tmp_path, "--out", str(tmp_path / "d.xlsx")).stdout)
    assert env["ask_now"]["field"] == "boq_cost_items[M1].wastage_pct"
    cfg["boq_cost_items"][0]["rate_card_source"] = eng("rate card RC-01")["source"]
    assert _run_in(DRY, cfg, tmp_path, "--out", str(tmp_path / "d.xlsx")).returncode == 0



# ---------------------------------------------------------------------------------------------------------------
# boq-packager
# ---------------------------------------------------------------------------------------------------------------
RFQ_GEN = REPO / "contractor/skills/boq-packager/scripts/generate_rfq_packages.py"


def _pkg_inputs(tmp: Path) -> tuple[Path, Path]:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bill"
    ws.append(["No", "Description", "Unit", "Qty", "Rate", "Amount"])
    ws.append([1, "Kerb stone", "m", 48, None, None])
    ws.append([2, "Extra over for rock excavation", "m3", "Rate Only", None, None])
    boq = tmp / "client.xlsx"
    wb.save(boq)
    sheet = {"sheet_name": "Bill", "sheet_role": "BOQ_BILL", "default_discipline": "Civil", "data_start_row": 2,
             "columns": {"code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6},
             "row_semantics": {"min_unquantified_preamble_len": 100000, "rate_only_tokens": ["Rate Only"]}}
    schema = tmp / "schema.json"
    schema.write_text(json.dumps({"sheets": [sheet]}), encoding="utf-8")
    return boq, schema


def _pkg_run(tmp: Path, plan: dict) -> subprocess.CompletedProcess:
    boq, schema = _pkg_inputs(tmp)
    pp = tmp / "plan.json"
    pp.write_text(json.dumps(plan), encoding="utf-8")
    return subprocess.run([sys.executable, str(RFQ_GEN), "--boq", str(boq), "--schema-json", str(schema),
                           "--plan-json", str(pp), "--out-dir", str(tmp / "out")],
                          capture_output=True, text=True, encoding="utf-8")


def _pkg_plan(att) -> dict:
    plan = {"packages": [{"package_code": "WP-01", "package_name": "Kerbs", "procurement_mode": "SUPPLY_ONLY",
                          "approved_vendors": [], "master_boq_ids": ["BOQ-BILL-R0002", "BOQ-BILL-R0003"]}]}
    if att is not None:
        plan["attendance_matrix"] = att
    return plan


@pytest.mark.parametrize("att", [None, {"Scaffolding": "By Main Contractor"}, eng({})])
def test_packager_attendance_matrix_is_one_sourced_fact(tmp_path: Path, att) -> None:
    proc = _pkg_run(tmp_path, _pkg_plan(att))
    assert proc.returncode == 3, proc.stdout + proc.stderr
    env = json.loads(proc.stdout)
    assert env["ask_now"]["field"] == "attendance_matrix" and env["missing_count"] == 1
    assert not (tmp_path / "out").exists()


def test_packager_rfq_leaves_rate_only_quantity_and_bidder_rates_blank(tmp_path: Path) -> None:
    proc = _pkg_run(tmp_path, _pkg_plan(eng({"Scaffolding": "By Main Contractor"}, "Who provides scaffolding?")))
    assert proc.returncode == 0, proc.stdout + proc.stderr
    rfq = next((tmp_path / "out").glob("RFQ_WP-01_*.xlsx"))
    ws = openpyxl.load_workbook(rfq)["RFQ_BOQ_Pricing"]
    rows = {ws.cell(r, 1).value: [ws.cell(r, c).value for c in range(1, 8)] for r in range(1, ws.max_row + 1)}
    assert rows["BOQ-BILL-R0002"][4] == 48 and rows["BOQ-BILL-R0002"][5:7] == [None, None]
    assert rows["BOQ-BILL-R0003"][4] is None and rows["BOQ-BILL-R0003"][5:7] == [None, None]


def test_packager_unknown_procurement_mode_is_refused_not_silently_skipped(tmp_path: Path) -> None:
    plan = _pkg_plan(eng({"Scaffolding": "By Main Contractor"}))
    plan["packages"][0]["procurement_mode"] = "SUBCONTRACT_SUPPLY_AND_APPLY"
    proc = _pkg_run(tmp_path, plan)
    env = json.loads(proc.stdout)  # an unknown mode is asked (with the modes as options), never skipped
    assert proc.returncode == 3 and env["ask_now"]["field"] == "packages[WP-01].procurement_mode"



# ---------------------------------------------------------------------------------------------------------------
# pdf verify-math, docx, pptx, company-branding
# ---------------------------------------------------------------------------------------------------------------
PDF_CLI = REPO / "contractor/skills/pdf/scripts/pdf_triage_and_crop.py"
DOCX_CLI = REPO / "contractor/skills/docx/scripts/build_and_validate_docx.py"
PPTX_CLI = REPO / "contractor/skills/pptx/scripts/build_adjudication_pptx.py"
BRAND_CLI = REPO / "contractor/skills/company-branding/scripts/apply_contractor_brand.py"


def _cli(script: Path, *args: str) -> subprocess.CompletedProcess:
    return subprocess.run([sys.executable, str(script), *args], capture_output=True, text=True, encoding="utf-8")


def _vm(tmp: Path, payload: dict) -> subprocess.CompletedProcess:
    p = tmp / "vm.json"
    p.write_text(json.dumps(payload), encoding="utf-8")
    return _cli(PDF_CLI, "verify-math", "--json-file", str(p))


def test_pdf_verify_math_is_exact_unless_a_sourced_fact_says_otherwise(tmp_path: Path) -> None:
    quote = {"items": [{"quantity": "3", "unit_rate": "10.005", "amount": "30.02"}], "printed_grand_total": "30.02"}
    # "10.005" alone is ambiguous (10.005 or 10005): refused until the decimal mark is a sourced Fact.
    # A verification that does not pass is a decision: NEEDS_ENGINEER (exit 3) with the verification attached.
    env = json.loads(_vm(tmp_path, quote).stdout)
    assert env["status"] == "NEEDS_ENGINEER" and env["verification"]["status"] == "unverifiable"
    assert env["ask_now"]["field"] == "line[1].unread"
    quote["decimal_comma_mode"] = doc("false", "quote, amounts written 1,250.00")
    proc = _vm(tmp_path, quote)
    env = json.loads(proc.stdout)
    assert proc.returncode == 3 and env["verification"]["status"] == "verification_failed"  # 30.015 != 30.02
    assert env["ask_now"]["field"] == "line[1].amount" and env["ask_now"]["impact"] == "DECISIVE"
    assert {o["value"] for o in env["ask_now"]["options"]} == {"30.02", "30.015"}
    for key, bare in (("amount_rounding_decimals", 2), ("tolerance", "0.01"), ("currency_tokens", ["SAR"])):
        env = json.loads(_vm(tmp_path, {**quote, key: bare}).stdout)
        assert env["status"] == "NEEDS_ENGINEER" and env["ask_now"]["field"] == key  # one question asked now
    env = json.loads(_vm(tmp_path, {**quote, "amount_rounding_decimals": doc(2, "quote note 2")}).stdout)
    assert env["ask_now"]["field"] == "amount_rounding_mode"
    ok = _vm(tmp_path, {**quote, "amount_rounding_decimals": doc(2, "quote note 2"),
                        "amount_rounding_mode": doc("ROUND_HALF_UP", "quote note 2")})
    assert ok.returncode == 0, ok.stdout
    assert {e["field"] for e in json.loads(ok.stdout)["fact_ledger"]} == {
        "amount_rounding_decimals", "amount_rounding_mode", "decimal_comma_mode"}


def _spec(tmp: Path, spec: dict) -> Path:
    p = tmp / "spec.json"
    p.write_text(json.dumps(spec), encoding="utf-8")
    return p


def test_docx_redlines_need_an_author_and_get_unique_change_ids(tmp_path: Path) -> None:
    red = {"clause_ref": "Cl. 14.2", "original_text": "a", "proposed_text": "b"}
    spec = {"title": "Qualifications", "sections": [{"heading": "PC", "redlines": [red, red, red]}]}
    out = tmp_path / "q.docx"
    proc = _cli(DOCX_CLI, "build", "--spec-json", str(_spec(tmp_path, spec)), "--out", str(out))
    env = json.loads(proc.stdout)
    assert proc.returncode == 3 and env["status"] == "NEEDS_ENGINEER" and env["ask_now"]["field"] == "author"
    assert env["missing_count"] == 1 and not out.exists()
    spec["author"] = "Engineer-confirmed company"
    res = json.loads(_cli(DOCX_CLI, "build", "--spec-json", str(_spec(tmp_path, spec)), "--out", str(out)).stdout)
    assert res["status"] == "ok" and res["tracked_insertions"] == 3 and res["tracked_deletions"] == 3


def test_pptx_title_is_never_invented(tmp_path: Path) -> None:
    proc = _cli(PPTX_CLI, "--spec-json", str(_spec(tmp_path, {"slides": []})), "--out", str(tmp_path / "d.pptx"))
    env = json.loads(proc.stdout)
    assert proc.returncode == 3 and env["ask_now"]["field"] == "project_title" and env["ask_now"]["impact"] == "PRESENTATION"


def test_branding_refuses_client_files_and_styles_generated_ones(tmp_path: Path) -> None:
    prof = tmp_path / "brand.json"
    prof.write_text(json.dumps({"company_name_en": "Engineer Co", "header_tagline": "Confidential"}), encoding="utf-8")
    client = tmp_path / "client.xlsx"
    wb = openpyxl.Workbook()
    wb.active.append(["Item", "Rate"])
    wb.save(client)
    before = client.read_bytes()
    proc = _cli(BRAND_CLI, "--profile", str(prof), "--xlsx", str(client))
    assert proc.returncode == 2 and "never restyled" in proc.stderr and client.read_bytes() == before
    gen = tmp_path / "gen.xlsx"
    wb = openpyxl.Workbook()
    wb.active.append(["Item", "Rate"])
    wb.create_sheet("Provenance")
    wb.save(gen)
    proc = _cli(BRAND_CLI, "--profile", str(prof), "--xlsx", str(gen))
    assert proc.returncode == 0, proc.stderr
    ws = openpyxl.load_workbook(gen).worksheets[0]
    assert ws["A1"].fill.fgColor.rgb.endswith("0E1B2C") and ws.oddHeader.left.text == "Engineer Co"
    prof.write_text(json.dumps({"primary_hex": "0E1B2C"}), encoding="utf-8")
    proc = _cli(BRAND_CLI, "--profile", str(prof), "--xlsx", str(gen))
    assert proc.returncode == 3 and json.loads(proc.stdout)["ask_now"]["field"] == "company_name_en"  # never invented



# ---------------------------------------------------------------------------------------------------------------
# Round-2 T5 findings: uncalculated formulas, truncated hidden priced copies, quantity cells holding text
# ---------------------------------------------------------------------------------------------------------------
def _t5_like_bill(tmp: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bill"
    ws.append(["No", "Description", "Unit", "Qty", "Rate", "Amount"])
    ws.append([1, "Granular sub-base, close graded material mixed in plant at OMC", "cum", 120, 2924.85, "=D2*E2"])
    ws.append([2, "Lettering in cement concrete", "Per letter", "7000 letters", 6.15, "=D3*E3"])
    leg = wb.create_sheet("IPC_Backup_Rev0")
    leg.sheet_state = "hidden"
    leg.append(["Sl", "Description", "Qty", "Unit", "Estimated Rate", "Amount"])
    leg.append(["1", "Granular sub-base, close graded", 120, "cum", 2924.85, 350982])
    p = tmp / "t5.xlsx"
    wb.save(p)  # openpyxl saves formulas without calculated values
    return p


T5_SHEET = {"sheet_name": "Bill", "sheet_role": "BOQ_BILL", "data_start_row": 2,
            "columns": {"code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6},
            "row_semantics": {"min_unquantified_preamble_len": 100000}}


def test_engine_flags_uncalculated_formula_and_truncated_hidden_priced_copy(tmp_path: Path) -> None:
    sys.path.insert(0, str(REPO / "_shared"))
    from qs_excel_engine import parse_boq_with_schema

    rep = parse_boq_with_schema(_t5_like_bill(tmp_path), {"sheets": [T5_SHEET]})
    types = {(a["type"], a.get("row")) for a in rep.formula_anomalies}
    assert ("AMOUNT_FORMULA_NOT_CALCULATED", 2) in types and ("ZEROED_EXTENSION_ERROR", 2) not in types
    qty_text = next(a for a in rep.formula_anomalies if a["type"] == "NON_NUMERIC_QTY_TEXT")
    assert qty_text["unit"] == "Per letter" and qty_text["quantity_text"] == "7000 letters"
    copy_flag = next(a for a in rep.formula_anomalies if a["type"] == "HIDDEN_SHEET_PRICED_COPY_OF_BILL")
    assert copy_flag["rows"][0]["matched_on"] == "description_start+quantity+rate"


def test_packager_asks_how_to_treat_a_quantity_cell_holding_text(tmp_path: Path) -> None:
    boq = _t5_like_bill(tmp_path)
    schema = tmp_path / "schema.json"
    schema.write_text(json.dumps({"sheets": [T5_SHEET]}), encoding="utf-8")
    plan = {"attendance_matrix": eng({"Scaffolding": "Main Contractor"}),
            "packages": [{"package_code": "WP", "package_name": "Civil", "procurement_mode": "SUPPLY_ONLY",
                          "approved_vendors": [], "master_boq_ids": ["BOQ-BILL-R0002"]}]}
    pp = tmp_path / "plan.json"

    def run() -> subprocess.CompletedProcess:
        pp.write_text(json.dumps(plan), encoding="utf-8")
        return _cli(RFQ_GEN, "--boq", str(boq), "--schema-json", str(schema), "--plan-json", str(pp),
                    "--out-dir", str(tmp_path / "out"))

    env = json.loads(run().stdout)
    assert env["ask_now"]["field"] == "non_numeric_quantity_rows.BOQ-BILL-R0003" and env["missing_count"] == 1
    plan["non_numeric_quantity_rows"] = {"BOQ-BILL-R0003": eng("price_as_rate_only")}
    plan["packages"][0]["master_boq_ids"].append("BOQ-BILL-R0003")
    proc = run()
    assert proc.returncode == 0, proc.stdout + proc.stderr
    ws = openpyxl.load_workbook(next((tmp_path / "out").glob("RFQ_*.xlsx")))["RFQ_BOQ_Pricing"]
    row = next(r for r in ws.iter_rows(min_row=2, values_only=True) if r[0] == "BOQ-BILL-R0003")
    assert row[3] == "Per letter" and row[4] is None  # client unit kept, quantity blank, never 0


def test_pdf_triage_folds_arabic_presentation_forms_only() -> None:
    sys.path.insert(0, str(REPO / "_shared"))
    from qs_pdf_vision import fold_arabic_presentation_forms

    shaped = "\ufeb3\ufee0\u0637\ufe94 m\u00b2"  # C07 page 1 stores "سلطة" as shaped glyphs
    assert fold_arabic_presentation_forms(shaped) == "\u0633\u0644\u0637\u0629 m\u00b2"  # m² untouched
