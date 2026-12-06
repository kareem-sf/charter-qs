"""Regression tests for the Consultant / PQS and Client / Employer packs (round-01 real-data hardening).

Every expected figure is hand-computed with explicit half-up cent rounding in the comments, independent of the
engines under test. Real-document oracles (Madison, Tampa, Ann Arbor, Camden, PBC) are recorded in
evals/agentic/rounds/round-01/A3.md; these synthetic cases pin the generic rules those documents exposed.
"""

from __future__ import annotations

import json
import subprocess
import sys
from decimal import Decimal
from pathlib import Path

import openpyxl

REPO_ROOT = Path(__file__).resolve().parent.parent
TER = "consultant/skills/tender-evaluation-report/scripts/evaluate_contractor_tenders.py"
NRM = "consultant/skills/cost-plan-nrm/scripts/build_elemental_cost_plan.py"
IPC = "consultant/skills/interim-valuation-certifier/scripts/certify_interim_payment.py"
FA = "consultant/skills/variation-and-final-account/scripts/build_final_account.py"
CCB = "client/skills/change-control-board/scripts/run_change_control_board.py"
LEDGER = "client/skills/drawdown-and-retention-ledger/scripts/reconcile_payment_ledger.py"
CAPEX = "client/skills/capex-feasibility-cashflow/scripts/build_employer_capex_cashflow.py"


def _run(rel: str, cfg: dict, tmp: Path, name: str, expect: int = 0, out: bool = True) -> dict:
    cfg_path = tmp / f"{name}.json"
    cfg_path.write_text(json.dumps(cfg, ensure_ascii=False), encoding="utf-8")
    args = [sys.executable, str(REPO_ROOT / rel), "--config-json", str(cfg_path)]
    if out:
        args += ["--out", str(tmp / f"{name}.xlsx")]
    proc = subprocess.run(args, capture_output=True, text=True, encoding="utf-8", errors="replace")
    assert proc.returncode == expect, f"{rel} exit {proc.returncode} (expected {expect})\n{proc.stdout}\n{proc.stderr}"
    return json.loads(proc.stdout) if expect == 0 else {}


def _types(res: dict) -> list[str]:
    return [f["type"] for f in res["flags"]]


# ------------------------------------------------------------------ tender-evaluation-report
def _ter_cfg(rounding: str) -> dict:
    return {
        "extension_rounding": rounding,
        "unbalanced_reference": "median_of_bidders",
        "arithmetic_correction_rule": "unit_rate_governs",
        "pte_items": [
            {"master_boq_id": "A", "quantity": "3", "is_early_cashflow_stage": True},
            {"master_boq_id": "B", "quantity": "7"},
            {"master_boq_id": "MOB", "pricing_basis": "pct_of_measured_subtotal", "pct": "10"},
            {"master_boq_id": "CONT", "pricing_basis": "fixed_amount", "fixed_amount": "1000"},
        ],
        "contractors": [
            {"name": "X", "submitted_rates": {"A": "1.005", "B": "2.333"}, "submitted_amounts": {"MOB": "5"}},
            {"name": "Y", "submitted_rates": {"A": "1", "B": "2"}, "submitted_amounts": {"A": "4.00", "CONT": "900"}},
            {"name": "Z", "submitted_rates": {"A": "10", "B": "2"}},
        ],
    }


def test_ter_percentage_fixed_items_rounding_conventions_and_median_reference(tmp_path: Path) -> None:
    res = _run(TER, _ter_cfg("total_only"), tmp_path, "ter_total")
    tot = {r["contractor"]: r["corrected_net_total"] for r in res["rankings"]}
    # X: 3.015 + 16.331 = 19.346; MOB 10% = 1.9346; + 1000 fixed -> 1021.2806 -> 1021.28 (rounded once)
    assert tot == {"X": "1021.28", "Y": "1018.70", "Z": "1048.40"}
    assert res["lowest_corrected_bidder"] == "Y"
    line = _run(TER, _ter_cfg("line"), tmp_path, "ter_line")
    # X line-rounded: 3.02 + 16.33 = 19.35; MOB 1.935 -> 1.94; total 1021.29
    assert {r["contractor"]: r["corrected_net_total"] for r in line["rankings"]}["X"] == "1021.29"
    types = {(c["contractor"], c["item"], c["type"]) for c in res["item_corrections"]}
    assert ("Y", "A", "EXTENSION_ERROR_RATE_GOVERNS") in types  # 3 x 1 = 3.00, stated 4.00
    assert ("X", "MOB", "PERCENTAGE_ITEM_RECOMPUTED") in types
    assert ("Y", "CONT", "FIXED_ALLOWANCE_RESTORED") in types
    unb = {r["contractor"]: r["unbalanced_items_count"] for r in res["rankings"]}
    # Z item A: 10 vs median(1.005, 1) = 1.0025 -> ratio 9.98 > 1.60
    assert unb == {"X": 0, "Y": 0, "Z": 1}


def test_ter_duplicate_ids_and_uncited_correction_rule_fail_closed(tmp_path: Path) -> None:
    dup = _ter_cfg("line")
    dup["pte_items"].append({"master_boq_id": "A", "quantity": "1"})
    _run(TER, dup, tmp_path, "ter_dup", expect=3)
    norule = _ter_cfg("line")
    del norule["arithmetic_correction_rule"]
    _run(TER, norule, tmp_path, "ter_norule", expect=3)


# ------------------------------------------------------------------ cost-plan-nrm
def test_nrm_markup_cascade_follows_stated_order_and_bases(tmp_path: Path) -> None:
    cfg = {
        "gifa_m2": "10",
        "markup_rounding_decimals": 0,
        "require_nrm1_group_codes": True,
        "elements": [{"code": "1.1", "name": "Substructure", "amount": "1000"}, {"code": "2.1", "name": "Frame", "amount": "2000"}],
        "markups": [
            {"code": "9", "name": "Preliminaries", "pct": "10", "base": ["WORKS"]},
            {"code": "13", "name": "Risk", "pct": "5", "base": ["WORKS", "9"]},
            {"code": "10", "name": "OH&P", "pct": "10", "base": ["WORKS", "9", "13"]},
        ],
    }
    res = _run(NRM, cfg, tmp_path, "nrm")
    # 300; 5% of 3300 = 165; 10% of 3465 = 346.5 -> 347 (whole units, half-up); total 3812; /10 m2
    assert [m["amount"] for m in res["markups"]] == ["300", "165", "347"]
    assert Decimal(res["total_cost_limit"]) == Decimal("3812")
    assert Decimal(res["cost_per_m2_gifa"]) == Decimal("381.20")
    unmapped = dict(cfg, elements=cfg["elements"] + [{"code": "X9", "name": "Abnormal", "amount": "5"}])
    _run(NRM, unmapped, tmp_path, "nrm_unmapped", expect=3)


# ------------------------------------------------------------------ interim-valuation-certifier
def _ipc_cfg(**over) -> dict:
    cfg = {
        "rounding": {"minor_unit_decimals": 2, "mode": "half_up"},
        "contract": {"original_contract_sum": "100000"},
        "measured_items": [{"id": "M1", "contract_qty": "100", "unit_rate": "1000", "previous_qty": "40", "cumulative_qty": "60"}],
        "retention": {"rate_pct": "10", "basis": "incremental", "previous_retention_held": "4000",
                      "limit": {"type": "pct_of_original_contract_sum", "value": "5"}},
        "previous_certificates_total": "36000",
    }
    cfg.update(over)
    return cfg


def test_ipc_incremental_retention_cap_release_advance_and_negative_certificate(tmp_path: Path) -> None:
    res = _run(IPC, _ipc_cfg(), tmp_path, "ipc_cap")
    # raw 4000 + 10% x (60000 - 40000) = 6000, capped at 5% x 100000 = 5000; F 55000; due 55000 - 36000
    assert res["retention"]["held_to_date"] == "5000.00"
    assert res["amount_due"] == "19000.00"
    assert res["balance_to_finish_incl_retention"] == "45000.00"
    assert "RETENTION_LIMIT_REACHED" in _types(res)
    assert res["formula_reconciliation"]["status"] in ("ok", "not_verified")

    ret = _ipc_cfg()["retention"]
    rel = _run(IPC, _ipc_cfg(retention={**ret, "releases": [{"pct_of_retention": "50"}]}), tmp_path, "ipc_rel")
    assert rel["retention"]["held_to_date"] == "2500.00" and rel["amount_due"] == "21500.00"

    adv = {"amount": "10000", "recovery_rule": {"mode": "rate_on_excess_over_threshold", "threshold_base_amount": "100000",
                                                 "threshold_pct": "10", "rate_pct": "15"}}
    a = _run(IPC, _ipc_cfg(advance_payment=adv), tmp_path, "ipc_adv")
    # 15% x (60000 - 10000) = 7500 recovered; 55000 - 7500 - 36000
    assert a["advance_payment"]["recovered_to_date"] == "7500.00" and a["amount_due"] == "11500.00"

    neg = _run(IPC, _ipc_cfg(previous_certificates_total="60000"), tmp_path, "ipc_neg")
    assert neg["amount_due"] == "-5000.00" and "NEGATIVE_CERTIFICATE" in _types(neg)

    no_ret = _ipc_cfg()
    del no_ret["retention"]
    _run(IPC, no_ret, tmp_path, "ipc_noret", expect=3)


# ------------------------------------------------------------------ variation-and-final-account
def _fa_cfg() -> dict:
    return {
        "rounding": {"minor_unit_decimals": 2, "mode": "half_up"},
        "contract": {"original_contract_sum": "10000"},
        "provisional_sums": [{"id": "PS1", "amount": "1000", "expended_amount": "600"}],
        "remeasured_items": [{"id": "R1", "unit_rate": "2.5", "contract_qty": "100", "final_qty": "110"}],
        "variations": [
            {"id": "V1", "status": "AGREED", "valuation_method": "contract_rate", "qty": "3", "unit_rate": "10.005", "instruction_ref": "SI-1"},
            {"id": "V2", "status": "AGREED", "valuation_method": "pro_rata", "qty": "4", "base_rate": "10", "rate_adjustment_pct": "12.5", "instruction_ref": "SI-2"},
            {"id": "V3", "status": "AGREED", "valuation_method": "star_rate", "qty": "2", "unit_rate": "50", "instruction_ref": "SI-3",
             "rate_build_up": [{"component": "labour", "amount": "30"}, {"component": "materials", "amount": "15"}]},
            {"id": "V4", "status": "AGREED", "valuation_method": "dayworks", "instruction_ref": "SI-4", "dayworks": [
                {"category": "labour", "prime_cost": "200", "percentage_addition_pct": "15", "signed_sheet_ref": "DW-1"},
                {"category": "materials", "prime_cost": "100", "percentage_addition_pct": "10"}]},
            {"id": "V5", "status": "AGREED", "valuation_method": "omission", "qty": "5", "unit_rate": "20", "instruction_ref": "SI-5"},
            {"id": "V6", "status": "PENDING", "valuation_method": "lump_sum", "amount": "500", "instruction_ref": "SI-6"},
            {"id": "V7", "status": "DISPUTED", "valuation_method": "lump_sum", "amount": "250", "contractor_claimed_amount": "400", "instruction_ref": "SI-7"},
            {"id": "V8", "status": "REJECTED", "valuation_method": "lump_sum", "amount": "999"},
        ],
        "final_payment": {"previous_certificates_total": "9000", "retention_still_held": "200", "deductions": [{"id": "LD", "amount": "300"}]},
        "contractor_final_account_claim": "10100",
    }


def test_final_account_values_every_method_and_reconciles(tmp_path: Path) -> None:
    res = _run(FA, _fa_cfg(), tmp_path, "fa")
    vals = {v["id"]: v["value"] for v in res["variations"]}
    # 30.015 -> 30.02; 4 x 11.25; 2 x 50; 230 + 110; -(5 x 20)
    assert vals["V1"] == "30.02" and vals["V2"] == "45.00" and vals["V3"] == "100.00" and vals["V4"] == "340.00" and vals["V5"] == "-100.00"
    assert res["provisional_sums_adjustment"] == "-400.00" and res["remeasurement_adjustment"] == "25.00"
    assert res["agreed_variations"] == "415.02"
    assert res["final_account_sum"] == "10040.02"  # 10000 - 400 + 25 + 415.02
    assert res["anticipated_final_account"] == "10790.02"  # + 500 pending + 250 disputed
    assert res["contract_growth_pct"] == "0.40"
    assert res["final_payment_balance"] == "540.02"  # 10040.02 - 200 - 300 - 9000
    assert res["contractor_claim_gap"] == "59.98"
    t = _types(res)
    for flag in ("STAR_RATE_BUILD_UP_MISMATCH", "DAYWORK_SHEET_NOT_REFERENCED", "CLAIMED_VS_VALUED", "VARIATION_WITHOUT_INSTRUCTION",
                 "CONTRACTOR_FINAL_ACCOUNT_DIFFERS"):
        assert flag in t, flag
    assert res["formula_reconciliation"]["status"] in ("ok", "not_verified")
    wb = openpyxl.load_workbook(tmp_path / "fa.xlsx")
    assert str(wb["Final_Account_Summary"]["C7"].value).startswith("=SUM(")


def test_final_account_fails_closed_and_binds_stated_amount_only_when_asked(tmp_path: Path) -> None:
    bad = _fa_cfg()
    del bad["provisional_sums"][0]["expended_amount"]
    _run(FA, bad, tmp_path, "fa_bad", expect=3)
    method = _fa_cfg()
    method["variations"][0]["valuation_method"] = "guess"
    _run(FA, method, tmp_path, "fa_method", expect=3)
    # Printed qty 7706.70 x 4.05 = 31212.14 but the record says 31212.13 (true qty 7706.6988)
    cfg = {"contract": {"original_contract_sum": "31000"},
           "remeasured_items": [{"id": "Q", "unit_rate": "4.05", "contract_qty": "7654.32", "final_qty": "7706.70", "stated_final_amount": "31212.13"}]}
    default = _run(FA, cfg, tmp_path, "fa_qty")
    assert "FINAL_EXTENSION_DIFFERS" in _types(default) and default["remeasurement_adjustment"] == "212.14"  # 31212.14 - 31000.00
    stated = _run(FA, {**cfg, "final_amount_basis": "stated_amount_when_given"}, tmp_path, "fa_stated")
    assert stated["remeasurement_adjustment"] == "212.13"


# ------------------------------------------------------------------ change-control-board
def _ccb_cfg() -> dict:
    return {
        "contract": {"original_contract_sum": "1000000"},
        "contingency": {"pct_of_contract": "5"},
        "delegated_authority": [
            {"role": "Board", "unlimited": True},
            {"role": "PM", "max_single_change": "10000"},
            {"role": "Director", "max_single_change": "50000"},
        ],
        "escalation_rules": [{"condition": "cumulative_exceeds_contingency", "role": "Board"},
                             {"condition": "changes_completion_date", "role": "Board"}],
        "cumulative_growth_limit_pct": {"value": "10"},
        "change_requests": [
            {"id": "C1", "status": "APPROVED", "pqs_valued_amount": "9000", "approved_by_role": "PM", "scope_ref": "S1"},
            {"id": "C2", "status": "APPROVED", "pqs_valued_amount": "8000", "approved_by_role": "PM", "scope_ref": "S1"},
            {"id": "C3", "status": "APPROVED", "pqs_valued_amount": "30000", "approved_by_role": "PM"},
            {"id": "C4", "status": "APPROVED", "pqs_valued_amount": "6000", "approved_by_role": "Director"},
            {"id": "C5", "status": "PENDING", "pqs_valued_amount": "60000", "contractor_quoted_amount": "65000"},
            {"id": "C6", "status": "REJECTED"},
            {"id": "C7", "status": "APPROVED", "pqs_valued_amount": "-2000", "approved_by_role": "PM", "time_impact_days": 5},
        ],
    }


def test_change_control_board_authority_split_contingency_and_growth(tmp_path: Path) -> None:
    res = _run(CCB, _ccb_cfg(), tmp_path, "ccb")
    assert res["approved_changes"] == "51000.00" and res["revised_contract_sum"] == "1051000.00"
    assert res["contingency"] == "50000.00" and res["contingency_remaining"] == "-1000.00"
    assert res["contract_growth_pct"] == "5.10" and res["contract_growth_incl_pending_pct"] == "11.10"
    assert res["growth_limit_headroom"] == "49000.00"
    req = res["required_authority"]
    assert req["C1"] == "PM" and req["C3"] == "Director" and req["C4"] == "Board" and req["C5"] == "Board" and req["C7"] == "Board"
    exceeded = {f["item"] for f in res["flags"] if f["type"] == "AUTHORITY_EXCEEDED"}
    assert exceeded == {"C3", "C4", "C7"}
    t = _types(res)
    for flag in ("POSSIBLE_SPLIT_CHANGE", "CONTINGENCY_EXHAUSTED", "PENDING_WOULD_BREACH_GROWTH_LIMIT", "QUOTE_ABOVE_VALUATION"):
        assert flag in t, flag
    assert res["formula_reconciliation"]["status"] in ("ok", "not_verified")
    dup = _ccb_cfg()
    dup["change_requests"].append({"id": "C1", "status": "PENDING", "pqs_valued_amount": "1"})
    _run(CCB, dup, tmp_path, "ccb_dup", expect=3)


# ------------------------------------------------------------------ drawdown-and-retention-ledger
def test_payment_ledger_arithmetic_chain_retention_payments_and_draws(tmp_path: Path) -> None:
    cfg = {
        "contract": {"original_contract_sum": "1000"},
        "retention_policy": {"limit": {"type": "pct_of_contract_sum_to_date", "value": "5"}},
        "certificates": [
            {"number": "1", "sequence": 1, "contract_sum_to_date": "1000", "gross_to_date": "300", "retention_to_date": "15", "previous_certified": "0", "amount_certified": "285"},
            {"number": "2", "sequence": 2, "contract_sum_to_date": "1000", "gross_to_date": "500", "retention_to_date": "25", "previous_certified": "285", "amount_certified": "190"},
            {"number": "3", "sequence": 3, "contract_sum_to_date": "1100", "gross_to_date": "1150", "retention_to_date": "60", "previous_certified": "475", "amount_certified": "600"},
        ],
        "payments": [{"id": "P1", "certificate_number": "1", "amount": "285"}, {"id": "P2", "certificate_number": "2", "amount": "190.01"},
                     {"id": "P4", "certificate_number": "9", "amount": "50"}],
        "funding": {"draws": [{"id": "D1", "amount": "475", "certificate_numbers": ["1", "2"]}, {"id": "D2", "amount": "615", "certificate_numbers": ["3"]}]},
    }
    res = _run(LEDGER, cfg, tmp_path, "ledger")
    t = _types(res)
    for flag in ("CERTIFICATE_ARITHMETIC", "OVER_CERTIFIED", "RETENTION_EXCEEDS_LIMIT", "OVERPAYMENT", "UNPAID_CERTIFICATE",
                 "PAYMENT_WITHOUT_CERTIFICATE", "DRAW_NOT_SUPPORTED"):
        assert flag in t, flag
    assert "CHAIN_BREAK" not in t and "CERTIFICATE_GAP" not in t
    assert res["certificates"][2]["recomputed_amount"] == "615.00"  # 1150 - 60 - 475
    assert res["certificates"][2]["retention_limit"] == "55.00"
    assert res["sum_certified_in_ledger"] == "1075.00" and res["total_paid"] == "525.01" and res["certified_unpaid"] == "549.99"
    assert res["net_cumulative_certified"] == "1090.00" and res["balance_to_finish_incl_retention"] == "10.00"
    assert res["total_drawn"] == "1090.00"
    assert res["formula_reconciliation"]["status"] in ("ok", "not_verified")

    broken = {"contract": {"original_contract_sum": "1000"}, "certificates": [
        cfg["certificates"][0],
        {**cfg["certificates"][1], "previous_certified": "280", "amount_certified": "195"},
        {**cfg["certificates"][2], "sequence": 5},
    ]}
    b = _run(LEDGER, broken, tmp_path, "ledger_broken")
    assert "CHAIN_BREAK" in _types(b) and "CERTIFICATE_GAP" in _types(b)
    _run(LEDGER, {"contract": {"original_contract_sum": "1000"}, "certificates": []}, tmp_path, "ledger_empty", expect=3)


# ------------------------------------------------------------------ capex-feasibility-cashflow
def test_capex_explicit_profile_retention_cap_and_split_release(tmp_path: Path) -> None:
    cfg = {
        "construction_months": 4, "advance_payment_pct": "10", "retention_pct": "5", "employer_contingency_pct": "0",
        "capex_packages": [{"code": "C1", "name": "Works", "amount": "100000"}],
        "monthly_progress_pct": ["10", "40", "40", "10"], "progress_profile_source": "[Programme rev B - cash-flow forecast]",
        "retention_limit_pct": "3",
        "retention_release_schedule": [{"month_after_completion": 1, "pct": "50"}, {"month_after_completion": 12, "pct": "50"}],
    }
    res = _run(CAPEX, cfg, tmp_path, "capex")
    draws = [Decimal(d["amount"]) for d in res["monthly_drawdowns"]]
    # advance 10000; M1 10000-1000-500; M2 40000-4000-2000; M3 40000-4000-500 (cap 3000 reached); M4 10000-1000-0; releases 1500 + 1500
    assert draws == [Decimal(x) for x in ("10000.00", "8500.00", "34000.00", "35500.00", "9000.00", "1500.00", "1500.00")]
    assert sum(draws) == Decimal("100000.00")
    assert res["retention_held_at_completion"] == "3000.00"
    assert not any(a.startswith("PROGRESS_PROFILE") for a in res["assumptions_flagged"])
    default = _run(CAPEX, {k: v for k, v in cfg.items() if k not in ("monthly_progress_pct", "progress_profile_source")}, tmp_path, "capex_default")
    assert any(a.startswith("PROGRESS_PROFILE_DEFAULT_LOGISTIC") for a in default["assumptions_flagged"])
    _run(CAPEX, {**cfg, "monthly_progress_pct": ["10", "40", "40", "9"]}, tmp_path, "capex_bad", expect=3)
