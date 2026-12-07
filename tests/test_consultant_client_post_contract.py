"""Regression tests for the Consultant / PQS and Client / Employer packs under the strict EITL rule.

Every commercial parameter is a sourced Fact (document citation or Engineer confirmation) and every line record carries
its own citation. Expected figures are hand-computed in the comments, independent of the engines under test. Real-document
oracles (Madison, Tampa, Ann Arbor, Camden, PBC, NJDOT) are recorded in evals/agentic/rounds/round-0*/A3.md and B3.md;
these synthetic cases pin the generic rules those documents exposed. The second half removes each required Fact in turn
and asserts the engine stops with exit 3 and a NEEDS_ENGINEER envelope that asks for exactly that Fact.
"""

from __future__ import annotations

import copy
import json
import subprocess
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent
TER = "consultant/skills/tender-evaluation-report/scripts/evaluate_contractor_tenders.py"
NRM = "consultant/skills/cost-plan-nrm/scripts/build_elemental_cost_plan.py"
IPC = "consultant/skills/interim-valuation-certifier/scripts/certify_interim_payment.py"
FA = "consultant/skills/variation-and-final-account/scripts/build_final_account.py"
CCB = "client/skills/change-control-board/scripts/run_change_control_board.py"
LEDGER = "client/skills/drawdown-and-retention-ledger/scripts/reconcile_payment_ledger.py"
CAPEX = "client/skills/capex-feasibility-cashflow/scripts/build_employer_capex_cashflow.py"
GATE = "client/skills/award-governance-gate/scripts/verify_award_recommendation.py"

DOC = {"type": "document", "file": "Contract.pdf", "locator": "Particular Conditions, Clause 14"}
ENG = {"type": "engineer", "question": "Confirm the policy figure for this project?", "answer": "Confirmed", "confirmed_at": "2026-12-06T10:00:00Z"}


def F(value: Any, source: dict[str, Any] = DOC) -> dict[str, Any]:
    return {"value": value, "source": source}


def NA() -> dict[str, Any]:
    return F("not_applied", ENG)


MONEY_BASE = {"minor_unit_decimals": F(2), "mode": F("half_up")}
MONEY = {**MONEY_BASE, "line_amounts": F("round"), "percentage_amounts": F("round")}


def L(**rec: Any) -> dict[str, Any]:
    """A line record with its own citation."""
    return {**rec, "source": DOC}


def _run(rel: str, cfg: dict, tmp: Path, name: str, expect: int = 0, out: bool = True) -> dict:
    cfg_path = tmp / f"{name}.json"
    cfg_path.write_text(json.dumps(cfg, ensure_ascii=False), encoding="utf-8")
    args = [sys.executable, str(REPO_ROOT / rel), "--config-json", str(cfg_path)]
    if out:
        args += ["--out", str(tmp / f"{name}.xlsx")]
    proc = subprocess.run(args, capture_output=True, text=True, encoding="utf-8", errors="replace")
    assert proc.returncode == expect, f"{rel} exit {proc.returncode} (expected {expect})\n{proc.stdout}\n{proc.stderr}"
    return json.loads(proc.stdout)


def _types(res: dict) -> list[str]:
    return [f["type"] for f in res["flags"]]


# ------------------------------------------------------------------ tender-evaluation-report
def _ter_cfg(rounding: str) -> dict:
    return {
        "rounding": MONEY_BASE,
        "extension_rounding": F(rounding),
        "provisional_sum_total": F("0"),
        "unbalanced_reference": F("median_of_bidders"),
        "arithmetic_correction_rule": F("unit_rate_governs"),
        "unbalanced_rate_ratio_limit": F("1.60", ENG),
        "unbalanced_low_ratio_limit": NA(),
        "frontload_share_delta_limit_pct": F("8", ENG),
        "early_stage_item_ids": F(["A"], ENG),
        "abnormally_low_pct_of_pte": NA(),
        "pte_items": [
            L(master_boq_id="A", pricing_basis="measured", quantity="3"),
            L(master_boq_id="B", pricing_basis="measured", quantity="7"),
            L(master_boq_id="MOB", pricing_basis="pct_of_measured_subtotal", pct="10"),
            L(master_boq_id="CONT", pricing_basis="fixed_amount", fixed_amount="1000"),
        ],
        "contractors": [
            L(name="X", discount_pct="0", submitted_rates={"A": "1.005", "B": "2.333"}, submitted_amounts={"MOB": "5"}),
            L(name="Y", discount_pct="0", submitted_rates={"A": "1", "B": "2"}, submitted_amounts={"A": "4.00", "CONT": "900"}),
            L(name="Z", discount_pct="0", submitted_rates={"A": "10", "B": "2"}),
        ],
    }


def test_ter_percentage_fixed_items_rounding_conventions_and_median_reference(tmp_path: Path, recalc_status: str) -> None:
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
    # Z item A: 10 vs exact Decimal median(1.005, 1) = 1.0025 -> ratio 9.975 > 1.60 (Engineer-confirmed limit)
    assert unb == {"X": 0, "Y": 0, "Z": 1}
    z = {r["contractor"]: r for r in res["rankings"]}["Z"]
    assert z["unbalanced_items"][0]["reference_rate"] == "1.0025"
    assert {p["field"] for p in res["provenance"]} >= {"extension_rounding", "unbalanced_rate_ratio_limit", "early_stage_item_ids"}
    assert res["formula_reconciliation"]["status"] == recalc_status


def test_ter_not_applied_thresholds_are_reported_as_not_tested_never_as_balanced(tmp_path: Path) -> None:
    cfg = _ter_cfg("line")
    cfg["unbalanced_rate_ratio_limit"] = NA()
    cfg["frontload_share_delta_limit_pct"] = NA()
    del cfg["early_stage_item_ids"]
    res = _run(TER, cfg, tmp_path, "ter_na")
    for r in res["rankings"]:
        assert r["front_loading_flagged"] is None and r["unbalanced_check_applied"] is False


def test_ter_duplicate_ids_and_uncited_records_fail_closed(tmp_path: Path) -> None:
    dup = _ter_cfg("line")
    dup["pte_items"].append(L(master_boq_id="A", pricing_basis="measured", quantity="1"))
    assert _run(TER, dup, tmp_path, "ter_dup", expect=3)["ask_now"]["field"] == "pte_items.master_boq_id"
    uncited = _ter_cfg("line")
    del uncited["contractors"][2]["source"]
    assert _run(TER, uncited, tmp_path, "ter_uncited", expect=3)["ask_now"]["field"] == "contractors[Z].source"
    nobasis = _ter_cfg("line")
    del nobasis["pte_items"][0]["pricing_basis"]
    assert _run(TER, nobasis, tmp_path, "ter_nobasis", expect=3)["ask_now"]["field"] == "pte_items[A].pricing_basis"


# ------------------------------------------------------------------ cost-plan-nrm
def _nrm_cfg() -> dict:
    return {
        "rounding": MONEY,
        "gifa_m2": F("10"),
        "markup_rounding_decimals": F(0),
        "elements": [L(code="1.1", nrm1_group="1", name="Substructure", amount="1000"), L(code="2.1", nrm1_group="2", name="Frame", amount="2000")],
        "markups": [
            L(code="9", name="Preliminaries", pct="10", base=["WORKS"]),
            L(code="13", name="Risk", pct="5", base=["WORKS", "9"]),
            L(code="10", name="OH&P", pct="10", base=["WORKS", "9", "13"]),
        ],
    }


def test_nrm_markup_cascade_follows_stated_order_and_bases(tmp_path: Path) -> None:
    res = _run(NRM, _nrm_cfg(), tmp_path, "nrm")
    # 300; 5% of 3300 = 165; 10% of 3465 = 346.5 -> 347 (whole units, half-up); total 3812; /10 m2 = 381.2 exactly
    assert [m["amount"] for m in res["markups"]] == ["300", "165", "347"]
    assert Decimal(res["total_cost_limit"]) == Decimal("3812")
    assert Decimal(res["cost_per_m2_gifa"]) == Decimal("381.2")
    unmapped = _nrm_cfg()
    unmapped["elements"].append(L(code="X9", name="Abnormal", amount="5"))
    assert _run(NRM, unmapped, tmp_path, "nrm_scheme", expect=3)["ask_now"]["field"] == "element_code_scheme"
    unmapped["element_code_scheme"] = F("nrm1", ENG)
    env = _run(NRM, unmapped, tmp_path, "nrm_unmapped", expect=3)
    assert env["ask_now"]["field"] == "elements.nrm1_group" and len(env["ask_now"]["options"]) == 9
    legacy = {k: v for k, v in _nrm_cfg().items() if k != "markups"}
    legacy.update({"preliminaries_pct": "10", "ohp_pct": "5", "risk_contingency_pct": "3"})
    assert _run(NRM, legacy, tmp_path, "nrm_legacy", expect=3)["ask_now"]["field"] == "markups"


# ------------------------------------------------------------------ interim-valuation-certifier
def _ipc_cfg(**over: Any) -> dict:
    cfg = {
        "rounding": MONEY,
        "contract": {"original_contract_sum": F("100000")},
        "measured_items": [L(id="M1", contract_qty="100", unit_rate="1000", previous_qty="40", cumulative_qty="60")],
        "retention": {"rate_pct": F("10"), "basis": F("incremental"), "previous_retention_held": F("4000"),
                      "limit": {"type": F("pct_of_original_contract_sum"), "value": F("5")}},
        "previous_certificates_total": F("36000"),
        "overrun_alert_pct": F("10", ENG),
        "advance_payment": NA(),
        "vat": NA(),
    }
    cfg.update(over)
    return cfg


def test_ipc_incremental_retention_cap_release_advance_and_negative_certificate(tmp_path: Path, recalc_status: str) -> None:
    res = _run(IPC, _ipc_cfg(), tmp_path, "ipc_cap")
    # raw 4000 + 10% x (60000 - 40000) = 6000, capped at 5% x 100000 = 5000; F 55000; due 55000 - 36000
    assert res["retention"]["held_to_date"] == "5000.00"
    assert res["amount_due"] == "19000.00"
    assert res["balance_to_finish_incl_retention"] == "45000.00"
    assert "RETENTION_LIMIT_REACHED" in _types(res)
    assert res["formula_reconciliation"]["status"] == recalc_status
    assert any(p["field"] == "retention.rate_pct" and p["source"] == DOC for p in res["provenance"])
    assert "Provenance" in openpyxl.load_workbook(tmp_path / "ipc_cap.xlsx").sheetnames

    ret = _ipc_cfg()["retention"]
    rel = _run(IPC, _ipc_cfg(retention={**ret, "releases": [L(pct_of_retention="50")]}), tmp_path, "ipc_rel")
    assert rel["retention"]["held_to_date"] == "2500.00" and rel["amount_due"] == "21500.00"

    adv = {"amount": F("10000"), "recovery_rule": {"mode": F("rate_on_excess_over_threshold"), "threshold_base_amount": F("100000"),
                                                   "threshold_pct": F("10"), "rate_pct": F("15"), "full_recovery_by_pct": NA()}}
    a = _run(IPC, _ipc_cfg(advance_payment=adv), tmp_path, "ipc_adv")
    # 15% x (60000 - 10000) = 7500 recovered; 55000 - 7500 - 36000
    assert a["advance_payment"]["recovered_to_date"] == "7500.00" and a["amount_due"] == "11500.00"

    neg = _run(IPC, _ipc_cfg(previous_certificates_total=F("60000")), tmp_path, "ipc_neg")
    assert neg["amount_due"] == "-5000.00" and "NEGATIVE_CERTIFICATE" in _types(neg)

    vat = _run(IPC, _ipc_cfg(vat={"rate_pct": F("5")}), tmp_path, "ipc_vat")
    assert vat["vat_on_amount_due"] == "950.00" and vat["amount_due_incl_vat"] == "19950.00"


def test_ipc_materials_on_site_need_their_own_retention_rate_and_previous_value(tmp_path: Path) -> None:
    cfg = _ipc_cfg(materials_on_site=[L(id="MOS1", value="2000", eligible_pct="90")])
    env = _run(IPC, cfg, tmp_path, "ipc_mos", expect=3)
    assert {m["field"] for m in env["missing"]} == {"retention.materials_rate_pct", "retention.previous_materials_value"}
    cfg["retention"].update({"materials_rate_pct": F("5"), "previous_materials_value": F("0")})
    cfg["retention"]["limit"] = {"type": F("none")}
    res = _run(IPC, cfg, tmp_path, "ipc_mos_ok")
    # 4000 + 10% x 20000 + 5% x 1800 = 6090
    assert res["materials_on_site_to_date"] == "1800.00" and res["retention"]["held_to_date"] == "6090.00"


# ------------------------------------------------------------------ variation-and-final-account
def _fa_cfg() -> dict:
    return {
        "rounding": MONEY,
        "contract": {"original_contract_sum": F("10000")},
        "final_amount_basis": F("qty_x_rate"),
        "provisional_sums": [L(id="PS1", amount="1000", expended_amount="600")],
        "remeasured_items": [L(id="R1", unit_rate="2.5", contract_qty="100", final_qty="110")],
        "variations": [
            L(id="V1", status="AGREED", valuation_method="contract_rate", qty="3", unit_rate="10.005", instruction_ref="SI-1"),
            L(id="V2", status="AGREED", valuation_method="pro_rata", qty="4", base_rate="10", rate_adjustment_pct="12.5", instruction_ref="SI-2"),
            L(id="V3", status="AGREED", valuation_method="star_rate", qty="2", unit_rate="50", instruction_ref="SI-3",
              rate_build_up=[{"component": "labour", "amount": "30"}, {"component": "materials", "amount": "15"}]),
            L(id="V4", status="AGREED", valuation_method="dayworks", instruction_ref="SI-4", dayworks=[
                {"category": "labour", "prime_cost": "200", "percentage_addition_pct": "15", "signed_sheet_ref": "DW-1"},
                {"category": "materials", "prime_cost": "100", "percentage_addition_pct": "10"}]),
            L(id="V5", status="AGREED", valuation_method="omission", qty="5", unit_rate="20", instruction_ref="SI-5"),
            L(id="V6", status="PENDING", valuation_method="lump_sum", amount="500", instruction_ref="SI-6"),
            L(id="V7", status="DISPUTED", valuation_method="lump_sum", amount="250", contractor_claimed_amount="400", instruction_ref="SI-7"),
            L(id="V8", status="REJECTED", valuation_method="lump_sum", amount="999"),
        ],
        "final_payment": {"previous_certificates_total": F("9000"), "retention_still_held": F("200"), "deductions": [L(id="LD", amount="300")]},
        "contractor_final_account_claim": F("10100"),
    }


def test_final_account_values_every_method_and_reconciles(tmp_path: Path, recalc_status: str) -> None:
    res = _run(FA, _fa_cfg(), tmp_path, "fa")
    vals = {v["id"]: v["value"] for v in res["variations"]}
    # 30.015 -> 30.02; 4 x 11.25; 2 x 50; 230 + 110; -(5 x 20)
    assert vals["V1"] == "30.02" and vals["V2"] == "45.00" and vals["V3"] == "100.00" and vals["V4"] == "340.00" and vals["V5"] == "-100.00"
    assert res["provisional_sums_adjustment"] == "-400.00" and res["remeasurement_adjustment"] == "25.00"
    assert res["agreed_variations"] == "415.02"
    assert res["final_account_sum"] == "10040.02"  # 10000 - 400 + 25 + 415.02
    assert res["anticipated_final_account"] == "10790.02"  # + 500 pending + 250 disputed
    assert Decimal(res["contract_growth_pct"]) == Decimal("0.4002")  # exact, not display-rounded
    assert res["final_payment_balance"] == "540.02"  # 10040.02 - 200 - 300 - 9000
    assert res["contractor_claim_gap"] == "59.98"
    t = _types(res)
    for flag in ("STAR_RATE_BUILD_UP_MISMATCH", "DAYWORK_SHEET_NOT_REFERENCED", "CLAIMED_VS_VALUED", "VARIATION_WITHOUT_INSTRUCTION",
                 "CONTRACTOR_FINAL_ACCOUNT_DIFFERS"):
        assert flag in t, flag
    assert res["formula_reconciliation"]["status"] == recalc_status
    wb = openpyxl.load_workbook(tmp_path / "fa.xlsx")
    assert str(wb["Final_Account_Summary"]["C7"].value).startswith("=SUM(")


def test_final_account_fails_closed_and_binds_stated_amount_only_when_asked(tmp_path: Path) -> None:
    bad = _fa_cfg()
    del bad["provisional_sums"][0]["expended_amount"]
    assert _run(FA, bad, tmp_path, "fa_bad", expect=3)["ask_now"]["field"] == "PS1.expended_amount"
    method = _fa_cfg()
    method["variations"][0]["valuation_method"] = "guess"
    assert _run(FA, method, tmp_path, "fa_method", expect=3)["ask_now"]["field"] == "V1.valuation_method"
    # Printed qty 7706.70 x 4.05 = 31212.14 but the record says 31212.13 (true qty 7706.6988)
    cfg = {"rounding": MONEY, "contract": {"original_contract_sum": F("31000")}, "final_amount_basis": F("qty_x_rate"),
           "remeasured_items": [L(id="Q", unit_rate="4.05", contract_qty="7654.32", final_qty="7706.70", stated_final_amount="31212.13")]}
    qr = _run(FA, cfg, tmp_path, "fa_qty")
    assert "FINAL_EXTENSION_DIFFERS" in _types(qr) and qr["remeasurement_adjustment"] == "212.14"  # 31212.14 - 31000.00
    stated = _run(FA, {**cfg, "final_amount_basis": F("stated_amount_when_given", ENG)}, tmp_path, "fa_stated")
    assert stated["remeasurement_adjustment"] == "212.13"


def test_final_account_contract_extension_follows_the_sourced_basis_not_a_silent_choice(tmp_path: Path) -> None:
    # 3 x 33.335 = 100.005 -> 100.01 computed; the priced BOQ line says 100.00. Final 4 x 33.335 = 133.34.
    item = L(id="Q", unit_rate="33.335", contract_qty="3", final_qty="4", contract_amount="100.00")
    cfg = {"rounding": MONEY, "contract": {"original_contract_sum": F("100.00")}, "final_amount_basis": F("qty_x_rate"), "remeasured_items": [item]}
    qr = _run(FA, cfg, tmp_path, "fa_cx")
    assert "CONTRACT_EXTENSION_DIFFERS" in _types(qr) and qr["remeasurement_adjustment"] == "33.33"  # 133.34 - 100.01
    st = _run(FA, {**cfg, "final_amount_basis": F("stated_amount_when_given", ENG)}, tmp_path, "fa_cx_stated")
    assert st["remeasurement_adjustment"] == "33.34"  # 133.34 - 100.00


# ------------------------------------------------------------------ change-control-board
def _ccb_cfg() -> dict:
    return {
        "rounding": MONEY,
        "contract": {"original_contract_sum": F("1000000")},
        "contingency": {"basis": F("pct_of_original_contract_sum"), "value": F("5")},
        "delegated_authority": [
            L(role="Board", unlimited=True),
            L(role="PM", max_single_change="10000"),
            L(role="Director", max_single_change="50000"),
        ],
        "escalation_rules": [L(condition="cumulative_exceeds_contingency", role="Board"), L(condition="changes_completion_date", role="Board")],
        "cumulative_growth_limit_pct": F("10"),
        "near_limit_band_pct": NA(),
        "change_requests": [
            L(id="C1", status="APPROVED", pqs_valued_amount="9000", approved_by_role="PM", scope_ref="S1", time_impact_days=0),
            L(id="C2", status="APPROVED", pqs_valued_amount="8000", approved_by_role="PM", scope_ref="S1", time_impact_days=0),
            L(id="C3", status="APPROVED", pqs_valued_amount="30000", approved_by_role="PM", time_impact_days=0),
            L(id="C4", status="APPROVED", pqs_valued_amount="6000", approved_by_role="Director", time_impact_days=0),
            L(id="C5", status="PENDING", pqs_valued_amount="60000", contractor_quoted_amount="65000", time_impact_days=0),
            L(id="C6", status="REJECTED", time_impact_days=0),
            L(id="C7", status="APPROVED", pqs_valued_amount="-2000", approved_by_role="PM", time_impact_days=5),
        ],
    }


def test_change_control_board_authority_split_contingency_and_growth(tmp_path: Path, recalc_status: str) -> None:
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
    assert res["formula_reconciliation"]["status"] == recalc_status
    dup = _ccb_cfg()
    dup["change_requests"].append(L(id="C1", status="PENDING", pqs_valued_amount="1", time_impact_days=0))
    assert _run(CCB, dup, tmp_path, "ccb_dup", expect=3)["ask_now"]["field"] == "C1.id"


def test_change_control_growth_cap_is_tested_unrounded(tmp_path: Path) -> None:
    # 150,040 / 1,000,000 = 15.004% approved: above a 15% cap although it displays as 15.00%.
    cfg = _ccb_cfg()
    cfg["cumulative_growth_limit_pct"] = F("15")
    cfg["contingency"] = {"basis": F("not_applied", ENG)}
    cfg["escalation_rules"] = [L(condition="changes_completion_date", role="Board")]
    cfg["change_requests"] = [L(id="C1", status="APPROVED", pqs_valued_amount="150040", approved_by_role="Board", time_impact_days=0)]
    res = _run(CCB, cfg, tmp_path, "ccb_cap")
    assert res["contract_growth_pct"] == "15.00" and "CUMULATIVE_GROWTH_LIMIT_BREACH" in _types(res)


# ------------------------------------------------------------------ drawdown-and-retention-ledger
def _ledger_cfg() -> dict:
    return {
        "rounding": MONEY,
        "contract": {"original_contract_sum": F("1000")},
        "retention_policy": {"limit": {"type": F("pct_of_contract_sum_to_date"), "value": F("5")}},
        "certificates": [
            L(number="1", sequence=1, contract_sum_to_date="1000", gross_to_date="300", retention_to_date="15", other_deductions_to_date="0", previous_certified="0", amount_certified="285"),
            L(number="2", sequence=2, contract_sum_to_date="1000", gross_to_date="500", retention_to_date="25", other_deductions_to_date="0", previous_certified="285", amount_certified="190"),
            L(number="3", sequence=3, contract_sum_to_date="1100", gross_to_date="1150", retention_to_date="60", other_deductions_to_date="0", previous_certified="475", amount_certified="600"),
        ],
        "payments": [L(id="P1", certificate_number="1", amount="285"), L(id="P2", certificate_number="2", amount="190.01"),
                     L(id="P4", certificate_number="9", amount="50")],
        "funding": {"draws": [L(id="D1", amount="475", certificate_numbers=["1", "2"]), L(id="D2", amount="615", certificate_numbers=["3"])]},
    }


def test_payment_ledger_arithmetic_chain_retention_payments_and_draws(tmp_path: Path, recalc_status: str) -> None:
    cfg = _ledger_cfg()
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
    assert res["formula_reconciliation"]["status"] == recalc_status

    broken = {k: v for k, v in cfg.items() if k not in ("payments", "funding")}
    broken["retention_policy"] = {"limit": {"type": F("none")}}
    broken["certificates"] = [cfg["certificates"][0], {**cfg["certificates"][1], "previous_certified": "280", "amount_certified": "195"},
                              {**cfg["certificates"][2], "sequence": 5}]
    b = _run(LEDGER, broken, tmp_path, "ledger_broken")
    assert "CHAIN_BREAK" in _types(b) and "CERTIFICATE_GAP" in _types(b) and b["payments_checked"] is False
    assert _run(LEDGER, {**broken, "certificates": []}, tmp_path, "ledger_empty", expect=3)["ask_now"]["field"] == "certificates"


# ------------------------------------------------------------------ capex-feasibility-cashflow
def _capex_cfg() -> dict:
    return {
        "rounding": MONEY,
        "construction_months": F(4),
        "employer_contingency_pct": F("0"),
        "contingency_drawdown_basis": F("not_drawn_in_forecast", ENG),
        "advance_payment_pct": F("10"),
        "advance_recovery": {"rate_pct": F("10"), "start_after_cumulative_progress_pct": F("0")},
        "retention_pct": F("5"),
        "retention_limit_pct": F("3"),
        "retention_release_schedule": F([{"month_after_completion": 1, "pct": "50"}, {"month_after_completion": 12, "pct": "50"}]),
        "capex_packages": [L(code="C1", name="Works", category="Construction", amount="100000")],
        "monthly_progress_pct": F(["10", "40", "40", "10"], {"type": "document", "file": "Programme_revB.pdf", "locator": "Cash-flow forecast, p.3"}),
    }


def test_capex_explicit_profile_retention_cap_and_split_release(tmp_path: Path) -> None:
    res = _run(CAPEX, _capex_cfg(), tmp_path, "capex")
    draws = [Decimal(d["amount"]) for d in res["monthly_drawdowns"]]
    # advance 10000; M1 10000-1000-500; M2 40000-4000-2000; M3 40000-4000-500 (cap 3000 reached); M4 10000-1000-0; releases 1500 + 1500
    assert draws == [Decimal(x) for x in ("10000.00", "8500.00", "34000.00", "35500.00", "9000.00", "1500.00", "1500.00")]
    assert sum(draws) == Decimal("100000.00")
    assert res["retention_held_at_completion"] == "3000.00" and res["flags"] == []
    assert any(p["field"] == "monthly_progress_pct" for p in res["provenance"])
    no_profile = {k: v for k, v in _capex_cfg().items() if k != "monthly_progress_pct"}
    assert _run(CAPEX, no_profile, tmp_path, "capex_noprofile", expect=3)["ask_now"]["field"] == "monthly_progress_pct"
    bad = _capex_cfg()
    bad["monthly_progress_pct"] = F(["10", "40", "40", "9"])
    assert _run(CAPEX, bad, tmp_path, "capex_bad", expect=3)["ask_now"]["field"] == "monthly_progress_pct"


def test_capex_advance_not_recovered_is_flagged_not_swept(tmp_path: Path) -> None:
    cfg = _capex_cfg()
    cfg["advance_recovery"] = {"rate_pct": F("10"), "start_after_cumulative_progress_pct": F("50")}
    res = _run(CAPEX, cfg, tmp_path, "capex_adv")
    # recovery starts after 50% cumulative: months 3 and 4 recover 4000 + 1000 = 5000 of 10000
    assert res["advance_recovered_by_completion"] == "5000.00"
    assert [f["type"] for f in res["flags"]] == ["ADVANCE_NOT_FULLY_RECOVERED_BY_COMPLETION"]
    assert Decimal(res["total_drawn"]) == Decimal("105000.00")


def test_capex_profile_from_projected_amounts_never_from_a_rounded_percent_row(tmp_path: Path) -> None:
    # A real projected-spending report prints a 2-dp "% of bid" row that adds to 99.99: it is refused, and the money row
    # (shares of its own total, exactly) is used; cumulative rounding: 33.33, 66.67 - 33.33 = 33.34, 100.00 - 66.67 = 33.33.
    cfg = {k: v for k, v in _capex_cfg().items() if k != "monthly_progress_pct"}
    cfg.update({"construction_months": F(3), "advance_payment_pct": F("0"), "retention_pct": F("0"),
                "capex_packages": [L(code="C1", name="Works", amount="100.00")]})
    del cfg["advance_recovery"], cfg["retention_limit_pct"], cfg["retention_release_schedule"]
    bad = {**cfg, "monthly_progress_pct": F(["33.33", "33.33", "33.33"])}
    assert _run(CAPEX, bad, tmp_path, "capex_pctrow", expect=3)["ask_now"]["field"] == "monthly_progress_pct"
    res = _run(CAPEX, {**cfg, "monthly_progress_amounts": F(["1", "1", "1"])}, tmp_path, "capex_amounts")
    assert [d["amount"] for d in res["monthly_drawdowns"]] == ["0.00", "33.33", "33.34", "33.33"]


# ------------------------------------------------------------------ award-governance-gate
def _gate_cfg() -> dict:
    return {
        "approved_package_budget": F("1000000.00"),
        "recommended_award_amount": F("950000"),
        "compliant_bidders_count": F(4),
        "min_compliant_bidders": F(3, ENG),
        "performance_security_pct": F("10"),
        "min_performance_security_pct": F("10"),
        "front_loading_flagged": F(False),
        "unbalanced_items_count": F(0),
        "lowest_compliant_bid_amount": F("950000"),
    }


def test_award_gate_has_no_policy_defaults(tmp_path: Path) -> None:
    res = _run(GATE, _gate_cfg(), tmp_path, "gate", out=False)
    assert res["governance_decision"] == "APPROVED_UNCONDITIONAL" and res["budget_variance_amount"] == "-50000.00"
    for k in ("min_compliant_bidders", "min_performance_security_pct"):
        cfg = _gate_cfg()
        del cfg[k]
        env = _run(GATE, cfg, tmp_path, f"gate_no_{k}", expect=3, out=False)
        assert env["missing_count"] == 1 and env["ask_now"]["field"] == k


# ------------------------------------------------------------------ EITL: remove each Fact -> exactly that question
def _drop(cfg: dict, path: str) -> dict:
    c = copy.deepcopy(cfg)
    cur = c
    parts = path.split(".")
    for p in parts[:-1]:
        cur = cur[p]
    del cur[parts[-1]]
    return c


FACT_CASES = [
    (IPC, _ipc_cfg, ["rounding.minor_unit_decimals", "rounding.mode", "rounding.line_amounts", "rounding.percentage_amounts", "contract.original_contract_sum", "previous_certificates_total",
                     "overrun_alert_pct", "retention.rate_pct", "retention.basis", "retention.limit.type", "retention.limit.value",
                     "retention.previous_retention_held", "advance_payment", "vat"], True),
    (FA, _fa_cfg, ["rounding.mode", "contract.original_contract_sum", "final_amount_basis", "final_payment.previous_certificates_total",
                   "final_payment.retention_still_held"], True),
    (CCB, _ccb_cfg, ["rounding.minor_unit_decimals", "contract.original_contract_sum", "contingency.basis", "contingency.value",
                     "cumulative_growth_limit_pct", "escalation_rules", "near_limit_band_pct"], True),
    (LEDGER, _ledger_cfg, ["rounding.mode", "contract.original_contract_sum", "retention_policy.limit.type", "retention_policy.limit.value"], True),
    (CAPEX, _capex_cfg, ["rounding.mode", "construction_months", "employer_contingency_pct", "contingency_drawdown_basis", "advance_payment_pct",
                         "advance_recovery.rate_pct", "advance_recovery.start_after_cumulative_progress_pct", "retention_pct", "retention_limit_pct",
                         "retention_release_schedule", "monthly_progress_pct"], True),
    (TER, lambda: _ter_cfg("line"), ["rounding.minor_unit_decimals", "provisional_sum_total", "arithmetic_correction_rule",
                                     "unbalanced_reference", "unbalanced_rate_ratio_limit", "unbalanced_low_ratio_limit",
                                     "frontload_share_delta_limit_pct", "early_stage_item_ids", "abnormally_low_pct_of_pte"], True),
    (NRM, _nrm_cfg, ["rounding.mode", "gifa_m2", "markup_rounding_decimals"], True),
    (GATE, _gate_cfg, list(_gate_cfg().keys()), False),
]


@pytest.mark.parametrize("engine, make, fields, has_out", FACT_CASES, ids=[c[0].split("/")[-1] for c in FACT_CASES])
def test_removing_each_fact_stops_and_asks_for_exactly_that_fact(tmp_path: Path, engine: str, make: Any, fields: list[str], has_out: bool) -> None:
    for i, field in enumerate(fields):
        env = _run(engine, _drop(make(), field), tmp_path, f"drop{i}", expect=3, out=has_out)
        assert env["status"] == "NEEDS_ENGINEER" and env["missing_count"] == 1, (field, env["missing"])
        assert env["ask_now"]["field"] == field
        assert env["ask_now"]["question_en"] and env["ask_now"]["question_ar"]


@pytest.mark.parametrize("engine, make, fields, has_out", FACT_CASES, ids=[c[0].split("/")[-1] for c in FACT_CASES])
def test_a_bare_value_without_provenance_is_never_accepted(tmp_path: Path, engine: str, make: Any, fields: list[str], has_out: bool) -> None:
    cfg = copy.deepcopy(make())  # MONEY and the policy dicts are shared module constants
    path = fields[0].split(".")
    cur = cfg
    for p in path[:-1]:
        cur = cur[p]
    cur[path[-1]] = cur[path[-1]]["value"]  # strip the citation, keep the number
    env = _run(engine, cfg, tmp_path, "bare", expect=3, out=has_out)
    assert env["ask_now"]["field"] == fields[0] and "without provenance" in env["missing"][0]["reason"]
