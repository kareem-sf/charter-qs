#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""Employer Board Award Governance Gate over PQS Tender Evaluation Report vs Approved CapEx."""

from __future__ import annotations

import argparse
import json
import sys
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_excel_engine import to_decimal  # noqa: E402


def verify_governance(cfg_path: Path) -> dict[str, Any]:
    cfg = json.loads(cfg_path.read_text(encoding="utf-8-sig"))
    approved_budget = to_decimal(cfg.get("approved_package_budget"))
    recommended_bid = to_decimal(cfg.get("recommended_award_amount"))
    compliant_bidders_cnt = int(cfg.get("compliant_bidders_count") or 0)
    perf_bond_pct = to_decimal(cfg.get("performance_security_pct"))
    front_loaded = bool(cfg.get("front_loading_flagged", False))
    unbalanced_cnt = int(cfg.get("unbalanced_items_count") or 0)
    # Governance thresholds are policy, so they are explicit inputs with conventional defaults.
    min_bidders = int(cfg.get("min_compliant_bidders", 3))
    min_security_pct = to_decimal(cfg.get("min_performance_security_pct", "10"))
    assumptions: list[str] = []
    if "min_compliant_bidders" not in cfg:
        assumptions.append("MIN_COMPLIANT_BIDDERS_DEFAULT_3: cite the procurement policy threshold.")
    if "min_performance_security_pct" not in cfg:
        assumptions.append("MIN_PERFORMANCE_SECURITY_DEFAULT_10_PCT: cite the ITB / conditions of contract (US public works often require 100% bonds).")
    if cfg.get("compliant_bidders_count") is None:
        assumptions.append("COMPLIANT_BIDDERS_COUNT_NOT_GIVEN: treated as 0; take it from the tender evaluation report.")
    lowest = to_decimal(cfg.get("lowest_compliant_bid_amount"))

    if approved_budget is None or recommended_bid is None or perf_bond_pct is None or min_security_pct is None:
        print("[FAIL] Zero-Assumption Gate: approved_package_budget, recommended_award_amount, and performance_security_pct required.", file=sys.stderr)
        sys.exit(3)
    if approved_budget <= Decimal("0") or recommended_bid <= Decimal("0"):
        print("[FAIL] Zero-Assumption Gate: approved_package_budget and recommended_award_amount must be positive.", file=sys.stderr)
        sys.exit(3)

    budget_delta = recommended_bid - approved_budget
    budget_var_pct = (budget_delta / approved_budget * Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    conditions: list[str] = []
    if budget_delta > Decimal("0"):
        conditions.append(f"BUDGET_OVERRUN: Award exceeds approved package budget by {budget_delta} (+{budget_var_pct}%) — Board virement/contingency release required.")
    if compliant_bidders_cnt < min_bidders:
        conditions.append(f"LOW_COMPETITION_ALERT: Only {compliant_bidders_cnt} compliant bidder(s) — record procurement justification.")
    if front_loaded or unbalanced_cnt > 0:
        conditions.append(f"UNBALANCED_BID_SAFEGUARD: {unbalanced_cnt} unbalanced rates / front-loading detected — require enhanced Performance Security or cap interim advance under FIDIC 14.2.")
    if lowest is not None and recommended_bid > lowest:
        conditions.append(f"NOT_LOWEST_COMPLIANT_BID: Recommended award exceeds the lowest compliant corrected bid {lowest} by {recommended_bid - lowest}; record the value-for-money justification.")
    if perf_bond_pct < min_security_pct:
        conditions.append(f"SECURITY_BELOW_MINIMUM: Performance security is {perf_bond_pct}% (< required {min_security_pct}%).")

    decision = "APPROVED_UNCONDITIONAL" if not conditions else ("CONDITIONAL_BOARD_APPROVAL" if budget_delta <= Decimal("0") else "REQUIRES_BUDGET_VIREMENT_OR_VE")
    return {
        "status": "ok",
        "governance_decision": decision,
        "approved_package_budget": str(approved_budget),
        "recommended_award_amount": str(recommended_bid),
        "budget_variance_amount": str(budget_delta),
        "budget_variance_pct": str(budget_var_pct),
        "governance_conditions": conditions,
        "thresholds_applied": {
            "min_compliant_bidders": min_bidders,
            "min_performance_security_pct": str(min_security_pct),
        },
        "assumptions_flagged": assumptions,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Run Employer Board Award Governance Check.")
    parser.add_argument("--config-json", required=True)
    args = parser.parse_args()
    print(json.dumps(verify_governance(Path(args.config_json)), ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
