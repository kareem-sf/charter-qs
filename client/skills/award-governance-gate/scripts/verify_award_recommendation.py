#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""Employer Board Award Governance Gate over the PQS Tender Evaluation Report vs the approved budget.

Strict EITL: the budget, the recommended award, the bidder count, the security percentage, the front-loading result and
every policy threshold (minimum compliant bidders, minimum performance security) are Facts cited from the documents or
confirmed by the Engineer. There is no conventional default; a missing threshold exits 3 with one NEEDS_ENGINEER question.
"""

from __future__ import annotations

import argparse
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_contract_ledger import NOT_APPLIED, FactBook, ask, begin, get_rule, load_config, rule_or_not_applied, run_engine  # noqa: E402

ZERO = Decimal("0")


def read_facts(cfg: dict[str, Any]) -> tuple[FactBook, dict[str, Any]]:
    begin(cfg)
    fb = FactBook(cfg)
    f: dict[str, Any] = {}
    f["budget"] = fb.get("approved_package_budget", ask(
        "approved_package_budget", "What budget did the Employer approve for this package (board minute or CapEx approval)?",
        "ما الميزانية المعتمدة من المالك لهذه الحزمة (محضر مجلس الإدارة أو اعتماد الميزانية الرأسمالية)؟", "budget test"), minimum=Decimal("0.01"))
    f["award"] = fb.get("recommended_award_amount", ask(
        "recommended_award_amount", "What corrected tender sum does the evaluation report recommend for award?",
        "ما قيمة العطاء المصححة الموصى بالترسية عليها في تقرير التقييم؟", "the sum tested against the budget"), minimum=Decimal("0.01"))
    f["bidders"] = fb.get("compliant_bidders_count", ask(
        "compliant_bidders_count", "How many bids were found compliant in the tender evaluation report?",
        "كم عدد العطاءات المستوفية للشروط في تقرير تقييم العطاءات؟", "competition test"), kind="int", minimum=ZERO)
    f["min_bidders"] = get_rule(fb, "min_compliant_bidders", ask(
        "min_compliant_bidders", "What minimum number of compliant bids does the Employer's procurement policy require before award?",
        "ما الحد الأدنى لعدد العطاءات المستوفية الذي تشترطه سياسة المشتريات لدى المالك قبل الترسية؟", "competition threshold"), kind="int", minimum=ZERO)
    f["security"] = fb.get("performance_security_pct", ask(
        "performance_security_pct", "What performance security percentage does the recommended bidder provide (from the contract / bid)?",
        "ما نسبة ضمان حسن التنفيذ التي يقدمها المتقدم الموصى به (من العقد / العطاء)؟", "security test"), kind="percent")
    f["min_security"] = get_rule(fb, "min_performance_security_pct", ask(
        "min_performance_security_pct", "What minimum performance security percentage do the ITB / conditions of contract require?",
        "ما الحد الأدنى لنسبة ضمان حسن التنفيذ المطلوب في تعليمات المناقصين / شروط العقد؟", "security threshold"), kind="percent")
    f["front_loaded"] = fb.get("front_loading_flagged", ask(
        "front_loading_flagged", "Did the tender evaluation report flag the recommended bid as front-loaded (true / false)?",
        "هل أشار تقرير التقييم إلى تحميل أمامي في العطاء الموصى به (نعم / لا)؟", "unbalanced-bid safeguard"), kind="bool")
    f["unbalanced"] = fb.get("unbalanced_items_count", ask(
        "unbalanced_items_count", "How many unbalanced rates did the tender evaluation report list for the recommended bid?",
        "كم عدد الأسعار غير المتوازنة التي أوردها تقرير التقييم للعطاء الموصى به؟", "unbalanced-bid safeguard"), kind="int", minimum=ZERO)
    f["lowest"] = rule_or_not_applied(fb, "lowest_compliant_bid_amount", ask(
        "lowest_compliant_bid_amount", "What is the lowest compliant corrected bid in the evaluation report (or does the award not follow a lowest-price rule)?",
        "ما أقل عطاء مستوف مصحح في تقرير التقييم (أم أن الترسية لا تتبع قاعدة أقل سعر)؟", "value-for-money test"), rule=False, minimum=ZERO)
    # This is an approve / refer gate: every fact here decides the board's decision, so each question is DECISIVE.
    for m in fb.missing:
        m["question"]["impact"] = "DECISIVE"
    return fb, f


def verify_governance(cfg: dict[str, Any]) -> dict[str, Any]:
    fb, f = read_facts(cfg)
    fb.require_complete()
    approved_budget, recommended_bid = f["budget"], f["award"]
    budget_delta = recommended_bid - approved_budget
    budget_var_pct = (budget_delta / approved_budget * Decimal("100")).normalize()

    conditions: list[str] = []
    if budget_delta > ZERO:
        conditions.append(f"BUDGET_OVERRUN: Award exceeds approved package budget by {budget_delta} (+{budget_var_pct}%) - Board virement/contingency release required.")
    if f["bidders"] < f["min_bidders"]:
        conditions.append(f"LOW_COMPETITION_ALERT: Only {f['bidders']} compliant bidder(s) against the policy minimum {f['min_bidders']} - record procurement justification.")
    if f["front_loaded"] or f["unbalanced"] > 0:
        conditions.append(f"UNBALANCED_BID_SAFEGUARD: {f['unbalanced']} unbalanced rates / front-loading detected - require enhanced Performance Security or cap interim advance under FIDIC 14.2.")
    if f["lowest"] != NOT_APPLIED and recommended_bid > f["lowest"]:
        conditions.append(f"NOT_LOWEST_COMPLIANT_BID: Recommended award exceeds the lowest compliant corrected bid {f['lowest']} by {recommended_bid - f['lowest']}; record the value-for-money justification.")
    if f["security"] < f["min_security"]:
        conditions.append(f"SECURITY_BELOW_MINIMUM: Performance security is {f['security']}% (< required {f['min_security']}%).")

    decision = "APPROVED_UNCONDITIONAL" if not conditions else ("CONDITIONAL_BOARD_APPROVAL" if budget_delta <= ZERO else "REQUIRES_BUDGET_VIREMENT_OR_VE")
    return {
        "status": "ok",
        "governance_decision": decision,
        "approved_package_budget": str(approved_budget),
        "recommended_award_amount": str(recommended_bid),
        "budget_variance_amount": str(budget_delta),
        "budget_variance_pct": str(budget_var_pct),
        "governance_conditions": conditions,
        "thresholds_applied": {"min_compliant_bidders": f["min_bidders"], "min_performance_security_pct": str(f["min_security"])},
        "provenance": fb.ledger(),
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Run Employer Board Award Governance Check.")
    parser.add_argument("--config-json", required=True)
    args = parser.parse_args()
    run_engine(verify_governance, load_config(args.config_json))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
