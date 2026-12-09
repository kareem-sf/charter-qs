#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""Employer Board Award Governance Gate over PQS Tender Evaluation Report vs Approved CapEx (100% Pure Stdlib)."""

from __future__ import annotations

import argparse
import json
import re
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_core_math import quantize_dec, resolve_currency_decimals, to_decimal  # noqa: E402

_STRICT_INT_RE = re.compile(r"^[+-]?\d+$")


def _parse_strict_int(val: Any, field_name: str, *, min_val: int = 0) -> int:
    """Parse an exact integer (rejecting None, bool, float, and decimal strings like '3.0' or '3.5')."""
    if val is None or isinstance(val, (bool, float)):
        print(
            f"[FAIL] Zero-Assumption Gate: '{field_name}'={val!r} must be an exact integer >= {min_val}.",
            file=sys.stderr,
        )
        sys.exit(3)
    if isinstance(val, int):
        iv = val
    elif isinstance(val, str):
        s = val.strip()
        if not _STRICT_INT_RE.fullmatch(s):
            print(
                f"[FAIL] Zero-Assumption Gate: '{field_name}'={val!r} must be an exact integer >= {min_val}.",
                file=sys.stderr,
            )
            sys.exit(3)
        iv = int(s)
    else:
        print(
            f"[FAIL] Zero-Assumption Gate: '{field_name}'={val!r} must be an exact integer >= {min_val}.",
            file=sys.stderr,
        )
        sys.exit(3)

    if iv < min_val:
        print(
            f"[FAIL] Zero-Assumption Gate: '{field_name}'={iv} must be >= {min_val}.",
            file=sys.stderr,
        )
        sys.exit(3)
    return iv


def verify_governance(cfg_path: Path) -> dict[str, Any]:
    cfg = json.loads(cfg_path.read_text(encoding="utf-8-sig"))
    if not isinstance(cfg, dict):
        print("[FAIL] Governance config JSON must be an object.", file=sys.stderr)
        sys.exit(3)

    currency_raw = cfg.get("currency")
    currency = str(currency_raw).strip().upper() if currency_raw is not None and str(currency_raw).strip() else None
    try:
        dp = resolve_currency_decimals(currency, cfg.get("currency_decimals"))
    except ValueError as exc:
        print(f"[FAIL] Invalid currency precision configuration: {exc}", file=sys.stderr)
        sys.exit(3)

    if "compliant_bidders_count" not in cfg:
        print("[FAIL] Zero-Assumption Gate: 'compliant_bidders_count' is explicitly required.", file=sys.stderr)
        sys.exit(3)
    compliant_bidders_cnt = _parse_strict_int(cfg.get("compliant_bidders_count"), "compliant_bidders_count", min_val=0)
    min_bidders = _parse_strict_int(cfg.get("min_compliant_bidders", 3), "min_compliant_bidders", min_val=1)
    unbalanced_cnt = _parse_strict_int(cfg.get("unbalanced_items_count", 0), "unbalanced_items_count", min_val=0)
    unpriced_cnt = _parse_strict_int(cfg.get("unpriced_items_count", 0), "unpriced_items_count", min_val=0)

    raw_fl = cfg.get("front_loading_flagged", False)
    if not isinstance(raw_fl, bool):
        print("[FAIL] 'front_loading_flagged' must be a boolean.", file=sys.stderr)
        sys.exit(3)
    front_loaded = raw_fl

    approved_budget_raw = to_decimal(cfg.get("approved_package_budget"))
    recommended_bid_raw = to_decimal(cfg.get("recommended_award_amount"))
    perf_bond_pct = to_decimal(cfg.get("performance_security_pct")) if "performance_security_pct" in cfg else None
    min_security_pct = to_decimal(cfg.get("min_performance_security_pct", "10"))

    if approved_budget_raw is None or recommended_bid_raw is None or perf_bond_pct is None or min_security_pct is None:
        print(
            "[FAIL] Zero-Assumption Gate: approved_package_budget, recommended_award_amount, "
            "and performance_security_pct are required.",
            file=sys.stderr,
        )
        sys.exit(3)

    if approved_budget_raw <= Decimal("0") or recommended_bid_raw <= Decimal("0"):
        print(
            "[FAIL] Zero-Assumption Gate: approved_package_budget and recommended_award_amount must be positive.",
            file=sys.stderr,
        )
        sys.exit(3)

    if not (Decimal("0") <= perf_bond_pct <= Decimal("100")) or not (
        Decimal("0") <= min_security_pct <= Decimal("100")
    ):
        print(
            "[FAIL] Zero-Assumption Gate: performance_security_pct and min_performance_security_pct must be between 0 and 100.",
            file=sys.stderr,
        )
        sys.exit(3)

    approved_budget = quantize_dec(approved_budget_raw, dp)
    recommended_bid = quantize_dec(recommended_bid_raw, dp)
    if approved_budget <= Decimal("0") or recommended_bid <= Decimal("0"):
        print("[FAIL] Quantized budget and award amounts must be positive.", file=sys.stderr)
        sys.exit(3)

    budget_delta = quantize_dec(recommended_bid - approved_budget, dp)
    budget_var_pct = quantize_dec(budget_delta / approved_budget * Decimal("100"), 2)

    clause_ref = (
        str(cfg.get("unbalanced_clause_ref") or cfg.get("contract_framework") or "FIDIC 14.2").strip()
        or "FIDIC 14.2"
    )

    completeness_raw = cfg.get("priced_completeness")
    completeness_status = (
        str(completeness_raw).strip().upper() if completeness_raw is not None and str(completeness_raw).strip() else "COMPLETE"
    )
    is_incomplete = completeness_status != "COMPLETE" or unpriced_cnt > 0

    conditions: list[str] = []
    if is_incomplete:
        conditions.append(
            f"INCOMPLETE_TENDER_BLOCK: Recommended tender completeness is '{completeness_status}' "
            f"(unpriced_items_count={unpriced_cnt}) — incomplete bids cannot be awarded."
        )
    if budget_delta > Decimal("0"):
        conditions.append(
            f"BUDGET_OVERRUN: Award exceeds approved package budget by {budget_delta} (+{budget_var_pct}%) — "
            "Board virement/contingency release required."
        )
    if compliant_bidders_cnt < min_bidders:
        conditions.append(
            f"LOW_COMPETITION_ALERT: Only {compliant_bidders_cnt} compliant bidder(s) — record procurement justification."
        )
    if front_loaded or unbalanced_cnt > 0:
        conditions.append(
            f"UNBALANCED_BID_SAFEGUARD: {unbalanced_cnt} unbalanced rates / front-loading detected — "
            f"require enhanced Performance Security or cap interim advance under {clause_ref}."
        )
    if perf_bond_pct < min_security_pct:
        conditions.append(
            f"SECURITY_BELOW_MINIMUM: Performance security is {perf_bond_pct}% (< required {min_security_pct}%)."
        )

    if is_incomplete:
        decision = "REJECTED_INCOMPLETE_TENDER"
    elif not conditions:
        decision = "APPROVED_UNCONDITIONAL"
    elif budget_delta <= Decimal("0"):
        decision = "CONDITIONAL_BOARD_APPROVAL"
    else:
        decision = "REQUIRES_BUDGET_VIREMENT_OR_VE"

    return {
        "status": "ok",
        "governance_decision": decision,
        "currency": currency,
        "currency_decimals": dp,
        "contract_clause_applied": clause_ref,
        "approved_package_budget": str(approved_budget),
        "recommended_award_amount": str(recommended_bid),
        "budget_variance_amount": str(budget_delta),
        "budget_variance_pct": str(budget_var_pct),
        "governance_conditions": conditions,
        "thresholds_applied": {
            "min_compliant_bidders": min_bidders,
            "min_performance_security_pct": str(min_security_pct),
        },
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
