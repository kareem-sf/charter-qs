#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""Deterministic EITL Go/No-Go Tender Scorer & Audit Recorder.

Refuses to compute a recommendation if any required Engineer-in-the-Loop (EITL)
internal contractor input is missing or invalid — strictly preventing LLM assumptions.
"""

from __future__ import annotations

import argparse
import json
import sys
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_graph_db import TenderGraphDB  # noqa: E402

REQUIRED_EITL_KEYS = (
    "eligibility_fit",       # PASS | JV_REQUIRED | FAIL_DISQUALIFIER
    "bonding_and_cashflow",  # STRONG | TIGHT_FINANCING_COST | BLOCKED
    "bidding_time_capacity", # SUFFICIENT | EXTENSION_NEEDED | IMPOSSIBLE
    "execution_and_client",  # FAVORABLE | NEUTRAL_FIRST_TIME | HIGH_RISK
)

DEFAULT_SCORE_MAP: dict[str, dict[str, Decimal]] = {
    "eligibility_fit": {"PASS": Decimal("30"), "JV_REQUIRED": Decimal("18"), "FAIL_DISQUALIFIER": Decimal("0")},
    "bonding_and_cashflow": {"STRONG": Decimal("25"), "TIGHT_FINANCING_COST": Decimal("14"), "BLOCKED": Decimal("0")},
    "bidding_time_capacity": {"SUFFICIENT": Decimal("20"), "EXTENSION_NEEDED": Decimal("11"), "IMPOSSIBLE": Decimal("0")},
    "execution_and_client": {"FAVORABLE": Decimal("25"), "NEUTRAL_FIRST_TIME": Decimal("16"), "HIGH_RISK": Decimal("5")},
}


def _to_policy_dec(val: Any, label: str) -> Decimal:
    try:
        d = Decimal(str(val))
        if not d.is_finite():
            raise ValueError(label)
        return d
    except (InvalidOperation, ValueError):
        print(f"[INVALID_SCORING_POLICY] Invalid numeric value for '{label}': {val!r}", file=sys.stderr)
        sys.exit(3)


def _build_effective_score_map(policy_weights: Any) -> dict[str, dict[str, Decimal]]:
    eff: dict[str, dict[str, Decimal]] = {
        k: dict(opts) for k, opts in DEFAULT_SCORE_MAP.items()
    }
    if not isinstance(policy_weights, dict):
        return eff

    for k, custom in policy_weights.items():
        if k not in eff:
            continue
        if isinstance(custom, dict):
            eff[k] = {
                str(opt_name).strip(): _to_policy_dec(opt_score, f"weights.{k}.{opt_name}")
                for opt_name, opt_score in custom.items()
            }
        else:
            # Numeric max-weight override: scale default option scores proportionally
            target_max = _to_policy_dec(custom, f"weights.{k}")
            base_max = max(DEFAULT_SCORE_MAP[k].values())
            if base_max > Decimal("0"):
                eff[k] = {
                    opt_name: (opt_score * target_max / base_max).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
                    for opt_name, opt_score in DEFAULT_SCORE_MAP[k].items()
                }
    return eff


def _localize_verdict(canonical: str, verdict_labels: dict[str, Any]) -> str:
    if not isinstance(verdict_labels, dict) or not verdict_labels:
        return canonical
    candidates = [
        canonical,
        canonical.replace(" ", "_"),
        canonical.replace("-", "_"),
        canonical.replace(" ", "_").replace("-", "_"),
    ]
    if canonical.startswith("HOLD"):
        candidates.append("HOLD")
    for key in candidates:
        if key in verdict_labels and str(verdict_labels[key]).strip():
            return str(verdict_labels[key]).strip()
    return canonical


def _format_score(val: Decimal) -> str:
    q = val.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    if q == q.to_integral_value():
        return str(int(q))
    return str(q.normalize())


def _persist_decision_to_db(
    db_path: Path | None,
    eitl_answers: dict[str, Any],
    canonical_verdict: str,
    display_verdict: str,
) -> None:
    if not db_path:
        return
    db = TenderGraphDB(db_path)
    try:
        for k in REQUIRED_EITL_KEYS:
            if k in eitl_answers:
                db.record_eitl_decision("tender-brief", k, f"EITL Gate: {k}", str(eitl_answers[k]))
        verdict_val = display_verdict if display_verdict == canonical_verdict else f"{canonical_verdict} ({display_verdict})"
        db.record_eitl_decision("tender-brief", "final_verdict", "Go/No-Go Adjudication", verdict_val)
    finally:
        db.close()


def evaluate_gonogo(payload: dict[str, Any], db_path: Path | None = None) -> dict[str, Any]:
    verdict_labels: dict[str, Any] = payload.get("verdict_labels") or {}
    eitl_answers: dict[str, Any] = payload.get("eitl_answers") or {}

    if bool(payload.get("critical_docs_missing") or payload.get("hold_insufficient_facts")):
        canonical_hold = "HOLD - INSUFFICIENT FACTS"
        disp_hold = _localize_verdict(canonical_hold, verdict_labels)
        _persist_decision_to_db(db_path, eitl_answers, canonical_hold, disp_hold)
        hold_conditions = (
            payload.get("missing_docs_list")
            if "missing_docs_list" in payload
            else (payload.get("custom_conditions") or payload.get("notes") or [])
        )
        res_hold: dict[str, Any] = {
            "status": "ok",
            "verdict": disp_hold,
            "score": None,
            "weighted_score_out_of_100": None,
            "conditions": hold_conditions,
            "rationale": "Critical tender documents are missing and Engineer chose to hold until received.",
        }
        if disp_hold != canonical_hold:
            res_hold["canonical_verdict"] = canonical_hold
        return res_hold

    missing_keys = [k for k in REQUIRED_EITL_KEYS if k not in eitl_answers or eitl_answers[k] in (None, "")]
    if missing_keys:
        print(
            f"[FAIL] Zero-Assumption Violation: Missing confirmed EITL engineer answers for {missing_keys}",
            file=sys.stderr,
        )
        sys.exit(3)

    policy: dict[str, Any] = payload.get("scoring_policy") or {}
    score_map = _build_effective_score_map(policy.get("weights"))
    go_min_score = _to_policy_dec(policy.get("go_min_score", 78), "go_min_score")
    conditional_min_score = _to_policy_dec(policy.get("conditional_min_score", 55), "conditional_min_score")

    normalized_answers: dict[str, str] = {}
    for k in REQUIRED_EITL_KEYS:
        raw_ans = str(eitl_answers[k]).strip()
        allowed_map = score_map[k]
        if raw_ans not in allowed_map:
            print(
                f"[INVALID_EITL_OPTION] Invalid option {eitl_answers[k]!r} for criterion '{k}'. "
                f"Allowed options: {sorted(allowed_map.keys())}",
                file=sys.stderr,
            )
            sys.exit(3)
        normalized_answers[k] = raw_ans

    informational_notes: list[str] = [
        str(n) for n in (payload.get("custom_conditions") or payload.get("notes") or []) if str(n).strip()
    ]
    explicit_mitigation_required = bool(payload.get("mitigation_conditions_required", False))
    mitigation_conditions: list[str] = []
    hard_blockers: list[str] = []

    if normalized_answers["eligibility_fit"] == "FAIL_DISQUALIFIER":
        hard_blockers.append("Mandatory pre-qualification/classification requirement not met and no JV partner.")
    if normalized_answers["bonding_and_cashflow"] == "BLOCKED":
        hard_blockers.append("Bank bonding limit or project cash-flow deficit exceeds company threshold.")
    if normalized_answers["bidding_time_capacity"] == "IMPOSSIBLE":
        hard_blockers.append("Insufficient estimating window to produce a safe commercial bid.")

    if normalized_answers["eligibility_fit"] == "JV_REQUIRED":
        mitigation_conditions.append("Subject to signing binding Joint Venture / Consortium agreement prior to submission.")
    if normalized_answers["bonding_and_cashflow"] == "TIGHT_FINANCING_COST":
        mitigation_conditions.append("Include negative cash-flow financing charges inside Preliminaries / Mark-up.")
    if normalized_answers["bidding_time_capacity"] == "EXTENSION_NEEDED":
        mitigation_conditions.append("Submit immediate formal request for tender closing date extension.")

    total_score = Decimal("0")
    has_weak_criterion = False
    for k in REQUIRED_EITL_KEYS:
        ans = normalized_answers[k]
        crit_score = score_map[k][ans]
        crit_max = max(score_map[k].values()) if score_map[k] else Decimal("0")
        total_score += crit_score
        if crit_max > Decimal("0") and (crit_score <= crit_max * Decimal("0.5")):
            has_weak_criterion = True

    requires_conditional_downgrade = (
        bool(mitigation_conditions)
        or explicit_mitigation_required
        or has_weak_criterion
    )

    all_conditions = [*mitigation_conditions, *informational_notes]

    if hard_blockers:
        canonical_verdict = "NO-GO"
    elif total_score >= go_min_score and not requires_conditional_downgrade:
        canonical_verdict = "GO"
    elif total_score >= conditional_min_score:
        canonical_verdict = "CONDITIONAL GO"
    else:
        canonical_verdict = "NO-GO"

    display_verdict = _localize_verdict(canonical_verdict, verdict_labels)
    _persist_decision_to_db(db_path, normalized_answers, canonical_verdict, display_verdict)

    out: dict[str, Any] = {
        "status": "ok",
        "verdict": display_verdict,
        "weighted_score_out_of_100": _format_score(total_score),
        "hard_disqualifiers": hard_blockers,
        "conditions_for_proceeding": all_conditions,
        "confirmed_engineer_inputs": normalized_answers,
        "thresholds_applied": {
            "go_min_score": _format_score(go_min_score),
            "conditional_min_score": _format_score(conditional_min_score),
        },
    }
    if display_verdict != canonical_verdict:
        out["canonical_verdict"] = canonical_verdict
    return out


def main() -> None:
    parser = argparse.ArgumentParser(description="Score Tender Go/No-Go strictly from confirmed EITL facts.")
    parser.add_argument("--input-json", required=True, help="JSON file containing confirmed eitl_answers")
    parser.add_argument("--db", help="Optional path to tender_graph.db to persist EITL audit trail")
    args = parser.parse_args()

    in_path = Path(args.input_json)
    if not in_path.exists():
        print(f"[FAIL] Input JSON not found: {in_path}", file=sys.stderr)
        sys.exit(2)
    data = json.loads(in_path.read_text(encoding="utf-8-sig"))
    res = evaluate_gonogo(data, Path(args.db) if args.db else None)
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
