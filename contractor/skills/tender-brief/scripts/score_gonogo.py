#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""Deterministic EITL Go/No-Go Tender Scorer & Audit Recorder.

Refuses to compute a recommendation if any required Engineer-in-the-Loop (EITL)
internal contractor input is missing — strictly preventing LLM assumptions.
"""

from __future__ import annotations

import argparse
import json
import sys
from decimal import Decimal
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

SCORE_MAP = {
    "eligibility_fit": {"PASS": 30, "JV_REQUIRED": 18, "FAIL_DISQUALIFIER": 0},
    "bonding_and_cashflow": {"STRONG": 25, "TIGHT_FINANCING_COST": 14, "BLOCKED": 0},
    "bidding_time_capacity": {"SUFFICIENT": 20, "EXTENSION_NEEDED": 11, "IMPOSSIBLE": 0},
    "execution_and_client": {"FAVORABLE": 25, "NEUTRAL_FIRST_TIME": 16, "HIGH_RISK": 5},
}


def evaluate_gonogo(payload: dict[str, Any], db_path: Path | None = None) -> dict[str, Any]:
    if payload.get("critical_docs_missing"):
        return {
            "status": "ok",
            "verdict": "HOLD - INSUFFICIENT FACTS",
            "score": None,
            "conditions": payload.get("missing_docs_list", []),
            "rationale": "Critical tender documents are missing and Engineer chose to hold until received.",
        }

    eitl_answers = payload.get("eitl_answers") or {}
    missing_keys = [k for k in REQUIRED_EITL_KEYS if k not in eitl_answers]
    if missing_keys:
        print(
            f"[FAIL] Zero-Assumption Violation: Missing confirmed EITL engineer answers for {missing_keys}",
            file=sys.stderr,
        )
        sys.exit(3)

    conditions: list[str] = list(payload.get("custom_conditions") or [])
    hard_blockers: list[str] = []

    if eitl_answers["eligibility_fit"] == "FAIL_DISQUALIFIER":
        hard_blockers.append("Mandatory pre-qualification/classification requirement not met and no JV partner.")
    if eitl_answers["bonding_and_cashflow"] == "BLOCKED":
        hard_blockers.append("Bank bonding limit or project cash-flow deficit exceeds company threshold.")
    if eitl_answers["bidding_time_capacity"] == "IMPOSSIBLE":
        hard_blockers.append("Insufficient estimating window to produce a safe commercial bid.")

    if eitl_answers["eligibility_fit"] == "JV_REQUIRED":
        conditions.append("Subject to signing binding Joint Venture / Consortium agreement prior to submission.")
    if eitl_answers["bonding_and_cashflow"] == "TIGHT_FINANCING_COST":
        conditions.append("Include negative cash-flow financing charges inside Preliminaries / Mark-up.")
    if eitl_answers["bidding_time_capacity"] == "EXTENSION_NEEDED":
        conditions.append("Submit immediate formal request for tender closing date extension.")

    total_score = sum(SCORE_MAP[k][eitl_answers[k]] for k in REQUIRED_EITL_KEYS)

    if hard_blockers:
        verdict = "NO-GO"
    elif total_score >= 78 and not conditions:
        verdict = "GO"
    elif total_score >= 52:
        verdict = "CONDITIONAL GO"
    else:
        verdict = "NO-GO"

    if db_path and db_path.exists():
        db = TenderGraphDB(db_path)
        for k in REQUIRED_EITL_KEYS:
            db.record_eitl_decision("tender-brief", k, f"EITL Gate: {k}", str(eitl_answers[k]))
        db.record_eitl_decision("tender-brief", "final_verdict", "Go/No-Go Adjudication", verdict)
        db.close()

    return {
        "status": "ok",
        "verdict": verdict,
        "weighted_score_out_of_100": str(Decimal(total_score)),
        "hard_disqualifiers": hard_blockers,
        "conditions_for_proceeding": conditions,
        "confirmed_engineer_inputs": eitl_answers,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Score Tender Go/No-Go strictly from confirmed EITL facts.")
    parser.add_argument("--input-json", required=True, help="JSON file containing confirmed eitl_answers")
    parser.add_argument("--db", help="Optional path to tender_graph.db to persist EITL audit trail")
    args = parser.parse_args()

    data = json.loads(Path(args.input_json).read_text(encoding="utf-8-sig"))
    res = evaluate_gonogo(data, Path(args.db) if args.db else None)
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
