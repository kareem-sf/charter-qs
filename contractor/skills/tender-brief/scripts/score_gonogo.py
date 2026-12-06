#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""Deterministic, fact-gated Go/No-Go bid decision scorer and audit recorder.

Strict EITL rule: no score, weight, threshold or criterion is built into this script. The scorecard (criteria, the
answer options of each criterion, the points of each option, which options are hard blockers and which attach a
condition) and the verdict thresholds come from the company's bid policy document (cited) or are confirmed once by
the Engineer. Each criterion answer is a separate Engineer-confirmed Fact. Missing Facts exit 3 with a
NEEDS_ENGINEER envelope whose `ask_now` is the single next question.

Input (`--input-json`):
    {"hold_for_missing_documents": {"value": false, "source": {...}},   # optional; true -> HOLD
     "bid_policy": {
        "scorecard": {"value": {"criteria": [
            {"key": "eligibility_fit", "question_en": "...", "question_ar": "...",
             "options": {"PASS": {"points": ...}, "JV_REQUIRED": {"points": ..., "condition": "..."},
                         "FAIL_DISQUALIFIER": {"points": ..., "hard_blocker": "..."}}}, ...]},
                      "source": {"type": "document", "file": "Bid_Policy.pdf", "locator": "Section 3, Table 2"}},
        "verdict_thresholds": {"value": {"go_min_score": ..., "go_requires_no_conditions": true,
                                         "conditional_go_min_score": ...}, "source": {...}}},
     "answers": {"eligibility_fit": {"value": "PASS", "source": {"type": "engineer", ...}}, ...}}
"""

from __future__ import annotations

import argparse
import json
import sys
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_eitl import FactBook, NeedsEngineer, Question, emit_needs_engineer  # noqa: E402
from qs_graph_db import TenderGraphDB  # noqa: E402


def _dec(v: Any) -> Decimal | None:
    if isinstance(v, bool) or v is None:
        return None
    try:
        d = Decimal(str(v).strip())
    except (InvalidOperation, ValueError):
        return None
    return d if d.is_finite() else None


def _scorecard_problems(card: Any) -> list[str]:
    if not isinstance(card, dict) or not isinstance(card.get("criteria"), list) or not card["criteria"]:
        return ["scorecard must hold a non-empty 'criteria' list"]
    probs: list[str] = []
    keys: set[str] = set()
    for i, c in enumerate(card["criteria"]):
        if not isinstance(c, dict) or not str(c.get("key") or "").strip():
            probs.append(f"criterion #{i + 1} has no 'key'")
            continue
        if c["key"] in keys:
            probs.append(f"criterion '{c['key']}' appears twice")
        keys.add(c["key"])
        opts = c.get("options")
        if not isinstance(opts, dict) or not opts:
            probs.append(f"criterion '{c['key']}' has no options")
            continue
        for name, o in opts.items():
            if not isinstance(o, dict) or _dec(o.get("points")) is None:
                probs.append(f"option '{c['key']}.{name}' has no numeric 'points'")
    return probs


def evaluate_gonogo(payload: dict[str, Any], db_path: Path | None = None) -> dict[str, Any]:
    """Return the verdict, or raise NeedsEngineer naming the next missing Fact."""
    fb = FactBook(payload)
    if "hold_for_missing_documents" in payload:
        hold = fb.get("hold_for_missing_documents", Question(
            "hold_for_missing_documents", "Gate 1 decision: proceed on the documents received or hold.",
            "Critical tender documents are missing. Proceed on the documents received, or hold until they arrive?",
            "بعض مستندات المناقصة الأساسية غير موجودة. هل نستمر بالمستندات المتاحة أم نتوقف حتى استلامها؟"), kind="bool")
        fb.require_complete()
        if hold:
            return {
                "status": "ok",
                "verdict": "HOLD - INSUFFICIENT FACTS",
                "score": None,
                "conditions": payload.get("missing_docs_list", []),
                "rationale": "Critical tender documents are missing and the Engineer chose to hold until they are received.",
                "provenance": fb.ledger(),
            }

    card = fb.get("bid_policy.scorecard", Question(
        "bid_policy.scorecard",
        "The criteria, answer options, points, hard blockers and conditions of the Go/No-Go decision.",
        "Which Go/No-Go scorecard applies (criteria, options and points)? Please share the company bid policy or confirm one.",
        "ما نموذج تقييم قرار دخول المناقصة المعتمد (المعايير والخيارات والنقاط)؟ يرجى مشاركة سياسة الشركة أو تأكيده."),
        kind="text")
    rules = fb.get("bid_policy.verdict_thresholds", Question(
        "bid_policy.verdict_thresholds",
        "The minimum scores for GO and CONDITIONAL GO, and whether GO requires no attached conditions.",
        "What are the company's verdict thresholds (minimum score for GO and for CONDITIONAL GO; may a GO carry conditions)?",
        "ما حدود القرار المعتمدة لدى الشركة (الحد الأدنى لقرار الدخول وللدخول المشروط، وهل يسمح الدخول بشروط)؟"),
        kind="text")
    fb.require_complete()

    probs = _scorecard_problems(card)
    if not isinstance(rules, dict) or _dec(rules.get("go_min_score")) is None or _dec(rules.get("conditional_go_min_score")) is None \
            or not isinstance(rules.get("go_requires_no_conditions"), bool):
        probs.append("verdict_thresholds needs numeric go_min_score, conditional_go_min_score and boolean go_requires_no_conditions")
    if probs:
        print(f"[FAIL] Bid policy facts are malformed: {probs}", file=sys.stderr)
        sys.exit(2)

    answers: dict[str, str] = {}
    for c in card["criteria"]:
        key = c["key"]
        opts = list(c["options"])
        answers[key] = fb.get(f"answers.{key}", Question(
            f"answers.{key}", f"Scorecard criterion '{key}'.",
            str(c.get("question_en") or f"Which option applies for '{key}'? Options: {opts}"),
            str(c.get("question_ar") or f"أي خيار ينطبق على '{key}'؟ الخيارات: {opts}"),
            options=[{"value": o} for o in opts]), kind="enum", choices=opts)
    fb.require_complete()

    conditions: list[str] = [str(x) for x in (payload.get("custom_conditions") or [])]
    hard_blockers: list[str] = []
    total = Decimal(0)
    breakdown: list[dict[str, Any]] = []
    for c in card["criteria"]:
        opt = c["options"][answers[c["key"]]]
        pts = _dec(opt["points"])
        total += pts
        breakdown.append({"criterion": c["key"], "answer": answers[c["key"]], "points": format(pts, "f")})
        if opt.get("hard_blocker"):
            hard_blockers.append(str(opt["hard_blocker"]))
        if opt.get("condition"):
            conditions.append(str(opt["condition"]))

    go_min = _dec(rules["go_min_score"])
    cond_min = _dec(rules["conditional_go_min_score"])
    if hard_blockers:
        verdict = "NO-GO"
    elif total >= go_min and not (rules["go_requires_no_conditions"] and conditions):
        verdict = "GO"
    elif total >= cond_min:
        verdict = "CONDITIONAL GO"
    else:
        verdict = "NO-GO"

    if db_path and db_path.exists():
        db = TenderGraphDB(db_path)
        for c in card["criteria"]:
            db.record_eitl_decision("tender-brief", c["key"], f"EITL Gate: {c['key']}", str(answers[c["key"]]))
        db.record_eitl_decision("tender-brief", "final_verdict", "Go/No-Go Adjudication", verdict)
        db.close()

    return {
        "status": "ok",
        "verdict": verdict,
        "total_score": format(total, "f"),
        "score_breakdown": breakdown,
        "hard_disqualifiers": hard_blockers,
        "conditions_for_proceeding": conditions,
        "confirmed_engineer_inputs": answers,
        "provenance": fb.ledger(),
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Score Tender Go/No-Go strictly from cited policy facts and Engineer answers.")
    parser.add_argument("--input-json", required=True, help="JSON with bid_policy facts and Engineer answers")
    parser.add_argument("--db", help="Optional path to tender_graph.db to persist the EITL audit trail")
    parser.add_argument("--language", help="Engineer's language for the question envelope (ar | en)")
    args = parser.parse_args()

    data = json.loads(Path(args.input_json).read_text(encoding="utf-8-sig"))
    try:
        res = evaluate_gonogo(data, Path(args.db) if args.db else None)
    except NeedsEngineer as err:
        emit_needs_engineer(err, language=args.language)
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
