"""Lock the strict EITL rule enforced by _shared/qs_eitl.py: no default, no guess, no probability."""

from __future__ import annotations

import json
import os
import subprocess
import sys
import textwrap
from decimal import Decimal
from pathlib import Path

import pytest

from qs_eitl import EXIT_NEEDS_ENGINEER, FactBook, NeedsEngineer, Question

REPO_ROOT = Path(__file__).resolve().parent.parent
DOC = {"type": "document", "file": "Contract.pdf", "locator": "Page 41, Clause 14.3(c)"}
ENG = {"type": "engineer", "question": "Retention rate?", "answer": "5%", "confirmed_at": "2026-12-06T10:15:00Z"}


def q(field: str) -> Question:
    return Question(field, "needed for the certificate", f"{field}?", f"{field}؟")


def test_document_and_engineer_facts_are_accepted_and_ledgered() -> None:
    fb = FactBook({"a": {"value": "5", "source": DOC}, "b": {"value": 2, "source": ENG}})
    assert fb.get("a", q("a"), kind="percent") == Decimal("5")
    assert fb.get("b", q("b"), kind="int") == 2
    fb.require_complete()
    assert [row["source"]["type"] for row in fb.ledger()] == ["document", "engineer"]


@pytest.mark.parametrize(
    "raw, fragment",
    [
        (None, "not in the documents"),
        (5, "bare value without provenance"),
        ({"value": 5}, "has no source"),
        ({"value": 5, "source": {"type": "default"}}, "not allowed"),
        ({"value": 5, "source": {"type": "heuristic", "file": "x", "locator": "y"}}, "not allowed"),
        ({"value": 5, "source": {"type": "document", "file": "Contract.pdf"}}, "missing locator"),
        ({"value": 5, "source": {"type": "engineer", "question": "Rate?"}}, "missing answer"),
        ({"value": 150, "source": DOC}, "outside"),
    ],
)
def test_anything_but_a_sourced_fact_stops_the_engine(raw: object, fragment: str) -> None:
    fb = FactBook({} if raw is None else {"rate": raw})
    assert fb.get("rate", q("rate"), kind="percent") is None
    with pytest.raises(NeedsEngineer) as exc:
        fb.require_complete()
    assert fragment in exc.value.missing[0]["reason"]
    assert fb.ledger() == []


def test_candidates_become_options_only_with_their_own_citation_and_are_never_selected() -> None:
    fb = FactBook({})
    cands = [{"value": "5", "source": DOC}, {"value": "10", "source": None}, {"value": "7", "source": {"type": "default"}}]
    assert fb.get("limit", q("limit"), kind="percent", candidates=cands) is None
    opts = fb.missing[0]["question"]["options"]
    assert opts == [{"value": "5", "source": DOC}]


def test_every_missing_fact_is_collected_before_stopping() -> None:
    fb = FactBook({"a": {"value": "1", "source": DOC}})
    for field in ("a", "b", "c"):
        fb.get(field, q(field))
    with pytest.raises(NeedsEngineer) as exc:
        fb.require_complete()
    assert [m["field"] for m in exc.value.missing] == ["b", "c"]


def test_envelope_asks_exactly_one_question_now_and_exits_3(tmp_path: Path) -> None:
    script = tmp_path / "engine.py"
    script.write_text(
        textwrap.dedent(
            f"""
            import sys
            sys.path.insert(0, {str(REPO_ROOT / "_shared")!r})
            from qs_eitl import FactBook, NeedsEngineer, Question, emit_needs_engineer
            fb = FactBook({{}})
            fb.get("retention.rate_pct", Question("retention.rate_pct", "deduction", "Retention rate?", "نسبة المحتجزات؟"), kind="percent")
            fb.get("rounding.minor_unit_decimals", Question("rounding.minor_unit_decimals", "money", "Decimals?", "الكسور؟"), kind="int")
            try:
                fb.require_complete()
            except NeedsEngineer as err:
                emit_needs_engineer(err, language="ar")
            """
        ),
        encoding="utf-8",
    )
    # cp1252 reproduces the Windows console: an Arabic question must never crash the envelope.
    env_vars = {**os.environ, "PYTHONIOENCODING": "cp1252"}
    proc = subprocess.run([sys.executable, str(script)], capture_output=True, text=True, encoding="utf-8", env=env_vars)
    assert proc.returncode == EXIT_NEEDS_ENGINEER, proc.stderr
    env = json.loads(proc.stdout)
    assert env["status"] == "NEEDS_ENGINEER"
    assert env["missing_count"] == 2
    assert env["ask_now"]["field"] == "retention.rate_pct"
    assert env["ask_now"]["question_ar"] == "نسبة المحتجزات؟"
