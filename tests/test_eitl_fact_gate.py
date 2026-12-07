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


def test_ask_now_is_the_decisive_question_not_the_first_one_read(tmp_path: Path) -> None:
    # Blind red-team runs showed engines asking the rounding rule first while the fact that decides the result
    # (retention limit, contingency, a words-vs-figures conflict) waited behind it.
    script = tmp_path / "order.py"
    script.write_text(
        textwrap.dedent(
            f"""
            import sys
            sys.path.insert(0, {str(REPO_ROOT / "_shared")!r})
            from qs_eitl import FactBook, NeedsEngineer, Question, emit_needs_engineer
            doc = lambda loc: {{"type": "document", "file": "Contract.pdf", "locator": loc}}
            fb = FactBook({{}})
            fb.get("rounding.mode", Question("rounding.mode", "money", "Rounding?", "التقريب؟"), kind="text", impact="PRESENTATION")
            fb.get("retention.limit_pct", Question("retention.limit_pct", "limit", "Limit?", "الحد؟"), kind="percent")
            fb.get("award.winner_rule", Question("award.winner_rule", "ranking", "Rule?", "القاعدة؟"), kind="text", impact="DECISIVE")
            fb.get("retention.rate_pct", Question("retention.rate_pct", "rate", "Rate?", "النسبة؟"), kind="percent",
                   candidates=[{{"value": "5", "source": doc("p.3")}}, {{"value": "10", "source": doc("p.9")}}])
            try:
                fb.require_complete()
            except NeedsEngineer as err:
                emit_needs_engineer(err, language="en")
            """
        ),
        encoding="utf-8",
    )
    proc = subprocess.run([sys.executable, str(script)], capture_output=True, text=True, encoding="utf-8")
    assert proc.returncode == EXIT_NEEDS_ENGINEER, proc.stderr
    env = json.loads(proc.stdout)
    # Impact first (DECISIVE before MATERIAL); within MATERIAL the documents' own conflict comes first.
    assert env["ask_now"]["field"] == "award.winner_rule"
    assert [m["field"] for m in env["missing"]] == [
        "award.winner_rule", "retention.rate_pct", "retention.limit_pct", "rounding.mode"]


def test_impact_must_be_a_known_rank() -> None:
    with pytest.raises(ValueError):
        FactBook({}).get("x", q("x"), impact="URGENT")


def test_enum_choices_without_sources_are_not_a_document_conflict() -> None:
    from qs_eitl import _ask_order

    choice = {"field": "mode", "question": {"impact": "MATERIAL", "options": [{"value": "half_up"}, {"value": "half_even"}]}}
    first = {"field": "decimals", "question": {"impact": "MATERIAL", "options": []}}
    assert [m["field"] for m in _ask_order([first, choice])] == ["decimals", "mode"]


def test_fact_keys_may_contain_dots() -> None:
    fb = FactBook({"items": {"2.1": {"rate": {"value": "150.50", "source": DOC}}}, "clause": {"14.3": {"value": 5, "source": DOC}}})
    assert fb.get("items.2.1.rate", q("items.2.1.rate")) == Decimal("150.50")
    assert fb.get("clause.14.3", q("clause.14.3"), kind="percent") == Decimal("5")
    fb.require_complete()


def test_decisive_document_conflicts_are_asked_before_material_ones() -> None:
    from qs_eitl import _ask_order

    doc = lambda loc: {"type": "document", "file": "Contract.pdf", "locator": loc}  # noqa: E731
    two = [{"value": "a", "source": doc("p.1")}, {"value": "b", "source": doc("p.2")}]
    unit = {"field": "unit", "question": {"impact": "MATERIAL", "options": two}}
    form = {"field": "contract_form", "question": {"impact": "DECISIVE", "options": two}}
    plain = {"field": "retention", "question": {"impact": "DECISIVE", "options": []}}
    # A DECISIVE conflict, then the DECISIVE plain fact, then the MATERIAL conflict.
    assert [m["field"] for m in _ask_order([plain, unit, form])] == ["contract_form", "retention", "unit"]


def test_a_fact_stated_twice_agrees_conflicts_or_takes_the_engineers_ruling() -> None:
    p3 = {"type": "document", "file": "Cert05.pdf", "locator": "Page 1 line E"}
    p7 = {"type": "document", "file": "Cert05.pdf", "locator": "Page 7 retention schedule"}
    agree = FactBook({"ret": {"statements": [{"value": "5", "source": p3}, {"value": "5.0", "source": p7}]}})
    assert agree.get("ret", q("ret"), kind="percent") == Decimal("5")  # "5" and "5.0" state the same value
    same = FactBook({"ret": {"statements": [{"value": "5", "source": p3}, {"value": "5", "source": p7}]}})
    assert same.get("ret", q("ret"), kind="percent") == Decimal("5")
    assert len(same.ledger()) == 2  # both citations are kept
    clash = FactBook({"ret": {"statements": [{"value": "5", "source": p3}, {"value": "2.5", "source": p7}]}})
    assert clash.get("ret", q("ret"), kind="percent") is None
    m = clash.missing[0]
    assert "only the Engineer's ruling decides" in m["reason"]
    assert [o["value"] for o in m["question"]["options"]] == ["5", "2.5"]
    ruled = FactBook({"ret": {"statements": [{"value": "5", "source": p3}, {"value": "2.5", "source": p7}],
                              "ruling": {"value": "2.5", "source": ENG}}})
    assert ruled.get("ret", q("ret"), kind="percent") == Decimal("2.5")
    assert {r.get("role") for r in ruled.ledger()} >= {"conflicting_statement"}
    not_engineer = FactBook({"ret": {"statements": [{"value": "5", "source": p3}, {"value": "2.5", "source": p7}],
                                     "ruling": {"value": "2.5", "source": p7}}})
    assert not_engineer.get("ret", q("ret"), kind="percent") is None  # only an Engineer ruling resolves a conflict


def test_envelope_carries_findings_already_established(tmp_path: Path) -> None:
    script = tmp_path / "f.py"
    script.write_text(textwrap.dedent(f"""
        import sys
        sys.path.insert(0, {str(REPO_ROOT / "_shared")!r})
        from qs_eitl import FactBook, NeedsEngineer, Question, emit_needs_engineer
        fb = FactBook({{}})
        fb.get("rounding.mode", Question("rounding.mode", "m", "R?", "ق؟"), kind="text", impact="PRESENTATION")
        try:
            fb.require_complete()
        except NeedsEngineer as err:
            emit_needs_engineer(err, findings=[{{"flag": "RETENTION_ABOVE_LIMIT", "excess": "43131.34"}}])
        """), encoding="utf-8")
    env = json.loads(subprocess.run([sys.executable, str(script)], capture_output=True, text=True, encoding="utf-8").stdout)
    assert env["findings_so_far"] == [{"flag": "RETENTION_ABOVE_LIMIT", "excess": "43131.34"}]


def test_engineer_rulings_and_standing_instructions_are_never_asked_twice() -> None:
    ans = {"value": "half_up", "source": ENG}
    fb = FactBook({"engineer_rulings": {"rounding.mode": ans}})
    assert fb.get("rounding.mode", q("rounding.mode"), kind="text") == "half_up"
    fb.require_complete()
    firm = FactBook({"standing_instructions": {"markup_pct": {"value": "12", "source": ENG}}})
    assert firm.get("markup_pct", q("markup_pct"), kind="percent") == Decimal("12")
    # a ruling without an Engineer source is not an answer: the fact stays missing
    bad = FactBook({"engineer_rulings": {"rounding.mode": {"value": "half_up", "source": DOC}}})
    assert bad.get("rounding.mode", q("rounding.mode"), kind="text") is None
