"""Numbers typed as text in external workbooks are parsed only when their decimal mark is unambiguous."""

from __future__ import annotations

import importlib.util
from decimal import Decimal
from pathlib import Path

import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent
READERS = [
    "contractor/skills/bid-leveler/scripts/extract_returned_rfq_quotes.py",
    "subcontractor/skills/trade-quotation-builder/scripts/qs_rfq_contract.py",
    "subcontractor/skills/scope-and-attendance-auditor/scripts/qs_rfq_contract.py",
    "consultant/skills/pte-and-boq-auditor/scripts/audit_unpriced_boq_and_pte.py",
]


def _load(rel: str):
    path = REPO_ROOT / rel
    name = f"reader_{abs(hash(rel))}"
    spec = importlib.util.spec_from_file_location(name, path)
    mod = importlib.util.module_from_spec(spec)
    import sys

    sys.modules[name] = mod  # dataclasses resolve their module through sys.modules
    sys.path.insert(0, str(path.parent))
    try:
        spec.loader.exec_module(mod)  # type: ignore[union-attr]
    finally:
        sys.path.remove(str(path.parent))
    return mod


@pytest.mark.parametrize("rel", READERS)
def test_ambiguous_text_numbers_are_refused_not_guessed(rel: str) -> None:
    to_decimal = _load(rel).to_decimal
    assert to_decimal(1250.5) == Decimal("1250.5")
    assert to_decimal("1.250,50") == Decimal("1250.50")
    assert to_decimal("1,250.50") == Decimal("1250.50")
    assert to_decimal("12,5") == Decimal("12.5")
    # A single separator followed by three digits is 1250 in one convention and 1.25 in the other.
    assert to_decimal("1,250") is None
    assert to_decimal("1.250") is None
