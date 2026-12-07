"""Shared pytest helpers."""

from __future__ import annotations

import shutil

import pytest

from qs_excel_engine import find_soffice


@pytest.fixture(scope="session")
def recalc_status() -> str:
    """Status a LibreOffice-reconciled workbook must report on this machine.

    With LibreOffice the live formulas are recalculated and must reconcile ("ok"). Without it nothing was
    recalculated, so the only honest status is "NOT_VERIFIED" (never a silent pass).
    """
    return "ok" if (find_soffice() or shutil.which("soffice")) else "NOT_VERIFIED"
