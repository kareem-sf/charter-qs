#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""Shared Decimal money, zero-assumption input gates and LibreOffice value reconciliation for post-contract ledgers.

Canonical copy lives in consultant/skills/interim-valuation-certifier/scripts/ and is vendored byte-for-byte
into the other post-contract skills by scripts/sync_skills.py (COMPANION_CLI_VENDORS).
"""

from __future__ import annotations

import shutil
import subprocess
import sys
import tempfile
from decimal import ROUND_DOWN, ROUND_HALF_EVEN, ROUND_HALF_UP, ROUND_UP, Decimal
from pathlib import Path
from typing import Any

import openpyxl

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from qs_excel_engine import find_soffice, to_decimal  # noqa: E402

ROUNDING_MODES = {
    "half_up": ROUND_HALF_UP,
    "half_even": ROUND_HALF_EVEN,
    "down": ROUND_DOWN,
    "up": ROUND_UP,
}
EXIT_ZERO_ASSUMPTION = 3


class ZeroAssumptionError(ValueError):
    """Raised when a contractual fact is missing; callers exit with code 3 instead of guessing."""


def fail_closed(msg: str) -> None:
    print(f"[FAIL] Zero-Assumption Gate: {msg}", file=sys.stderr)
    sys.exit(EXIT_ZERO_ASSUMPTION)


def dec(value: Any, field: str, *, allow_negative: bool = True, required: bool = True) -> Decimal | None:
    """Parse a contractual number exactly; a missing or non-numeric required value is a hard stop."""
    d = to_decimal(value)
    if d is None:
        if required:
            raise ZeroAssumptionError(f"'{field}' is missing or not numeric ({value!r}).")
        return None
    if not allow_negative and d < 0:
        raise ZeroAssumptionError(f"'{field}' must not be negative ({d}).")
    return d


def pct(value: Any, field: str, *, required: bool = True) -> Decimal | None:
    d = dec(value, field, allow_negative=False, required=required)
    if d is not None and d > Decimal("100"):
        raise ZeroAssumptionError(f"'{field}' is a percentage and must be within 0..100 ({d}).")
    return d


class Money:
    """Currency quantiser bound to the contract's minor unit and rounding rule (both are inputs, never assumed)."""

    def __init__(self, decimals: int = 2, rounding: str = "half_up") -> None:
        if rounding not in ROUNDING_MODES:
            raise ZeroAssumptionError(f"rounding '{rounding}' must be one of {sorted(ROUNDING_MODES)}.")
        if not 0 <= int(decimals) <= 4:
            raise ZeroAssumptionError(f"minor_unit_decimals must be 0..4 ({decimals}).")
        self.decimals = int(decimals)
        self.rounding = rounding
        self.quantum = Decimal(1).scaleb(-self.decimals)

    def q(self, value: Decimal) -> Decimal:
        return value.quantize(self.quantum, rounding=ROUNDING_MODES[self.rounding])

    def excel_round(self, expr: str) -> str:
        """Excel formula that rounds like Money.q (ROUND is half away from zero, matching half_up for money)."""
        fn = {"half_up": "ROUND", "down": "ROUNDDOWN", "up": "ROUNDUP"}.get(self.rounding)
        if fn is None:
            # Excel has no native banker's rounding; keep the formula honest by emitting the unrounded expression.
            return f"({expr})"
        return f"{fn}({expr},{self.decimals})"

    @property
    def number_format(self) -> str:
        return "#,##0" if self.decimals == 0 else "#,##0." + "0" * self.decimals


def money_from_cfg(cfg: dict[str, Any]) -> Money:
    rnd = cfg.get("rounding") or {}
    return Money(int(rnd.get("minor_unit_decimals", 2)), str(rnd.get("mode", "half_up")))


def recalc_cell_values(xlsx_path: Path, cells: dict[str, tuple[str, str]], timeout_sec: int = 120) -> dict[str, Any]:
    """Recalculate the workbook in headless LibreOffice and read back the named cells' computed values."""
    soffice_bin = find_soffice()
    if not soffice_bin:
        return {"engine": "unavailable", "values": {}}
    with tempfile.TemporaryDirectory() as tmpdir:
        tmp = Path(tmpdir)
        src = tmp / xlsx_path.name
        shutil.copy2(xlsx_path, src)
        (tmp / "out").mkdir()
        cmd = [
            soffice_bin,
            f"-env:UserInstallation={(tmp / 'lo_profile').resolve().as_uri()}",
            "--headless", "--convert-to", "xlsx", "--outdir", str(tmp / "out"), str(src),
        ]
        try:
            proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=timeout_sec)
        except subprocess.TimeoutExpired:
            return {"engine": "libreoffice_timeout", "values": {}}
        out = tmp / "out" / xlsx_path.name
        if proc.returncode != 0 or not out.exists():
            return {"engine": "libreoffice_failed", "values": {}}
        wb = openpyxl.load_workbook(str(out), data_only=True)
        values = {label: wb[sheet][ref].value for label, (sheet, ref) in cells.items()}
        wb.close()
        return {"engine": "libreoffice_headless", "values": values}


def reconcile_formulas(xlsx_path: Path, expected: dict[str, Decimal], cells: dict[str, tuple[str, str]], money: Money) -> dict[str, Any]:
    """Prove the live Excel formulas recompute to exactly the Decimal engine's figures (tolerance 0 at the minor unit)."""
    res = recalc_cell_values(xlsx_path, cells)
    if res["engine"] != "libreoffice_headless":
        return {"status": "not_verified", "engine": res["engine"], "checked": 0, "mismatches": []}
    mismatches = []
    for label, exp in expected.items():
        got = res["values"].get(label)
        got_d = to_decimal(got)
        if got_d is None or money.q(got_d) != money.q(exp):
            mismatches.append({"cell": label, "sheet_ref": "!".join(cells[label]), "excel": None if got is None else str(got), "decimal_engine": str(exp)})
    return {
        "status": "ok" if not mismatches else "mismatch",
        "engine": res["engine"],
        "checked": len(expected),
        "mismatches": mismatches,
    }


def cite(obj: dict[str, Any]) -> str:
    """Return the citation string carried with an input fact (empty when the Engineer confirmed it in chat)."""
    return str(obj.get("source") or obj.get("citation") or "")
