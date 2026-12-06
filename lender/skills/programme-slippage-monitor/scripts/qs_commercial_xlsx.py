#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""CharterQS commercial workbook helpers: penny-exact Decimal rounding and LibreOffice value reconciliation.

Every deliverable that carries live Excel formulas is recalculated headlessly by LibreOffice and each
formula result named by the caller is compared with the deterministic Decimal engine at half a unit of
the reporting precision the caller states.
A workbook whose formulas disagree with the engine is reported as `MISMATCH`, never silently shipped.
"""

from __future__ import annotations

import shutil
import subprocess
import tempfile
from datetime import date, datetime
from decimal import ROUND_DOWN, ROUND_HALF_UP, ROUND_UP, Decimal
from pathlib import Path
from typing import Any

import openpyxl

from qs_excel_engine import EXCEL_ERROR_TOKENS, find_soffice, to_decimal

EXCEL_EPOCH = datetime(1899, 12, 30)


def excel_serial(val: date | datetime) -> Decimal:
    """Excel/LibreOffice serial number of a date or datetime (1900 date system)."""
    dt = val if isinstance(val, datetime) else datetime(val.year, val.month, val.day)
    return Decimal(int((dt - EXCEL_EPOCH).total_seconds())) / Decimal(86400)


# Rounding is a Fact (the contract, the bill's stated precision or the Engineer), never a built-in choice.
# Only modes that a live Excel formula reproduces exactly are offered, so the workbook and the engine agree.
ROUNDING_MODES = {"ROUND_HALF_UP": (ROUND_HALF_UP, "ROUND"), "ROUND_DOWN": (ROUND_DOWN, "ROUNDDOWN"),
                  "ROUND_UP": (ROUND_UP, "ROUNDUP")}


class Rounding:
    """Quantiser built from two Facts: the number of decimals and the rounding mode."""

    def __init__(self, decimals: int, mode: str) -> None:
        if mode not in ROUNDING_MODES:
            raise ValueError(f"[ZERO_ASSUMPTION_GATE] rounding mode {mode!r} is not one of {sorted(ROUNDING_MODES)}.")
        if not isinstance(decimals, int) or decimals < 0 or decimals > 6:
            raise ValueError(f"[ZERO_ASSUMPTION_GATE] rounding decimals {decimals!r} must be a whole number 0..6.")
        self.decimals = decimals
        self.mode = mode
        self.step = Decimal(1).scaleb(-decimals)

    def q(self, val: Decimal) -> Decimal:
        return val.quantize(self.step, rounding=ROUNDING_MODES[self.mode][0])

    def xl(self, expr: str) -> str:
        """The same rounding as a live Excel formula fragment."""
        return f"{ROUNDING_MODES[self.mode][1]}({expr},{self.decimals})"

    def as_dict(self) -> dict[str, Any]:
        return {"decimals": self.decimals, "mode": self.mode}


def req_dec(cfg: dict[str, Any], key: str, ctx: str = "") -> Decimal:
    """Zero-assumption accessor: a missing or non-numeric commercial input is a hard failure."""
    val = to_decimal(cfg.get(key))
    if val is None:
        raise ValueError(f"[ZERO_ASSUMPTION_GATE] '{key}'{(' in ' + ctx) if ctx else ''} is required and must be numeric.")
    return val


def opt_dec(cfg: dict[str, Any], key: str) -> Decimal | None:
    """A numeric value if present, else None. There is no default: the caller decides what absence means."""
    return to_decimal(cfg.get(key))


def recalc_values(xlsx_path: Path, timeout_sec: int = 180) -> tuple[Any | None, str]:
    """Recalculate with headless LibreOffice and return a data_only workbook of computed values.

    Returns (workbook_or_None, engine_label). None means LibreOffice is unavailable or failed; callers
    must then report reconciliation as NOT_VERIFIED rather than passing.
    """
    soffice = find_soffice()
    if not soffice:
        return None, "libreoffice_unavailable"
    tmp = Path(tempfile.mkdtemp(prefix="cqs_recalc_"))
    try:
        src = tmp / xlsx_path.name
        shutil.copy2(xlsx_path, src)
        outdir = tmp / "out"
        outdir.mkdir()
        cmd = [soffice, f"-env:UserInstallation={(tmp / 'profile').resolve().as_uri()}", "--headless",
               "--convert-to", "xlsx", "--outdir", str(outdir), str(src)]
        try:
            proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout_sec)
        except subprocess.TimeoutExpired:
            return None, "libreoffice_timeout"
        out = outdir / xlsx_path.name
        if proc.returncode != 0 or not out.exists():
            return None, "libreoffice_failed"
        wb = openpyxl.load_workbook(str(out), data_only=True)
        return wb, "libreoffice_headless"
    finally:
        # The loaded workbook is fully in memory; the temp folder can go.
        shutil.rmtree(tmp, ignore_errors=True)


def reconcile_cells(xlsx_path: Path, expected: list[tuple[str, str, Decimal]], decimals: int) -> dict[str, Any]:
    """Compare LibreOffice-recalculated cell values with the Decimal engine values.

    `decimals` is the reporting precision the result is stated in (a Fact, e.g. the currency's minor unit);
    the comparison tolerance is half of one unit in that last place, so any visible difference is a mismatch.
    """
    wb, engine = recalc_values(xlsx_path)
    if wb is None:
        return {"status": "NOT_VERIFIED", "engine": engine, "checked": 0, "mismatches": []}
    tol = Decimal(1).scaleb(-decimals) / 2
    mismatches: list[dict[str, str]] = []
    errors: list[dict[str, str]] = []
    for sname in wb.sheetnames:
        ws = wb[sname]
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and any(t in c.value for t in EXCEL_ERROR_TOKENS):
                    errors.append({"cell": f"{sname}!{c.coordinate}", "value": c.value})
    for sheet, cell, exp in expected:
        got_raw = wb[sheet][cell].value
        got = excel_serial(got_raw) if isinstance(got_raw, (date, datetime)) else to_decimal(got_raw)
        if got is None or abs(got - exp) >= tol:
            mismatches.append({"cell": f"{sheet}!{cell}", "workbook": str(got_raw), "engine": str(exp)})
    wb.close()
    status = "ok" if not mismatches and not errors else "MISMATCH"
    return {"status": status, "engine": engine, "checked": len(expected), "tolerance": str(tol),
            "mismatches": mismatches[:50], "formula_errors": errors[:50]}
