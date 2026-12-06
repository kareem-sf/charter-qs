#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""CharterQS commercial workbook helpers: penny-exact Decimal rounding and LibreOffice value reconciliation.

Every deliverable that carries live Excel formulas is recalculated headlessly by LibreOffice and each
formula result named by the caller is compared with the deterministic Decimal engine at 0.00 tolerance.
A workbook whose formulas disagree with the engine is reported as `MISMATCH`, never silently shipped.
"""

from __future__ import annotations

import shutil
import subprocess
import tempfile
from datetime import date, datetime
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path
from typing import Any

import openpyxl

from qs_excel_engine import EXCEL_ERROR_TOKENS, find_soffice, to_decimal

CENT = Decimal("0.01")
EXCEL_EPOCH = datetime(1899, 12, 30)


def excel_serial(val: date | datetime) -> Decimal:
    """Excel/LibreOffice serial number of a date or datetime (1900 date system)."""
    dt = val if isinstance(val, datetime) else datetime(val.year, val.month, val.day)
    return Decimal(int((dt - EXCEL_EPOCH).total_seconds())) / Decimal(86400)


def q2(val: Decimal) -> Decimal:
    """Commercial cent rounding (ROUND_HALF_UP), never binary float rounding."""
    return val.quantize(CENT, rounding=ROUND_HALF_UP)


def qn(val: Decimal, dp: int) -> Decimal:
    return val.quantize(Decimal(1).scaleb(-dp), rounding=ROUND_HALF_UP)


def req_dec(cfg: dict[str, Any], key: str, ctx: str = "") -> Decimal:
    """Zero-assumption accessor: a missing or non-numeric commercial input is a hard failure."""
    val = to_decimal(cfg.get(key))
    if val is None:
        raise ValueError(f"[ZERO_ASSUMPTION_GATE] '{key}'{(' in ' + ctx) if ctx else ''} is required and must be numeric.")
    return val


def opt_dec(cfg: dict[str, Any], key: str, default: Decimal | None = None) -> Decimal | None:
    val = to_decimal(cfg.get(key))
    return default if val is None else val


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


def reconcile_cells(xlsx_path: Path, expected: list[tuple[str, str, Decimal]]) -> dict[str, Any]:
    """Compare LibreOffice-recalculated cell values against Decimal engine values (0.00 tolerance)."""
    wb, engine = recalc_values(xlsx_path)
    if wb is None:
        return {"status": "NOT_VERIFIED", "engine": engine, "checked": 0, "mismatches": []}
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
        got_q = q2(got) if got is not None else None
        if got_q != q2(exp):
            mismatches.append({"cell": f"{sheet}!{cell}", "workbook": str(got_raw), "engine": str(q2(exp))})
    wb.close()
    status = "ok" if not mismatches and not errors else "MISMATCH"
    return {"status": status, "engine": engine, "checked": len(expected), "mismatches": mismatches[:50],
            "formula_errors": errors[:50]}
