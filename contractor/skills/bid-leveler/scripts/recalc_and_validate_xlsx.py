#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "openpyxl>=3.1.2",
# ]
# ///
"""Standalone Construction Spreadsheet Recalculator & Formula/BOQ Validator."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_excel_engine import parse_and_audit_boq, recalculate_and_verify_xlsx  # noqa: E402


def main() -> None:
    parser = argparse.ArgumentParser(description="Recalculate Excel formulas via headless LibreOffice and audit QS math.")
    parser.add_argument("--xlsx", required=True, help="Target .xlsx / .xlsm workbook")
    parser.add_argument("--boq-audit", action="store_true", help="Also run full BOQ hierarchy & Decimal math audit")
    args = parser.parse_args()

    path = Path(args.xlsx)
    if not path.exists():
        print(f"[FAIL] Workbook not found: {path}", file=sys.stderr)
        sys.exit(2)

    out: dict[str, object] = {"formula_check": recalculate_and_verify_xlsx(path)}
    if args.boq_audit:
        rep = parse_and_audit_boq(path)
        out["boq_audit"] = {
            "visible_sheets": rep.visible_sheets,
            "hidden_sheets": rep.hidden_sheets,
            "hidden_rows_count": rep.hidden_rows_count,
            "measured_items_count": rep.measured_items_count,
            "formula_anomalies": rep.formula_anomalies,
        }
    print(json.dumps(out, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
