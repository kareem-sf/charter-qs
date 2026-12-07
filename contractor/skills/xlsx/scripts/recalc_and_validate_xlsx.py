#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "openpyxl>=3.1.2",
# ]
# ///
"""Standalone Construction Spreadsheet Recalculator & Formula/BOQ Validator.

`--xlsx` alone recalculates every formula with headless LibreOffice and reports broken cells. The status is
"ok" only when LibreOffice really recalculated the file; without it the result is "NOT_VERIFIED".

`--schema-json` adds the BOQ audit (Qty x Rate == Amount, hidden sheets/rows, leaked-rate hidden sheets). The audit
reads the workbook through the Agent's schema contract only: no column, header row or number convention is guessed.
If the contract leaves a number-interpretation fact open (undeclared currency token, ambiguous decimal mark) the
script exits 3 with a NEEDS_ENGINEER envelope instead of auditing guessed numbers.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_eitl import NeedsEngineer  # noqa: E402
from qs_excel_engine import (  # noqa: E402
    confirmation_table,
    emit_needs_engineer_with,
    parse_boq_with_schema,
    recalculate_and_verify_xlsx,
)


def main() -> None:
    parser = argparse.ArgumentParser(description="Recalculate Excel formulas via headless LibreOffice and audit QS math.")
    parser.add_argument("--xlsx", required=True, help="Target .xlsx / .xlsm workbook")
    parser.add_argument("--schema-json", help="WorkbookSchemaContract for the BOQ audit (required for --boq-audit)")
    parser.add_argument("--boq-audit", action="store_true", help="Also run the BOQ Decimal math audit (needs --schema-json)")
    parser.add_argument("--language", choices=["en", "ar"], help="Engineer's language for a NEEDS_ENGINEER question")
    args = parser.parse_args()

    path = Path(args.xlsx)
    if not path.exists():
        print(f"[FAIL] Workbook not found: {path}", file=sys.stderr)
        sys.exit(2)

    out: dict[str, object] = {"formula_check": recalculate_and_verify_xlsx(path)}
    if args.boq_audit or args.schema_json:
        if not args.schema_json:
            print(
                "[FAIL] --boq-audit needs --schema-json: the BOQ columns, first data row and number conventions are "
                "read from the Agent's schema contract, never guessed.",
                file=sys.stderr,
            )
            sys.exit(2)
        raw = json.loads(Path(args.schema_json).read_text(encoding="utf-8-sig"))
        schema = (raw.get("excel_schemas") or {}).get(path.name, raw)
        rep = parse_boq_with_schema(path, schema)
        audit = {
            "visible_sheets": rep.visible_sheets,
            "hidden_sheets": rep.hidden_sheets,
            "hidden_rows_count": rep.hidden_rows_count,
            "measured_items_count": rep.measured_items_count,
            "formula_anomalies": rep.formula_anomalies,
            "reconciliation_diagnostics": rep.reconciliation_diagnostics,
            "fact_ledger": rep.fact_ledger,
            # The bill's own contradictions and plausibility findings (hidden scope rows, stated amount vs amount
            # column, units, quantities, duplicate sums) do not stop the audit: one consolidated confirmation table.
            "status": "PROVISIONAL" if rep.pending_confirmations else "COMPLETE",
            "confirmation_table": confirmation_table(rep.pending_confirmations),
        }
        try:
            rep.require_complete()
        except NeedsEngineer as err:
            # Numbers resting on an undeclared convention: asked first; the audit so far is attached for the agent.
            emit_needs_engineer_with(err, language=args.language, formula_check=out["formula_check"], boq_audit=audit)
        out["boq_audit"] = audit
    print(json.dumps(out, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
