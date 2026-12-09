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
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_excel_engine import (  # noqa: E402
    parse_boq_with_schema,
    probe_workbook_structure,
    recalculate_and_verify_xlsx,
)


def _resolve_workbook_schema(raw_schema: dict[str, Any], xlsx_path: Path) -> dict[str, Any]:
    if isinstance(raw_schema.get("sheets"), list):
        return raw_schema
    excel_schemas = raw_schema.get("excel_schemas")
    if isinstance(excel_schemas, dict):
        if xlsx_path.name in excel_schemas and isinstance(excel_schemas[xlsx_path.name], dict):
            return excel_schemas[xlsx_path.name]
        if len(excel_schemas) == 1:
            only_val = next(iter(excel_schemas.values()))
            if isinstance(only_val, dict):
                return only_val
    return raw_schema


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Probe workbook structure, recalculate Excel formulas via headless LibreOffice, and audit schema-bound BOQ math."
    )
    parser.add_argument("--xlsx", required=True, help="Target .xlsx / .xlsm workbook")
    parser.add_argument(
        "--probe-only",
        action="store_true",
        help="Run Pass-1 zero-hardcode structural X-ray JSON and exit 0",
    )
    parser.add_argument(
        "--boq-audit",
        action="store_true",
        help="Also run Pass-2 schema-bound BOQ hierarchy & Decimal math audit (requires --schema-json)",
    )
    parser.add_argument(
        "--schema-json",
        help="Path to WorkbookSchemaContract or TenderIngestionContract JSON (required with --boq-audit)",
    )
    parser.add_argument(
        "--visible-only",
        action="store_true",
        help="Check formula evaluation strictly on visible worksheets",
    )
    parser.add_argument(
        "--timeout",
        type=int,
        default=120,
        help="LibreOffice headless recalculation timeout in seconds (default: 120)",
    )
    args = parser.parse_args()

    path = Path(args.xlsx)
    if not path.exists():
        print(f"[FAIL] Workbook not found: {path}", file=sys.stderr)
        sys.exit(2)

    if args.probe_only:
        probe_res = probe_workbook_structure(path)
        print(json.dumps(probe_res, ensure_ascii=False, indent=2))
        sys.exit(0)

    if args.boq_audit and not args.schema_json:
        print(
            "[AGENT_SCHEMA_REQUIRED] `--boq-audit` requires `--schema-json <path>` synthesized from `--probe-only`.",
            file=sys.stderr,
        )
        sys.exit(3)

    boq_summary: dict[str, Any] | None = None
    if args.boq_audit:
        schema_path = Path(args.schema_json)
        if not schema_path.exists():
            print(f"[FAIL] Schema JSON not found: {schema_path}", file=sys.stderr)
            sys.exit(2)
        try:
            raw_schema = json.loads(schema_path.read_text(encoding="utf-8-sig"))
            wb_schema = _resolve_workbook_schema(raw_schema, path)
            rep = parse_boq_with_schema(path, wb_schema)
        except (ValueError, json.JSONDecodeError) as exc:
            print(f"[AGENT_SCHEMA_REQUIRED] {exc}", file=sys.stderr)
            sys.exit(3)

        boq_summary = {
            "visible_sheets": rep.visible_sheets,
            "hidden_sheets": rep.hidden_sheets,
            "skipped_auxiliary_sheets": rep.skipped_auxiliary_sheets,
            "hidden_rows_count": rep.hidden_rows_count,
            "measured_items_count": rep.measured_items_count,
            "provisional_sums_count": rep.provisional_sums_count,
            "rate_only_count": rep.rate_only_count,
            "formula_anomalies_count": len(rep.formula_anomalies),
            "formula_anomalies": rep.formula_anomalies,
            "reconciliation_diagnostics": rep.reconciliation_diagnostics,
        }

    formula_check = recalculate_and_verify_xlsx(
        path,
        timeout_sec=args.timeout,
        visible_only=args.visible_only,
    )
    overall_ok = formula_check.get("status") == "ok"

    out: dict[str, Any] = {
        "status": "ok" if overall_ok else str(formula_check.get("status") or "errors_found"),
        "formula_check": formula_check,
    }
    if boq_summary is not None:
        out["boq_audit_summary"] = boq_summary

    print(json.dumps(out, ensure_ascii=False, indent=2))
    if not overall_ok:
        sys.exit(3)


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
