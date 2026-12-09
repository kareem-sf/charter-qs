#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "openpyxl>=3.1.2",
# ]
# ///
"""CharterQS v2.0 Two-Pass Agentic BOQ Hierarchy Parser & Trade Cluster Builder.

- Mode 1 (`--probe-only`): Emits Zero-Hardcode Structural X-Ray (`probe_workbook_structure`) so the Agent
  can inspect headers, merged cells, formulas, and row samples in any language/layout.
- Mode 2 (`--schema-json <WorkbookSchemaContract.json>`): Deterministically parses the BOQ using the Agent's
  schema contract, resolves context/preamble inheritance, verifies reconciliation totals, and groups trade clusters.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_excel_engine import parse_boq_with_schema, probe_workbook_structure  # noqa: E402


def _emit_json(payload: dict[str, Any], out_path: str | None) -> None:
    rendered = json.dumps(payload, ensure_ascii=False, indent=2)
    if out_path:
        out_file = Path(out_path)
        out_file.parent.mkdir(parents=True, exist_ok=True)
        out_file.write_text(rendered, encoding="utf-8")
    print(rendered)


def main() -> None:
    parser = argparse.ArgumentParser(description="Two-Pass Agentic BOQ Hierarchy Parser.")
    parser.add_argument("--boq", required=True, help="Path to client .xlsx / .xlsm BOQ")
    parser.add_argument("--probe-only", action="store_true", help="Run Pass-1 structural X-ray only")
    parser.add_argument("--schema-json", help="Path to Agent-synthesized WorkbookSchemaContract JSON for Pass-2")
    parser.add_argument("--exclude-hidden", action="store_true", help="Exclude hidden Excel rows (default)")
    parser.add_argument("--include-hidden", action="store_true", help="Include hidden Excel rows in parsed items")
    parser.add_argument("--out", help="Optional path to write parsed JSON output")
    args = parser.parse_args()

    if args.exclude_hidden and args.include_hidden:
        parser.error("Cannot combine --exclude-hidden and --include-hidden.")

    boq_path = Path(args.boq)
    if not boq_path.exists():
        print(f"[FAIL] BOQ file not found: {boq_path}", file=sys.stderr)
        sys.exit(2)

    if args.probe_only:
        _emit_json(probe_workbook_structure(boq_path), args.out)
        return

    if not args.schema_json:
        print(
            "[FAIL] CharterQS v2.0 requires either `--probe-only` (Pass 1) or `--schema-json <file>` (Pass 2). "
            "Never rely on hardcoded BOQ column guessing.",
            file=sys.stderr,
        )
        sys.exit(3)

    schema_path = Path(args.schema_json)
    if not schema_path.exists():
        print(f"[FAIL] Schema JSON file not found: {schema_path}", file=sys.stderr)
        sys.exit(2)

    raw_schema = json.loads(schema_path.read_text(encoding="utf-8-sig"))
    wb_schema = raw_schema.get("excel_schemas", {}).get(boq_path.name, raw_schema)

    if args.exclude_hidden:
        inc_hidden = False
    elif args.include_hidden:
        inc_hidden = True
    else:
        inc_hidden = bool(wb_schema.get("include_hidden_rows", False))

    report = parse_boq_with_schema(boq_path, wb_schema, include_hidden_rows=inc_hidden)
    if report.measured_items_count == 0 and report.provisional_sums_count == 0 and report.rate_only_count == 0:
        print("[FAIL] Zero actionable BOQ rows found with supplied schema.", file=sys.stderr)
        sys.exit(2)

    clusters: dict[str, list[str]] = {}
    provisional_sums_for_eitl: list[dict[str, Any]] = []
    rate_only_items_for_eitl: list[dict[str, Any]] = []

    for r in report.rows:
        if r.row_kind in ("MEASURED_ITEM", "RATE_ONLY"):
            key = f"{r.discipline} :: {r.parent_heading}"
            clusters.setdefault(key, []).append(r.master_boq_id)
        if r.row_kind == "PROVISIONAL_SUM":
            provisional_sums_for_eitl.append(
                {
                    "master_boq_id": r.master_boq_id,
                    "sheet_name": r.sheet_name,
                    "row_number": r.row_number,
                    "item_code": r.item_code,
                    "discipline": r.discipline,
                    "description": r.raw_description,
                    "full_inherited_description": r.full_inherited_description,
                    "unit": r.unit,
                    "quantity": r.quantity,
                    "rate": r.rate,
                    "amount": r.amount,
                    "is_hidden_row": r.is_hidden_row,
                }
            )
        elif r.row_kind == "RATE_ONLY":
            rate_only_items_for_eitl.append(
                {
                    "master_boq_id": r.master_boq_id,
                    "sheet_name": r.sheet_name,
                    "row_number": r.row_number,
                    "item_code": r.item_code,
                    "discipline": r.discipline,
                    "description": r.raw_description,
                    "full_inherited_description": r.full_inherited_description,
                    "unit": r.unit,
                    "rate": r.rate,
                    "is_hidden_row": r.is_hidden_row,
                }
            )

    payload = report.to_dict()
    payload["include_hidden_rows"] = inc_hidden
    payload["suggested_trade_clusters_for_eitl"] = [
        {"cluster": k, "item_count": len(v), "master_boq_ids": v} for k, v in clusters.items()
    ]
    payload["provisional_sums_for_eitl"] = provisional_sums_for_eitl
    payload["rate_only_items_for_eitl"] = rate_only_items_for_eitl
    _emit_json(payload, args.out)


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
