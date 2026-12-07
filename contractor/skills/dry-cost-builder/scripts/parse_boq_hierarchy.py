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

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_eitl import NeedsEngineer, emit_needs_engineer  # noqa: E402
from qs_excel_engine import confirmation_table, parse_boq_with_schema, probe_workbook_structure  # noqa: E402


def main() -> None:
    parser = argparse.ArgumentParser(description="Two-Pass Agentic BOQ Hierarchy Parser.")
    parser.add_argument("--boq", required=True, help="Path to client .xlsx / .xlsm / legacy .xls BOQ")
    parser.add_argument("--probe-only", action="store_true", help="Run Pass-1 structural X-ray only")
    parser.add_argument("--schema-json", help="Path to Agent-synthesized WorkbookSchemaContract JSON for Pass-2")
    parser.add_argument("--exclude-hidden", action="store_true", help="Exclude hidden Excel rows")
    parser.add_argument("--language", choices=["en", "ar"], help="Engineer's language for the NEEDS_ENGINEER envelope")
    args = parser.parse_args()

    boq_path = Path(args.boq)
    if not boq_path.exists():
        print(f"[FAIL] BOQ file not found: {boq_path}", file=sys.stderr)
        sys.exit(2)

    if args.probe_only:
        print(json.dumps(probe_workbook_structure(boq_path), ensure_ascii=False, indent=2))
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

    report = parse_boq_with_schema(boq_path, wb_schema, include_hidden_rows=not args.exclude_hidden)
    try:
        # Only a number that rests on an undeclared convention (currency token, decimal mark) stops the parse; every
        # bill finding and every pending confirmation is still reported with it.
        report.require_complete()
    except NeedsEngineer as err:
        findings = [{"type": a.get("type"), "detail": a.get("detail"), **({"rows": a["rows"]} if a.get("rows") else {})}
                    for a in report.formula_anomalies]
        findings.append({"type": "PENDING_CONFIRMATIONS", "confirmation_table": confirmation_table(report.pending_confirmations)})
        emit_needs_engineer(err, language=args.language, findings=findings)
    if report.measured_items_count == 0 and report.provisional_sums_count == 0 and report.rate_only_count == 0:
        print("[FAIL] Zero actionable BOQ rows found with supplied schema.", file=sys.stderr)
        sys.exit(2)

    clusters: dict[str, list[str]] = {}
    for r in report.rows:
        if r.row_kind in ("MEASURED_ITEM", "RATE_ONLY"):
            key = f"{r.discipline} :: {r.parent_heading}"
            clusters.setdefault(key, []).append(r.master_boq_id)

    payload = report.to_dict()
    payload["suggested_trade_clusters_for_eitl"] = [
        {"cluster": k, "item_count": len(v), "master_boq_ids": v} for k, v in clusters.items()
    ]
    print(json.dumps(payload, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
