#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""PQS Pre-Publication BOQ Hygiene Auditor & Sanitizer (Prevents Hidden IPC/Rate Leaks!)."""

from __future__ import annotations

import argparse
import json
import shutil
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_excel_engine import parse_boq_with_schema, recalculate_and_verify_xlsx, to_decimal  # noqa: E402


def audit_and_sanitize_tender_boq(
    boq_xlsx: Path,
    schema_json: Path,
    clean_out_xlsx: Path | None = None,
) -> dict[str, Any]:
    raw_sc = json.loads(schema_json.read_text(encoding="utf-8-sig"))
    wb_sc = (raw_sc.get("excel_schemas") or {}).get(boq_xlsx.name) or raw_sc
    rep = parse_boq_with_schema(boq_xlsx, wb_sc)

    leaked_rates_count = sum(
        1 for r in rep.rows
        if r.row_kind in ("MEASURED_ITEM", "RATE_ONLY") and r.rate and (to_decimal(r.rate) or Decimal("0")) > Decimal("0")
    )
    duplicate_codes: list[str] = []
    seen_sec_codes: set[tuple[str, str, str]] = set()
    for r in rep.rows:
        if r.row_kind == "MEASURED_ITEM" and r.item_code:
            key = (r.sheet_name, r.parent_heading, r.item_code)
            if key in seen_sec_codes:
                duplicate_codes.append(f"{r.sheet_name}!R{r.row_number} ({r.item_code})")
            seen_sec_codes.add(key)

    sanitized_path_str = None
    removed_hidden_sheets: list[str] = []
    if clean_out_xlsx is not None:
        clean_out_xlsx.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(boq_xlsx, clean_out_xlsx)
        wb = openpyxl.load_workbook(str(clean_out_xlsx))
        spec_by_name = {str(s["sheet_name"]): s for s in (wb_sc.get("sheets") or []) if "sheet_name" in s}

        # Strip all hidden legacy IPC / internal cost backup sheets before issuing to tenderers!
        for sname in list(wb.sheetnames):
            if wb[sname].sheet_state != "visible":
                removed_hidden_sheets.append(sname)
                del wb[sname]

        # Clear any leaked PTE unit rates from active BOQ rate columns
        for r in rep.rows:
            if r.sheet_name in wb.sheetnames and r.row_kind in ("MEASURED_ITEM", "RATE_ONLY"):
                s_spec = spec_by_name.get(r.sheet_name) or spec_by_name.get(r.sheet_name.strip())
                if s_spec:
                    rc = int((s_spec.get("columns") or {}).get("rate_col") or 0)
                    if rc > 0:
                        wb[r.sheet_name].cell(r.row_number, rc).value = None

        wb.save(str(clean_out_xlsx))
        sanitized_path_str = str(clean_out_xlsx)

    recalc = recalculate_and_verify_xlsx(clean_out_xlsx) if clean_out_xlsx else None
    publication_ready = (
        len(rep.hidden_sheets) == 0
        and leaked_rates_count == 0
        and len(duplicate_codes) == 0
        and all(a.get("type") != "EXCEL_FORMULA_ERROR" for a in rep.formula_anomalies)
    )

    return {
        "status": "ok",
        "publication_ready_as_is": publication_ready,
        "hidden_sheets_detected_leak_risk": rep.hidden_sheets,
        "hidden_rows_detected": rep.hidden_rows_count,
        "leaked_pte_rates_detected": leaked_rates_count,
        "duplicate_section_item_codes": duplicate_codes,
        "formula_and_summary_anomalies": rep.formula_anomalies,
        "measured_items_count": rep.measured_items_count,
        "sanitized_unpriced_boq": sanitized_path_str,
        "removed_hidden_sheets_count": len(removed_hidden_sheets),
        "sanitized_formula_verification": recalc,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Audit & sanitize unpriced tender BOQ before publication.")
    parser.add_argument("--boq", required=True)
    parser.add_argument("--schema-json", required=True)
    parser.add_argument("--export-clean-unpriced", help="Optional path to write sanitized unpriced BOQ .xlsx")
    args = parser.parse_args()
    res = audit_and_sanitize_tender_boq(
        Path(args.boq), Path(args.schema_json),
        Path(args.export_clean_unpriced) if args.export_clean_unpriced else None,
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
