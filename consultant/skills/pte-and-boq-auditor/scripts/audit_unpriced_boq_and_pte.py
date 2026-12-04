#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""PQS Pre-Publication BOQ Hygiene Auditor & Sanitizer (Prevents Hidden IPC/Rate Leaks!)."""

from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_excel_engine import parse_boq_with_schema, recalculate_and_verify_xlsx, to_decimal  # noqa: E402


def _defined_name_refs_sheets(dn: Any, target_sheets: set[str]) -> bool:
    """Return True if an openpyxl DefinedName references any sheet in target_sheets."""
    if not target_sheets:
        return False
    target_lower = {s.lower() for s in target_sheets}
    try:
        for sheet_title, _coord in dn.destinations:
            if sheet_title and str(sheet_title).strip("'").lower() in target_lower:
                return True
    except Exception:
        pass
    attr_text = str(getattr(dn, "attr_text", "") or "")
    if not attr_text:
        return False
    for sname in target_sheets:
        escaped_quoted = re.escape(sname.replace("'", "''"))
        if re.search(rf"'{escaped_quoted}'!", attr_text, flags=re.IGNORECASE):
            return True
        if re.search(rf"(?<![A-Za-z0-9_.\$]){re.escape(sname)}!", attr_text, flags=re.IGNORECASE):
            return True
    return False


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
        if r.row_kind in ("MEASURED_ITEM", "RATE_ONLY") and r.rate and (to_decimal(r.rate) or Decimal("0")) != Decimal("0")
    )
    leaked_amounts_count = sum(
        1 for r in rep.rows
        if r.row_kind in ("MEASURED_ITEM", "RATE_ONLY")
        and not r.formula_str
        and r.amount is not None
        and (to_decimal(r.amount) or Decimal("0")) != Decimal("0")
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
    removed_defined_names_count = 0

    if clean_out_xlsx is not None:
        clean_out_xlsx.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(boq_xlsx, clean_out_xlsx)
        wb = openpyxl.load_workbook(str(clean_out_xlsx))
    else:
        wb = openpyxl.load_workbook(str(boq_xlsx))

    # Count any cell comments (PQS internal pricing notes / confidential rate comments) across all sheets
    leaked_comments_count = sum(
        1
        for ws in wb.worksheets
        for cell in ws._cells.values()
        if cell.comment is not None
    )

    if clean_out_xlsx is not None:
        spec_by_name = {str(s["sheet_name"]): s for s in (wb_sc.get("sheets") or []) if "sheet_name" in s}

        # Strip all hidden / veryHidden legacy IPC or internal cost backup sheets before issuing to tenderers!
        for sname in list(wb.sheetnames):
            if wb[sname].sheet_state != "visible":
                removed_hidden_sheets.append(sname)
                del wb[sname]

        # Prune any workbook-level or sheet-local DefinedNames referencing removed hidden/veryHidden sheets
        removed_hidden_set = set(removed_hidden_sheets)
        if removed_hidden_set:
            for dn_name in list(wb.defined_names.keys()):
                dn = wb.defined_names.get(dn_name)
                if dn is not None and _defined_name_refs_sheets(dn, removed_hidden_set):
                    del wb.defined_names[dn_name]
                    removed_defined_names_count += 1
            for ws in wb.worksheets:
                for dn_name in list(ws.defined_names.keys()):
                    dn = ws.defined_names.get(dn_name)
                    if dn is not None and _defined_name_refs_sheets(dn, removed_hidden_set):
                        del ws.defined_names[dn_name]
                        removed_defined_names_count += 1

        # Strip all cell comments from remaining visible sheets so confidential PQS notes never leak
        for ws in wb.worksheets:
            for cell in ws._cells.values():
                if cell.comment is not None:
                    cell.comment = None

        # Clear any leaked PTE unit rates and non-formula leaked PTE amounts from active BOQ columns
        for r in rep.rows:
            if r.sheet_name in wb.sheetnames and r.row_kind in ("MEASURED_ITEM", "RATE_ONLY"):
                s_spec = spec_by_name.get(r.sheet_name) or spec_by_name.get(r.sheet_name.strip())
                if s_spec:
                    cols = s_spec.get("columns") or {}
                    rc = int(cols.get("rate_col") or 0)
                    if rc > 0:
                        wb[r.sheet_name].cell(r.row_number, rc).value = None
                    ac = int(cols.get("amount_col") or 0)
                    if ac > 0:
                        amt_cell = wb[r.sheet_name].cell(r.row_number, ac)
                        is_formula = isinstance(amt_cell.value, str) and amt_cell.value.strip().startswith("=")
                        if not is_formula and amt_cell.value is not None:
                            amt_d = to_decimal(amt_cell.value)
                            if amt_d is not None and amt_d != Decimal("0"):
                                amt_cell.value = None

        wb.save(str(clean_out_xlsx))
        sanitized_path_str = str(clean_out_xlsx)

    wb.close()

    recalc = recalculate_and_verify_xlsx(clean_out_xlsx) if clean_out_xlsx else None
    publication_ready = (
        len(rep.hidden_sheets) == 0
        and leaked_rates_count == 0
        and leaked_amounts_count == 0
        and leaked_comments_count == 0
        and len(duplicate_codes) == 0
        and all(a.get("type") != "EXCEL_FORMULA_ERROR" for a in rep.formula_anomalies)
    )

    return {
        "status": "ok",
        "publication_ready_as_is": publication_ready,
        "hidden_sheets_detected_leak_risk": rep.hidden_sheets,
        "hidden_rows_detected": rep.hidden_rows_count,
        "leaked_pte_rates_detected": leaked_rates_count,
        "leaked_pte_amounts_detected": leaked_amounts_count,
        "leaked_comments_detected": leaked_comments_count,
        "duplicate_section_item_codes": duplicate_codes,
        "formula_and_summary_anomalies": rep.formula_anomalies,
        "measured_items_count": rep.measured_items_count,
        "sanitized_unpriced_boq": sanitized_path_str,
        "removed_hidden_sheets_count": len(removed_hidden_sheets),
        "removed_defined_names_count": removed_defined_names_count,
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
