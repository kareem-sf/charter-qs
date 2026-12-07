#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""PQS Pre-Publication BOQ Hygiene Auditor & Sanitizer (hidden IPC / backup tabs, leaked PTE rates, comments).

Audit mode (no `--export-clean-unpriced`) only reports. Sanitize mode never decides for the Engineer:
- every hidden / veryHidden sheet needs a recorded decision (`hidden_sheet_decisions`: {"<sheet>": "remove" | "keep"}),
  because a hidden sheet may be a live lookup the bill's formulas depend on, or a legacy IPC / PTE backup that must go;
- a sheet is never removed while a kept sheet's formula or a defined name still points at it (the bill would break);
- cell comments are stripped only on a recorded decision (`strip_cell_comments`: true | false);
- rates and hard-typed amounts are cleared only on a recorded decision (`clear_bound_rate_and_amount_values`), and only in
  the columns the WorkbookSchemaContract binds as rate / amount (percentage-rate BoQs publish the estimate rates on purpose).
Decisions are Facts in `--facts-json` (cited or Engineer-confirmed); a missing decision exits 3 with NEEDS_ENGINEER.
"""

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

from qs_contract_ledger import FactBook, ask, check_source, gap, run_engine  # noqa: E402
from qs_excel_engine import materialize_openxml_workbook, parse_boq_with_schema, recalculate_and_verify_xlsx  # noqa: E402
from qs_excel_engine import to_decimal as _to_decimal_config  # noqa: E402


def to_decimal(val):  # noqa: F811
    """Cell value from an external workbook. Numeric cells are exact; a number typed as text is parsed only when its
    decimal mark is unambiguous ("auto"): '1.250' or '1,250' returns None and is reported, never read as 1.25 or 1250."""
    return _to_decimal_config(val, None, "auto")

ACTIONS = ("keep", "remove")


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
    return bool(attr_text) and _text_refs_sheets(attr_text, target_sheets)


def _text_refs_sheets(text: str, target_sheets: set[str]) -> bool:
    for sname in target_sheets:
        escaped_quoted = re.escape(sname.replace("'", "''"))
        if re.search(rf"'{escaped_quoted}'!", text, flags=re.IGNORECASE):
            return True
        if re.search(rf"(?<![A-Za-z0-9_.\$]){re.escape(sname)}!", text, flags=re.IGNORECASE):
            return True
    return False


def _formula_dependants(wb: Any, removed: set[str]) -> list[str]:
    """Cells on sheets that are kept whose formulas point at a sheet about to be removed."""
    hits: list[str] = []
    for ws in wb.worksheets:
        if ws.title in removed:
            continue
        for row in ws.iter_rows():
            for cell in row:
                v = cell.value
                if isinstance(v, str) and v.startswith("=") and _text_refs_sheets(v, removed):
                    hits.append(f"{ws.title}!{cell.coordinate}")
    return hits


def audit_and_sanitize_tender_boq(cfg: dict[str, Any], boq_xlsx: Path, schema_json: Path, clean_out_xlsx: Path | None = None) -> dict[str, Any]:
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

    src_x = materialize_openxml_workbook(boq_xlsx)  # legacy .xls is converted once; the source file is never modified
    wb = openpyxl.load_workbook(str(src_x))
    leaked_comments_count = sum(1 for ws in wb.worksheets for cell in ws._cells.values() if cell.comment is not None)
    hidden_now = [ws.title for ws in wb.worksheets if ws.sheet_state != "visible"]
    dependants_all = _formula_dependants(wb, set(hidden_now))

    sanitized_path_str = None
    removed_hidden_sheets: list[str] = []
    kept_hidden_sheets: list[str] = []
    removed_defined_names_count = 0
    cleared_rate_cells = 0
    cleared_amount_cells = 0
    if isinstance(cfg, dict):
        from qs_rule_facts import screen_engineer_sources  # noqa: PLC0415
        cfg.setdefault("_engineer_source_refusals", screen_engineer_sources(cfg))
    fb = FactBook(cfg)

    if clean_out_xlsx is not None:
        # ---- Decisions the Engineer owns (no default: every hidden sheet and the comment policy are explicit Facts)
        decisions: dict[str, str] = {}
        if hidden_now:
            raw = cfg.get("hidden_sheet_decisions")
            en = f"The workbook has hidden sheets {hidden_now}. For each one, should it be removed before issue (legacy IPC / PTE backup) or kept (a live sheet the bill needs)?"
            ar = f"الملف يحوي أوراقا مخفية {hidden_now}. لكل ورقة: هل تحذف قبل الطرح (نسخة مستخلص أو تقدير قديمة) أم تبقى (ورقة فعالة تحتاجها المقايسة)؟"
            opts = [{"value": f"{s}: {a}"} for s in hidden_now for a in ACTIONS]
            if not isinstance(raw, dict) or not isinstance(raw.get("value"), dict):
                fb.missing.append(gap("hidden_sheet_decisions", "is not recorded", en, ar, options=opts).missing[0])
            elif check_source(fb, "hidden_sheet_decisions", raw.get("source"), en, ar):
                decisions = {str(k): str(v) for k, v in raw["value"].items()}
                undecided = [s for s in hidden_now if decisions.get(s) not in ACTIONS]
                if undecided:
                    fb.missing.append(gap("hidden_sheet_decisions", f"has no remove / keep decision for {undecided}", en, ar,
                                          options=[o for o in opts if o["value"].split(":")[0] in undecided]).missing[0])
                else:
                    fb.used.append({"field": "hidden_sheet_decisions", "value": json.dumps(decisions, ensure_ascii=False), "source": raw["source"]})
        strip_comments = False
        if leaked_comments_count:
            strip_comments = fb.get("strip_cell_comments", ask(
                "strip_cell_comments", f"The workbook carries {leaked_comments_count} cell comments. Should all comments be stripped before issue to bidders?",
                f"الملف يحوي {leaked_comments_count} تعليقا على الخلايا. هل تحذف جميع التعليقات قبل الطرح للمقاولين؟", "comments may carry PTE notes"), kind="bool")
        clear_values = False
        if leaked_rates_count or leaked_amounts_count:
            # Some procurement systems publish the estimate rates on purpose (percentage-above / below BoQs): clearing them
            # would destroy the tender. Whether the bound rate / amount values are a leak is the Engineer's decision.
            clear_values = fb.get("clear_bound_rate_and_amount_values", ask(
                "clear_bound_rate_and_amount_values",
                f"The bound rate column holds {leaked_rates_count} rates and the amount column {leaked_amounts_count} typed amounts. "
                "Are they a confidential estimate to clear before issue, or published on purpose (for example a percentage-rate BoQ)?",
                f"عمود السعر يحوي {leaked_rates_count} سعرا وعمود المبلغ {leaked_amounts_count} مبلغا مكتوبا. هل هي تقدير سري يجب مسحه قبل الطرح، "
                "أم منشورة عمدا (مثل مقايسة النسبة المئوية فوق / تحت التقدير)؟", "clearing them changes what bidders receive"), kind="bool")
        fb.require_complete()
        to_remove = {s for s in hidden_now if decisions.get(s) == "remove"}
        kept_hidden_sheets = [s for s in hidden_now if decisions.get(s) == "keep"]
        dependants = _formula_dependants(wb, to_remove)
        if dependants:
            raise gap("hidden_sheet_decisions", f"would remove sheets that kept formulas still use ({dependants[:10]})",
                                    f"Kept cells {dependants[:10]} read from sheets marked for removal. Should those formulas be converted to values first, or the sheets kept?",
                                    f"خلايا باقية {dependants[:10]} تقرأ من أوراق ستحذف. هل نحول هذه المعادلات إلى قيم أولا أم نبقي الأوراق؟")

        wb.close()
        clean_out_xlsx.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src_x, clean_out_xlsx)
        wb = openpyxl.load_workbook(str(clean_out_xlsx))
        spec_by_name = {str(s["sheet_name"]): s for s in (wb_sc.get("sheets") or []) if "sheet_name" in s}
        for sname in list(wb.sheetnames):
            if sname in to_remove:
                removed_hidden_sheets.append(sname)
                del wb[sname]
        if to_remove:
            for dn_name in list(wb.defined_names.keys()):
                dn = wb.defined_names.get(dn_name)
                if dn is not None and _defined_name_refs_sheets(dn, to_remove):
                    del wb.defined_names[dn_name]
                    removed_defined_names_count += 1
            for ws in wb.worksheets:
                for dn_name in list(ws.defined_names.keys()):
                    dn = ws.defined_names.get(dn_name)
                    if dn is not None and _defined_name_refs_sheets(dn, to_remove):
                        del ws.defined_names[dn_name]
                        removed_defined_names_count += 1
        if strip_comments:
            for ws in wb.worksheets:
                for cell in ws._cells.values():
                    if cell.comment is not None:
                        cell.comment = None
        # Clear leaked PTE unit rates and hard-typed leaked amounts only in the schema-bound rate / amount columns,
        # and only when the Engineer has decided they are a leak.
        for r in (rep.rows if clear_values else []):
            if r.sheet_name in wb.sheetnames and r.row_kind in ("MEASURED_ITEM", "RATE_ONLY"):
                s_spec = spec_by_name.get(r.sheet_name) or spec_by_name.get(r.sheet_name.strip())
                if not s_spec:
                    continue
                cols = s_spec.get("columns") or {}
                rc = int(cols.get("rate_col") or 0)
                if rc > 0 and wb[r.sheet_name].cell(r.row_number, rc).value is not None:
                    wb[r.sheet_name].cell(r.row_number, rc).value = None
                    cleared_rate_cells += 1
                ac = int(cols.get("amount_col") or 0)
                if ac > 0:
                    amt_cell = wb[r.sheet_name].cell(r.row_number, ac)
                    is_formula = isinstance(amt_cell.value, str) and amt_cell.value.strip().startswith("=")
                    if not is_formula and amt_cell.value is not None:
                        amt_d = to_decimal(amt_cell.value)
                        if amt_d is not None and amt_d != Decimal("0"):
                            amt_cell.value = None
                            cleared_amount_cells += 1
        wb.save(str(clean_out_xlsx))
        sanitized_path_str = str(clean_out_xlsx)
    wb.close()

    recalc = recalculate_and_verify_xlsx(clean_out_xlsx) if clean_out_xlsx else None
    publication_ready = (
        len(rep.hidden_sheets) == 0
        and rep.hidden_rows_count == 0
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
        "formulas_reading_hidden_sheets": dependants_all[:50],
        "hidden_rows_detected": rep.hidden_rows_count,
        "leaked_pte_rates_detected": leaked_rates_count,
        "leaked_pte_amounts_detected": leaked_amounts_count,
        "leaked_comments_detected": leaked_comments_count,
        "duplicate_section_item_codes": duplicate_codes,
        "formula_and_summary_anomalies": rep.formula_anomalies,
        "measured_items_count": rep.measured_items_count,
        "sanitized_unpriced_boq": sanitized_path_str,
        "removed_hidden_sheets": removed_hidden_sheets,
        "removed_hidden_sheets_count": len(removed_hidden_sheets),
        "kept_hidden_sheets": kept_hidden_sheets,
        "removed_defined_names_count": removed_defined_names_count,
        "cleared_rate_cells": cleared_rate_cells,
        "cleared_amount_cells": cleared_amount_cells,
        "provenance": fb.ledger(),
        "sanitized_formula_verification": recalc,
        # A legacy .xls / .xlsm is issued as .xlsx: VBA macros and custom functions do not survive. A tender whose template
        # must be uploaded unmodified cannot be issued from this copy; the Engineer decides how to issue it.
        "format_warning": (f"source is {boq_xlsx.suffix}; the sanitized copy is .xlsx without VBA macros or custom functions"
                           if sanitized_path_str and boq_xlsx.suffix.lower() != ".xlsx" else None),
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Audit & sanitize unpriced tender BOQ before publication.")
    parser.add_argument("--boq", required=True)
    parser.add_argument("--schema-json", required=True)
    parser.add_argument("--export-clean-unpriced", help="Optional path to write sanitized unpriced BOQ .xlsx")
    parser.add_argument("--facts-json", help="Engineer decisions: hidden_sheet_decisions, strip_cell_comments, clear_bound_rate_and_amount_values (required to sanitize)")
    args = parser.parse_args()
    cfg = json.loads(Path(args.facts_json).read_text(encoding="utf-8-sig")) if args.facts_json else {}
    run_engine(audit_and_sanitize_tender_boq, cfg, Path(args.boq), Path(args.schema_json),
               Path(args.export_clean_unpriced) if args.export_clean_unpriced else None)


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
