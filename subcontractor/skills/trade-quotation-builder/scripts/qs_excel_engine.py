#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "openpyxl>=3.1.2",
# ]
# ///
"""CharterQS v2.0 — 100% Zero-Hardcode Two-Pass Agentic Excel BOQ Engine.

Architecture:
- Pass 1 (`probe_workbook_structure`): Pure structural & statistical X-ray of any Excel workbook
  (sheets, hidden states, merged cell coordinates, ECMA-376 formula errors, column data-type
  distributions, and top/middle/bottom row samples) with ZERO linguistic or template hardcodes.
- Agent Brain (Host LLM): Inspects the structural X-ray in any language or layout and synthesizes
  a project-specific `WorkbookSchemaContract` JSON (resolving ambiguities with the Engineer via EITL).
- Pass 2 (`parse_boq_with_schema`): Executes the Agent's schema contract deterministically across
  tens of thousands of rows using exact `Decimal` arithmetic, hierarchy/preamble inheritance,
  headless LibreOffice formula verification, and automatic `reconciliation_diagnostics`.
"""

from __future__ import annotations

import ast
import math
import os
import re
import shutil
import subprocess
import tempfile
import zipfile
from dataclasses import asdict, dataclass, field
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ECMA-376 / ISO-29500 standard spreadsheet formula error literals (file-format specification, not domain language)
EXCEL_ERROR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "Err:")

FONT_HEADER = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
FONT_SECTION = Font(name="Calibri", size=10, bold=True, color="1B365D")
FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")
FONT_FORMULA = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")

FILL_NAVY = PatternFill("solid", fgColor="1B365D")
FILL_SECTION = PatternFill("solid", fgColor="E8EEF5")
FILL_INPUT = PatternFill("solid", fgColor="FFFDF0")
FILL_ALERT = PatternFill("solid", fgColor="FDE8E8")
FILL_BEST = PatternFill("solid", fgColor="E6F4EA")

THIN_BORDER_SIDE = Side(border_style="thin", color="D0D7DE")
GRID_BORDER = Border(
    left=THIN_BORDER_SIDE, right=THIN_BORDER_SIDE, top=THIN_BORDER_SIDE, bottom=THIN_BORDER_SIDE
)


_ARABIC_DIGITS_MAP = str.maketrans(
    "٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹٫٬",
    "01234567890123456789.,",
)
_INVISIBLE_BIDI_RE = re.compile(r"[\u200b-\u200f\u202a-\u202e\u2066-\u2069\ufeff\u00a0\u202f]")


def to_decimal(
    val: Any,
    null_tokens: set[str] | None = None,
    decimal_comma_mode: str = "auto",
) -> Decimal | None:
    """Convert raw cell value to exact Decimal (handling Eastern Arabic digits, BiDi marks, accounting negatives, and EU/US separators)."""
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, Decimal):
        return val if val.is_finite() else None
    if isinstance(val, (int, float)):
        try:
            d = Decimal(str(val))
            return d if d.is_finite() else None
        except InvalidOperation:
            return None
    if isinstance(val, str):
        cleaned = _INVISIBLE_BIDI_RE.sub("", val).translate(_ARABIC_DIGITS_MAP).strip()
        if not cleaned:
            return None
        if null_tokens and cleaned.lower() in null_tokens:
            return None
        # Accounting parentheses negative: e.g. "(25,000.00)" -> "-25,000.00"
        is_paren_neg = cleaned.startswith("(") and cleaned.endswith(")") and len(cleaned) > 2
        if is_paren_neg:
            cleaned = "-" + cleaned[1:-1].strip()
        # Strip internal spaces used as thousands separators: e.g. "165 315,00" -> "165315,00"
        if re.fullmatch(r"[+-]?\d[\d\s.,]*\d", cleaned):
            cleaned = re.sub(r"\s+", "", cleaned)
        if "," in cleaned and "." in cleaned:
            # Whichever separator appears LAST is the decimal separator ("1.250,50" vs "1,250.50")
            if cleaned.rfind(",") > cleaned.rfind("."):
                cleaned = cleaned.replace(".", "").replace(",", ".")
            else:
                cleaned = cleaned.replace(",", "")
        elif "," in cleaned:
            if decimal_comma_mode == "true" or (
                decimal_comma_mode == "auto"
                and re.fullmatch(r"[+-]?\d+,\d{1,2}", cleaned)
            ):
                cleaned = cleaned.replace(",", ".")
            else:
                cleaned = cleaned.replace(",", "")
        try:
            d = Decimal(cleaned)
            return d if d.is_finite() else None
        except InvalidOperation:
            return None
    return None


@dataclass
class ParsedBOQRow:
    master_boq_id: str
    sheet_name: str
    row_number: int
    item_code: str
    row_kind: str  # HEADING | PREAMBLE | MEASURED_ITEM | PROVISIONAL_SUM | RATE_ONLY
    raw_description: str
    full_inherited_description: str
    parent_heading: str
    preamble_context: str
    unit: str
    quantity: str | None
    rate: str | None
    amount: str | None
    formula_str: str
    is_hidden_row: bool = False
    discipline: str = "General"
    anomalies: list[str] = field(default_factory=list)


@dataclass
class WorkbookAuditReport:
    file_name: str
    visible_sheets: list[str]
    hidden_sheets: list[str]
    skipped_auxiliary_sheets: list[str]
    hidden_rows_count: int
    measured_items_count: int
    provisional_sums_count: int
    rate_only_count: int
    formula_anomalies: list[dict[str, Any]]
    shared_formula_sheets: list[str]
    reconciliation_diagnostics: list[dict[str, Any]]
    rows: list[ParsedBOQRow]

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def detect_shared_formulas_xml(xlsx_path: Path) -> list[str]:
    flagged: list[str] = []
    with zipfile.ZipFile(xlsx_path, "r") as zf:
        for name in zf.namelist():
            if name.startswith("xl/worksheets/sheet") and name.endswith(".xml"):
                raw = zf.read(name).decode("utf-8", errors="ignore")
                if 't="shared"' in raw:
                    flagged.append(name)
    return flagged


def probe_workbook_structure(
    xlsx_path: Path,
    max_cols_scan: int = 30,
    top_sample_limit: int = 22,
    mid_sample_limit: int = 6,
    bottom_sample_limit: int = 8,
) -> dict[str, Any]:
    """Pass 1: Pure structural & statistical X-ray of any workbook (Zero semantic hardcodes).

    Produces a compact JSON representation (~2-5 KB per sheet) so the LLM Agent can inspect
    the exact layout, merged cells, formulas, headers, continuation rows, and totals in any language
    and synthesize a `WorkbookSchemaContract`.
    """
    wb_f = openpyxl.load_workbook(str(xlsx_path), data_only=False)
    wb_v = openpyxl.load_workbook(str(xlsx_path), data_only=True)

    sheets_probe: list[dict[str, Any]] = []
    for sname in wb_f.sheetnames:
        ws_f = wb_f[sname]
        ws_v = wb_v[sname]
        state = ws_f.sheet_state
        max_r = ws_v.max_row or 0
        max_c = min(ws_v.max_column or 0, max_cols_scan)

        merged_top = [
            str(rng)
            for rng in ws_f.merged_cells.ranges
            if rng.min_row <= 35 and rng.min_col <= max_cols_scan
        ][:40]

        hidden_rows = sum(1 for r in range(1, max_r + 1) if ws_f.row_dimensions[r].hidden)

        formula_errors: list[dict[str, Any]] = []
        non_empty_row_indices: list[int] = []
        col_stats: dict[int, dict[str, Any]] = {
            c: {
                "col_index": c,
                "col_letter": get_column_letter(c),
                "numeric_count": 0,
                "string_count": 0,
                "formula_count": 0,
                "total_str_len": 0,
                "short_tokens": [],
                "formula_samples": [],
            }
            for c in range(1, max_c + 1)
        }

        scan_r_cap = min(max_r, 3000)
        for r in range(1, scan_r_cap + 1):
            row_has_val = False
            for c in range(1, max_c + 1):
                v = ws_v.cell(r, c).value
                f = ws_f.cell(r, c).value
                is_f = isinstance(f, str) and f.startswith("=")
                if is_f:
                    st = col_stats[c]
                    st["formula_count"] += 1
                    if len(st["formula_samples"]) < 3 and f not in st["formula_samples"]:
                        st["formula_samples"].append(f[:60])
                if v is None:
                    continue
                if isinstance(v, str):
                    s = v.strip()
                    if not s:
                        continue
                    row_has_val = True
                    if any(tok in s for tok in EXCEL_ERROR_TOKENS) and len(formula_errors) < 25:
                        formula_errors.append(
                            {"cell": f"{get_column_letter(c)}{r}", "error": s, "formula": str(f or "")[:60]}
                        )
                    st = col_stats[c]
                    st["string_count"] += 1
                    st["total_str_len"] += len(s)
                    if len(s) <= 18 and len(st["short_tokens"]) < 8 and s not in st["short_tokens"]:
                        st["short_tokens"].append(s)
                elif isinstance(v, (int, float, Decimal)) and not isinstance(v, bool):
                    row_has_val = True
                    col_stats[c]["numeric_count"] += 1
            if row_has_val:
                non_empty_row_indices.append(r)

        def _serialize_row(r_idx: int) -> dict[str, Any]:
            cells: dict[str, Any] = {}
            for c in range(1, max_c + 1):
                v = ws_v.cell(r_idx, c).value
                f = ws_f.cell(r_idx, c).value
                is_f = isinstance(f, str) and f.startswith("=")
                if v is None and not is_f:
                    continue
                s_val: Any = v.strip()[:140] if isinstance(v, str) else (v if (isinstance(v, (int, float)) and not isinstance(v, bool)) or v is None else str(v)[:140])
                if s_val == "" and not is_f:
                    continue
                entry: Any = {"v": s_val, "f": f[:60]} if is_f else s_val
                cells[f"C{c}({get_column_letter(c)})"] = entry
            return {
                "row": r_idx,
                "hidden": bool(ws_f.row_dimensions[r_idx].hidden),
                "cells": cells,
            }

        top_indices = non_empty_row_indices[:top_sample_limit]
        bottom_indices = [
            r for r in non_empty_row_indices[-bottom_sample_limit:] if r not in top_indices
        ]
        remaining = [
            r for r in non_empty_row_indices if r not in top_indices and r not in bottom_indices
        ]
        if len(remaining) <= mid_sample_limit:
            mid_indices = remaining
        else:
            step = max(1, len(remaining) // mid_sample_limit)
            mid_indices = remaining[::step][:mid_sample_limit]

        active_col_profiles = []
        for c in range(1, max_c + 1):
            st = col_stats[c]
            if st["numeric_count"] + st["string_count"] + st["formula_count"] == 0:
                continue
            avg_len = round(st["total_str_len"] / st["string_count"], 1) if st["string_count"] else 0.0
            active_col_profiles.append(
                {
                    "col_index": c,
                    "col_letter": st["col_letter"],
                    "numeric_cells": st["numeric_count"],
                    "string_cells": st["string_count"],
                    "formula_cells": st["formula_count"],
                    "avg_string_len": avg_len,
                    "sample_short_tokens": st["short_tokens"],
                    "sample_formulas": st["formula_samples"],
                }
            )

        sheets_probe.append(
            {
                "sheet_name": sname,
                "sheet_state": state,
                "max_row": max_r,
                "max_column": ws_v.max_column or 0,
                "non_empty_rows_count": len(non_empty_row_indices),
                "hidden_rows_count": hidden_rows,
                "merged_ranges_top": merged_top,
                "formula_errors": formula_errors,
                "column_profiles": active_col_profiles,
                "top_rows": [_serialize_row(r) for r in top_indices],
                "mid_rows": [_serialize_row(r) for r in mid_indices],
                "bottom_rows": [_serialize_row(r) for r in bottom_indices],
            }
        )

    wb_f.close()
    wb_v.close()
    return {
        "workbook_file": xlsx_path.name,
        "total_sheets": len(sheets_probe),
        "shared_formula_xml_sheets": detect_shared_formulas_xml(xlsx_path),
        "sheets": sheets_probe,
    }



_DIRECT_REF_RE = re.compile(r"^=(?:'([^']+)'|([A-Za-z0-9_]+))!\$?([A-Za-z]{1,3})\$?(\d+)$|^=\$?([A-Za-z]{1,3})\$?(\d+)$")


def _eval_const_ast(node: ast.AST) -> Decimal:
    if isinstance(node, ast.Expression):
        return _eval_const_ast(node.body)
    if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
        return Decimal(str(node.value))
    if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
        val = _eval_const_ast(node.operand)
        return val if isinstance(node.op, ast.UAdd) else -val
    if isinstance(node, ast.BinOp) and isinstance(node.op, (ast.Add, ast.Sub, ast.Mult, ast.Div)):
        left = _eval_const_ast(node.left)
        right = _eval_const_ast(node.right)
        if isinstance(node.op, ast.Add):
            return left + right
        if isinstance(node.op, ast.Sub):
            return left - right
        if isinstance(node.op, ast.Mult):
            return left * right
        if right != Decimal("0"):
            return left / right
    raise ValueError("Non-constant expression")


def _resolve_uncached_cell(wb_v: Any, wb_f: Any, sheet_name: str, r: int, c: int, depth: int = 0) -> Any:
    ws_v = wb_v[sheet_name]
    val = ws_v.cell(r, c).value
    if val is not None or depth > 2:
        return val
    ws_f = wb_f[sheet_name]
    f_raw = ws_f.cell(r, c).value
    if not isinstance(f_raw, str) or not f_raw.startswith("="):
        return None
    expr = f_raw.strip()
    m_ref = _DIRECT_REF_RE.match(expr)
    if m_ref:
        t_sheet = m_ref.group(1) or m_ref.group(2) or sheet_name
        col_let = m_ref.group(3) or m_ref.group(5)
        t_row = int(m_ref.group(4) or m_ref.group(6))
        if t_sheet in wb_v.sheetnames:
            from openpyxl.utils import column_index_from_string
            t_col = column_index_from_string(col_let)
            return _resolve_uncached_cell(wb_v, wb_f, t_sheet, t_row, t_col, depth + 1)
        return None
    clean_math = expr[1:].strip()
    if re.fullmatch(r"[0-9.+\-*/()\s]+", clean_math):
        try:
            return _eval_const_ast(ast.parse(clean_math, mode="eval"))
        except Exception:
            return None
    return None


def parse_boq_with_schema(
    xlsx_path: Path,
    schema: dict[str, Any],
    include_hidden_rows: bool = True,
) -> WorkbookAuditReport:
    """Pass 2: Execute Agent-synthesized `WorkbookSchemaContract` deterministically at C/Python speed.

    Zero hardcoded column names, zero hardcoded unit lists, zero hardcoded sheet regexes.
    Every project-specific structural rule comes from `schema` synthesized by the Agent after
    inspecting `probe_workbook_structure(xlsx_path)`.
    """
    sheet_specs_list = schema.get("sheets")
    if not isinstance(sheet_specs_list, list) or not sheet_specs_list:
        raise ValueError(
            "[AGENT_SCHEMA_REQUIRED] `WorkbookSchemaContract` must contain a non-empty 'sheets' list "
            "synthesized from `probe_workbook_structure`."
        )
    spec_by_name: dict[str, dict[str, Any]] = {
        str(s["sheet_name"]): s for s in sheet_specs_list if "sheet_name" in s
    }

    wb_f = openpyxl.load_workbook(str(xlsx_path), data_only=False)
    wb_v = openpyxl.load_workbook(str(xlsx_path), data_only=True)

    visible_sheets: list[str] = []
    hidden_sheets: list[str] = []
    skipped_aux: list[str] = []
    hidden_rows_total = 0
    anomalies: list[dict[str, Any]] = []
    parsed_rows: list[ParsedBOQRow] = []
    reconciliation_diagnostics: list[dict[str, Any]] = []

    for sheet_idx, sheet_name in enumerate(wb_f.sheetnames, start=1):
        ws_f = wb_f[sheet_name]
        ws_v = wb_v[sheet_name]
        if ws_f.sheet_state != "visible":
            hidden_sheets.append(sheet_name)
            continue
        visible_sheets.append(sheet_name)

        # 1. Sheet-wide scan for ECMA-376 Excel formula evaluation errors (#VALUE!, #REF!, etc.)
        for er in range(1, min(ws_v.max_row + 1, 2500)):
            for ec in range(1, min(ws_v.max_column + 1, 30)):
                cv = ws_v.cell(er, ec).value
                fv = ws_f.cell(er, ec).value
                if isinstance(cv, str) and any(tok in cv for tok in EXCEL_ERROR_TOKENS):
                    anomalies.append(
                        {
                            "sheet": sheet_name,
                            "row": er,
                            "cell": f"{get_column_letter(ec)}{er}",
                            "type": "EXCEL_FORMULA_ERROR",
                            "detail": f"Cell {sheet_name}!{get_column_letter(ec)}{er} evaluates to {cv} (formula: {fv})",
                        }
                    )

        s_spec = spec_by_name.get(sheet_name) or spec_by_name.get(sheet_name.strip())
        role = str((s_spec or {}).get("sheet_role", "IGNORE")).upper()
        if s_spec is None or role != "BOQ_BILL":
            skipped_aux.append(sheet_name)
            # Optional audit of hardcoded summary lines on SUMMARY_SHEET when Agent specifies summary_amount_col
            if s_spec and role == "SUMMARY_SHEET" and s_spec.get("summary_amount_col"):
                s_col = int(s_spec["summary_amount_col"])
                s_start = int(s_spec.get("data_start_row", 1))
                s_end = int(s_spec.get("data_end_row") or ws_v.max_row)
                for sr in range(s_start, min(s_end, ws_v.max_row) + 1):
                    sv = to_decimal(ws_v.cell(sr, s_col).value)
                    sf = ws_f.cell(sr, s_col).value
                    has_f = isinstance(sf, str) and sf.startswith("=")
                    if sv is not None and sv != Decimal("0") and not has_f:
                        anomalies.append(
                            {
                                "sheet": sheet_name,
                                "row": sr,
                                "type": "HARDCODED_SUMMARY_VALUE",
                                "detail": f"Summary cell {sheet_name}!{get_column_letter(s_col)}{sr} has hardcoded value {sv} without formula.",
                            }
                        )
            continue

        cols = s_spec.get("columns") or {}
        code_c = int(cols.get("code_col") or 0)
        cat_c = int(cols.get("category_col") or 0)
        desc_c = int(cols.get("description_col") or 0)
        if desc_c <= 0:
            raise ValueError(f"Sheet '{sheet_name}' BOQ_BILL schema must specify columns.description_col >= 1.")
        extra_attr_cols: list[dict[str, Any]] = list(cols.get("extra_attribute_cols") or [])
        unit_c = int(cols.get("unit_col") or 0)
        default_unit = str(cols.get("default_unit") or "").strip()
        qty_c = int(cols.get("qty_col") or 0)
        rate_c = int(cols.get("rate_col") or 0)
        amt_c = int(cols.get("amount_col") or 0)

        sem = s_spec.get("row_semantics") or {}
        dec_comma_mode = str(sem.get("decimal_comma_mode", "auto")).lower()
        null_tokens = {str(t).strip().lower() for t in (sem.get("null_tokens") or []) if str(t).strip()}
        rate_only_tokens = {str(t).strip().lower() for t in (sem.get("rate_only_tokens") or []) if str(t).strip()}
        skip_unit_tokens = {str(t).strip().upper() for t in (sem.get("skip_unit_tokens") or []) if str(t).strip()}
        preamble_unit_tokens = {str(t).strip().upper() for t in (sem.get("preamble_unit_tokens") or []) if str(t).strip()}
        prov_unit_tokens = {str(t).strip().upper() for t in (sem.get("provisional_unit_tokens") or []) if str(t).strip()}
        prov_phrases = [str(t).strip().lower() for t in (sem.get("provisional_phrases") or []) if str(t).strip()]
        preamble_phrases = [str(t).strip().lower() for t in (sem.get("preamble_phrases") or []) if str(t).strip()]
        min_preamble_len = int(sem.get("min_unquantified_preamble_len", 180))
        ditto_phrases = [str(t).strip().lower() for t in (sem.get("ditto_phrases") or []) if str(t).strip()]
        subtotal_phrases = [str(t).strip().lower() for t in (sem.get("subtotal_phrases") or []) if str(t).strip()]
        skip_exact_rows = {int(x) for x in (sem.get("skip_exact_rows") or [])}
        unlabeled_amt_is_sub = bool(sem.get("unlabeled_amount_only_is_subtotal", True))
        col1_heading_fallback = bool(sem.get("col1_heading_fallback", True))
        cont_cfg = sem.get("merge_adjacent_tag_continuation") or {}
        cont_enabled = bool(cont_cfg.get("enabled", False))
        cont_max_tag = int(cont_cfg.get("max_tag_chars", 24))
        cont_min_spec = int(cont_cfg.get("min_spec_chars", 18))
        stub_prefixes = [str(p) for p in (sem.get("prepend_prev_clause_for_prefixes") or []) if str(p)]

        disc_rules: list[dict[str, Any]] = list(s_spec.get("discipline_rules") or [])
        default_disc = str(s_spec.get("default_discipline") or "General")

        start_r = int(s_spec.get("data_start_row") or 2)
        end_r = min(ws_v.max_row, int(s_spec["data_end_row"])) if s_spec.get("data_end_row") else ws_v.max_row
        pinned_rows = [int(x) for x in (s_spec.get("pinned_note_rows") or [])]

        section_heading = sheet_name.strip()
        sub_heading = ""
        sheet_preamble = ""
        current_preamble = ""
        last_full_item_desc = ""
        last_clause_text = ""
        safe_sheet = re.sub(r"[^A-Za-z0-9]+", "", sheet_name)[:8].upper() or f"S{sheet_idx}"

        # Pinned sheet-level notes explicitly designated by Agent in `pinned_note_rows`
        for pr in pinned_rows:
            if 1 <= pr <= ws_v.max_row:
                parts = [
                    str(ws_v.cell(pr, pc).value).strip()
                    for pc in range(1, min(15, ws_v.max_column + 1))
                    if ws_v.cell(pr, pc).value is not None and str(ws_v.cell(pr, pc).value).strip()
                ]
                pre_txt = " ".join(parts).strip()
                if pre_txt:
                    sheet_preamble = (sheet_preamble + " | " + pre_txt[:240]).strip(" |")[:360]
                    parsed_rows.append(
                        ParsedBOQRow(
                            master_boq_id=f"BOQ-{safe_sheet}-R{pr:04d}",
                            sheet_name=sheet_name,
                            row_number=pr,
                            item_code="",
                            row_kind="PREAMBLE",
                            raw_description=pre_txt,
                            full_inherited_description=pre_txt,
                            parent_heading=section_heading,
                            preamble_context=sheet_preamble,
                            unit="",
                            quantity=None,
                            rate=None,
                            amount=None,
                            formula_str="",
                            is_hidden_row=bool(ws_f.row_dimensions[pr].hidden),
                            discipline=default_disc,
                            anomalies=[],
                        )
                    )

        sheet_measured_cnt = 0
        sheet_ro_cnt = 0
        sheet_ps_cnt = 0
        sheet_computed_sum = Decimal("0.00")
        detected_subtotals: list[dict[str, Any]] = []

        for r in range(start_r, end_r + 1):
            if r in skip_exact_rows:
                continue

            is_hidden = bool(ws_f.row_dimensions[r].hidden)
            if is_hidden:
                hidden_rows_total += 1
                if not include_hidden_rows:
                    continue

            code_val = ws_v.cell(r, code_c).value if code_c else None
            if code_val is None and code_c:
                cf_raw = str(ws_f.cell(r, code_c).value or "").strip()
                m_rowf = re.fullmatch(r"=ROW\(\)\s*-\s*(\d+)", cf_raw, re.IGNORECASE)
                if m_rowf:
                    code_val = r - int(m_rowf.group(1))
            cat_val = _resolve_uncached_cell(wb_v, wb_f, sheet_name, r, cat_c) if cat_c else None
            desc_val = _resolve_uncached_cell(wb_v, wb_f, sheet_name, r, desc_c)
            unit_val = _resolve_uncached_cell(wb_v, wb_f, sheet_name, r, unit_c) if unit_c else None
            qty_val = _resolve_uncached_cell(wb_v, wb_f, sheet_name, r, qty_c) if qty_c else None
            rate_val = _resolve_uncached_cell(wb_v, wb_f, sheet_name, r, rate_c) if rate_c else None
            amt_val = _resolve_uncached_cell(wb_v, wb_f, sheet_name, r, amt_c) if amt_c else None
            amt_formula = ws_f.cell(r, amt_c).value if amt_c else None

            raw_code_str = re.sub(r"^(\d+)\.0+$", r"\1", str(code_val).strip()) if code_val is not None else ""
            code_str = raw_code_str
            cat_str = str(cat_val).strip() if cat_val is not None else ""
            desc_str = str(desc_val).strip() if desc_val is not None else ""
            unit_str = str(unit_val).strip() if unit_val is not None else ""
            formula_str = str(amt_formula) if isinstance(amt_formula, str) and amt_formula.startswith("=") else ""

            if col1_heading_fallback and not desc_str and code_str and qty_val is None and not unit_str:
                desc_str = code_str
                code_str = ""

            if not desc_str and qty_val is None and amt_val is None:
                continue

            amt_dec = to_decimal(amt_val, null_tokens=null_tokens, decimal_comma_mode=dec_comma_mode)

            # Pure structural handling of unlabeled bottom sum / checker / currency sub-header rows
            if not desc_str and not code_str and not unit_str:
                if unlabeled_amt_is_sub and amt_dec is not None and amt_dec != Decimal("0") and qty_val is None:
                    detected_subtotals.append(
                        {"row": r, "label": "(Unlabeled Total)", "value": str(amt_dec), "has_formula": bool(formula_str)}
                    )
                    if not formula_str:
                        anomalies.append(
                            {
                                "sheet": sheet_name,
                                "row": r,
                                "type": "HARDCODED_SUBTOTAL",
                                "detail": f"Unlabeled total row {r} has hardcoded value {amt_val} with no formula.",
                            }
                        )
                continue

            desc_low = desc_str.lower()
            code_low = code_str.lower()
            is_subtotal_row = any(
                desc_low.startswith(sp) or code_low == sp for sp in subtotal_phrases
            )
            if is_subtotal_row:
                if amt_dec is not None and amt_dec != Decimal("0"):
                    detected_subtotals.append(
                        {"row": r, "label": (desc_str or code_str)[:50], "value": str(amt_dec), "has_formula": bool(formula_str)}
                    )
                    if not formula_str:
                        anomalies.append(
                            {
                                "sheet": sheet_name,
                                "row": r,
                                "type": "HARDCODED_SUBTOTAL",
                                "detail": f"Subtotal '{(desc_str or code_str)[:50]}' has hardcoded value {amt_val} with no formula.",
                            }
                        )
                continue

            if cat_str and cat_str != sub_heading:
                sub_heading = cat_str

            qty_raw_s = str(qty_val or "").strip().lower()
            rate_raw_s = str(rate_val or "").strip().lower()
            is_explicit_ro = (qty_raw_s in rate_only_tokens) or (rate_raw_s in rate_only_tokens)

            eff_nulls = null_tokens | rate_only_tokens
            qty_dec = to_decimal(qty_val, null_tokens=eff_nulls, decimal_comma_mode=dec_comma_mode)
            rate_dec = to_decimal(rate_val, null_tokens=eff_nulls, decimal_comma_mode=dec_comma_mode)

            row_anomalies: list[str] = []
            if is_hidden:
                row_anomalies.append("HIDDEN_ROW")

            # Agent-configured post-row continuation spec merging (e.g. 2-row MEP tag + duty spec)
            if (
                cont_enabled
                and qty_dec is None
                and not unit_str
                and not raw_code_str
                and amt_dec is None
                and not is_explicit_ro
                and parsed_rows
                and parsed_rows[-1].sheet_name == sheet_name
                and parsed_rows[-1].row_kind in ("MEASURED_ITEM", "RATE_ONLY")
                and r == parsed_rows[-1].row_number + 1
                and len(parsed_rows[-1].raw_description) <= cont_max_tag
                and len(desc_str) >= cont_min_spec
                and not desc_str.isupper()
                and not desc_str.rstrip().endswith(":")
            ):
                prev = parsed_rows[-1]
                prev.raw_description = f"{prev.raw_description} — {desc_str}"
                if prev.preamble_context:
                    prev.full_inherited_description = (
                        f"[{prev.parent_heading}] {prev.raw_description} (Preamble: {prev.preamble_context[:320]})"
                    )
                else:
                    prev.full_inherited_description = f"[{prev.parent_heading}] {prev.raw_description}"
                last_full_item_desc = prev.raw_description
                continue

            if unit_str and unit_str.upper() in skip_unit_tokens:
                continue
            if unit_str.upper() in preamble_unit_tokens:
                row_kind = "PREAMBLE"
                current_preamble = (current_preamble + " | " + desc_str[:180]).strip(" |")[-400:]
                full_desc = desc_str
                parent_crumb = section_heading
            elif qty_dec is None and not unit_str and not default_unit and not is_explicit_ro:
                last_clause_text = desc_str
                cased_chars = [ch for ch in desc_str if ch.isalpha() and (ch.isupper() or ch.islower())]
                is_caps_banner = bool(cased_chars) and (sum(1 for ch in cased_chars if ch.isupper()) / len(cased_chars) >= 0.78)
                if any(pp in desc_low for pp in preamble_phrases) or (not is_caps_banner and len(desc_str) >= min_preamble_len):
                    current_preamble = (current_preamble + " | " + desc_str[:220]).strip(" |")[-450:]
                    row_kind = "PREAMBLE"
                else:
                    if is_caps_banner or desc_str.isupper():
                        section_heading = desc_str
                        sub_heading = ""
                    else:
                        sub_heading = desc_str
                    row_kind = "HEADING"
                full_desc = desc_str
                parent_crumb = f"{section_heading} > {sub_heading}".strip(" >")
            else:
                if not unit_str and default_unit and (qty_dec is not None or is_explicit_ro):
                    unit_str = default_unit

                # Assemble multi-column schedule attributes specified in `extra_attribute_cols`
                if extra_attr_cols:
                    labeled_bits: list[str] = []
                    unlabeled_bits: list[str] = []
                    first_attr = ""
                    second_attr = ""
                    for a_spec in extra_attr_cols:
                        ac = int(a_spec["col"])
                        alabel = str(a_spec.get("label") or "").strip()
                        aval = str(ws_v.cell(r, ac).value or "").strip()
                        if not aval:
                            continue
                        if not first_attr:
                            first_attr = aval
                        elif not second_attr:
                            second_attr = aval
                        if alabel:
                            labeled_bits.append(f"{alabel}: {aval}")
                        else:
                            unlabeled_bits.append(aval)
                    if labeled_bits:
                        desc_str = f"{desc_str} ({', '.join(labeled_bits)})"
                    if unlabeled_bits:
                        desc_str = f"{desc_str} — {' | '.join(unlabeled_bits)}"
                    if not code_str and first_attr:
                        code_str = f"{first_attr[:8]}-{second_attr or r}"

                # Prepend preceding clause title for stub rows (e.g. JBCC 'F:...') when configured by Agent
                if stub_prefixes and last_clause_text and any(desc_str.startswith(pfx) for pfx in stub_prefixes):
                    desc_str = f"{last_clause_text} [{desc_str[:32]}...]"

                parent_crumb = f"{section_heading} > {sub_heading}".strip(" >")
                lump_units = {str(u).strip().upper() for u in (sem.get("lump_sum_units") or ["SUM", "ITEM", "LS"])} | prov_unit_tokens
                parent_low = parent_crumb.lower()
                is_prov = (
                    (unit_str.upper() in prov_unit_tokens)
                    or any(phr in desc_low for phr in prov_phrases)
                    or (unit_str.upper() in lump_units and any(phr in parent_low for phr in prov_phrases))
                )
                if is_prov:
                    row_kind = "PROVISIONAL_SUM"
                    sheet_ps_cnt += 1
                    if amt_dec is not None:
                        sheet_computed_sum += amt_dec
                elif is_explicit_ro or qty_dec is None or qty_dec == Decimal("0"):
                    row_kind = "RATE_ONLY"
                    sheet_ro_cnt += 1
                    row_anomalies.append("ZERO_OR_RATE_ONLY_QTY")
                else:
                    row_kind = "MEASURED_ITEM"
                    sheet_measured_cnt += 1
                    if not code_str and cat_str:
                        code_str = f"{cat_str[:10]}-{r}"
                    if amt_dec is not None:
                        sheet_computed_sum += amt_dec

                if ditto_phrases and last_full_item_desc and any(dp in desc_low for dp in ditto_phrases):
                    full_desc = f"[{parent_crumb}] {last_full_item_desc} -> {desc_str}"
                else:
                    full_desc = f"[{parent_crumb}] {desc_str}"
                    last_full_item_desc = desc_str

                eff_preamble = f"{sheet_preamble} | {current_preamble[-220:]}".strip(" |")
                if eff_preamble:
                    full_desc = f"{full_desc} (Preamble: {eff_preamble[:360]})"

                # Deterministic Decimal Extension Audit (Qty * Rate == Amount)
                if qty_dec is not None and qty_dec > Decimal("0") and rate_dec is not None and rate_dec > Decimal("0"):
                    expected = (qty_dec * rate_dec).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
                    actual = (amt_dec if amt_dec is not None else Decimal("0.00")).quantize(
                        Decimal("0.01"), rounding=ROUND_HALF_UP
                    )
                    if amt_c and (amt_val is not None or formula_str):
                        if abs(expected - actual) > Decimal("0.05"):
                            err_tag = "ZEROED_EXTENSION_ERROR" if actual == Decimal("0.00") else "MATH_MISMATCH"
                            row_anomalies.append(f"{err_tag}:{expected}!={actual}")
                            anomalies.append(
                                {
                                    "sheet": sheet_name,
                                    "row": r,
                                    "type": err_tag,
                                    "detail": f"Item {code_str or r}: {qty_dec} * {rate_dec} = {expected}, sheet shows {actual}",
                                }
                            )
                        elif not formula_str and amt_dec is not None:
                            row_anomalies.append("HARDCODED_AMOUNT")

            # Agent-supplied dynamic discipline mapping rules (0 hardcoded keywords in Python)
            row_disc = default_disc
            if disc_rules:
                hdr_probe = f"{parent_crumb} {cat_str}".lower()
                matched_disc = False
                for rule in disc_rules:
                    tokens = [str(x).lower() for x in (rule.get("match_any") or [])]
                    if any(tok in hdr_probe for tok in tokens):
                        row_disc = str(rule["discipline"])
                        matched_disc = True
                        break
                if not matched_disc:
                    for rule in disc_rules:
                        tokens = [str(x).lower() for x in (rule.get("match_any") or [])]
                        if any(tok in desc_low for tok in tokens):
                            row_disc = str(rule["discipline"])
                            break

            eff_p_ctx = f"{sheet_preamble} | {current_preamble[-220:]}".strip(" |")[:360]
            parsed_rows.append(
                ParsedBOQRow(
                    master_boq_id=f"BOQ-{safe_sheet}-R{r:04d}",
                    sheet_name=sheet_name,
                    row_number=r,
                    item_code=code_str,
                    row_kind=row_kind,
                    raw_description=desc_str,
                    full_inherited_description=full_desc,
                    parent_heading=parent_crumb,
                    preamble_context=eff_p_ctx,
                    unit=unit_str,
                    quantity=str(qty_dec) if qty_dec is not None else None,
                    rate=str(rate_dec) if rate_dec is not None else None,
                    amount=str(amt_dec) if amt_dec is not None else None,
                    formula_str=formula_str,
                    is_hidden_row=is_hidden,
                    discipline=row_disc,
                    anomalies=row_anomalies,
                )
            )

        q_sum = sheet_computed_sum.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        rec_status = "UNPRICED_TENDER_BOQ" if q_sum == Decimal("0.00") else "PRICED_COMPUTED"
        if detected_subtotals and q_sum > Decimal("0.00"):
            last_sub = Decimal(detected_subtotals[-1]["value"]).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            rec_status = "RECONCILED_EXACT" if abs(q_sum - last_sub) <= Decimal("0.10") else f"DELTA_{q_sum - last_sub}"

        reconciliation_diagnostics.append(
            {
                "sheet_name": sheet_name,
                "measured_items": sheet_measured_cnt,
                "provisional_sums": sheet_ps_cnt,
                "rate_only_items": sheet_ro_cnt,
                "computed_items_sum": str(q_sum),
                "detected_sheet_subtotals": detected_subtotals,
                "reconciliation_status": rec_status,
            }
        )

    wb_f.close()
    wb_v.close()

    return WorkbookAuditReport(
        file_name=xlsx_path.name,
        visible_sheets=visible_sheets,
        hidden_sheets=hidden_sheets,
        skipped_auxiliary_sheets=skipped_aux,
        hidden_rows_count=hidden_rows_total,
        measured_items_count=sum(1 for x in parsed_rows if x.row_kind == "MEASURED_ITEM"),
        provisional_sums_count=sum(1 for x in parsed_rows if x.row_kind == "PROVISIONAL_SUM"),
        rate_only_count=sum(1 for x in parsed_rows if x.row_kind == "RATE_ONLY"),
        formula_anomalies=anomalies,
        shared_formula_sheets=detect_shared_formulas_xml(xlsx_path),
        reconciliation_diagnostics=reconciliation_diagnostics,
        rows=parsed_rows,
    )


def find_soffice() -> str | None:
    """Locate LibreOffice: $CHARTERQS_SOFFICE, then PATH, then standard per-OS install folders."""
    override = os.environ.get("CHARTERQS_SOFFICE", "").strip()
    if override and Path(override).is_file():
        return override
    on_path = shutil.which("soffice") or shutil.which("libreoffice")
    if on_path:
        return on_path
    candidates: list[Path] = []
    for env_var in ("PROGRAMFILES", "PROGRAMFILES(X86)", "LOCALAPPDATA"):
        base = os.environ.get(env_var)
        if base:
            candidates.append(Path(base) / "LibreOffice" / "program" / "soffice.exe")
            candidates.append(Path(base) / "Programs" / "LibreOffice" / "program" / "soffice.exe")
    candidates.append(Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"))
    return next((str(c) for c in candidates if c.is_file()), None)


def recalculate_and_verify_xlsx(xlsx_path: Path, timeout_sec: int = 120, visible_only: bool = False) -> dict[str, Any]:
    soffice_bin = find_soffice()
    if not soffice_bin:
        return _static_formula_syntax_scan(xlsx_path, note="LibreOffice not installed; ran static XML formula check.")

    with tempfile.TemporaryDirectory() as tmpdir:
        tmp_dir_path = Path(tmpdir)
        profile_dir = tmp_dir_path / "lo_profile"
        src_copy = tmp_dir_path / xlsx_path.name
        shutil.copy2(xlsx_path, src_copy)

        if visible_only:
            wb_chk = openpyxl.load_workbook(str(src_copy), data_only=False)
            hidden_names = [s for s in wb_chk.sheetnames if wb_chk[s].sheet_state != "visible"]
            if len(hidden_names) > 10:
                vis_formulas = []
                for s in wb_chk.sheetnames:
                    if wb_chk[s].sheet_state == "visible":
                        ws_c = wb_chk[s]
                        for rr in range(1, ws_c.max_row + 1):
                            for cc in range(1, ws_c.max_column + 1):
                                fv = ws_c.cell(rr, cc).value
                                if isinstance(fv, str) and fv.startswith("="):
                                    vis_formulas.append(fv)
                joined_vf = " ".join(vis_formulas)
                if not any(hn in joined_vf for hn in hidden_names):
                    for hn in hidden_names:
                        del wb_chk[hn]
                    wb_chk.save(str(src_copy))
            wb_chk.close()

        cmd = [
            soffice_bin,
            # A per-run profile keeps parallel runs isolated; as_uri() yields a valid file:/// URL on Windows too.
            f"-env:UserInstallation={profile_dir.resolve().as_uri()}",
            "--headless",
            "--convert-to",
            "xlsx",
            "--outdir",
            str(tmp_dir_path / "out"),
            str(src_copy),
        ]
        (tmp_dir_path / "out").mkdir(exist_ok=True)
        try:
            proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=timeout_sec)
        except subprocess.TimeoutExpired:
            return {
                **_static_formula_syntax_scan(xlsx_path),
                "engine": "static_xml_fallback",
                "libreoffice_status": f"timeout_after_{timeout_sec}s",
            }
        recalc_file = tmp_dir_path / "out" / xlsx_path.name
        if proc.returncode != 0 or not recalc_file.exists():
            # Report the static check's verdict, but never pretend LibreOffice recalculated the file.
            return {
                **_static_formula_syntax_scan(xlsx_path),
                "engine": "static_xml_fallback",
                "libreoffice_status": "recalc_process_failed",
                "stderr": (proc.stderr or "")[:500],
            }

        wb_val = openpyxl.load_workbook(str(recalc_file), data_only=True)
        wb_frm = openpyxl.load_workbook(str(src_copy), data_only=False)
        errors_found: list[dict[str, Any]] = []
        formula_count = 0

        for sname in wb_val.sheetnames:
            ws_v = wb_val[sname]
            ws_f = wb_frm[sname] if sname in wb_frm.sheetnames else None
            if visible_only and ws_v.sheet_state != "visible":
                continue
            for r in range(1, ws_v.max_row + 1):
                for c in range(1, ws_v.max_column + 1):
                    fval = ws_f.cell(r, c).value if ws_f else None
                    if isinstance(fval, str) and fval.startswith("="):
                        formula_count += 1
                    cval = ws_v.cell(r, c).value
                    if isinstance(cval, str) and any(tok in cval for tok in EXCEL_ERROR_TOKENS):
                        if len(errors_found) < 100:
                            errors_found.append(
                                {
                                    "sheet": sname,
                                    "cell": f"{get_column_letter(c)}{r}",
                                    "error": cval,
                                    "formula": str(fval or ""),
                                }
                            )
        wb_val.close()
        wb_frm.close()
        return {
            "status": "errors_found" if errors_found else "ok",
            "engine": "libreoffice_headless",
            "formula_cells_checked": formula_count,
            "total_errors": len(errors_found),
            "errors": errors_found,
        }


def _static_formula_syntax_scan(xlsx_path: Path, note: str = "") -> dict[str, Any]:
    wb = openpyxl.load_workbook(str(xlsx_path), data_only=False)
    errors: list[dict[str, Any]] = []
    formula_count = 0
    for sname in wb.sheetnames:
        ws = wb[sname]
        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                val = ws.cell(r, c).value
                if isinstance(val, str) and val.startswith("="):
                    formula_count += 1
                    if val.count("(") != val.count(")") or any(tok in val for tok in EXCEL_ERROR_TOKENS):
                        errors.append(
                            {"sheet": sname, "cell": f"{get_column_letter(c)}{r}", "formula": val}
                        )
    wb.close()
    return {
        "status": "errors_found" if errors else "ok",
        "engine": "static_xml_scan",
        "formula_cells_checked": formula_count,
        "total_errors": len(errors),
        "errors": errors[:100],
        "note": note,
    }


def auto_fit_columns(ws: Any, min_width: int = 12, max_width: int = 64) -> None:
    from openpyxl.styles import Alignment, Border, Side

    subtle_row_border = Border(bottom=Side(style="thin", color="E4E4E7"))
    col_widths: dict[int, int] = {}
    for col in ws.columns:
        c_idx = col[0].column
        col_letter = get_column_letter(c_idx)
        max_line = min_width
        has_formula_or_num = False
        for cell in col[:400]:
            v = cell.value
            if v is None:
                continue
            if isinstance(v, (int, float, Decimal)):
                has_formula_or_num = True
                disp = f"{float(v):,.2f}"
                if len(disp) > max_line:
                    max_line = len(disp)
                continue
            if isinstance(v, str) and v.startswith("="):
                has_formula_or_num = True
                max_line = max(max_line, 16)
                continue
            for ln in str(v).splitlines():
                if len(ln) > max_line:
                    max_line = len(ln)
        pad = 6 if has_formula_or_num else 4
        w = max(min_width, min(max_width, max_line + pad))
        col_widths[c_idx] = w
        ws.column_dimensions[col_letter].width = w

    # Compute dynamic row heights & uniform vertical='center' alignment so multi-line rows never stagger!
    for r_idx in range(1, ws.max_row + 1):
        if r_idx == 1:
            ws.row_dimensions[r_idx].height = 28
            for c_idx in range(1, ws.max_column + 1):
                hc = ws.cell(r_idx, c_idx)
                cur_h = hc.alignment
                hc.alignment = Alignment(
                    horizontal=(cur_h.horizontal if (cur_h and cur_h.horizontal) else "left"),
                    vertical="center",
                    wrap_text=True,
                )
            continue
        max_lines = 1
        for c_idx in range(1, ws.max_column + 1):
            cell = ws.cell(r_idx, c_idx)
            cur_al = cell.alignment
            v = cell.value
            is_num_or_f = isinstance(v, (int, float, Decimal)) or (
                isinstance(v, str) and v.startswith("=") and cell.number_format and ("0" in cell.number_format or "%" in cell.number_format)
            )
            default_h = "right" if is_num_or_f else "left"
            horiz = (cur_al.horizontal if (cur_al and cur_al.horizontal) else default_h)
            wrap = bool(cur_al and cur_al.wrap_text)
            if v is not None and not (isinstance(v, str) and v.startswith("=")):
                s = str(v)
                eff_w = max(12, col_widths.get(c_idx, 20) - 3)
                lines_here = sum(max(1, math.ceil(len(ln) / eff_w)) for ln in s.splitlines()) or 1
                if lines_here > 1 or len(s) > eff_w:
                    wrap = True
                if lines_here > max_lines:
                    max_lines = lines_here
            cell.alignment = Alignment(horizontal=horiz, vertical="center", wrap_text=wrap, indent=(1 if horiz == "left" and c_idx > 1 else 0))
            if not (cell.border and (cell.border.top.style or cell.border.bottom.style)):
                cell.border = subtle_row_border
        ws.row_dimensions[r_idx].height = max(21, round(max_lines * 15.0 + 8, 1))

    # Configure clean Landscape A4 fit-to-1-page-wide setup for PDF/Print exports
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    if ws.max_row >= 2:
        ws.print_title_rows = "1:1"


def writeback_rates_to_client_boq(
    orig_boq_path: Path,
    out_boq_path: Path,
    schema: dict[str, Any],
    rates_by_master_id: dict[str, Decimal | str | float],
) -> dict[str, Any]:
    """Non-destructively write final Selling Rates into a clone of the Client's native `.xlsx` BOQ.

    Guarantees:
    1. Preserves 100% of Client formulas (`=ROUND(E6*F6,2)`, `=SUM(...)`), merged cells, styles, and hidden tabs.
    2. Writes strictly into `(sheet_name, row_number, rate_col)` (and `amount_col` ONLY if client sheet has no formula there).
    3. Runs a cell-by-cell Zero-Mutation Integrity Audit verifying `0` client codes, descriptions, units, or quantities changed.
    4. Runs headless LibreOffice formula verification (`0` `#REF!`/`#VALUE!`/`#NAME?` errors on visible BOQ/Summary sheets).
    """
    rep = parse_boq_with_schema(orig_boq_path, schema)
    spec_by_name = {str(s["sheet_name"]): s for s in (schema.get("sheets") or []) if "sheet_name" in s}

    out_boq_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(orig_boq_path, out_boq_path)

    wb_edit = openpyxl.load_workbook(str(out_boq_path), data_only=False)
    written_cells: set[tuple[str, int, int]] = set()
    written_count = 0
    missing_rates: list[str] = []
    computed_extension_total = Decimal("0.00")

    for row in rep.rows:
        if row.row_kind not in ("MEASURED_ITEM", "RATE_ONLY"):
            continue
        s_spec = spec_by_name.get(row.sheet_name) or spec_by_name.get(row.sheet_name.strip())
        if not s_spec:
            continue
        cols = s_spec.get("columns") or {}
        rate_c = int(cols.get("rate_col") or 0)
        amt_c = int(cols.get("amount_col") or 0)
        if rate_c <= 0:
            raise ValueError(f"Sheet '{row.sheet_name}' schema lacks `rate_col` required for Client BOQ write-back.")

        raw_r = rates_by_master_id.get(row.master_boq_id)
        if raw_r is None:
            if row.row_kind == "MEASURED_ITEM":
                missing_rates.append(row.master_boq_id)
            continue

        r_dec = to_decimal(raw_r)
        if r_dec is None:
            missing_rates.append(row.master_boq_id)
            continue
        r_q = r_dec.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

        ws = wb_edit[row.sheet_name]
        ws.cell(row.row_number, rate_c).value = float(r_q)
        written_cells.add((row.sheet_name, row.row_number, rate_c))
        written_count += 1

        if row.row_kind == "MEASURED_ITEM" and row.quantity:
            q_dec = to_decimal(row.quantity) or Decimal("0")
            ext = (q_dec * r_q).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            computed_extension_total += ext
            if amt_c > 0:
                existing_f = ws.cell(row.row_number, amt_c).value
                if not (isinstance(existing_f, str) and existing_f.startswith("=")):
                    ws.cell(row.row_number, amt_c).value = f"=ROUND({get_column_letter(int(cols['qty_col']))}{row.row_number}*{get_column_letter(rate_c)}{row.row_number},2)"
                    written_cells.add((row.sheet_name, row.row_number, amt_c))

    if missing_rates:
        raise ValueError(
            f"[ZERO_BLANK_WRITEBACK_GATE] Refusing incomplete Client BOQ write-back; missing rates for {len(missing_rates)} measured items: {missing_rates[:10]}"
        )

    wb_edit.save(str(out_boq_path))

    # Zero-Mutation Integrity Audit across ALL visible sheets (every non-written cell formula/literal must match 100%!)
    wb_orig_f = openpyxl.load_workbook(str(orig_boq_path), read_only=True, data_only=False)
    mutated_client_cells: list[str] = []
    for sname in wb_orig_f.sheetnames:
        ws_o = wb_orig_f[sname]
        ws_n = wb_edit[sname]
        if ws_o.sheet_state != "visible":
            continue
        for rr, orig_row in enumerate(ws_o.iter_rows(values_only=True), start=1):
            for cc, vo in enumerate(orig_row, start=1):
                if (sname, rr, cc) in written_cells:
                    continue
                vn = ws_n.cell(rr, cc).value
                if vo != vn:
                    mutated_client_cells.append(f"{sname}!{get_column_letter(cc)}{rr}: {vo!r} -> {vn!r}")
    wb_orig_f.close()
    wb_edit.close()

    if mutated_client_cells:
        raise RuntimeError(f"[CLIENT_BOQ_MUTATION_ERROR] Non-rate cells modified: {mutated_client_cells[:5]}")

    recalc = recalculate_and_verify_xlsx(out_boq_path, visible_only=True)
    return {
        "status": "ok",
        "priced_client_boq": str(out_boq_path),
        "items_written": written_count,
        "computed_measured_selling_total": str(computed_extension_total),
        "mutated_non_rate_cells_count": len(mutated_client_cells),
        "formula_verification": recalc,
    }
