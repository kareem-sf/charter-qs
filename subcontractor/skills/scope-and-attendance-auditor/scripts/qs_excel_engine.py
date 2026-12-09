#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "openpyxl>=3.1.2",
# ]
# ///
"""CharterQS Zero-Hardcode Two-Pass Agentic Excel BOQ Engine.

Architecture:
- Pass 1 (`probe_workbook_structure`): Pure structural & statistical X-ray of any Excel workbook
  (sheets, hidden states, merged cell coordinates, ECMA-376 formula errors, column data-type
  distributions, and top/middle/bottom row samples) with ZERO linguistic or template hardcodes.
  Falls back cleanly to 100%-stdlib `zipfile + xml.etree.ElementTree` when `openpyxl` is absent.
- Agent Brain (Host LLM): Inspects the structural X-ray in any language or layout and synthesizes
  a project-specific `WorkbookSchemaContract` JSON (resolving ambiguities with the Engineer via EITL).
- Pass 2 (`parse_boq_with_schema`): Executes the Agent's schema contract deterministically across
  tens of thousands of rows using exact `Decimal` arithmetic, ISO-4217 currency precision,
  hierarchy/preamble inheritance, headless LibreOffice formula verification, and automatic
  `reconciliation_diagnostics`.
"""

from __future__ import annotations

import ast
import hashlib
import math
import os
import re
import shutil
import subprocess
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from dataclasses import asdict, dataclass, field
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any

from qs_core_math import (
    _ARABIC_DIGITS_MAP,
    _INVISIBLE_BIDI_RE,
    ParsedBOQRow,
    excel_number_format,
    is_caps_banner,
    quantize_dec,
    resolve_currency_decimals,
    resolve_rate_decimals,
    to_decimal,
)

try:
    import openpyxl
    from openpyxl.cell.cell import MergedCell
    from openpyxl.styles import Border, Font, PatternFill, Side
    from openpyxl.utils import column_index_from_string, get_column_letter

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
except ImportError:  # pragma: no cover - stdlib fallback when openpyxl is absent
    openpyxl = None  # type: ignore[assignment]
    MergedCell = object  # type: ignore[assignment,misc]
    FONT_HEADER = FONT_SECTION = FONT_INPUT = FONT_FORMULA = FONT_FORMULA_BOLD = FONT_LINK = None  # type: ignore[assignment]
    FILL_NAVY = FILL_SECTION = FILL_INPUT = FILL_ALERT = FILL_BEST = None  # type: ignore[assignment]
    THIN_BORDER_SIDE = GRID_BORDER = None  # type: ignore[assignment]

    def get_column_letter(col_idx: int) -> str:
        letters: list[str] = []
        n = int(col_idx)
        while n > 0:
            n, rem = divmod(n - 1, 26)
            letters.append(chr(65 + rem))
        return "".join(reversed(letters)) or "A"

    def column_index_from_string(col_str: str) -> int:
        idx = 0
        for ch in col_str.strip().upper():
            idx = idx * 26 + (ord(ch) - 64)
        return idx


# ECMA-376 / ISO-29500 standard spreadsheet formula error literals (file-format specification, not domain language)
EXCEL_ERROR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "Err:")


def _require_openpyxl() -> Any:
    if openpyxl is None:
        raise RuntimeError(
            "[DEPENDENCY_MISSING] `openpyxl` is required for Excel workbook parsing/writing. "
            "Install via `pip install openpyxl` or use `probe_workbook_structure` stdlib XML fallback."
        )
    return openpyxl


def _extract_formula_str(raw_f: Any) -> str:
    """Extract formula text starting with '=' from strings or openpyxl ArrayFormula / DataTableFormula objects."""
    if isinstance(raw_f, str):
        s = raw_f.strip()
        return s if s.startswith("=") else ""
    txt = getattr(raw_f, "text", None)
    if isinstance(txt, str):
        s = txt.strip()
        return s if s.startswith("=") else ""
    return ""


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


def _probe_workbook_stdlib_xml(
    xlsx_path: Path,
    max_cols_scan: int = 40,
    top_sample_limit: int = 22,
    mid_sample_limit: int = 6,
    bottom_sample_limit: int = 8,
) -> dict[str, Any]:
    """100%-stdlib OOXML ZIP+ElementTree fallback for `probe_workbook_structure` when `openpyxl` is absent."""
    ns = {
        "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    }
    cell_ref_re = re.compile(r"^([A-Za-z]+)(\d+)$")
    sheets_probe: list[dict[str, Any]] = []
    with zipfile.ZipFile(xlsx_path, "r") as zf:
        shared: list[str] = []
        if "xl/sharedStrings.xml" in zf.namelist():
            sroot = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in sroot.findall("m:si", ns):
                shared.append("".join(t.text or "" for t in si.findall(".//m:t", ns)))
        wb_xml = ET.fromstring(zf.read("xl/workbook.xml"))
        rels_xml = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        rmap = {rel.attrib["Id"]: rel.attrib["Target"].lstrip("/") for rel in rels_xml}

        for sh in wb_xml.findall(".//m:sheet", ns):
            sname = sh.attrib.get("name", "")
            state = sh.attrib.get("state", "visible")
            rid = sh.attrib.get(f"{{{ns['r']}}}id", "")
            target = rmap.get(rid, "")
            if target and not target.startswith("xl/"):
                target = f"xl/{target}"
            if target not in zf.namelist():
                continue
            sxml = ET.fromstring(zf.read(target))
            merged_top = [
                mc.attrib.get("ref", "")
                for mc in sxml.findall(".//m:mergeCells/m:mergeCell", ns)
                if mc.attrib.get("ref")
            ][:40]
            rows_parsed: list[dict[str, Any]] = []
            max_r = 0
            max_c = 0
            hidden_rows = 0
            formula_errors: list[dict[str, Any]] = []
            for r_el in sxml.findall(".//m:sheetData/m:row", ns):
                r_idx = int(r_el.attrib.get("r", "0") or 0)
                max_r = max(max_r, r_idx)
                is_hid = r_el.attrib.get("hidden") in ("1", "true")
                if is_hid:
                    hidden_rows += 1
                cells_out: dict[str, Any] = {}
                for c_el in r_el.findall("m:c", ns):
                    ref = c_el.attrib.get("r", "")
                    m_cr = cell_ref_re.match(ref)
                    if not m_cr:
                        continue
                    c_idx = column_index_from_string(m_cr.group(1))
                    max_c = max(max_c, c_idx)
                    if c_idx > max_cols_scan:
                        continue
                    t = c_el.attrib.get("t", "")
                    f_el = c_el.find("m:f", ns)
                    v_el = c_el.find("m:v", ns)
                    f_txt = f"={f_el.text}" if (f_el is not None and f_el.text) else ""
                    val: Any = v_el.text if v_el is not None else None
                    if t == "s" and isinstance(val, str) and val.isdigit() and int(val) < len(shared):
                        val = shared[int(val)]
                    elif t == "inlineStr":
                        val = "".join(x.text or "" for x in c_el.findall(".//m:t", ns))
                    elif t in ("", "n") and isinstance(val, str):
                        try:
                            val = int(val) if "." not in val and "e" not in val.lower() else float(val)
                        except ValueError:
                            pass
                    if isinstance(val, str) and any(tok in val for tok in EXCEL_ERROR_TOKENS):
                        formula_errors.append({"cell": ref, "error": val, "formula": f_txt[:60]})
                    if val is None and not f_txt:
                        continue
                    cells_out[f"C{c_idx}({m_cr.group(1).upper()})"] = (
                        {"v": val, "f": f_txt[:60]} if f_txt else val
                    )
                if cells_out:
                    rows_parsed.append({"row": r_idx, "hidden": is_hid, "cells": cells_out})

            top_rows = rows_parsed[:top_sample_limit]
            bottom_rows = rows_parsed[-bottom_sample_limit:] if len(rows_parsed) > top_sample_limit else []
            mid_pool = rows_parsed[top_sample_limit : max(top_sample_limit, len(rows_parsed) - bottom_sample_limit)]
            step = max(1, len(mid_pool) // max(1, mid_sample_limit))
            mid_rows = mid_pool[::step][:mid_sample_limit]
            sheets_probe.append(
                {
                    "sheet_name": sname,
                    "sheet_state": state,
                    "max_row": max_r,
                    "max_column": max_c,
                    "non_empty_rows_count": len(rows_parsed),
                    "scanned_rows_cap": max_r,
                    "truncated_scan": False,
                    "hidden_rows_count": hidden_rows,
                    "merged_ranges_top": merged_top,
                    "formula_errors": formula_errors[:40],
                    "column_profiles": [],
                    "top_rows": top_rows,
                    "mid_rows": mid_rows,
                    "bottom_rows": bottom_rows,
                    "engine": "stdlib_ooxml_fallback",
                }
            )
    return {
        "workbook_file": xlsx_path.name,
        "total_sheets": len(sheets_probe),
        "shared_formula_xml_sheets": detect_shared_formulas_xml(xlsx_path),
        "sheets": sheets_probe,
    }


def probe_workbook_structure(
    xlsx_path: Path,
    max_cols_scan: int = 40,
    top_sample_limit: int = 22,
    mid_sample_limit: int = 6,
    bottom_sample_limit: int = 8,
) -> dict[str, Any]:
    """Pass 1: Pure structural & statistical X-ray of any workbook (Zero semantic hardcodes).

    Produces a compact JSON representation (~2-5 KB per sheet) so the LLM Agent can inspect
    the exact layout, merged cells, formulas, headers, continuation rows, and totals in any language
    and synthesize a `WorkbookSchemaContract`.
    """
    if openpyxl is None:
        return _probe_workbook_stdlib_xml(
            xlsx_path,
            max_cols_scan=max_cols_scan,
            top_sample_limit=top_sample_limit,
            mid_sample_limit=mid_sample_limit,
            bottom_sample_limit=bottom_sample_limit,
        )

    wb_f = openpyxl.load_workbook(str(xlsx_path), data_only=False)
    wb_v = openpyxl.load_workbook(str(xlsx_path), data_only=True)

    sheets_probe: list[dict[str, Any]] = []
    for sname in wb_f.sheetnames:
        ws_f = wb_f[sname]
        ws_v = wb_v[sname]
        state = ws_f.sheet_state
        max_r = max(ws_v.max_row or 0, ws_f.max_row or 0)
        max_col_full = max(ws_v.max_column or 0, ws_f.max_column or 0)
        max_c = min(max_col_full, max_cols_scan)

        merged_top = [
            str(rng)
            for rng in ws_f.merged_cells.ranges
            if rng.min_row <= 45 and rng.min_col <= max_cols_scan
        ][:50]

        hidden_rows = sum(1 for rd in ws_f.row_dimensions.values() if rd.hidden)
        hidden_cols = [
            col_key
            for col_key, cd in ws_f.column_dimensions.items()
            if getattr(cd, "hidden", False)
        ]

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

        profile_scan_limit = 3000
        scan_r_cap = min(max_r, profile_scan_limit)
        truncated_scan = max_r > scan_r_cap

        if scan_r_cap > 0 and max_c > 0:
            for r, (v_row, f_row) in enumerate(
                zip(
                    ws_v.iter_rows(min_row=1, max_row=scan_r_cap, max_col=max_c, values_only=True),
                    ws_f.iter_rows(min_row=1, max_row=scan_r_cap, max_col=max_c, values_only=True),
                ),
                start=1,
            ):
                row_has_val = False
                for c, (v, f_raw) in enumerate(zip(v_row, f_row), start=1):
                    f = _extract_formula_str(f_raw)
                    is_f = bool(f)
                    if is_f:
                        row_has_val = True
                        st = col_stats[c]
                        st["formula_count"] += 1
                        if len(st["formula_samples"]) < 3 and f not in st["formula_samples"]:
                            st["formula_samples"].append(f[:80])
                    if v is None:
                        continue
                    if isinstance(v, str):
                        s = v.strip()
                        if not s:
                            continue
                        row_has_val = True
                        if any(tok in s for tok in EXCEL_ERROR_TOKENS) and len(formula_errors) < 40:
                            formula_errors.append(
                                {"cell": f"{get_column_letter(c)}{r}", "error": s, "formula": f[:80]}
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

        if truncated_scan and max_c > 0:
            # Fast tail scan beyond profile_scan_limit so non_empty_rows_count, bottom_rows, and tail formula_errors are exact
            for r, (v_row, f_row) in enumerate(
                zip(
                    ws_v.iter_rows(min_row=scan_r_cap + 1, max_row=max_r, max_col=max_c, values_only=True),
                    ws_f.iter_rows(min_row=scan_r_cap + 1, max_row=max_r, max_col=max_c, values_only=True),
                ),
                start=scan_r_cap + 1,
            ):
                row_has = False
                for c, (v, f_raw) in enumerate(zip(v_row, f_row), start=1):
                    f = _extract_formula_str(f_raw)
                    if f:
                        row_has = True
                    if isinstance(v, str):
                        s = v.strip()
                        if s:
                            row_has = True
                            if any(tok in s for tok in EXCEL_ERROR_TOKENS) and len(formula_errors) < 40:
                                formula_errors.append(
                                    {"cell": f"{get_column_letter(c)}{r}", "error": s, "formula": f[:80]}
                                )
                    elif v is not None and not isinstance(v, bool):
                        row_has = True
                if row_has:
                    non_empty_row_indices.append(r)

        if max_col_full > max_c and max_r > 0 and len(formula_errors) < 40:
            for r, (v_row, f_row) in enumerate(
                zip(
                    ws_v.iter_rows(min_row=1, max_row=max_r, min_col=max_c + 1, max_col=max_col_full, values_only=True),
                    ws_f.iter_rows(min_row=1, max_row=max_r, min_col=max_c + 1, max_col=max_col_full, values_only=True),
                ),
                start=1,
            ):
                for c_off, (v, f_raw) in enumerate(zip(v_row, f_row), start=max_c + 1):
                    if isinstance(v, str):
                        s = v.strip()
                        if s and any(tok in s for tok in EXCEL_ERROR_TOKENS) and len(formula_errors) < 40:
                            f = _extract_formula_str(f_raw)
                            formula_errors.append(
                                {"cell": f"{get_column_letter(c_off)}{r}", "error": s, "formula": f[:80]}
                            )

        def _serialize_row(r_idx: int) -> dict[str, Any]:
            cells: dict[str, Any] = {}
            for c in range(1, max_c + 1):
                v = ws_v.cell(r_idx, c).value
                f = _extract_formula_str(ws_f.cell(r_idx, c).value)
                is_f = bool(f)
                if v is None and not is_f:
                    continue
                s_val: Any = (
                    v.strip()[:140]
                    if isinstance(v, str)
                    else (
                        v
                        if (isinstance(v, (int, float)) and not isinstance(v, bool)) or v is None
                        else str(v)[:140]
                    )
                )
                if s_val == "" and not is_f:
                    continue
                entry: Any = {"v": s_val, "f": f[:80]} if is_f else s_val
                cells[f"C{c}({get_column_letter(c)})"] = entry
            rd = ws_f.row_dimensions.get(r_idx)
            return {
                "row": r_idx,
                "hidden": bool(rd and rd.hidden),
                "cells": cells,
            }

        top_indices = non_empty_row_indices[:top_sample_limit]
        top_set = set(top_indices)
        bottom_indices = [
            r for r in non_empty_row_indices[-bottom_sample_limit:] if r not in top_set
        ]
        bottom_set = set(bottom_indices)
        remaining = [
            r for r in non_empty_row_indices if r not in top_set and r not in bottom_set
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
                "max_column": max_col_full,
                "non_empty_rows_count": len(non_empty_row_indices),
                "scanned_rows_cap": scan_r_cap,
                "truncated_scan": truncated_scan,
                "hidden_rows_count": hidden_rows,
                "hidden_columns": hidden_cols,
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


# Unicode-capable unquoted or single-quoted Excel sheet references (supports Arabic, French, Turkish, CJK, etc.)
_SHEET_PREFIX_PAT = r"(?:(?:'((?:[^']|'')+)'|([^\s'!\[\]:*?/+=\-(),;]+))!)?"
_DIRECT_REF_RE = re.compile(rf"^={_SHEET_PREFIX_PAT}\$?([A-Za-z]{{1,3}})\$?(\d+)$")
_FUNC_CALL_RE = re.compile(r"^=\s*\+?\s*([A-Za-z_][A-Za-z0-9_.]*)\s*\((.*)\)\s*$", re.IGNORECASE)
_RANGE_REF_RE = re.compile(
    rf"^{_SHEET_PREFIX_PAT}\$?([A-Za-z]{{1,3}})\$?(\d+)\s*:\s*\$?([A-Za-z]{{1,3}})\$?(\d+)$"
)
_CELL_REF_RE = re.compile(rf"^{_SHEET_PREFIX_PAT}\$?([A-Za-z]{{1,3}})\$?(\d+)$")
_INLINE_CELL_TOKEN_RE = re.compile(
    r"(?:(?:'((?:[^']|'')+)'|([^\s'!\[\]:*?/+=\-(),;]+))!)?\$?([A-Za-z]{1,3})\$?(\d+)(?!\s*\()"
)
_ROUND_PREC_RE = re.compile(r"ROUND\s*\(.+[,;]\s*([+-]?\d+)\s*\)", re.IGNORECASE)
_MAX_SUM_RANGE_CELLS = 20000


def _quantize_signed_dec(val: Decimal, ndigits: int) -> Decimal:
    """Round Decimal with Excel ROUND(val, ndigits) semantics supporting both >= 0 and negative ndigits (-1, -2, -3)."""
    if ndigits >= 0:
        return quantize_dec(val, ndigits)
    return val.quantize(Decimal(f"1E{-ndigits}"), rounding=ROUND_HALF_UP).quantize(Decimal("1"))


def _split_formula_args(inner: str) -> list[str]:
    """Split top-level Excel function arguments on `,` or `;` (EU locale), respecting quotes and nested parens."""
    args: list[str] = []
    cur: list[str] = []
    in_squote = False
    in_dquote = False
    paren_depth = 0
    i = 0
    n = len(inner)
    while i < n:
        ch = inner[i]
        if ch == "'" and not in_dquote:
            if in_squote and i + 1 < n and inner[i + 1] == "'":
                cur.append("''")
                i += 2
                continue
            in_squote = not in_squote
            cur.append(ch)
        elif ch == '"' and not in_squote:
            in_dquote = not in_dquote
            cur.append(ch)
        elif not in_squote and not in_dquote:
            if ch == "(":
                paren_depth += 1
                cur.append(ch)
            elif ch == ")":
                paren_depth -= 1
                if paren_depth < 0:
                    return []
                cur.append(ch)
            elif ch in (",", ";") and paren_depth == 0:
                args.append("".join(cur).strip())
                cur = []
            else:
                cur.append(ch)
        else:
            cur.append(ch)
        i += 1
    if in_squote or in_dquote or paren_depth != 0:
        return []
    args.append("".join(cur).strip())
    return args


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
        raise ZeroDivisionError("Formula division by zero")
    raise ValueError("Non-constant expression")


def _resolve_uncached_cell(
    wb_v: Any,
    wb_f: Any,
    sheet_name: str,
    r: int,
    c: int,
    depth: int = 0,
    visited: frozenset[tuple[str, int, int]] = frozenset(),
) -> Any:
    ws_v = wb_v[sheet_name]
    val = ws_v.cell(r, c).value
    if val is not None or depth > 8:
        return val
    cell_key = (sheet_name, r, c)
    if cell_key in visited:
        return None
    next_visited = visited | {cell_key}
    ws_f = wb_f[sheet_name]
    expr = _extract_formula_str(ws_f.cell(r, c).value)
    if not expr:
        return None
    if expr.startswith("=+"):
        expr = "=" + expr[2:].lstrip()

    # Top-level direct single-cell reference preserves string values (e.g. ='Hidden_QTO'!E15 -> "m3") as well as numbers
    m_top_ref = _DIRECT_REF_RE.match(expr)
    if m_top_ref:
        raw_sh_top = m_top_ref.group(1).replace("''", "'") if m_top_ref.group(1) is not None else m_top_ref.group(2)
        t_sheet_top = raw_sh_top or sheet_name
        if t_sheet_top not in wb_v.sheetnames:
            return None
        t_col_top = column_index_from_string(m_top_ref.group(3))
        t_row_top = int(m_top_ref.group(4))
        cv_top = _resolve_uncached_cell(wb_v, wb_f, t_sheet_top, t_row_top, t_col_top, depth + 1, next_visited)
        if cv_top is None and not _extract_formula_str(wb_f[t_sheet_top].cell(t_row_top, t_col_top).value):
            return Decimal("0")
        return cv_top

    def _eval_expr(sub_expr: str) -> Decimal | None:
        s = sub_expr.strip()
        if not s:
            return None
        if not s.startswith("="):
            s_eq = "=" + s
        else:
            s_eq = s

        # 1. ROW() helper (e.g. =ROW()-2)
        if re.fullmatch(r"=\s*ROW\s*\(\s*\)\s*(?:[+\-]\s*\d+)?", s_eq, re.IGNORECASE):
            replaced = re.sub(r"ROW\s*\(\s*\)", str(r), s_eq[1:], flags=re.IGNORECASE)
            try:
                return _eval_const_ast(ast.parse(replaced, mode="eval"))
            except Exception:
                return None

        # 2. Direct single-cell reference
        m_ref = _DIRECT_REF_RE.match(s_eq)
        if m_ref:
            raw_sh = m_ref.group(1).replace("''", "'") if m_ref.group(1) is not None else m_ref.group(2)
            t_sheet = raw_sh or sheet_name
            if t_sheet not in wb_v.sheetnames:
                return None
            t_col = column_index_from_string(m_ref.group(3))
            t_row = int(m_ref.group(4))
            cv = _resolve_uncached_cell(wb_v, wb_f, t_sheet, t_row, t_col, depth + 1, next_visited)
            return Decimal("0") if cv is None and not _extract_formula_str(wb_f[t_sheet].cell(t_row, t_col).value) else to_decimal(cv)

        # 3. Top-level function call: SUM, SUBTOTAL, ROUND, ABS, MIN, MAX
        m_fn = _FUNC_CALL_RE.match(s_eq)
        if m_fn:
            fname = m_fn.group(1).upper().replace("_XLFN.", "")
            args = _split_formula_args(m_fn.group(2).strip())
            if args and all(a != "" for a in args):
                if fname in ("SUM", "SUBTOTAL"):
                    sub_func_code = 9
                    if fname == "SUBTOTAL":
                        if len(args) < 2:
                            return None
                        fc_dec = _eval_expr(args[0])
                        if fc_dec is None:
                            return None
                        sub_func_code = int(fc_dec)
                        if sub_func_code not in (
                            1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11,
                            101, 102, 103, 104, 105, 106, 107, 108, 109, 110, 111,
                        ):
                            return None
                        sum_args = args[1:]
                    else:
                        sum_args = args
                    collected_nums: list[Decimal] = []
                    counta_nonempty = 0
                    for arg in sum_args:
                        m_rng = _RANGE_REF_RE.match(arg)
                        if m_rng:
                            raw_sh = m_rng.group(1).replace("''", "'") if m_rng.group(1) is not None else m_rng.group(2)
                            t_sheet = raw_sh or sheet_name
                            if t_sheet not in wb_v.sheetnames:
                                return None
                            c1, r1 = column_index_from_string(m_rng.group(3)), int(m_rng.group(4))
                            c2, r2 = column_index_from_string(m_rng.group(5)), int(m_rng.group(6))
                            r_lo, r_hi = (r1, r2) if r1 <= r2 else (r2, r1)
                            c_lo, c_hi = (c1, c2) if c1 <= c2 else (c2, c1)
                            if (r_hi - r_lo + 1) * (c_hi - c_lo + 1) > _MAX_SUM_RANGE_CELLS:
                                return None
                            t_ws_f = wb_f[t_sheet]
                            af_lo, af_hi = 0, -1
                            if fname == "SUBTOTAL":
                                af_ref = getattr(getattr(t_ws_f, "auto_filter", None), "ref", None)
                                if af_ref:
                                    m_af = _RANGE_REF_RE.match(str(af_ref).strip())
                                    if m_af:
                                        af_r1, af_r2 = int(m_af.group(4)), int(m_af.group(6))
                                        af_lo, af_hi = min(af_r1, af_r2), max(af_r1, af_r2)
                            for rr in range(r_lo, r_hi + 1):
                                if fname == "SUBTOTAL":
                                    rd_sub = t_ws_f.row_dimensions.get(rr)
                                    if rd_sub and rd_sub.hidden and (sub_func_code >= 100 or (af_lo <= rr <= af_hi)):
                                        continue
                                for cc in range(c_lo, c_hi + 1):
                                    if (t_sheet, rr, cc) in next_visited:
                                        return None
                                    raw_sub_f = _extract_formula_str(t_ws_f.cell(rr, cc).value)
                                    if fname == "SUBTOTAL" and raw_sub_f and re.search(r"\bSUBTOTAL\s*\(", raw_sub_f, re.IGNORECASE):
                                        # Excel SUBTOTAL ignores nested SUBTOTAL cells inside its range to prevent 2x double-counting
                                        continue
                                    cv = _resolve_uncached_cell(wb_v, wb_f, t_sheet, rr, cc, depth + 1, next_visited)
                                    if cv is None:
                                        if raw_sub_f:
                                            return None
                                        continue
                                    if isinstance(cv, str):
                                        if any(tok in cv for tok in EXCEL_ERROR_TOKENS):
                                            return None
                                        if cv != "":
                                            counta_nonempty += 1
                                        continue
                                    counta_nonempty += 1
                                    if isinstance(cv, (int, float, Decimal)) and not isinstance(cv, bool):
                                        d = to_decimal(cv)
                                        if d is None:
                                            return None
                                        collected_nums.append(d)
                            continue
                        val_arg = _eval_expr(arg)
                        if val_arg is None:
                            return None
                        counta_nonempty += 1
                        collected_nums.append(val_arg)
                    base_code = sub_func_code - 100 if sub_func_code >= 100 else sub_func_code
                    if fname == "SUM" or base_code == 9:
                        return sum(collected_nums, Decimal("0"))
                    if base_code == 2:
                        return Decimal(len(collected_nums))
                    if base_code == 3:
                        return Decimal(counta_nonempty)
                    if base_code == 1:
                        if not collected_nums:
                            return None
                        return sum(collected_nums, Decimal("0")) / Decimal(len(collected_nums))
                    if not collected_nums:
                        if base_code in (7, 8, 10, 11):
                            return None
                        return Decimal("0")
                    if base_code == 4:
                        return max(collected_nums)
                    if base_code == 5:
                        return min(collected_nums)
                    if base_code == 6:
                        prod = Decimal("1")
                        for x in collected_nums:
                            prod *= x
                        return prod
                    n_cnt = len(collected_nums)
                    if base_code in (7, 10) and n_cnt < 2:
                        return None
                    mean_v = sum(collected_nums, Decimal("0")) / Decimal(n_cnt)
                    ss = sum(((x - mean_v) ** 2 for x in collected_nums), Decimal("0"))
                    var_v = ss / Decimal(n_cnt - 1 if base_code in (7, 10) else n_cnt)
                    return var_v if base_code in (10, 11) else var_v.sqrt()
                if fname == "ROUND" and len(args) == 2:
                    v0 = _eval_expr(args[0])
                    v1 = _eval_expr(args[1])
                    if v0 is None or v1 is None:
                        return None
                    return _quantize_signed_dec(v0, int(v1))
                if fname == "ABS" and len(args) == 1:
                    v0 = _eval_expr(args[0])
                    return abs(v0) if v0 is not None else None

        # 4. General arithmetic expression containing cell references and/or constants (e.g. =E6*F6, =A5+1, =(F2+G2)*E2)
        body = s_eq[1:].strip()
        if ":" in body or '"' in body:
            return None

        failed = False

        def _sub_cell(m: re.Match[str]) -> str:
            nonlocal failed
            raw_sh = m.group(1).replace("''", "'") if m.group(1) is not None else m.group(2)
            t_sheet = raw_sh or sheet_name
            if t_sheet not in wb_v.sheetnames:
                failed = True
                return "0"
            t_col = column_index_from_string(m.group(3))
            t_row = int(m.group(4))
            if (t_sheet, t_row, t_col) in next_visited:
                failed = True
                return "0"
            cv = _resolve_uncached_cell(wb_v, wb_f, t_sheet, t_row, t_col, depth + 1, next_visited)
            if cv is None:
                if _extract_formula_str(wb_f[t_sheet].cell(t_row, t_col).value):
                    failed = True
                    return "0"
                return "0"
            d = to_decimal(cv)
            if d is None:
                failed = True
                return "0"
            return f"({d})"

        # Allow nested ROUND(...) inside arithmetic by evaluating inner ROUND calls first
        round_inner_re = re.compile(r"\bROUND\s*\(([^()]+)\)", re.IGNORECASE)
        for _ in range(3):
            m_ri = round_inner_re.search(body)
            if not m_ri:
                break
            r_val = _eval_expr("=ROUND(" + m_ri.group(1) + ")")
            if r_val is None:
                return None
            body = body[: m_ri.start()] + f"({r_val})" + body[m_ri.end() :]

        substituted = _INLINE_CELL_TOKEN_RE.sub(_sub_cell, body)
        if failed:
            return None
        substituted = re.sub(r"(\d+(?:\.\d+)?)\s*%", r"(\1/100)", substituted)
        if re.fullmatch(r"[0-9.+\-*/()\s]+", substituted):
            try:
                return _eval_const_ast(ast.parse(substituted, mode="eval"))
            except Exception:
                return None
        return None

    return _eval_expr(expr)


def _build_safe_sheet_map(sheetnames: list[str]) -> dict[str, str]:
    """Generate deterministic, collision-free `safe_sheet` prefixes for all sheets in a workbook."""
    bases: list[tuple[int, str, str]] = []
    for idx, sname in enumerate(sheetnames, start=1):
        alnum = re.sub(r"[^A-Za-z0-9]+", "", sname).upper()
        base = alnum[:8] if alnum else f"S{idx}"
        bases.append((idx, sname, base))

    counts = Counter(base for _, _, base in bases)
    used: set[str] = {base for _, _, base in bases if counts[base] == 1}
    safe_map: dict[str, str] = {}

    for idx, sname, base in bases:
        if counts[base] == 1:
            safe_map[sname] = base
        else:
            digest = hashlib.sha256(sname.encode("utf-8")).hexdigest().upper()
            candidate = f"{base}_{digest[:6]}"
            if candidate in used:
                candidate = f"{base}_{digest[:10]}"
            if candidate in used:
                candidate = f"{base}_{digest[:6]}_{idx}"
            used.add(candidate)
            safe_map[sname] = candidate
    return safe_map


def _build_horizontal_merge_anchor_map(ws_f: Any) -> dict[tuple[int, int], tuple[int, int]]:
    """Map secondary cells `(r, c)` inside a single-row horizontal merge to their anchor `(min_row, min_col)`."""
    anchor_map: dict[tuple[int, int], tuple[int, int]] = {}
    for rng in ws_f.merged_cells.ranges:
        if rng.min_row == rng.max_row and rng.max_col > rng.min_col:
            anchor = (rng.min_row, rng.min_col)
            for cc in range(rng.min_col + 1, rng.max_col + 1):
                anchor_map[(rng.min_row, cc)] = anchor
    return anchor_map


def _matches_subtotal_phrase(desc_low: str, code_low: str, subtotal_phrases: list[str]) -> bool:
    for sp in subtotal_phrases:
        if not sp:
            continue
        if desc_low.startswith(sp) or desc_low.endswith(sp) or code_low == sp:
            return True
        if len(desc_low) <= 90 and re.search(rf"(?:^|[\s\-:/(]){re.escape(sp)}(?:$|[\s\-:/)])", desc_low):
            return True
    return False


def parse_boq_with_schema(
    xlsx_path: Path,
    schema: dict[str, Any],
    include_hidden_rows: bool = True,
    workbook_prefix: str = "",
) -> WorkbookAuditReport:
    """Pass 2: Execute Agent-synthesized `WorkbookSchemaContract` deterministically at C/Python speed.

    Zero hardcoded column names, zero hardcoded unit lists, zero hardcoded sheet regexes.
    Every project-specific structural rule comes from `schema` synthesized by the Agent after
    inspecting `probe_workbook_structure(xlsx_path)`.
    """
    _require_openpyxl()
    sheet_specs_list = schema.get("sheets")
    if not isinstance(sheet_specs_list, list) or not sheet_specs_list:
        raise ValueError(
            "[AGENT_SCHEMA_REQUIRED] `WorkbookSchemaContract` must contain a non-empty 'sheets' list "
            "synthesized from `probe_workbook_structure`."
        )
    spec_by_name: dict[str, dict[str, Any]] = {
        str(s["sheet_name"]): s for s in sheet_specs_list if "sheet_name" in s
    }

    amt_decimals = resolve_currency_decimals(
        schema.get("currency"), schema.get("currency_decimals")
    )
    ext_tol = max(Decimal("0.05"), (Decimal(10) ** (-amt_decimals)) * Decimal("5")) if amt_decimals > 0 else Decimal("1")

    wb_f = openpyxl.load_workbook(str(xlsx_path), data_only=False)
    wb_v = openpyxl.load_workbook(str(xlsx_path), data_only=True)
    safe_sheet_map = _build_safe_sheet_map(wb_f.sheetnames)
    clean_wb_pfx = re.sub(r"[^A-Za-z0-9]+", "", workbook_prefix).upper()[:8]

    visible_sheets: list[str] = []
    hidden_sheets: list[str] = []
    skipped_aux: list[str] = []
    hidden_rows_total = 0
    anomalies: list[dict[str, Any]] = []
    parsed_rows: list[ParsedBOQRow] = []
    reconciliation_diagnostics: list[dict[str, Any]] = []

    for sheet_name in wb_f.sheetnames:
        ws_f = wb_f[sheet_name]
        ws_v = wb_v[sheet_name]
        if ws_f.sheet_state != "visible":
            hidden_sheets.append(sheet_name)
            continue
        visible_sheets.append(sheet_name)

        max_r_full = max(ws_v.max_row or 0, ws_f.max_row or 0)
        max_c_full = max(ws_v.max_column or 0, ws_f.max_column or 0)

        # 1. Full sheet-wide streaming scan for ECMA-376 Excel formula evaluation errors (zero row/col truncation!)
        if max_r_full > 0 and max_c_full > 0:
            for er, (v_erow, f_erow) in enumerate(
                zip(
                    ws_v.iter_rows(min_row=1, max_row=max_r_full, max_col=max_c_full, values_only=True),
                    ws_f.iter_rows(min_row=1, max_row=max_r_full, max_col=max_c_full, values_only=True),
                ),
                start=1,
            ):
                for ec, (cv, fv_raw) in enumerate(zip(v_erow, f_erow), start=1):
                    if isinstance(cv, str) and any(tok in cv for tok in EXCEL_ERROR_TOKENS):
                        fv = _extract_formula_str(fv_raw) or str(fv_raw or "")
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
            if s_spec and role == "SUMMARY_SHEET" and s_spec.get("summary_amount_col"):
                s_col = int(s_spec["summary_amount_col"])
                s_start = int(s_spec.get("data_start_row", 1))
                s_end = int(s_spec.get("data_end_row") or max_r_full)
                for sr in range(s_start, min(s_end, max_r_full) + 1):
                    sv = to_decimal(ws_v.cell(sr, s_col).value)
                    has_f = bool(_extract_formula_str(ws_f.cell(sr, s_col).value))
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

        sheet_amt_decimals = resolve_currency_decimals(
            s_spec.get("currency") or schema.get("currency"),
            s_spec.get("currency_decimals") if "currency_decimals" in s_spec else schema.get("currency_decimals"),
        )
        sheet_tol = max(Decimal("0.05"), (Decimal(10) ** (-sheet_amt_decimals)) * Decimal("5")) if sheet_amt_decimals > 0 else Decimal("1")

        top_sem = schema.get("row_semantics") or {}
        sheet_sem = s_spec.get("row_semantics") or {}
        sem = {**top_sem, **sheet_sem}
        row_overrides = s_spec.get("row_overrides") or {}
        dec_comma_mode = str(sem.get("decimal_comma_mode", "auto")).lower()
        cur_tokens = {str(t).strip().lower() for t in (sem.get("currency_tokens") or []) if str(t).strip()} or None
        null_tokens = {str(t).strip().lower() for t in (sem.get("null_tokens") or []) if str(t).strip()}
        rate_only_tokens = {str(t).strip().lower() for t in (sem.get("rate_only_tokens") or []) if str(t).strip()}
        rate_only_phrases = [str(t).strip().lower() for t in (sem.get("rate_only_phrases") or []) if str(t).strip()]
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
        lump_units = {str(u).strip().upper() for u in (sem.get("lump_sum_units") or []) if str(u).strip()} | prov_unit_tokens

        disc_rules: list[dict[str, Any]] = list(s_spec.get("discipline_rules") or [])
        default_disc = str(s_spec.get("default_discipline") or "General")

        start_r = int(s_spec.get("data_start_row") or 2)
        end_r = min(max_r_full, int(s_spec["data_end_row"])) if s_spec.get("data_end_row") else max_r_full
        pinned_rows = [int(x) for x in (s_spec.get("pinned_note_rows") or [])]

        section_heading = sheet_name.strip()
        sub_heading = ""
        sheet_preamble = ""
        current_preamble = ""
        last_full_item_desc = ""
        last_clause_text = ""
        base_safe_sheet = safe_sheet_map[sheet_name]
        safe_sheet = f"{clean_wb_pfx}_{base_safe_sheet}" if clean_wb_pfx else base_safe_sheet
        merge_anchors = _build_horizontal_merge_anchor_map(ws_f)

        for pr in pinned_rows:
            if 1 <= pr <= max_r_full:
                parts = [
                    str(ws_v.cell(pr, pc).value).strip()
                    for pc in range(1, max_c_full + 1)
                    if ws_v.cell(pr, pc).value is not None and str(ws_v.cell(pr, pc).value).strip()
                ]
                pre_txt = " ".join(parts).strip()
                if pre_txt:
                    sheet_preamble = (sheet_preamble + " | " + pre_txt).strip(" |")
                    rd_p = ws_f.row_dimensions.get(pr)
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
                            preamble_context=sheet_preamble[:500],
                            unit="",
                            quantity=None,
                            rate=None,
                            amount=None,
                            formula_str="",
                            is_hidden_row=bool(rd_p and rd_p.hidden),
                            discipline=default_disc,
                            anomalies=[],
                        )
                    )

        sheet_measured_cnt = 0
        sheet_ro_cnt = 0
        sheet_ps_cnt = 0
        sheet_priced_items_cnt = 0
        sheet_computed_sum = Decimal("0")
        detected_subtotals: list[dict[str, Any]] = []

        for r in range(start_r, end_r + 1):
            if r in skip_exact_rows:
                continue

            rd_r = ws_f.row_dimensions.get(r)
            is_hidden = bool(rd_r and rd_r.hidden)
            if is_hidden:
                hidden_rows_total += 1
                if not include_hidden_rows:
                    continue

            code_val = _resolve_uncached_cell(wb_v, wb_f, sheet_name, r, code_c) if code_c else None
            cat_val = _resolve_uncached_cell(wb_v, wb_f, sheet_name, r, cat_c) if cat_c else None
            desc_val = _resolve_uncached_cell(wb_v, wb_f, sheet_name, r, desc_c)
            if desc_val is None and (r, desc_c) in merge_anchors:
                ar, ac = merge_anchors[(r, desc_c)]
                if ac != code_c:
                    desc_val = _resolve_uncached_cell(wb_v, wb_f, sheet_name, ar, ac)
                elif code_val is not None:
                    # Horizontal banner merged across code_col..desc_col
                    desc_val = code_val
                    code_val = None
            unit_val = _resolve_uncached_cell(wb_v, wb_f, sheet_name, r, unit_c) if unit_c else None
            qty_raw_f = _extract_formula_str(ws_f.cell(r, qty_c).value) if qty_c else ""
            qty_has_formula = bool(qty_raw_f)
            qty_val = _resolve_uncached_cell(wb_v, wb_f, sheet_name, r, qty_c) if qty_c else None
            rate_val = _resolve_uncached_cell(wb_v, wb_f, sheet_name, r, rate_c) if rate_c else None
            amt_val = _resolve_uncached_cell(wb_v, wb_f, sheet_name, r, amt_c) if amt_c else None
            formula_str = _extract_formula_str(ws_f.cell(r, amt_c).value) if amt_c else ""

            raw_code_str = re.sub(r"^(\d+)\.0+$", r"\1", str(code_val).strip()) if code_val is not None else ""
            code_str = raw_code_str
            cat_str = str(cat_val).strip() if cat_val is not None else ""
            desc_str = str(desc_val).strip() if desc_val is not None else ""
            unit_str = str(unit_val).strip() if unit_val is not None else ""

            if col1_heading_fallback and not desc_str and code_str and qty_val is None and not qty_has_formula and not unit_str:
                desc_str = code_str
                code_str = ""

            if not desc_str and qty_val is None and not qty_has_formula and amt_val is None:
                continue

            amt_dec = to_decimal(
                amt_val, null_tokens=null_tokens, decimal_comma_mode=dec_comma_mode, currency_tokens=cur_tokens
            )

            # Pure structural handling of unlabeled bottom sum / checker / currency sub-header rows
            if not desc_str and not code_str and not unit_str:
                if unlabeled_amt_is_sub and amt_dec is not None and amt_dec != Decimal("0") and qty_val is None and not qty_has_formula:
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
            eff_nulls = null_tokens | rate_only_tokens
            qty_dec = to_decimal(
                qty_val, null_tokens=eff_nulls, decimal_comma_mode=dec_comma_mode, currency_tokens=cur_tokens
            )
            rate_dec = to_decimal(
                rate_val, null_tokens=eff_nulls, decimal_comma_mode=dec_comma_mode, currency_tokens=cur_tokens
            )

            is_subtotal_row = (
                qty_dec is None
                and not qty_has_formula
                and rate_dec is None
                and _matches_subtotal_phrase(desc_low, code_low, subtotal_phrases)
            )
            if is_subtotal_row:
                if amt_dec is not None and amt_dec != Decimal("0"):
                    detected_subtotals.append(
                        {"row": r, "label": (desc_str or code_str)[:60], "value": str(amt_dec), "has_formula": bool(formula_str)}
                    )
                    if not formula_str:
                        anomalies.append(
                            {
                                "sheet": sheet_name,
                                "row": r,
                                "type": "HARDCODED_SUBTOTAL",
                                "detail": f"Subtotal '{(desc_str or code_str)[:60]}' has hardcoded value {amt_val} with no formula.",
                            }
                        )
                continue

            if cat_str and cat_str != sub_heading:
                sub_heading = cat_str

            qty_raw_s = ("" if qty_val is None else str(qty_val)).strip().lower()
            rate_raw_s = ("" if rate_val is None else str(rate_val)).strip().lower()
            unit_low = unit_str.lower()

            is_explicit_ro = (
                (bool(qty_raw_s) and qty_raw_s in rate_only_tokens)
                or (bool(rate_raw_s) and rate_raw_s in rate_only_tokens)
                or (bool(unit_low) and unit_low in rate_only_tokens)
                or any(phr in desc_low for phr in rate_only_phrases)
                or (
                    (qty_dec is None or qty_dec == Decimal("0"))
                    and any(
                        len(tok) >= 4 and re.search(rf"\b{re.escape(tok)}\b", desc_low)
                        for tok in rate_only_tokens
                    )
                )
            )

            row_anomalies: list[str] = []
            if is_hidden:
                row_anomalies.append("HIDDEN_ROW")

            # Agent-configured post-row continuation spec merging (e.g. 2-row MEP tag + duty spec)
            if (
                cont_enabled
                and qty_dec is None
                and not qty_has_formula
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
                and not is_caps_banner(desc_str)
                and not desc_str.rstrip().endswith(":")
            ):
                prev = parsed_rows[-1]
                prev.raw_description = f"{prev.raw_description} - {desc_str}"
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
            ov_entry = row_overrides.get(str(r)) or row_overrides.get(r) or {}
            ov_kind = str(ov_entry.get("row_kind") or "").strip().upper() if isinstance(ov_entry, dict) else ""
            if ov_kind == "RATE_ONLY":
                is_explicit_ro = True
            if ov_kind == "PREAMBLE" or (unit_str and unit_str.upper() in preamble_unit_tokens):
                row_kind = "PREAMBLE"
                current_preamble = (current_preamble + " | " + desc_str[:220]).strip(" |")[-450:]
                full_desc = desc_str
                parent_crumb = section_heading
            elif ov_kind == "HEADING":
                last_clause_text = desc_str
                caps_banner = is_caps_banner(desc_str)
                if caps_banner or (not code_str and desc_str.rstrip().endswith(":")) or not sub_heading:
                    section_heading = desc_str
                    sub_heading = ""
                else:
                    sub_heading = desc_str
                row_kind = "HEADING"
                full_desc = desc_str
                parent_crumb = f"{section_heading} > {sub_heading}".strip(" >")
            elif (
                ov_kind not in ("PROVISIONAL_SUM", "RATE_ONLY", "MEASURED_ITEM")
                and qty_dec is None
                and not qty_has_formula
                and not unit_str
                and rate_dec is None
                and amt_dec is None
                and not is_explicit_ro
            ):
                # Unquantified, unpriced, unitless row -> HEADING or PREAMBLE even when `default_unit` is configured!
                last_clause_text = desc_str
                caps_banner = is_caps_banner(desc_str)
                if any(pp in desc_low for pp in preamble_phrases) or (not caps_banner and len(desc_str) >= min_preamble_len):
                    current_preamble = (current_preamble + " | " + desc_str[:240]).strip(" |")[-480:]
                    row_kind = "PREAMBLE"
                else:
                    if caps_banner or (not code_str and desc_str.rstrip().endswith(":")) or not sub_heading:
                        section_heading = desc_str
                        sub_heading = ""
                    else:
                        sub_heading = desc_str
                    row_kind = "HEADING"
                full_desc = desc_str
                parent_crumb = f"{section_heading} > {sub_heading}".strip(" >")
            else:
                if not unit_str and default_unit and (qty_dec is not None or qty_has_formula or is_explicit_ro):
                    unit_str = default_unit

                if extra_attr_cols:
                    labeled_bits: list[str] = []
                    unlabeled_bits: list[str] = []
                    first_attr = ""
                    second_attr = ""
                    for a_spec in extra_attr_cols:
                        ac = int(a_spec["col"])
                        alabel = str(a_spec.get("label") or "").strip()
                        raw_av = _resolve_uncached_cell(wb_v, wb_f, sheet_name, r, ac)
                        aval = "" if raw_av is None else str(raw_av).strip()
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
                        desc_str = f"{desc_str} - {' | '.join(unlabeled_bits)}"
                    if not code_str and first_attr:
                        code_str = f"{first_attr[:8]}-{second_attr or r}"

                if stub_prefixes and last_clause_text and any(desc_str.startswith(pfx) for pfx in stub_prefixes):
                    desc_str = f"{last_clause_text} [{desc_str[:32]}...]"

                parent_crumb = f"{section_heading} > {sub_heading}".strip(" >")
                parent_low = parent_crumb.lower()
                is_prov = (
                    ov_kind == "PROVISIONAL_SUM"
                    or (bool(unit_str) and unit_str.upper() in prov_unit_tokens)
                    or any(phr in desc_low for phr in prov_phrases)
                    or (bool(unit_str) and unit_str.upper() in lump_units and any(phr in parent_low for phr in prov_phrases))
                )
                if is_prov:
                    row_kind = "PROVISIONAL_SUM"
                    sheet_ps_cnt += 1
                    if qty_dec is None and qty_has_formula:
                        row_anomalies.append("UNCACHED_QTY_FORMULA")
                    if amt_dec is not None:
                        sheet_computed_sum += amt_dec
                    if (rate_dec is not None and rate_dec != Decimal("0")) or (amt_dec is not None and amt_dec != Decimal("0")):
                        sheet_priced_items_cnt += 1
                elif is_explicit_ro:
                    row_kind = "RATE_ONLY"
                    sheet_ro_cnt += 1
                    row_anomalies.append("ZERO_OR_RATE_ONLY_QTY")
                elif qty_dec is None and qty_has_formula:
                    row_kind = "MEASURED_ITEM"
                    sheet_measured_cnt += 1
                    row_anomalies.append("UNCACHED_QTY_FORMULA")
                    anomalies.append(
                        {
                            "sheet": sheet_name,
                            "row": r,
                            "cell": f"{get_column_letter(qty_c)}{r}",
                            "type": "UNCACHED_QTY_FORMULA",
                            "detail": f"Item {code_str or r}: qty cell {sheet_name}!{get_column_letter(qty_c)}{r} has uncached/unresolvable formula {qty_raw_f!r}",
                        }
                    )
                    if not code_str and cat_str:
                        code_str = f"{cat_str[:10]}-{r}"
                    if amt_dec is not None:
                        sheet_computed_sum += amt_dec
                    if (rate_dec is not None and rate_dec != Decimal("0")) or (amt_dec is not None and amt_dec != Decimal("0")):
                        sheet_priced_items_cnt += 1
                elif qty_dec is None:
                    row_kind = "RATE_ONLY"
                    sheet_ro_cnt += 1
                    row_anomalies.append("ZERO_OR_RATE_ONLY_QTY")
                else:
                    row_kind = "MEASURED_ITEM"
                    sheet_measured_cnt += 1
                    if qty_dec == Decimal("0"):
                        qty_dec = Decimal("0")
                        row_anomalies.append("ZERO_QUANTITY")
                    if not code_str and cat_str:
                        code_str = f"{cat_str[:10]}-{r}"
                    if amt_dec is not None:
                        sheet_computed_sum += amt_dec
                    if (rate_dec is not None and rate_dec != Decimal("0")) or (amt_dec is not None and amt_dec != Decimal("0")):
                        sheet_priced_items_cnt += 1

                if ditto_phrases and last_full_item_desc and any(dp in desc_low for dp in ditto_phrases):
                    full_desc = f"[{parent_crumb}] {last_full_item_desc} -> {desc_str}"
                else:
                    full_desc = f"[{parent_crumb}] {desc_str}"
                    last_full_item_desc = desc_str

                eff_preamble = f"{sheet_preamble} | {current_preamble[-240:]}".strip(" |")
                if eff_preamble:
                    full_desc = f"{full_desc} (Preamble: {eff_preamble[:380]})"

                # Deterministic Decimal Extension Audit (honoring formula ROUND(..., N) or currency minor-unit decimals)
                if qty_dec is not None and qty_dec != Decimal("0") and rate_dec is not None and rate_dec != Decimal("0"):
                    eff_dp = sheet_amt_decimals
                    m_rp = _ROUND_PREC_RE.search(formula_str)
                    if m_rp:
                        eff_dp = max(-6, min(6, int(m_rp.group(1))))
                    expected = _quantize_signed_dec(qty_dec * rate_dec, eff_dp)
                    actual = _quantize_signed_dec(amt_dec if amt_dec is not None else Decimal("0"), eff_dp)
                    eff_tol = max(
                        sheet_tol,
                        ext_tol,
                        (Decimal(10) ** (-eff_dp)) * Decimal("5") if eff_dp > 0 else Decimal("1"),
                    )
                    if amt_c and (amt_val is not None or formula_str):
                        if abs(expected - actual) > eff_tol:
                            err_tag = "ZEROED_EXTENSION_ERROR" if actual == Decimal("0") else "MATH_MISMATCH"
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

            row_disc = default_disc
            if disc_rules:
                hdr_probe = f"{parent_crumb} {cat_str}".lower()
                matched_disc = False
                for rule in disc_rules:
                    tokens = [str(x).lower() for x in (rule.get("match_any") or [])]
                    if not tokens and rule.get("heading_contains"):
                        tokens = [str(rule["heading_contains"]).lower()]
                    if any(tok in hdr_probe for tok in tokens):
                        row_disc = str(rule["discipline"])
                        matched_disc = True
                        break
                if not matched_disc:
                    for rule in disc_rules:
                        tokens = [str(x).lower() for x in (rule.get("match_any") or [])]
                        if not tokens and rule.get("heading_contains"):
                            tokens = [str(rule["heading_contains"]).lower()]
                        if any(tok in desc_low for tok in tokens):
                            row_disc = str(rule["discipline"])
                            break

            eff_p_ctx = f"{sheet_preamble} | {current_preamble[-240:]}".strip(" |")[:420]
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

        q_sum = quantize_dec(sheet_computed_sum, sheet_amt_decimals)
        rec_tol = max(Decimal("0.10"), (Decimal(10) ** (-sheet_amt_decimals)) * Decimal("10")) if sheet_amt_decimals > 0 else Decimal("1")
        has_nonzero_subtotal = any(
            quantize_dec(Decimal(s["value"]), sheet_amt_decimals) != Decimal("0")
            for s in detected_subtotals
        )
        if sheet_priced_items_cnt == 0 and q_sum == Decimal("0") and not has_nonzero_subtotal:
            rec_status = "UNPRICED_TENDER_BOQ"
        else:
            rec_status = "PRICED_COMPUTED"
            if detected_subtotals:
                sub_vals = [quantize_dec(Decimal(s["value"]), sheet_amt_decimals) for s in detected_subtotals]
                last_sub = sub_vals[-1]
                if abs(q_sum - last_sub) <= rec_tol or any(abs(q_sum - sv) <= rec_tol for sv in sub_vals):
                    rec_status = "RECONCILED_EXACT"
                else:
                    rec_status = f"DELTA_{q_sum - last_sub}"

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
    _require_openpyxl()
    soffice_bin = find_soffice()
    if not soffice_bin:
        return _static_formula_syntax_scan(
            xlsx_path,
            note="LibreOffice not installed; ran static + reference formula check.",
            visible_only=visible_only,
        )

    with tempfile.TemporaryDirectory() as tmpdir:
        tmp_dir_path = Path(tmpdir)
        profile_dir = tmp_dir_path / "lo_profile"
        src_copy = tmp_dir_path / xlsx_path.name
        shutil.copy2(xlsx_path, src_copy)

        if visible_only:
            is_xlsm = xlsx_path.suffix.lower() == ".xlsm"
            wb_chk = openpyxl.load_workbook(str(src_copy), data_only=False, keep_vba=is_xlsm)
            hidden_names = [s for s in wb_chk.sheetnames if wb_chk[s].sheet_state != "visible"]
            if len(hidden_names) > 10:
                vis_formulas: list[str] = []
                for s in wb_chk.sheetnames:
                    if wb_chk[s].sheet_state == "visible":
                        ws_c = wb_chk[s]
                        for row_vals in ws_c.iter_rows(values_only=True):
                            for fv_raw in row_vals:
                                fv = _extract_formula_str(fv_raw)
                                if fv:
                                    vis_formulas.append(fv)
                for dn in wb_chk.defined_names.values():
                    dn_txt = getattr(dn, "attr_text", "") or ""
                    if dn_txt:
                        vis_formulas.append(str(dn_txt))
                joined_vf = " ".join(vis_formulas)
                has_indirect_or_3d = "INDIRECT(" in joined_vf.upper() or bool(
                    re.search(r"(?:'[^'!]+:[^']+'!|:[^!,\s']+!)", joined_vf)
                )
                hidden_tokens = set(hidden_names) | {hn.replace("'", "''") for hn in hidden_names}
                if not has_indirect_or_3d and not any(ht in joined_vf for ht in hidden_tokens):
                    for hn in hidden_names:
                        del wb_chk[hn]
                    wb_chk.save(str(src_copy))
            wb_chk.close()

        cmd = [
            soffice_bin,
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
                **_static_formula_syntax_scan(xlsx_path, visible_only=visible_only),
                "engine": "static_xml_fallback",
                "recalculated_by_calc_engine": False,
                "libreoffice_status": f"timeout_after_{timeout_sec}s",
            }
        recalc_file = tmp_dir_path / "out" / f"{src_copy.stem}.xlsx"
        if not recalc_file.exists():
            recalc_file = tmp_dir_path / "out" / xlsx_path.name
        if proc.returncode != 0 or not recalc_file.exists():
            return {
                **_static_formula_syntax_scan(xlsx_path, visible_only=visible_only),
                "engine": "static_xml_fallback",
                "recalculated_by_calc_engine": False,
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
            max_r = max(ws_v.max_row or 0, ws_f.max_row or 0 if ws_f else 0)
            max_c = max(ws_v.max_column or 0, ws_f.max_column or 0 if ws_f else 0)
            if max_r == 0 or max_c == 0:
                continue
            f_rows = ws_f.iter_rows(min_row=1, max_row=max_r, max_col=max_c, values_only=True) if ws_f else ([None] * max_c for _ in range(max_r))
            for r, (v_row, f_row) in enumerate(
                zip(ws_v.iter_rows(min_row=1, max_row=max_r, max_col=max_c, values_only=True), f_rows),
                start=1,
            ):
                for c, (cval, f_raw) in enumerate(zip(v_row, f_row), start=1):
                    fval = _extract_formula_str(f_raw)
                    if fval:
                        formula_count += 1
                    if isinstance(cval, str) and any(tok in cval for tok in EXCEL_ERROR_TOKENS):
                        if len(errors_found) < 100:
                            errors_found.append(
                                {
                                    "sheet": sname,
                                    "cell": f"{get_column_letter(c)}{r}",
                                    "error": cval,
                                    "formula": fval,
                                }
                            )
        wb_val.close()
        wb_frm.close()
        return {
            "status": "errors_found" if errors_found else "ok",
            "engine": "libreoffice_headless",
            "recalculated_by_calc_engine": True,
            "formula_cells_checked": formula_count,
            "total_errors": len(errors_found),
            "errors": errors_found,
        }


_STATIC_SHEET_REF_RE = re.compile(r"(?:'((?:[^']|'')+)'|([A-Za-z0-9_.\u0080-\uffff]+))!\$?[A-Za-z]{1,3}\$?\d+")
_LITERAL_DIV_ZERO_RE = re.compile(r"/\s*0(?:\.0+)?(?![0-9])")


_FORMULA_DQ_STR_RE = re.compile(r'"(?:[^"]|"")*"')


def _static_formula_syntax_scan(xlsx_path: Path, note: str = "", visible_only: bool = False) -> dict[str, Any]:
    _require_openpyxl()
    wb = openpyxl.load_workbook(str(xlsx_path), read_only=True, data_only=False)
    known_sheets = set(wb.sheetnames)
    errors: list[dict[str, Any]] = []
    formula_count = 0
    for sname in wb.sheetnames:
        ws = wb[sname]
        if visible_only and getattr(ws, "sheet_state", "visible") != "visible":
            continue
        for r, row_vals in enumerate(ws.iter_rows(values_only=True), start=1):
            for c, val_raw in enumerate(row_vals, start=1):
                val = _extract_formula_str(val_raw)
                if not val:
                    if isinstance(val_raw, str) and any(tok in val_raw for tok in EXCEL_ERROR_TOKENS):
                        errors.append({"sheet": sname, "cell": f"{get_column_letter(c)}{r}", "error": val_raw, "formula": ""})
                    continue
                formula_count += 1
                bad_reason = ""
                if val.count('"') % 2 != 0:
                    bad_reason = "Unbalanced double quotes in formula"
                else:
                    val_no_str = _FORMULA_DQ_STR_RE.sub('""', val)
                    if val_no_str.count("(") != val_no_str.count(")"):
                        bad_reason = "Unbalanced parentheses in formula"
                    elif any(tok in val_no_str for tok in EXCEL_ERROR_TOKENS):
                        bad_reason = "Literal error token in formula"
                    elif _LITERAL_DIV_ZERO_RE.search(val_no_str):
                        bad_reason = "#DIV/0! literal division by zero"
                    else:
                        for m_sh in _STATIC_SHEET_REF_RE.finditer(val_no_str):
                            ref_sh = m_sh.group(1).replace("''", "'") if m_sh.group(1) is not None else m_sh.group(2)
                            if ref_sh and "[" not in ref_sh and ref_sh not in known_sheets:
                                bad_reason = f"#REF! missing worksheet '{ref_sh}'"
                                break
                if bad_reason:
                    errors.append(
                        {"sheet": sname, "cell": f"{get_column_letter(c)}{r}", "error": bad_reason, "formula": val}
                    )
    wb.close()
    return {
        "status": "errors_found" if errors else "ok",
        "engine": "static_xml_scan",
        "recalculated_by_calc_engine": False,
        "formula_cells_checked": formula_count,
        "total_errors": len(errors),
        "errors": errors[:100],
        "note": note,
    }


def auto_fit_columns(ws: Any, min_width: int = 12, max_width: int = 64, rtl: bool = False) -> None:
    _require_openpyxl()
    from openpyxl.styles import Alignment, Border, Side

    if rtl and getattr(ws, "views", None) and getattr(ws.views, "sheetView", None):
        ws.views.sheetView[0].rightToLeft = True

    subtle_row_border = Border(bottom=Side(style="thin", color="E4E4E7"))
    max_r = ws.max_row or 1
    max_c = ws.max_column or 1
    sample_r = min(max_r, 400)

    max_lines_by_col: dict[int, int] = {c: min_width for c in range(1, max_c + 1)}
    has_num_by_col: dict[int, bool] = {c: False for c in range(1, max_c + 1)}

    for row_vals in ws.iter_rows(min_row=1, max_row=sample_r, max_col=max_c, values_only=True):
        for c_idx, v in enumerate(row_vals, start=1):
            if v is None:
                continue
            if isinstance(v, (int, float, Decimal)) and not isinstance(v, bool):
                has_num_by_col[c_idx] = True
                disp = f"{Decimal(str(v)):,.2f}"
                if len(disp) > max_lines_by_col[c_idx]:
                    max_lines_by_col[c_idx] = len(disp)
            elif isinstance(v, str) and v.startswith("="):
                has_num_by_col[c_idx] = True
                max_lines_by_col[c_idx] = max(max_lines_by_col[c_idx], 16)
            else:
                for ln in str(v).splitlines():
                    if len(ln) > max_lines_by_col[c_idx]:
                        max_lines_by_col[c_idx] = len(ln)

    col_widths: dict[int, int] = {}
    for c_idx in range(1, max_c + 1):
        pad = 6 if has_num_by_col[c_idx] else 4
        w = max(min_width, min(max_width, max_lines_by_col[c_idx] + pad))
        col_widths[c_idx] = w
        ws.column_dimensions[get_column_letter(c_idx)].width = w

    for r_idx in range(1, max_r + 1):
        if r_idx == 1:
            ws.row_dimensions[r_idx].height = 28
            for c_idx in range(1, max_c + 1):
                hc = ws.cell(r_idx, c_idx)
                cur_h = hc.alignment
                hc.alignment = Alignment(
                    horizontal=(cur_h.horizontal if (cur_h and cur_h.horizontal) else ("right" if rtl else "left")),
                    vertical="center",
                    wrap_text=True,
                )
            continue
        max_lines = 1
        for c_idx in range(1, max_c + 1):
            cell = ws.cell(r_idx, c_idx)
            cur_al = cell.alignment
            v = cell.value
            f_txt = _extract_formula_str(v)
            is_num_or_f = (isinstance(v, (int, float, Decimal)) and not isinstance(v, bool)) or (
                bool(f_txt) and cell.number_format and ("0" in cell.number_format or "%" in cell.number_format)
            )
            default_h = "right" if (is_num_or_f or rtl) else "left"
            horiz = cur_al.horizontal if (cur_al and cur_al.horizontal) else default_h
            wrap = bool(cur_al and cur_al.wrap_text)
            if v is not None and not f_txt:
                s = str(v)
                eff_w = max(12, col_widths.get(c_idx, 20) - 3)
                lines_here = sum(max(1, math.ceil(len(ln) / eff_w)) for ln in s.splitlines()) or 1
                if lines_here > 1 or len(s) > eff_w:
                    wrap = True
                if lines_here > max_lines:
                    max_lines = lines_here
            cell.alignment = Alignment(
                horizontal=horiz,
                vertical="center",
                wrap_text=wrap,
                indent=(1 if horiz == "left" and c_idx > 1 and not rtl else 0),
            )
            if not (cell.border and (cell.border.top.style or cell.border.bottom.style)):
                cell.border = subtle_row_border
        ws.row_dimensions[r_idx].height = max(21, round(max_lines * 15.0 + 8, 1))

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    if max_r >= 2:
        ws.print_title_rows = "1:1"


def _effective_rate_precision(raw_dec: Decimal, base_rate_decimals: int) -> int:
    """Preserve significant unit-rate decimals (up to 6 dp) when a micro-rate or 3-dp currency rate is supplied."""
    tup = raw_dec.normalize().as_tuple()
    sig_dp = max(0, -int(tup.exponent)) if isinstance(tup.exponent, int) else base_rate_decimals
    return min(6, max(base_rate_decimals, sig_dp))


def writeback_rates_to_client_boq(
    orig_boq_path: Path,
    out_boq_path: Path,
    schema: dict[str, Any],
    rates_by_master_id: dict[str, Decimal | str | float],
) -> dict[str, Any]:
    """Non-destructively write final Selling Rates into a clone of the Client's native `.xlsx`/`.xlsm` BOQ.

    Guarantees:
    1. Preserves 100% of Client formulas (`=ROUND(E6*F6,2)`, `ArrayFormula`, `=SUM(...)`), VBA macros, merged cells, styles, and hidden tabs.
    2. Honors project `currency` / `currency_decimals` (0, 2, 3, or 4 dp) and unit-rate precision (no forced `0.01` truncation on 3-dp KWD/BHD/OMR/JOD or micro-rates).
    3. Writes strictly into `(sheet_name, row_number, rate_col)` (and `amount_col` ONLY if client sheet has no formula there).
    4. Runs a cell-by-cell Zero-Mutation Integrity Audit across ALL worksheets (visible & hidden).
    5. Runs headless LibreOffice formula verification (`0` `#REF!`/`#VALUE!`/`#NAME?` errors on visible BOQ/Summary sheets).
    """
    _require_openpyxl()
    inc_hidden = bool(schema.get("include_hidden_rows", False))
    rep = parse_boq_with_schema(orig_boq_path, schema, include_hidden_rows=True)
    spec_by_name = {str(s["sheet_name"]): s for s in (schema.get("sheets") or []) if "sheet_name" in s}

    amt_dp = resolve_currency_decimals(schema.get("currency"), schema.get("currency_decimals"))
    base_rate_dp = resolve_rate_decimals(amt_dp, schema.get("rate_decimals"))

    seen_master_ids: dict[str, tuple[str, int]] = {}
    seen_targets: set[tuple[str, int]] = set()
    missing_rates: list[str] = []
    planned_writes: list[tuple[ParsedBOQRow, int, int, int, Decimal, int]] = []

    for row in rep.rows:
        if row.row_kind not in ("MEASURED_ITEM", "RATE_ONLY"):
            continue
        if row.is_hidden_row and not inc_hidden and row.master_boq_id not in rates_by_master_id:
            continue
        if row.master_boq_id in seen_master_ids:
            prev_sheet, prev_row = seen_master_ids[row.master_boq_id]
            raise ValueError(
                f"[DUPLICATE_MASTER_BOQ_ID] Duplicate master_boq_id '{row.master_boq_id}' "
                f"targeting both {prev_sheet}!R{prev_row} and {row.sheet_name}!R{row.row_number}."
            )
        seen_master_ids[row.master_boq_id] = (row.sheet_name, row.row_number)
        target = (row.sheet_name, row.row_number)
        if target in seen_targets:
            raise ValueError(
                f"[DUPLICATE_WRITEBACK_TARGET] Multiple BOQ rows target the same cell {row.sheet_name}!R{row.row_number}."
            )
        seen_targets.add(target)

        s_spec = spec_by_name.get(row.sheet_name) or spec_by_name.get(row.sheet_name.strip())
        if not s_spec:
            continue
        cols = s_spec.get("columns") or {}
        rate_c = int(cols.get("rate_col") or 0)
        amt_c = int(cols.get("amount_col") or 0)
        qty_c = int(cols.get("qty_col") or 0)
        if rate_c <= 0:
            raise ValueError(f"Sheet '{row.sheet_name}' schema lacks `rate_col` required for Client BOQ write-back.")

        sheet_dp = resolve_currency_decimals(
            s_spec.get("currency") or schema.get("currency"),
            s_spec.get("currency_decimals") if "currency_decimals" in s_spec else schema.get("currency_decimals"),
        )
        sheet_rdp = resolve_rate_decimals(
            sheet_dp,
            s_spec.get("rate_decimals") if "rate_decimals" in s_spec else base_rate_dp,
        )

        raw_r = rates_by_master_id.get(row.master_boq_id)
        if raw_r is None:
            if row.row_kind == "MEASURED_ITEM":
                missing_rates.append(row.master_boq_id)
            continue

        r_dec = to_decimal(raw_r)
        if r_dec is None:
            missing_rates.append(row.master_boq_id)
            continue
        eff_rdp = _effective_rate_precision(r_dec, sheet_rdp)
        r_q = quantize_dec(r_dec, eff_rdp)
        planned_writes.append((row, rate_c, amt_c, qty_c, r_q, sheet_dp))

    if missing_rates:
        raise ValueError(
            f"[ZERO_BLANK_WRITEBACK_GATE] Refusing incomplete Client BOQ write-back; missing rates for {len(missing_rates)} measured items: {missing_rates[:10]}"
        )

    keep_vba = orig_boq_path.suffix.lower() == ".xlsm"

    with tempfile.TemporaryDirectory() as stage_dir:
        staged_path = Path(stage_dir) / out_boq_path.name
        shutil.copy2(orig_boq_path, staged_path)

        wb_edit = openpyxl.load_workbook(str(staged_path), data_only=False, keep_vba=keep_vba)
        written_cells: set[tuple[str, int, int]] = set()
        written_count = 0
        computed_extension_total = Decimal("0")

        try:
            for row, rate_c, amt_c, qty_c, r_q, sheet_dp in planned_writes:
                ws = wb_edit[row.sheet_name]
                target_cell = ws.cell(row.row_number, rate_c)
                if isinstance(target_cell, MergedCell):
                    raise ValueError(
                        f"[MERGED_RATE_CELL_ERROR] Target rate cell {row.sheet_name}!{get_column_letter(rate_c)}{row.row_number} is a non-anchor MergedCell."
                    )
                target_cell.value = r_q
                written_cells.add((row.sheet_name, row.row_number, rate_c))
                written_count += 1

                if row.row_kind == "MEASURED_ITEM" and row.quantity:
                    q_dec = to_decimal(row.quantity) or Decimal("0")
                    eff_ext_dp = sheet_dp
                    if amt_c > 0:
                        existing_f = _extract_formula_str(ws.cell(row.row_number, amt_c).value)
                        m_rp = _ROUND_PREC_RE.search(existing_f)
                        if m_rp:
                            eff_ext_dp = max(-6, min(6, int(m_rp.group(1))))
                        elif qty_c > 0 and not existing_f:
                            amt_cell = ws.cell(row.row_number, amt_c)
                            if not isinstance(amt_cell, MergedCell):
                                amt_cell.value = f"=ROUND({get_column_letter(qty_c)}{row.row_number}*{get_column_letter(rate_c)}{row.row_number},{sheet_dp})"
                                written_cells.add((row.sheet_name, row.row_number, amt_c))
                    ext = _quantize_signed_dec(q_dec * r_q, eff_ext_dp)
                    computed_extension_total += ext

            wb_edit.save(str(staged_path))

            # Zero-Mutation Integrity Audit across ALL sheets (visible AND hidden!)
            wb_orig_f = openpyxl.load_workbook(str(orig_boq_path), data_only=False, keep_vba=keep_vba)
            mutated_client_cells: list[str] = []
            try:
                for sname in wb_orig_f.sheetnames:
                    ws_o = wb_orig_f[sname]
                    ws_n = wb_edit[sname]
                    max_rr = max(ws_o.max_row or 0, ws_n.max_row or 0)
                    max_cc = max(ws_o.max_column or 0, ws_n.max_column or 0)
                    if max_rr == 0 or max_cc == 0:
                        continue
                    for rr, (o_row, n_row) in enumerate(
                        zip(
                            ws_o.iter_rows(min_row=1, max_row=max_rr, max_col=max_cc, values_only=True),
                            ws_n.iter_rows(min_row=1, max_row=max_rr, max_col=max_cc, values_only=True),
                        ),
                        start=1,
                    ):
                        for cc, (vo, vn) in enumerate(zip(o_row, n_row), start=1):
                            if (sname, rr, cc) in written_cells:
                                continue
                            fo, fn = _extract_formula_str(vo), _extract_formula_str(vn)
                            if (fo or fn) and fo == fn:
                                continue
                            if vo != vn:
                                mutated_client_cells.append(f"{sname}!{get_column_letter(cc)}{rr}: {vo!r} -> {vn!r}")
            finally:
                wb_orig_f.close()
        finally:
            wb_edit.close()

        if mutated_client_cells:
            raise RuntimeError(f"[CLIENT_BOQ_MUTATION_ERROR] Non-rate cells modified: {mutated_client_cells[:5]}")

        recalc = recalculate_and_verify_xlsx(staged_path, visible_only=True)

        out_boq_path.parent.mkdir(parents=True, exist_ok=True)
        tmp_commit = out_boq_path.parent / f".{out_boq_path.name}.{os.getpid()}.tmp"
        try:
            shutil.copy2(staged_path, tmp_commit)
            os.replace(tmp_commit, out_boq_path)
        except Exception:
            if tmp_commit.exists():
                tmp_commit.unlink(missing_ok=True)
            raise

    return {
        "status": "ok",
        "priced_client_boq": str(out_boq_path),
        "currency_decimals": amt_dp,
        "items_written": written_count,
        "computed_measured_selling_total": str(quantize_dec(computed_extension_total, amt_dp)),
        "mutated_non_rate_cells_count": len(mutated_client_cells),
        "formula_verification": recalc,
    }


extract_formula_str = _extract_formula_str
resolve_uncached_cell = _resolve_uncached_cell
