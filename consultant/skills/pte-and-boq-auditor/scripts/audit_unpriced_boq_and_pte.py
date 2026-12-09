#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""PQS Pre-Publication BOQ Hygiene Auditor & Atomic 8-Vector Confidential PTE Leak Sanitizer."""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.utils import column_index_from_string, get_column_letter

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_core_math import resolve_currency_decimals, to_decimal  # noqa: E402
from qs_excel_engine import (  # noqa: E402
    EXCEL_ERROR_TOKENS,
    extract_formula_str,
    parse_boq_with_schema,
    probe_workbook_structure,
    recalculate_and_verify_xlsx,
)

_NEUTRAL_CREATORS = frozenset({"", "openpyxl", "tender issue", "charterqs"})
_NEUTRAL_TITLES = frozenset({"", "tender issue"})
_DEFAULT_PROVISIONAL_SUMMARY_TOKENS = (
    "provisional",
    "contingency",
    "contingencies",
    "احتياطي",
    "مبلغ احتياطي",
    "somme provisoire",
)
_ROUND_ARG2_RE = re.compile(
    r"\b(?:ROUND|ROUNDUP|ROUNDDOWN|MROUND|TRUNC)\s*\((.*?)[,;]\s*\d+\s*\)",
    re.IGNORECASE,
)
_CELL_TOKEN_RE = re.compile(r"\$?[A-Za-z]{1,3}\$?\d+")
_SHEET_REF_EXTRACT_RE = re.compile(
    r"(?:^|[,(+\-*/=<>:&])\s*(?:'((?:[^']|'')+)'|([A-Za-z0-9_.\u0080-\uffff]+))!"
)
_STANDALONE_NUM_RE = re.compile(r"(?<![A-Za-z0-9_.])\d+(?:\.\d+)?(?![A-Za-z0-9_])")


def _col_to_index(col_spec: int | str) -> int:
    if isinstance(col_spec, int):
        return col_spec
    s = str(col_spec).strip()
    if s.isdigit():
        return int(s)
    return column_index_from_string(s)


def _clear_cell_safe(ws: Any, r: int, c: int) -> None:
    cell = ws.cell(r, c)
    if cell.comment is not None:
        cell.comment = None
    if not isinstance(cell, MergedCell):
        cell.value = None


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


def _formula_refs_bad_targets(f_str: str, bad_sheets: set[str], bad_names: set[str]) -> bool:
    if not f_str:
        return False
    if "[" in f_str and "]" in f_str:
        return True
    if any(tok in f_str for tok in EXCEL_ERROR_TOKENS):
        return True
    if bad_sheets:
        bad_low = {s.lower() for s in bad_sheets}
        for m in _SHEET_REF_EXTRACT_RE.finditer(f_str):
            sh = (m.group(1).replace("''", "'") if m.group(1) is not None else m.group(2) or "").strip()
            if sh.lower() in bad_low:
                return True
    if bad_names:
        for dn in bad_names:
            if dn and re.search(rf"(?<![A-Za-z0-9_.]){re.escape(dn)}(?![A-Za-z0-9_(])", f_str, flags=re.IGNORECASE):
                return True
    return False


def _classify_defined_name_leak(
    dn_name: str,
    dn: Any,
    hidden_sheets: set[str],
    visible_sheets: set[str],
) -> str | None:
    """Return leak classification string if DefinedName is confidential/dangling, else None."""
    attr_text = str(getattr(dn, "attr_text", "") or "").strip()
    if not attr_text:
        return "empty_defined_name"
    if _defined_name_refs_sheets(dn, hidden_sheets):
        return "references_hidden_sheet"
    if "[" in attr_text and "]" in attr_text:
        return "references_external_workbook"
    if any(tok in attr_text for tok in EXCEL_ERROR_TOKENS):
        return "contains_error_token"

    body = attr_text.lstrip("=").strip()
    if "!" not in body:
        if to_decimal(body) is not None:
            return "numeric_constant_literal"
        if re.fullmatch(r"[0-9.+\-*/()\s%]+", body) and any(ch.isdigit() for ch in body):
            return "numeric_constant_expression"
        return None

    vis_low = {s.lower() for s in visible_sheets}
    hid_low = {s.lower() for s in hidden_sheets}
    for m in _SHEET_REF_EXTRACT_RE.finditer(attr_text):
        sh = (m.group(1).replace("''", "'") if m.group(1) is not None else m.group(2) or "").strip()
        if sh and sh.lower() not in vis_low and sh.lower() not in hid_low:
            return f"references_missing_sheet:{sh}"
    return None


def _is_embedded_rate_formula(
    f_str: str,
    row_num: int,
    rate_col: int,
    bad_sheets: set[str],
    bad_names: set[str],
) -> bool:
    """Detect embedded PTE rate multipliers or secret references inside a BOQ amount_col formula."""
    if not f_str:
        return False
    stripped_zero = f_str.lstrip("=+ ").strip()
    if stripped_zero in {"0", "0.0", "0.00", '""'}:
        return False
    if _formula_refs_bad_targets(f_str, bad_sheets, bad_names):
        return True
    if rate_col > 0:
        r_let = get_column_letter(rate_col)
        refs_rate_cell = bool(
            re.search(rf"(?<![A-Za-z0-9_])\$?{r_let}\$?{row_num}(?!\d)", f_str, flags=re.IGNORECASE)
        )
        if not refs_rate_cell:
            return True

    # Strip quoted strings/sheet names, ROUND(..., dp) precision arg, function names, and cell coordinates
    probe = re.sub(r'"[^"]*"', '""', f_str)
    probe = re.sub(r"'(?:[^']|'')*'!", "", probe)
    for _ in range(3):
        next_p = _ROUND_ARG2_RE.sub(r"(\1)", probe)
        if next_p == probe:
            break
        probe = next_p
    probe = re.sub(r"[A-Za-z0-9_.\u0080-\uffff]+!", "", probe)
    probe = re.sub(r"\b[A-Za-z_][A-Za-z0-9_.]*\s*\(", "(", probe)
    probe = _CELL_TOKEN_RE.sub("CELL", probe)

    for m_num in _STANDALONE_NUM_RE.finditer(probe):
        tok = m_num.group(0)
        if tok not in {"0", "0.0", "0.00", "0.000", "1", "1.0", "100", "100.0"}:
            return True
    return False


def _inspect_zip_leak_parts(xlsx_path: Path) -> dict[str, Any]:
    threaded_count = 0
    threaded_files: list[str] = []
    persons_files: list[str] = []
    custom_prop_files: list[str] = []
    external_link_files: list[str] = []
    pivot_cache_files: list[str] = []

    with zipfile.ZipFile(xlsx_path, "r") as zf:
        for name in zf.namelist():
            low = name.lower()
            if low.startswith("xl/threadedcomments/") and low.endswith(".xml"):
                threaded_files.append(name)
                try:
                    root = ET.fromstring(zf.read(name))
                    cnt = sum(1 for el in root.iter() if el.tag.lower().endswith("threadedcomment"))
                    threaded_count += max(1, cnt)
                except Exception:
                    threaded_count += 1
            elif low.startswith("xl/persons/") and not low.endswith("/"):
                persons_files.append(name)
            elif low == "docprops/custom.xml" or (low.startswith("customxml/") and not low.endswith("/")):
                custom_prop_files.append(name)
            elif low.startswith("xl/externallinks/") and not low.endswith("/"):
                external_link_files.append(name)
            elif low.startswith("xl/pivotcache/") and not low.endswith("/"):
                pivot_cache_files.append(name)

    return {
        "threaded_comments_count": threaded_count,
        "threaded_comment_files": threaded_files,
        "persons_files": persons_files,
        "custom_prop_files": custom_prop_files,
        "external_link_files": external_link_files,
        "pivot_cache_files": pivot_cache_files,
    }


def _should_drop_ooxml_part(part_name: str) -> bool:
    low = part_name.lstrip("/").lower()
    if low == "docprops/custom.xml":
        return True
    for prefix in (
        "xl/threadedcomments/",
        "xl/persons/",
        "customxml/",
        "xl/externallinks/",
        "xl/pivotcache/",
    ):
        if low.startswith(prefix):
            return True
    if low.startswith("xl/comments") and low.endswith(".xml"):
        return True
    return False


def _scrub_ooxml_zip_packages(xlsx_path: Path) -> None:
    """Strip threadedComments, persons, customProps, customXml, externalLinks, and pivotCaches from .xlsx ZIP."""
    rel_drop_tokens = (
        "threadedcomment",
        "/comments",
        "/person",
        "custom-properties",
        "customxml",
        "externallink",
        "pivotcache",
    )
    tmp_zip = xlsx_path.with_name(f".{xlsx_path.name}.zipscrub.tmp")
    with zipfile.ZipFile(xlsx_path, "r") as zin, zipfile.ZipFile(
        tmp_zip, "w", compression=zipfile.ZIP_DEFLATED
    ) as zout:
        for item in zin.infolist():
            fname = item.filename
            if _should_drop_ooxml_part(fname):
                continue
            raw = zin.read(fname)
            low = fname.lower()

            if low == "[content_types].xml":
                ET.register_namespace("", "http://schemas.openxmlformats.org/package/2006/content-types")
                root = ET.fromstring(raw)
                for child in list(root):
                    part = child.attrib.get("PartName", "")
                    if part and _should_drop_ooxml_part(part):
                        root.remove(child)
                raw = ET.tostring(root, encoding="utf-8", xml_declaration=True)

            elif low.endswith(".rels"):
                ET.register_namespace("", "http://schemas.openxmlformats.org/package/2006/relationships")
                root = ET.fromstring(raw)
                for rel in list(root):
                    rtype = rel.attrib.get("Type", "").lower()
                    rtarget = rel.attrib.get("Target", "").lower()
                    if any(tok in rtype or tok in rtarget for tok in rel_drop_tokens) or _should_drop_ooxml_part(
                        rtarget
                    ):
                        root.remove(rel)
                raw = ET.tostring(root, encoding="utf-8", xml_declaration=True)

            elif low == "xl/workbook.xml":
                ET.register_namespace("", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
                ET.register_namespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
                root = ET.fromstring(raw)
                for child in list(root):
                    ctag = child.tag.split("}")[-1]
                    if ctag in ("externalReferences", "pivotCaches"):
                        root.remove(child)
                raw = ET.tostring(root, encoding="utf-8", xml_declaration=True)

            zout.writestr(item, raw)

    os.replace(tmp_zip, xlsx_path)


def _ranges_overlap_cols(sqref: Any, target_cols: set[int]) -> bool:
    if not target_cols or sqref is None:
        return False
    ranges = getattr(sqref, "ranges", None)
    if ranges is None:
        return False
    for rng in ranges:
        min_c = getattr(rng, "min_col", None)
        max_c = getattr(rng, "max_col", None)
        if min_c is not None and max_c is not None:
            if any(min_c <= col <= max_c for col in target_cols):
                return True
    return False


def _formula_refs_sensitive_cols(
    f_str: str,
    sensitive_cols: set[int],
    bad_sheets: set[str],
    bad_names: set[str],
) -> bool:
    if not f_str:
        return False
    if _formula_refs_bad_targets(f_str, bad_sheets, bad_names):
        return True
    if not sensitive_cols:
        return False
    probe = re.sub(r'"[^"]*"', '""', f_str)
    probe = re.sub(r"'(?:[^']|'')*'!", "", probe)
    probe = re.sub(r"[A-Za-z0-9_.\u0080-\uffff]+!", "", probe)
    for col_idx in sensitive_cols:
        col_let = get_column_letter(col_idx)
        if re.search(rf"(?<![A-Za-z0-9_.\$])\$?{col_let}\$?[1-9]\d*(?![A-Za-z0-9_])", probe, flags=re.IGNORECASE):
            return True
        if re.search(rf"(?<![A-Za-z0-9_.\$])\$?{col_let}:\$?{col_let}(?![A-Za-z0-9_])", probe, flags=re.IGNORECASE):
            return True
    return False


def _cf_rule_refs_sensitive(
    rule: Any,
    sensitive_cols: set[int],
    bad_sheets: set[str],
    bad_names: set[str],
) -> bool:
    raw_formulas = getattr(rule, "formula", None)
    formulas: list[str] = []
    if isinstance(raw_formulas, str):
        formulas.append(raw_formulas)
    elif raw_formulas:
        formulas.extend(str(f) for f in raw_formulas if f is not None)
    for scale_attr in ("colorScale", "dataBar", "iconSet"):
        sc_obj = getattr(rule, scale_attr, None)
        for cfvo in (getattr(sc_obj, "cfvo", None) or ()):
            cfvo_val = getattr(cfvo, "val", None)
            if isinstance(cfvo_val, str) and cfvo_val:
                formulas.append(cfvo_val)
    return any(_formula_refs_sensitive_cols(f_txt, sensitive_cols, bad_sheets, bad_names) for f_txt in formulas)


def _dv_refs_sensitive(
    dv: Any,
    sensitive_cols: set[int],
    bad_sheets: set[str],
    bad_names: set[str],
) -> bool:
    if not (dv.formula1 or dv.formula2):
        return False
    if _ranges_overlap_cols(getattr(dv, "sqref", None), sensitive_cols):
        return True
    return any(
        bool(f_raw) and _formula_refs_sensitive_cols(str(f_raw), sensitive_cols, bad_sheets, bad_names)
        for f_raw in (dv.formula1, dv.formula2)
    )


def _is_provisional_summary_row(ws: Any, r_idx: int, skip_col: int, custom_phrases: list[str]) -> bool:
    max_c = min(ws.max_column or 1, 25)
    parts: list[str] = []
    for c in range(1, max_c + 1):
        if c == skip_col:
            continue
        v = ws.cell(r_idx, c).value
        if v is not None and not extract_formula_str(v):
            s = str(v).strip()
            if s:
                parts.append(s.lower())
    joined = " ".join(parts)
    if not joined:
        return False
    tokens = tuple(custom_phrases) + _DEFAULT_PROVISIONAL_SUMMARY_TOKENS
    return any(tok in joined for tok in tokens if tok)


def _extract_hidden_col_indices(ws: Any) -> list[int]:
    cols: set[int] = set()
    for col_key, cd in ws.column_dimensions.items():
        if getattr(cd, "hidden", False):
            c_min = getattr(cd, "min", None)
            c_max = getattr(cd, "max", None)
            if isinstance(c_min, int) and isinstance(c_max, int) and c_min > 0 and c_max >= c_min:
                for cc in range(c_min, min(c_max, (ws.max_column or c_min) + 20) + 1):
                    cols.add(cc)
            else:
                try:
                    cols.add(column_index_from_string(str(col_key)))
                except Exception:
                    pass
    return sorted(cols)


def _scan_workbook_leaks(boq_xlsx: Path, wb_sc: dict[str, Any]) -> dict[str, Any]:
    rep = parse_boq_with_schema(boq_xlsx, wb_sc, include_hidden_rows=True)
    spec_by_name = {str(s["sheet_name"]): s for s in (wb_sc.get("sheets") or []) if "sheet_name" in s}

    wb_f = openpyxl.load_workbook(str(boq_xlsx), data_only=False)
    wb_v = openpyxl.load_workbook(str(boq_xlsx), data_only=True)

    hidden_sheets_set = set(rep.hidden_sheets)
    visible_sheets_set = set(rep.visible_sheets)

    # Vector 5: DefinedNames (workbook-level and sheet-local)
    flagged_defined_names: list[dict[str, str]] = []
    flagged_dn_name_set: set[str] = set()
    for dn_name in list(wb_f.defined_names.keys()):
        dn = wb_f.defined_names.get(dn_name)
        if dn is not None:
            reason = _classify_defined_name_leak(dn_name, dn, hidden_sheets_set, visible_sheets_set)
            if reason:
                flagged_defined_names.append({"scope": "workbook", "name": dn_name, "reason": reason})
                flagged_dn_name_set.add(dn_name)
    for ws_f in wb_f.worksheets:
        if ws_f.sheet_state != "visible":
            continue
        for dn_name in list(ws_f.defined_names.keys()):
            dn = ws_f.defined_names.get(dn_name)
            if dn is not None:
                reason = _classify_defined_name_leak(dn_name, dn, hidden_sheets_set, visible_sheets_set)
                if reason:
                    flagged_defined_names.append({"scope": ws_f.title, "name": dn_name, "reason": reason})
                    flagged_dn_name_set.add(dn_name)

    # Vector 2 & 3 & 8: Hidden columns, extra PTE columns, hidden rows, conditional formatting / DV thresholds
    hidden_columns_found: list[str] = []
    extra_pte_columns_with_data: list[str] = []
    vis_hidden_rows_count = 0
    cf_leaks_count = 0
    dangling_hidden_formula_refs: list[str] = []

    global_extra_cols = [_col_to_index(x) for x in (wb_sc.get("pte_extra_cols_to_clear") or [])]

    for sname in rep.visible_sheets:
        ws_f = wb_f[sname]
        ws_v = wb_v[sname]
        s_spec = spec_by_name.get(sname) or spec_by_name.get(sname.strip()) or {}
        role = str(s_spec.get("sheet_role", "IGNORE")).upper()
        cols_cfg = s_spec.get("columns") or {}
        rc = int(cols_cfg.get("rate_col") or 0)
        ac = int(cols_cfg.get("amount_col") or 0)
        sc = int(s_spec.get("summary_amount_col") or 0)
        extra_cols = sorted(
            set(global_extra_cols + [_col_to_index(x) for x in (s_spec.get("pte_extra_cols_to_clear") or [])])
        )

        for hc in _extract_hidden_col_indices(ws_f):
            hidden_columns_found.append(f"{sname}!{get_column_letter(hc)}")

        max_r = max(ws_f.max_row or 0, ws_v.max_row or 0)
        max_c = max(ws_f.max_column or 0, ws_v.max_column or 0)

        for ec in extra_cols:
            if ec <= 0:
                continue
            has_val = any(
                ws_f.cell(rr, ec).value is not None or ws_f.cell(rr, ec).comment is not None
                for rr in range(1, max_r + 1)
            )
            if has_val:
                extra_pte_columns_with_data.append(f"{sname}!{get_column_letter(ec)}")

        for r_idx, rd in ws_f.row_dimensions.items():
            if getattr(rd, "hidden", False):
                vis_hidden_rows_count += 1

        sensitive_cols = {c for c in (rc, ac, sc, *extra_cols) if c > 0}
        for cf in ws_f.conditional_formatting:
            if _ranges_overlap_cols(getattr(cf, "sqref", None), sensitive_cols):
                cf_leaks_count += 1
            else:
                for rule in getattr(cf, "rules", ()) or ():
                    if _cf_rule_refs_sensitive(rule, sensitive_cols, hidden_sheets_set, flagged_dn_name_set):
                        cf_leaks_count += 1
        if getattr(ws_f, "data_validations", None):
            for dv in ws_f.data_validations.dataValidation:
                if _dv_refs_sensitive(dv, sensitive_cols, hidden_sheets_set, flagged_dn_name_set):
                    cf_leaks_count += 1

        # Scan visible sheet formulas for references to hidden sheets / external links
        if max_r > 0 and max_c > 0:
            for rr, f_row in enumerate(
                ws_f.iter_rows(min_row=1, max_row=max_r, max_col=max_c, values_only=True), start=1
            ):
                for cc, f_raw in enumerate(f_row, start=1):
                    f_str = extract_formula_str(f_raw)
                    if f_str and _formula_refs_bad_targets(f_str, hidden_sheets_set, flagged_dn_name_set):
                        # Avoid double-counting cells that belong to BOQ rate/amount or Summary amount cols handled below
                        if role == "BOQ_BILL" and cc in (rc, ac):
                            continue
                        if role == "SUMMARY_SHEET" and cc == sc:
                            continue
                        dangling_hidden_formula_refs.append(f"{sname}!{get_column_letter(cc)}{rr}")

    all_hidden_rows_count = max(rep.hidden_rows_count, vis_hidden_rows_count)

    # Vector 4: Leaked rates & amounts on BOQ_BILL and SUMMARY_SHEET
    leaked_rates_count = 0
    leaked_amounts_count = 0
    embedded_formula_rate_leaks_count = 0
    leaked_summary_values_count = 0

    for r in rep.rows:
        if r.sheet_name not in visible_sheets_set or r.row_kind not in ("MEASURED_ITEM", "RATE_ONLY"):
            continue
        s_spec = spec_by_name.get(r.sheet_name) or spec_by_name.get(r.sheet_name.strip()) or {}
        cols_cfg = s_spec.get("columns") or {}
        rc = int(cols_cfg.get("rate_col") or 0)
        ac = int(cols_cfg.get("amount_col") or 0)
        ws_f = wb_f[r.sheet_name]
        ws_v = wb_v[r.sheet_name]

        if rc > 0:
            rc_raw_f = ws_f.cell(r.row_number, rc).value
            rc_f_str = extract_formula_str(rc_raw_f)
            rc_dec = to_decimal(r.rate) if r.rate is not None else to_decimal(rc_raw_f)
            if rc_f_str or (rc_dec is not None and rc_dec != Decimal("0")):
                leaked_rates_count += 1

        if ac > 0:
            ac_raw_f = ws_f.cell(r.row_number, ac).value
            ac_f_str = extract_formula_str(ac_raw_f)
            if ac_f_str:
                if _is_embedded_rate_formula(ac_f_str, r.row_number, rc, hidden_sheets_set, flagged_dn_name_set):
                    leaked_amounts_count += 1
                    embedded_formula_rate_leaks_count += 1
            else:
                ac_val = ws_v.cell(r.row_number, ac).value
                if ac_val is None:
                    ac_val = ac_raw_f
                ac_dec = to_decimal(ac_val)
                if ac_dec is not None and ac_dec != Decimal("0"):
                    leaked_amounts_count += 1

    # SUMMARY_SHEET audit
    global_prov_phrases = [str(p).strip().lower() for p in (wb_sc.get("provisional_phrases") or []) if str(p).strip()]
    for sname in rep.visible_sheets:
        s_spec = spec_by_name.get(sname) or spec_by_name.get(sname.strip()) or {}
        if str(s_spec.get("sheet_role", "")).upper() != "SUMMARY_SHEET":
            continue
        sc = int(s_spec.get("summary_amount_col") or 0)
        if sc <= 0:
            continue
        ws_f = wb_f[sname]
        ws_v = wb_v[sname]
        max_r = max(ws_f.max_row or 0, ws_v.max_row or 0)
        s_start = int(s_spec.get("data_start_row", 1))
        s_end = min(int(s_spec.get("data_end_row") or max_r), max_r)
        sem_prov = [
            str(p).strip().lower()
            for p in ((s_spec.get("row_semantics") or {}).get("provisional_phrases") or [])
            if str(p).strip()
        ]
        prov_phrases = global_prov_phrases + sem_prov

        for sr in range(s_start, s_end + 1):
            sf = extract_formula_str(ws_f.cell(sr, sc).value)
            if sf:
                if _formula_refs_bad_targets(sf, hidden_sheets_set, flagged_dn_name_set):
                    leaked_summary_values_count += 1
                    leaked_amounts_count += 1
            else:
                sv_raw = ws_v.cell(sr, sc).value
                if sv_raw is None:
                    sv_raw = ws_f.cell(sr, sc).value
                sv_dec = to_decimal(sv_raw)
                if sv_dec is not None and sv_dec != Decimal("0"):
                    if not _is_provisional_summary_row(ws_f, sr, sc, prov_phrases):
                        leaked_summary_values_count += 1
                        leaked_amounts_count += 1

    # Vector 6: Legacy + Excel 365 Threaded Comments
    legacy_comments_count = sum(
        1 for ws in wb_f.worksheets for cell in ws._cells.values() if cell.comment is not None
    )
    zip_info = _inspect_zip_leak_parts(boq_xlsx)
    threaded_comments_count = zip_info["threaded_comments_count"]
    leaked_comments_count = legacy_comments_count + threaded_comments_count

    # Vector 7: Document Metadata, Custom Properties, External Links & Pivot Caches
    metadata_leaks: list[str] = []
    props = wb_f.properties
    if props is not None:
        creator_s = str(getattr(props, "creator", "") or "").strip()
        if creator_s.lower() not in _NEUTRAL_CREATORS:
            metadata_leaks.append(f"properties.creator={creator_s!r}")
        title_s = str(getattr(props, "title", "") or "").strip()
        if title_s.lower() not in _NEUTRAL_TITLES:
            metadata_leaks.append(f"properties.title={title_s!r}")
        for attr in ("lastModifiedBy", "subject", "description", "keywords", "category", "comments"):
            val_s = str(getattr(props, attr, "") or "").strip()
            if val_s:
                metadata_leaks.append(f"properties.{attr}={val_s!r}")

    if zip_info["custom_prop_files"]:
        metadata_leaks.append(f"custom_xml_parts:{len(zip_info['custom_prop_files'])}")
    if zip_info["external_link_files"]:
        metadata_leaks.append(f"external_links:{len(zip_info['external_link_files'])}")
    if zip_info["pivot_cache_files"]:
        metadata_leaks.append(f"pivot_caches:{len(zip_info['pivot_cache_files'])}")
    if zip_info["persons_files"]:
        metadata_leaks.append(f"threaded_comment_persons:{len(zip_info['persons_files'])}")

    duplicate_codes: list[str] = []
    seen_sec_codes: set[tuple[str, str, str]] = set()
    for r in rep.rows:
        if not r.is_hidden_row and r.row_kind == "MEASURED_ITEM" and r.item_code:
            key = (r.sheet_name, r.parent_heading, r.item_code)
            if key in seen_sec_codes:
                duplicate_codes.append(f"{r.sheet_name}!R{r.row_number} ({r.item_code})")
            seen_sec_codes.add(key)

    wb_f.close()
    wb_v.close()

    total_confidential_leaks = (
        len(rep.hidden_sheets)
        + len(hidden_columns_found)
        + len(extra_pte_columns_with_data)
        + all_hidden_rows_count
        + leaked_rates_count
        + leaked_amounts_count
        + len(dangling_hidden_formula_refs)
        + len(flagged_defined_names)
        + leaked_comments_count
        + len(metadata_leaks)
        + cf_leaks_count
    )

    publication_ready = (
        total_confidential_leaks == 0
        and len(duplicate_codes) == 0
        and all(a.get("type") != "EXCEL_FORMULA_ERROR" for a in rep.formula_anomalies)
    )

    return {
        "rep": rep,
        "publication_ready": publication_ready,
        "total_confidential_leaks": total_confidential_leaks,
        "hidden_columns_found": hidden_columns_found,
        "extra_pte_columns_with_data": extra_pte_columns_with_data,
        "all_hidden_rows_count": all_hidden_rows_count,
        "leaked_rates_count": leaked_rates_count,
        "leaked_amounts_count": leaked_amounts_count,
        "embedded_formula_rate_leaks_count": embedded_formula_rate_leaks_count,
        "leaked_summary_values_count": leaked_summary_values_count,
        "dangling_hidden_formula_refs": dangling_hidden_formula_refs,
        "flagged_defined_names": flagged_defined_names,
        "flagged_dn_name_set": flagged_dn_name_set,
        "legacy_comments_count": legacy_comments_count,
        "threaded_comments_count": threaded_comments_count,
        "leaked_comments_count": leaked_comments_count,
        "metadata_leaks": metadata_leaks,
        "cf_leaks_count": cf_leaks_count,
        "duplicate_codes": duplicate_codes,
    }


def audit_and_sanitize_tender_boq(
    boq_xlsx: Path,
    schema_json: Path,
    clean_out_xlsx: Path | None = None,
) -> dict[str, Any]:
    raw_sc = json.loads(schema_json.read_text(encoding="utf-8-sig"))
    wb_sc = (raw_sc.get("excel_schemas") or {}).get(boq_xlsx.name) or raw_sc

    scan = _scan_workbook_leaks(boq_xlsx, wb_sc)
    rep = scan["rep"]

    sanitized_path_str: str | None = None
    removed_hidden_sheets: list[str] = []
    removed_defined_names_count = 0
    recalc: dict[str, Any] | None = None

    if clean_out_xlsx is not None:
        spec_by_name = {str(s["sheet_name"]): s for s in (wb_sc.get("sheets") or []) if "sheet_name" in s}
        base_dp = resolve_currency_decimals(wb_sc.get("currency"), wb_sc.get("currency_decimals"))
        global_extra_cols = [_col_to_index(x) for x in (wb_sc.get("pte_extra_cols_to_clear") or [])]
        global_prov_phrases = [
            str(p).strip().lower() for p in (wb_sc.get("provisional_phrases") or []) if str(p).strip()
        ]
        keep_vba = boq_xlsx.suffix.lower() == ".xlsm"

        with tempfile.TemporaryDirectory() as stage_dir:
            staged_xlsx = Path(stage_dir) / clean_out_xlsx.name
            shutil.copy2(boq_xlsx, staged_xlsx)

            wb = openpyxl.load_workbook(str(staged_xlsx), data_only=False, keep_vba=keep_vba)

            # 1. Strip all hidden / veryHidden worksheets
            for sname in list(wb.sheetnames):
                if wb[sname].sheet_state != "visible":
                    removed_hidden_sheets.append(sname)
                    del wb[sname]

            if not wb.sheetnames:
                wb.close()
                print("[FAIL] Sanitization aborted: workbook contains zero visible worksheets.", file=sys.stderr)
                sys.exit(3)

            removed_hidden_set = set(removed_hidden_sheets)
            visible_after_set = set(wb.sheetnames)

            # 5. Scrub leaky / dangling / constant DefinedNames (workbook & worksheet scopes)
            flagged_dn_names: set[str] = set()
            for dn_name in list(wb.defined_names.keys()):
                dn = wb.defined_names.get(dn_name)
                if dn is not None and _classify_defined_name_leak(
                    dn_name, dn, removed_hidden_set, visible_after_set
                ):
                    flagged_dn_names.add(dn_name)
                    del wb.defined_names[dn_name]
                    removed_defined_names_count += 1
            for ws in wb.worksheets:
                for dn_name in list(ws.defined_names.keys()):
                    dn = ws.defined_names.get(dn_name)
                    if dn is not None and _classify_defined_name_leak(
                        dn_name, dn, removed_hidden_set, visible_after_set
                    ):
                        flagged_dn_names.add(dn_name)
                        del ws.defined_names[dn_name]
                        removed_defined_names_count += 1

            # 6. Strip all legacy cell comments across remaining sheets
            for ws in wb.worksheets:
                for cell in ws._cells.values():
                    if cell.comment is not None:
                        cell.comment = None

            # 2, 3, 8 & dangling hidden-sheet formula scrub across all visible sheets
            for ws in wb.worksheets:
                sname = ws.title
                s_spec = spec_by_name.get(sname) or spec_by_name.get(sname.strip()) or {}
                role = str(s_spec.get("sheet_role", "IGNORE")).upper()
                cols_cfg = s_spec.get("columns") or {}
                qc = int(cols_cfg.get("qty_col") or 0)
                rc = int(cols_cfg.get("rate_col") or 0)
                ac = int(cols_cfg.get("amount_col") or 0)
                sc = int(s_spec.get("summary_amount_col") or 0)
                extra_cols = sorted(
                    set(global_extra_cols + [_col_to_index(x) for x in (s_spec.get("pte_extra_cols_to_clear") or [])])
                )
                max_r = ws.max_row or 0
                max_c = ws.max_column or 0

                # 2a. Clear & unhide hidden columns
                hidden_col_indices = _extract_hidden_col_indices(ws)
                for hc in hidden_col_indices:
                    for rr in range(1, max_r + 1):
                        _clear_cell_safe(ws, rr, hc)
                for _ck, cd in ws.column_dimensions.items():
                    if getattr(cd, "hidden", False):
                        cd.hidden = False

                # 2b. Clear configured extra PTE backup columns
                for ec in extra_cols:
                    if ec > 0:
                        for rr in range(1, max_r + 1):
                            _clear_cell_safe(ws, rr, ec)

                # 3. Clear all values/formulas/comments on hidden rows and unhide blanked rows (preserving row numbers!)
                for r_idx, rd in list(ws.row_dimensions.items()):
                    if getattr(rd, "hidden", False):
                        for cc in range(1, max(max_c, 1) + 1):
                            _clear_cell_safe(ws, r_idx, cc)
                        rd.hidden = False

                # 8. Strip conditional formatting & threshold data validations overlapping or referencing rate/amount/summary cols
                sensitive_cols = {c for c in (rc, ac, sc, *extra_cols) if c > 0}
                if sensitive_cols or removed_hidden_set or flagged_dn_names:
                    clean_cf = ConditionalFormattingList()
                    for cf in ws.conditional_formatting:
                        if _ranges_overlap_cols(getattr(cf, "sqref", None), sensitive_cols):
                            continue
                        for rule in cf.rules:
                            if not _cf_rule_refs_sensitive(
                                rule, sensitive_cols, removed_hidden_set, flagged_dn_names
                            ):
                                clean_cf.add(str(cf.sqref), rule)
                    ws.conditional_formatting = clean_cf

                    if getattr(ws, "data_validations", None):
                        kept_dvs = [
                            dv
                            for dv in ws.data_validations.dataValidation
                            if not _dv_refs_sensitive(
                                dv, sensitive_cols, removed_hidden_set, flagged_dn_names
                            )
                        ]
                        ws.data_validations.dataValidation = kept_dvs

                # 4c. Scrub SUMMARY_SHEET hardcoded non-PS values & broken hidden-sheet links
                if role == "SUMMARY_SHEET" and sc > 0:
                    s_start = int(s_spec.get("data_start_row", 1))
                    s_end = min(int(s_spec.get("data_end_row") or max_r), max_r)
                    sem_prov = [
                        str(p).strip().lower()
                        for p in ((s_spec.get("row_semantics") or {}).get("provisional_phrases") or [])
                        if str(p).strip()
                    ]
                    prov_phrases = global_prov_phrases + sem_prov
                    for sr in range(s_start, s_end + 1):
                        sc_val = ws.cell(sr, sc).value
                        sf = extract_formula_str(sc_val)
                        if sf:
                            if _formula_refs_bad_targets(sf, removed_hidden_set, flagged_dn_names):
                                _clear_cell_safe(ws, sr, sc)
                        elif sc_val is not None:
                            sv_d = to_decimal(sc_val)
                            if sv_d is not None and sv_d != Decimal("0"):
                                if not _is_provisional_summary_row(ws, sr, sc, prov_phrases):
                                    _clear_cell_safe(ws, sr, sc)

                # Clear any remaining formula cells on visible sheets pointing to removed hidden sheets / bad names
                for rr in range(1, max_r + 1):
                    for cc in range(1, max_c + 1):
                        if role == "BOQ_BILL" and cc in (rc, ac):
                            continue
                        f_str = extract_formula_str(ws.cell(rr, cc).value)
                        if f_str and _formula_refs_bad_targets(f_str, removed_hidden_set, flagged_dn_names):
                            _clear_cell_safe(ws, rr, cc)

            # 4a & 4b. Scrub leaked PTE unit rates (including formula rates!) & hardcoded/embedded-rate amounts on BOQ_BILL
            for r in rep.rows:
                if r.is_hidden_row:
                    continue
                if r.sheet_name in wb.sheetnames and r.row_kind in ("MEASURED_ITEM", "RATE_ONLY"):
                    s_spec = spec_by_name.get(r.sheet_name) or spec_by_name.get(r.sheet_name.strip())
                    if not s_spec:
                        continue
                    ws = wb[r.sheet_name]
                    cols_cfg = s_spec.get("columns") or {}
                    qc = int(cols_cfg.get("qty_col") or 0)
                    rc = int(cols_cfg.get("rate_col") or 0)
                    ac = int(cols_cfg.get("amount_col") or 0)
                    sheet_dp = resolve_currency_decimals(
                        s_spec.get("currency") or wb_sc.get("currency"),
                        s_spec.get("currency_decimals")
                        if "currency_decimals" in s_spec
                        else base_dp,
                    )

                    if rc > 0:
                        _clear_cell_safe(ws, r.row_number, rc)

                    if ac > 0:
                        amt_cell = ws.cell(r.row_number, ac)
                        if not isinstance(amt_cell, MergedCell):
                            amt_f = extract_formula_str(amt_cell.value)
                            if amt_f:
                                if _is_embedded_rate_formula(
                                    amt_f, r.row_number, rc, removed_hidden_set, flagged_dn_names
                                ):
                                    if qc > 0 and rc > 0:
                                        q_let = get_column_letter(qc)
                                        r_let = get_column_letter(rc)
                                        amt_cell.value = f"=ROUND({q_let}{r.row_number}*{r_let}{r.row_number},{sheet_dp})"
                                    else:
                                        amt_cell.value = None
                            elif amt_cell.value is not None:
                                amt_d = to_decimal(amt_cell.value)
                                if amt_d is not None and amt_d != Decimal("0"):
                                    amt_cell.value = None

            # 7. Scrub workbook document properties metadata
            if wb.properties is not None:
                wb.properties.creator = ""
                wb.properties.lastModifiedBy = ""
                wb.properties.title = "Tender Issue"
                wb.properties.subject = ""
                wb.properties.description = ""
                wb.properties.keywords = ""
                wb.properties.category = ""
                if hasattr(wb.properties, "comments"):
                    wb.properties.comments = ""

            wb.save(str(staged_xlsx))
            wb.close()

            # 6b & 7b. Post-save OOXML ZIP package scrub (threadedComments, persons, custom.xml, customXml, externalLinks, pivotCache)
            _scrub_ooxml_zip_packages(staged_xlsx)

            # Post-scrub verification gate: confirm ZERO confidential leaks remain & ZERO formula errors before committing!
            post_scan = _scan_workbook_leaks(staged_xlsx, wb_sc)
            recalc = recalculate_and_verify_xlsx(staged_xlsx)

            if post_scan["total_confidential_leaks"] > 0 or recalc.get("status") != "ok":
                print(
                    f"[FAIL] Atomic Sanitization Verification Gate blocked export: "
                    f"remaining_leaks={post_scan['total_confidential_leaks']}, "
                    f"formula_status={recalc.get('status')}",
                    file=sys.stderr,
                )
                sys.exit(3)

            clean_out_xlsx.parent.mkdir(parents=True, exist_ok=True)
            tmp_commit = clean_out_xlsx.parent / f".{clean_out_xlsx.name}.{os.getpid()}.tmp"
            shutil.copy2(staged_xlsx, tmp_commit)
            os.replace(tmp_commit, clean_out_xlsx)
            sanitized_path_str = str(clean_out_xlsx)

    return {
        "status": "ok",
        "publication_ready_as_is": scan["publication_ready"],
        "hidden_sheets_detected_leak_risk": rep.hidden_sheets,
        "hidden_or_very_hidden_sheets": rep.hidden_sheets,
        "hidden_columns_found": scan["hidden_columns_found"],
        "extra_pte_columns_detected": scan["extra_pte_columns_with_data"],
        "hidden_rows_detected": scan["all_hidden_rows_count"],
        "hidden_rows_leak_risk": scan["all_hidden_rows_count"] > 0,
        "leaked_pte_rates_detected": scan["leaked_rates_count"],
        "leaked_pte_amounts_detected": scan["leaked_amounts_count"],
        "embedded_formula_rate_leaks_detected": scan["embedded_formula_rate_leaks_count"],
        "leaked_summary_values_detected": scan["leaked_summary_values_count"],
        "dangling_hidden_formula_refs": scan["dangling_hidden_formula_refs"],
        "flagged_defined_names": scan["flagged_defined_names"],
        "leaked_comments_detected": scan["leaked_comments_count"],
        "threaded_comments_count": scan["threaded_comments_count"],
        "metadata_and_cache_leaks": scan["metadata_leaks"],
        "conditional_formatting_leaks_detected": scan["cf_leaks_count"],
        "duplicate_section_item_codes": scan["duplicate_codes"],
        "formula_and_summary_anomalies": rep.formula_anomalies,
        "measured_items_count": sum(
            1 for x in rep.rows if not x.is_hidden_row and x.row_kind == "MEASURED_ITEM"
        ),
        "sanitized_unpriced_boq": sanitized_path_str,
        "removed_hidden_sheets_count": len(removed_hidden_sheets),
        "removed_defined_names_count": removed_defined_names_count,
        "sanitized_formula_verification": recalc,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Audit & atomically sanitize unpriced tender BOQ before publication.")
    parser.add_argument("--boq", help="Path to draft BOQ / PTE .xlsx workbook")
    parser.add_argument("--xlsx", help="Alias for --boq (especially with --probe-only)")
    parser.add_argument("--probe-only", action="store_true", help="Pass 1 structural X-ray probe without --schema-json")
    parser.add_argument("--schema-json", help="Agent-synthesized WorkbookSchemaContract JSON")
    parser.add_argument("--export-clean-unpriced", help="Optional path to atomically write sanitized unpriced BOQ .xlsx")
    args = parser.parse_args()

    target_xlsx_str = args.xlsx or args.boq
    if not target_xlsx_str:
        parser.error("one of --boq or --xlsx is required")
    target_xlsx = Path(target_xlsx_str)

    if args.probe_only:
        print(json.dumps(probe_workbook_structure(target_xlsx), ensure_ascii=False, indent=2))
        return

    if not args.schema_json:
        parser.error("the following arguments are required: --schema-json")

    res = audit_and_sanitize_tender_boq(
        target_xlsx,
        Path(args.schema_json),
        Path(args.export_clean_unpriced) if args.export_clean_unpriced else None,
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
