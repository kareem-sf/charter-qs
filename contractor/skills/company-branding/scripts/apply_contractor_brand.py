#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "openpyxl>=3.1.2",
# ]
# ///
"""Apply Contractor Corporate Identity (colors, fonts, headers) to Excel workbooks safely."""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import sys
import tempfile
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Font, PatternFill

_HEX6_RE = re.compile(r"^[0-9A-Fa-f]{6}$")


def _validate_hex6(raw_hex: Any, field_name: str) -> str:
    cleaned = str(raw_hex or "").strip().lstrip("#")
    if not _HEX6_RE.fullmatch(cleaned):
        print(
            f"[INVALID_HEX_COLOR] `{field_name}` must be a 6-digit hex color (e.g. '1B365D'), got {raw_hex!r}.",
            file=sys.stderr,
        )
        sys.exit(3)
    return cleaned.upper()


def _wcag_relative_luminance(hex6: str) -> float:
    rgb = [int(hex6[i : i + 2], 16) / 255.0 for i in (0, 2, 4)]
    lin = [c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4 for c in rgb]
    return 0.2126 * lin[0] + 0.7152 * lin[1] + 0.0722 * lin[2]


def _contrasting_font_hex(bg_hex6: str) -> str:
    return "000000" if _wcag_relative_luminance(bg_hex6) > 0.179 else "FFFFFF"


def _escape_excel_header_amp(text: str) -> str:
    """Escape literal `&` as `&&` so Excel oddHeader/oddFooter never misinterprets `&P`, `&D`, `&A`, etc."""
    return str(text or "").replace("&", "&&")


def _is_header_label_str(val: Any) -> bool:
    if not isinstance(val, str):
        return False
    s = val.strip()
    if not s or s.startswith("="):
        return False
    # Reject pure numbers disguised as strings
    if re.fullmatch(r"[+-]?[\d,.\s]+%?", s):
        return False
    return True


def _detect_table_header_row(ws: Any, explicit_header_row: int | None = None) -> int | None:
    max_r = ws.max_row or 0
    max_c = ws.max_column or 0
    if max_r == 0 or max_c == 0:
        return None
    if explicit_header_row is not None:
        return explicit_header_row if 1 <= explicit_header_row <= max_r else None

    scan_limit = min(10, max_r)
    scan_cols = min(60, max_c)

    # 1. Check for an existing explicitly styled table header row (e.g. solid non-white fill on >= 2 string cells)
    for r in range(1, scan_limit + 1):
        styled_hdr_cells = 0
        str_cells = 0
        for c in range(1, scan_cols + 1):
            cell = ws.cell(r, c)
            if isinstance(cell, MergedCell) or not _is_header_label_str(cell.value):
                continue
            str_cells += 1
            fill = cell.fill
            fg_rgb = str(getattr(getattr(fill, "fgColor", None), "rgb", "") or "").upper()
            if getattr(fill, "fill_type", None) == "solid" and fg_rgb not in ("", "00000000", "FFFFFFFF", "00FFFFFF"):
                styled_hdr_cells += 1
        if styled_hdr_cells >= 2 and str_cells >= 2:
            return r

    # 2. First row within rows 1..10 with >= 3 populated string header cells (and zero formula cells)
    for r in range(1, scan_limit + 1):
        str_cnt = 0
        has_formula = False
        for c in range(1, scan_cols + 1):
            cell = ws.cell(r, c)
            if isinstance(cell, MergedCell):
                continue
            v = cell.value
            if isinstance(v, str) and v.strip().startswith("="):
                has_formula = True
                break
            if _is_header_label_str(v):
                str_cnt += 1
        if not has_formula and str_cnt >= 3:
            return r

    # 3. Fallback for 2-column sheets (skipping cover/metadata key-value rows like ["Package", "WP-07"] above ["Attendance Item", "Allocation"])
    if max_c == 2:
        saw_blank = False
        candidate_two_col: list[tuple[int, str, str]] = []
        for r in range(1, scan_limit + 1):
            v1 = ws.cell(r, 1).value
            v2 = ws.cell(r, 2).value
            if v1 is None and v2 is None:
                saw_blank = True
                continue
            if _is_header_label_str(v1) and _is_header_label_str(v2):
                s1, s2 = str(v1).strip(), str(v2).strip()
                if saw_blank:
                    return r
                candidate_two_col.append((r, s1, s2))

        for r, s1, s2 in candidate_two_col:
            # A metadata row typically ends key with ':' or puts an ID/code containing digits in column 2 (e.g. "WP-07")
            is_meta_kv = s1.endswith(":") or bool(re.search(r"\d", s2))
            if not is_meta_kv:
                return r
        if candidate_two_col and candidate_two_col[0][0] == 1:
            r0, s1, s2 = candidate_two_col[0]
            if not s1.endswith(":") and not re.search(r"\d", s2):
                return r0

    return None


def _looks_like_client_boq(xlsx_path: Path, wb: Any) -> str:
    name_low = xlsx_path.name.lower()
    if "client" in name_low and "boq" in name_low:
        return f"Filename '{xlsx_path.name}' indicates a Client BOQ."
    for sname in wb.sheetnames:
        ws = wb[sname]
        if getattr(getattr(ws, "protection", None), "sheet", False):
            return f"Worksheet '{sname}' is protected (Client BOQ Zero-Mutation lock)."
    return ""


def apply_brand_to_xlsx(
    profile_path: Path,
    xlsx_path: Path,
    *,
    out_path: Path | None = None,
    forbid_client_boq: bool = False,
    include_hidden_sheets: bool = False,
    explicit_header_row: int | None = None,
) -> dict[str, Any]:
    if not profile_path.exists() or not xlsx_path.exists():
        print("[FAIL] Profile or workbook path missing.", file=sys.stderr)
        sys.exit(2)

    prof = json.loads(profile_path.read_text(encoding="utf-8-sig"))
    p_hex = _validate_hex6(prof.get("primary_hex", "1B365D"), "primary_hex")
    a_hex: str | None = None
    if prof.get("accent_hex") is not None and str(prof.get("accent_hex")).strip() != "":
        a_hex = _validate_hex6(prof.get("accent_hex"), "accent_hex")

    font_color = _contrasting_font_hex(p_hex)
    f_name = str(prof.get("font_heading") or "Calibri")
    rtl = bool(prof.get("rtl", False))

    company_en = str(prof.get("company_name_en") or prof.get("company_name") or "").strip()
    company_ar = str(prof.get("company_name_ar") or "").strip()
    tagline = str(prof.get("header_tagline") or prof.get("tagline") or "").strip()
    footer_tagline = str(prof.get("footer_tagline") or "").strip()

    if rtl and company_ar and company_en:
        company_disp = f"{company_ar} - {company_en}"
    elif company_en and company_ar:
        company_disp = f"{company_en} - {company_ar}"
    else:
        company_disp = company_ar or company_en

    header_parts = [_escape_excel_header_amp(p) for p in (company_disp, tagline) if p]
    escaped_header_text = " | ".join(header_parts)
    escaped_footer_text = _escape_excel_header_amp(footer_tagline) if footer_tagline else ""

    target_out = out_path if out_path is not None else xlsx_path
    keep_vba = xlsx_path.suffix.lower() == ".xlsm"

    hdr_fill = PatternFill("solid", fgColor=p_hex)
    hdr_font = Font(name=f_name, size=11, bold=True, color=font_color)

    styled_sheets: list[dict[str, Any]] = []
    skipped_hidden_sheets: list[str] = []

    with tempfile.TemporaryDirectory() as tmp_dir:
        staged_file = Path(tmp_dir) / target_out.name
        shutil.copy2(xlsx_path, staged_file)
        wb = openpyxl.load_workbook(str(staged_file), data_only=False, keep_vba=keep_vba)
        try:
            if forbid_client_boq:
                reason = _looks_like_client_boq(xlsx_path, wb)
                if reason:
                    print(
                        f"[FORBIDDEN_CLIENT_BOQ_BRANDING] Refusing to modify Client BOQ workbook: {reason}",
                        file=sys.stderr,
                    )
                    sys.exit(3)

            for sname in wb.sheetnames:
                ws = wb[sname]
                if ws.sheet_state != "visible" and not include_hidden_sheets:
                    skipped_hidden_sheets.append(sname)
                    continue

                if rtl and getattr(ws, "views", None) and getattr(ws.views, "sheetView", None):
                    ws.views.sheetView[0].rightToLeft = True

                if escaped_header_text:
                    ws.oddHeader.center.text = escaped_header_text
                if escaped_footer_text:
                    ws.oddFooter.center.text = escaped_footer_text

                hdr_row = _detect_table_header_row(ws, explicit_header_row=explicit_header_row)
                styled_cells = 0
                if hdr_row is not None:
                    for c in range(1, (ws.max_column or 0) + 1):
                        cell = ws.cell(hdr_row, c)
                        if not isinstance(cell, MergedCell) and cell.value is not None and str(cell.value).strip() != "":
                            cell.fill = hdr_fill
                            cell.font = hdr_font
                            styled_cells += 1
                styled_sheets.append({"sheet": sname, "header_row": hdr_row, "styled_cells": styled_cells})

            wb.save(str(staged_file))
        finally:
            wb.close()

        target_out.parent.mkdir(parents=True, exist_ok=True)
        same_dir_stage = target_out.parent / f".{target_out.name}.{os.getpid()}.tmp"
        shutil.copy2(staged_file, same_dir_stage)
        os.replace(same_dir_stage, target_out)

    return {
        "status": "ok",
        "branded_workbook": str(target_out),
        "company": company_en or company_ar,
        "company_name_ar": company_ar,
        "primary_hex": p_hex,
        "accent_hex": a_hex,
        "header_font_color": font_color,
        "rtl": rtl,
        "sheets_styled": styled_sheets,
        "skipped_hidden_sheets": skipped_hidden_sheets,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Apply contractor corporate branding to Excel deliverables.")
    parser.add_argument("--profile", required=True, help="Path to brand profile JSON")
    parser.add_argument("--xlsx", required=True, help="Target .xlsx / .xlsm file")
    parser.add_argument("--out", default=None, help="Optional output workbook path (default: atomic in-place update)")
    parser.add_argument("--header-row", type=int, default=None, help="Explicit 1-based table header row override")
    parser.add_argument(
        "--include-hidden-sheets",
        action="store_true",
        help="Also brand hidden/veryHidden worksheets (skipped by default)",
    )
    parser.add_argument(
        "--forbid-client-boq",
        action="store_true",
        help="Refuse to brand workbooks identified as Client BOQs (Zero-Mutation safety gate)",
    )
    args = parser.parse_args()
    res = apply_brand_to_xlsx(
        Path(args.profile),
        Path(args.xlsx),
        out_path=Path(args.out) if args.out else None,
        forbid_client_boq=args.forbid_client_boq,
        include_hidden_sheets=args.include_hidden_sheets,
        explicit_header_row=args.header_row,
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
