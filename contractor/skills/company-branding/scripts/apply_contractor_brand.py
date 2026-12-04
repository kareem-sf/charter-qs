#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "openpyxl>=3.1.2",
# ]
# ///
"""Apply Contractor Corporate Identity (colors, fonts, headers) to Excel workbooks or save active profile."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill


def apply_brand_to_xlsx(profile_path: Path, xlsx_path: Path) -> dict[str, object]:
    if not profile_path.exists() or not xlsx_path.exists():
        print("[FAIL] Profile or workbook path missing.", file=sys.stderr)
        sys.exit(2)
    prof = json.loads(profile_path.read_text(encoding="utf-8-sig"))
    wb = openpyxl.load_workbook(str(xlsx_path))
    p_hex = prof.get("primary_hex", "1B365D").lstrip("#")
    f_name = prof.get("font_heading", "Calibri")

    hdr_fill = PatternFill("solid", fgColor=p_hex)
    hdr_font = Font(name=f_name, size=11, bold=True, color="FFFFFF")

    for sname in wb.sheetnames:
        ws = wb[sname]
        ws.oddHeader.center.text = f"{prof.get('company_name_en', '')} | {prof.get('header_tagline', '')}"
        for c in range(1, ws.max_column + 1):
            if ws.cell(1, c).value is not None:
                ws.cell(1, c).fill = hdr_fill
                ws.cell(1, c).font = hdr_font

    wb.save(str(xlsx_path))
    return {"status": "ok", "branded_workbook": str(xlsx_path), "company": prof.get("company_name_en")}


def main() -> None:
    parser = argparse.ArgumentParser(description="Apply contractor corporate branding to Excel deliverables.")
    parser.add_argument("--profile", required=True, help="Path to brand profile JSON")
    parser.add_argument("--xlsx", required=True, help="Target .xlsx file")
    args = parser.parse_args()
    print(json.dumps(apply_brand_to_xlsx(Path(args.profile), Path(args.xlsx)), ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
