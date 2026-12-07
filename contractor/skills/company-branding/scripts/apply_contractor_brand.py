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
import re
import sys
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Font, PatternFill


# brand/OUTPUTS.md section 1: the CharterQS house values used when the company profile leaves a style key out.
# These are presentation settings only; no number or commercial decision depends on them.
HOUSE_STYLE = {"primary_hex": "0E1B2C", "font_heading": "Calibri"}
GENERATED_MARKER = "CharterQS generated"
_HEX = re.compile(r"[0-9A-Fa-f]{6}")


def _is_charterqs_workbook(wb: Any) -> bool:
    """A workbook CharterQS generated carries a Provenance sheet or the generated marker in its keywords."""
    return "Provenance" in wb.sheetnames or GENERATED_MARKER in str(wb.properties.keywords or "")


def apply_brand_to_xlsx(profile_path: Path, xlsx_path: Path) -> dict[str, object]:
    if not profile_path.exists() or not xlsx_path.exists():
        print("[FAIL] Profile or workbook path missing.", file=sys.stderr)
        sys.exit(2)
    prof = json.loads(profile_path.read_text(encoding="utf-8-sig"))
    company = str(prof.get("company_name_en") or "").strip()
    if not company:
        # The header names the company issuing the document; it is never invented (and never "CharterQS").
        sys.path.insert(0, str(Path(__file__).resolve().parent))
        from qs_eitl import NeedsEngineer, Question, emit_needs_engineer

        q = Question("company_name_en", "The page header names the company issuing the document; it is never invented.",
                     "Which company name (English) goes in the header of this deliverable?",
                     "ما اسم الشركة (بالإنجليزية) الذي يظهر في ترويسة هذا المستند؟", [], "PRESENTATION")
        emit_needs_engineer(NeedsEngineer([{"field": "company_name_en", "reason": "'company_name_en' is not in the "
                                            "brand profile", "question": q.as_dict()}]))
    p_hex = str(prof.get("primary_hex") or HOUSE_STYLE["primary_hex"]).lstrip("#")
    if not _HEX.fullmatch(p_hex):
        print(f"[FAIL] primary_hex {p_hex!r} is not a 6-digit hex colour.", file=sys.stderr)
        sys.exit(2)
    f_name = str(prof.get("font_heading") or HOUSE_STYLE["font_heading"])

    wb = openpyxl.load_workbook(str(xlsx_path))
    if not _is_charterqs_workbook(wb):
        # brand/OUTPUTS.md: the client's file is never restyled (Zero-Mutation write-back, returned RFQs, forms).
        print(
            f"[FAIL] {xlsx_path.name} is not a CharterQS-generated workbook (no Provenance sheet or generated marker). "
            "A client's file is never restyled.",
            file=sys.stderr,
        )
        sys.exit(2)

    hdr_fill = PatternFill("solid", fgColor=p_hex)
    hdr_font = Font(name=f_name, size=11, bold=True, color="FFFFFF")
    tagline = str(prof.get("header_tagline") or "")

    for sname in wb.sheetnames:
        ws = wb[sname]
        ws.oddHeader.left.text = company
        ws.oddHeader.center.text = sname
        ws.oddHeader.right.text = tagline
        for c in range(1, ws.max_column + 1):
            if ws.cell(1, c).value is not None:
                ws.cell(1, c).fill = hdr_fill
                ws.cell(1, c).font = hdr_font

    wb.save(str(xlsx_path))
    return {"status": "ok", "branded_workbook": str(xlsx_path), "company": company, "primary_hex": p_hex}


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
