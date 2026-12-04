#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "pymupdf>=1.24.0",
#     "pdfplumber>=0.11.0",
#     "openpyxl>=3.1.2",
# ]
# ///
"""Construction PDF Page Triage, 300-DPI Scanned Crop Exporter & Post-Vision Math Verifier."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_pdf_vision import triage_and_extract_pdf, verify_vision_quote_math  # noqa: E402


def main() -> None:
    parser = argparse.ArgumentParser(description="Triage tender PDF or verify Vision-transcribed table math.")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_tri = sub.add_parser("triage", help="Extract vector text/tables and export 300-DPI PNGs for scanned pages")
    p_tri.add_argument("--pdf", required=True, help="Input PDF path")
    p_tri.add_argument("--crops-dir", help="Directory for 300-DPI scanned page PNGs")
    p_tri.add_argument("--dpi", type=int, default=300)

    p_ver = sub.add_parser("verify-math", help="Verify LLM Vision transcribed table rows against printed totals")
    p_ver.add_argument("--json-file", required=True, help="JSON with items[], printed_subtotal, printed_vat, printed_grand_total")

    args = parser.parse_args()
    if args.cmd == "triage":
        p = Path(args.pdf)
        if not p.exists():
            print(f"[FAIL] PDF not found: {p}", file=sys.stderr)
            sys.exit(2)
        res = triage_and_extract_pdf(
            p,
            crops_dir=Path(args.crops_dir) if args.crops_dir else None,
            dpi=args.dpi,
        )
        print(json.dumps(res.to_dict(), ensure_ascii=False, indent=2))
    elif args.cmd == "verify-math":
        data = json.loads(Path(args.json_file).read_text(encoding="utf-8-sig"))
        res_v = verify_vision_quote_math(
            items=data.get("items") or [],
            printed_subtotal=data.get("printed_subtotal"),
            printed_vat=data.get("printed_vat"),
            printed_grand_total=data.get("printed_grand_total"),
        )
        print(json.dumps(res_v, ensure_ascii=False, indent=2))
        if res_v["status"] != "ok":
            sys.exit(3)


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
