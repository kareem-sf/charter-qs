#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "pymupdf>=1.24.0,<2.0.0",
#     "pdfplumber>=0.11.0",
#     "pypdf>=4.0.0",
#     "openpyxl>=3.1.2",
# ]
# ///
"""Construction PDF Structural Probe, Page Triage, Scanned Crop Exporter, PDF BOQ Parser & Post-Vision Math Verifier."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_pdf_vision import (  # noqa: E402
    parse_pdf_boq_with_schema,
    probe_pdf_structure,
    triage_and_extract_pdf,
    verify_vision_quote_math,
)


def _resolve_pdf_boq_schema(raw_schema: dict[str, Any], pdf_path: Path) -> dict[str, Any]:
    pdf_schemas = raw_schema.get("pdf_boq_schemas")
    if isinstance(pdf_schemas, dict):
        if pdf_path.name in pdf_schemas and isinstance(pdf_schemas[pdf_path.name], dict):
            return pdf_schemas[pdf_path.name]
        if len(pdf_schemas) == 1:
            only_val = next(iter(pdf_schemas.values()))
            if isinstance(only_val, dict):
                return only_val
    return raw_schema


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Probe, triage, extract schema-bound PDF BOQs, or verify Vision-transcribed table math."
    )
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_prb = sub.add_parser("probe", help="Pass-1 zero-hardcode structural probe of PDF bookmarks, pages & tables")
    p_prb.add_argument("--pdf", required=True, help="Input PDF path")
    p_prb.add_argument("--min-chars", type=int, default=45, help="Minimum chars per page to classify as vector text")

    p_tri = sub.add_parser("triage", help="Extract vector text/tables and export PNGs for scanned pages")
    p_tri.add_argument("--pdf", required=True, help="Input PDF path")
    p_tri.add_argument("--crops-dir", help="Directory for scanned page PNGs")
    p_tri.add_argument("--dpi", type=int, default=300)
    p_tri.add_argument("--min-chars", type=int, default=45, help="Minimum chars per page to classify as vector text")
    p_tri.add_argument("--extract-tables", action="store_true", help="Extract ruled vector tables via pdfplumber")
    p_tri.add_argument("--max-scanned-crops", type=int, default=40, help="Maximum scanned page PNG crops to export")
    p_tri.add_argument(
        "--max-chars-per-page",
        type=int,
        default=None,
        help="Optional per-page character cap (default: None / untruncated)",
    )

    p_boq = sub.add_parser("parse-boq", help="Pass-2 schema-bound PDF Schedule of Quantities / BOQ parser")
    p_boq.add_argument("--pdf", required=True, help="Input PDF path")
    p_boq.add_argument("--schema-json", required=True, help="PDF BOQ schema JSON path")
    p_boq.add_argument(
        "--ocr-repair-json",
        default=None,
        help="Optional JSON with Vision/OCR item overrides ({items: {master_boq_id_or_code: {raw_description, unit}}})",
    )
    p_boq.add_argument(
        "--no-auto-repair-fonts",
        action="store_true",
        help="Disable automatic in-memory Type0 ToUnicode repair from embedded TrueType FontFile2 tables",
    )
    p_boq.add_argument(
        "--strict-pricing-ready",
        action="store_true",
        help="Exit with code 3 when pricing_ready is False (unverified multiline/unreadable quantities)",
    )

    p_ver = sub.add_parser("verify-math", help="Verify LLM Vision transcribed table rows against printed totals")
    p_ver.add_argument("--json-file", required=True, help="JSON with items[], printed/stated subtotal, vat, grand_total")
    p_ver.add_argument("--currency", default=None, help="Optional ISO-4217 currency code override (e.g. KWD, SAR, JPY)")
    p_ver.add_argument("--currency-decimals", type=int, default=None, help="Optional decimal places override (0..6)")
    p_ver.add_argument("--tolerance", default=None, help="Optional Decimal math tolerance override (default: 0.05)")

    args = parser.parse_args()

    if args.cmd == "probe":
        p = Path(args.pdf)
        if not p.exists():
            print(f"[FAIL] PDF not found: {p}", file=sys.stderr)
            sys.exit(2)
        res_p = probe_pdf_structure(p, min_chars_for_text=args.min_chars)
        print(json.dumps(res_p, ensure_ascii=False, indent=2))

    elif args.cmd == "triage":
        p = Path(args.pdf)
        if not p.exists():
            print(f"[FAIL] PDF not found: {p}", file=sys.stderr)
            sys.exit(2)
        res_t = triage_and_extract_pdf(
            p,
            crops_dir=Path(args.crops_dir) if args.crops_dir else None,
            min_chars_for_text=args.min_chars,
            dpi=args.dpi,
            extract_ruled_tables=args.extract_tables,
            max_scanned_crops=args.max_scanned_crops,
            max_chars_per_page=args.max_chars_per_page,
        )
        print(json.dumps(res_t.to_dict(), ensure_ascii=False, indent=2))

    elif args.cmd == "parse-boq":
        p = Path(args.pdf)
        sp = Path(args.schema_json)
        if not p.exists():
            print(f"[FAIL] PDF not found: {p}", file=sys.stderr)
            sys.exit(2)
        if not sp.exists():
            print(f"[FAIL] Schema JSON not found: {sp}", file=sys.stderr)
            sys.exit(2)
        raw_schema = json.loads(sp.read_text(encoding="utf-8-sig"))
        pdf_schema = _resolve_pdf_boq_schema(raw_schema, p)
        ocr_overrides = None
        if args.ocr_repair_json:
            op = Path(args.ocr_repair_json)
            if not op.exists():
                print(f"[FAIL] OCR repair JSON not found: {op}", file=sys.stderr)
                sys.exit(2)
            ocr_overrides = json.loads(op.read_text(encoding="utf-8-sig"))
        rep = parse_pdf_boq_with_schema(
            p,
            pdf_schema,
            return_report=True,
            auto_repair_fonts=not bool(args.no_auto_repair_fonts),
            ocr_repair_overrides=ocr_overrides,
        )
        assert isinstance(rep, dict)
        print(json.dumps(rep, ensure_ascii=False, indent=2))
        if args.strict_pricing_ready and not rep.get("pricing_ready", False):
            sys.exit(3)

    elif args.cmd == "verify-math":
        jf = Path(args.json_file)
        if not jf.exists():
            print(f"[FAIL] JSON file not found: {jf}", file=sys.stderr)
            sys.exit(2)
        data = json.loads(jf.read_text(encoding="utf-8-sig"))
        eff_tol = args.tolerance if args.tolerance is not None else data.get("tolerance", "0.05")
        eff_cur = args.currency if args.currency is not None else data.get("currency")
        eff_dp = args.currency_decimals if args.currency_decimals is not None else data.get("currency_decimals")
        try:
            res_v = verify_vision_quote_math(
                items=data.get("items") or [],
                printed_subtotal=data.get("printed_subtotal"),
                printed_vat=data.get("printed_vat"),
                printed_grand_total=data.get("printed_grand_total"),
                tolerance=str(eff_tol),
                currency=eff_cur,
                currency_decimals=eff_dp,
                stated_subtotal=data.get("stated_subtotal"),
                stated_vat=data.get("stated_vat"),
                stated_grand_total=data.get("stated_grand_total"),
                stated_total=data.get("stated_total"),
            )
        except ValueError as exc:
            print(f"[FAIL] Invalid verification parameter: {exc}", file=sys.stderr)
            sys.exit(3)
        print(json.dumps(res_v, ensure_ascii=False, indent=2))
        if res_v["status"] != "ok" or not res_v.get("verified"):
            sys.exit(3)


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
