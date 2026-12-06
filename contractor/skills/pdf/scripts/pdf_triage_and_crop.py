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
from decimal import Decimal
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_eitl import FactBook, NeedsEngineer, Question, emit_needs_engineer  # noqa: E402
from qs_excel_engine import ROUNDING_MODE_CHOICES  # noqa: E402
from qs_pdf_vision import triage_and_extract_pdf, verify_vision_quote_math  # noqa: E402

# Optional Facts for verify-math. Absent means the strictest reading: exact comparison, no rounding, no currency
# token stripped, and only unambiguous decimal separators accepted. Present means it changes the verdict, so it
# must carry a document citation or Engineer confirmation.


def _q(field: str, why: str, en: str, ar: str, options: list | None = None) -> Question:
    return Question(field, why, en, ar, options or [])


def _math_facts(data: dict) -> dict:
    """Read the optional verify-math Facts. Each present one must be sourced; missing ones keep exact comparison."""
    fb = FactBook(data)
    out: dict = {"tolerance": None, "amount_rounding": None, "currency_tokens": None, "decimal_comma_mode": "auto"}
    if data.get("tolerance") is not None:
        out["tolerance"] = fb.get("tolerance", _q(
            "tolerance", "A tolerance lets a printed total that differs from the computed one pass.",
            "What difference between printed and computed totals is acceptable (cite or confirm)?",
            "ما هو الفرق المقبول بين المجموع المطبوع والمحسوب (اذكر المصدر أو أكد)؟"), minimum=Decimal("0"))
    if data.get("amount_rounding_decimals") is not None or data.get("amount_rounding_mode") is not None:
        dec = fb.get("amount_rounding_decimals", _q(
            "amount_rounding_decimals", "Line amounts are compared after the rounding the quote states.",
            "To how many decimals does the quote round line amounts?", "إلى كم منزلة عشرية يقرّب العرض مبالغ البنود؟"),
            kind="int", minimum=Decimal("0"))
        mode = fb.get("amount_rounding_mode", _q(
            "amount_rounding_mode", "The rounding rule changes the computed amount at the half step.",
            "Which rounding rule does the quote use for line amounts?", "ما قاعدة التقريب المستخدمة لمبالغ البنود؟",
            [{"value": m} for m in ROUNDING_MODE_CHOICES]), kind="enum", choices=ROUNDING_MODE_CHOICES)
        if dec is not None and mode is not None:
            out["amount_rounding"] = (int(dec), mode)
    if data.get("currency_tokens") is not None:
        tok = fb.get("currency_tokens", _q(
            "currency_tokens", "Only currency tokens printed on the quote may be stripped from amounts.",
            "Which currency tokens are printed on the quote amounts?", "ما رموز العملة المطبوعة على مبالغ العرض؟"),
            kind="text")
        if tok is not None:
            out["currency_tokens"] = [str(t) for t in tok] if isinstance(tok, list) else [str(tok)]
    if data.get("decimal_comma_mode") is not None:
        out["decimal_comma_mode"] = fb.get("decimal_comma_mode", _q(
            "decimal_comma_mode", "Whether ',' is the decimal mark changes every amount on the quote.",
            "Does the quote write decimals with a comma?", "هل يكتب العرض الكسور العشرية بفاصلة؟",
            [{"value": "true"}, {"value": "false"}]), kind="enum", choices=("true", "false", "auto"))
    fb.require_complete()
    out["fact_ledger"] = fb.used
    return out


def main() -> None:
    parser = argparse.ArgumentParser(description="Triage tender PDF or verify Vision-transcribed table math.")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_tri = sub.add_parser("triage", help="Extract vector text/tables and export 300-DPI PNGs for scanned pages")
    p_tri.add_argument("--pdf", required=True, help="Input PDF path")
    p_tri.add_argument("--crops-dir", help="Directory for 300-DPI scanned page PNGs")
    p_tri.add_argument("--dpi", type=int, default=300)

    p_ver = sub.add_parser("verify-math", help="Verify LLM Vision transcribed table rows against printed totals")
    p_ver.add_argument("--json-file", required=True,
                       help="JSON with items[], printed_subtotal, printed_vat, printed_grand_total and optional sourced "
                            "Facts: tolerance, amount_rounding_decimals + amount_rounding_mode, currency_tokens, "
                            "decimal_comma_mode")
    p_ver.add_argument("--language", choices=["en", "ar"], help="Engineer's language for the NEEDS_ENGINEER envelope")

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
        try:
            facts = _math_facts(data)
        except NeedsEngineer as err:
            emit_needs_engineer(err, language=args.language)
        res_v = verify_vision_quote_math(
            items=data.get("items") or [],
            printed_subtotal=data.get("printed_subtotal"),
            printed_vat=data.get("printed_vat"),
            printed_grand_total=data.get("printed_grand_total"),
            tolerance=None if facts["tolerance"] is None else str(facts["tolerance"]),
            amount_rounding=facts["amount_rounding"],
            currency_tokens=facts["currency_tokens"],
            decimal_comma_mode=facts["decimal_comma_mode"],
        )
        res_v["fact_ledger"] = facts["fact_ledger"]
        print(json.dumps(res_v, ensure_ascii=False, indent=2))
        if res_v["status"] != "ok":
            sys.exit(3)


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
