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
from qs_excel_engine import ROUNDING_MODE_CHOICES, emit_needs_engineer_with  # noqa: E402
from qs_pdf_vision import triage_and_extract_pdf, verify_vision_quote_math  # noqa: E402

# Optional Facts for verify-math. Absent means the strictest reading: exact comparison, no rounding, no currency
# token stripped, and only unambiguous decimal separators accepted. Present means it changes the verdict, so it
# must carry a document citation or Engineer confirmation.


_IMPACT = {"tolerance": "MATERIAL", "amount_rounding_decimals": "PRESENTATION", "amount_rounding_mode": "PRESENTATION",
           "currency_tokens": "MATERIAL", "decimal_comma_mode": "DECISIVE"}


def _q(field: str, why: str, en: str, ar: str, options: list | None = None) -> Question:
    return Question(field, why, en, ar, options or [], _IMPACT.get(field, "MATERIAL"))


def _verification_questions(res: dict, src_file: str) -> list[dict]:
    """A failed or incomplete verification is a decision for the Engineer: one question per line or total that
    disagrees (both values shown; the printed one cited) and per line that could not be read."""
    out: list[dict] = []
    for e in res.get("line_math_mismatches") or []:
        q = Question(
            f"line[{e['row_index']}].amount",
            "The printed amount differs from quantity x rate on this line; which one stands is a contract matter "
            "(the tender's arithmetic-error clause, if any, says so).",
            f"Line {e['item']}: printed amount {e['printed_amount_read']} but {e['quantity_read']} x {e['rate_read']} = "
            f"{e['expected_amount']}. Which value stands?",
            f"البند {e['item']}: المبلغ المطبوع {e['printed_amount_read']} بينما {e['quantity_read']} × {e['rate_read']} = "
            f"{e['expected_amount']}. أي القيمتين تُعتمد؟",
            [{"value": e["printed_amount_read"], "label": "printed amount",
              "source": {"type": "document", "file": src_file, "locator": f"line {e['row_index']} ({e['item']}) amount"}},
             {"value": e["expected_amount"], "label": "quantity x rate (computed)"}],
            "DECISIVE")
        out.append({"field": q.field, "reason": f"'{q.field}' printed amount differs from qty x rate", "question": q.as_dict()})
    for m in res.get("summary_mismatches") or []:
        q = Question("printed_totals", "A printed total that the lines do not add up to changes the quote sum.",
                     f"{m} Which figure stands?", f"{m} أي رقم يُعتمد؟", [], "DECISIVE")
        out.append({"field": q.field, "reason": f"'{q.field}' {m}", "question": q.as_dict()})
    for u in res.get("unverifiable_lines") or []:
        q = Question(f"line[{u['row_index']}].unread", "A line that cannot be read cannot be verified or priced.",
                     f"Line {u['item']}: {', '.join(u['missing_or_unparseable_fields'])} could not be read from the "
                     "transcription. What does the page print?",
                     f"البند {u['item']}: تعذرت قراءة {', '.join(u['missing_or_unparseable_fields'])}. ما المطبوع في الصفحة؟",
                     [], "MATERIAL")
        out.append({"field": q.field, "reason": f"'{q.field}' {u['reason']}", "question": q.as_dict()})
    if not out and not res.get("items_count"):
        q = Question("items", "Nothing was transcribed, so nothing was verified.",
                     "No line items were transcribed from the page. Which page / table holds the quote lines?",
                     "لم تُنسخ أي بنود من الصفحة. أي صفحة أو جدول يحتوي بنود العرض؟", [], "MATERIAL")
        out.append({"field": q.field, "reason": "'items' is empty", "question": q.as_dict()})
    return out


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
        if res_v["status"] != "ok":
            emit_needs_engineer_with(
                NeedsEngineer(_verification_questions(res_v, str(data.get("source_file") or Path(args.json_file).name))),
                language=args.language, verification=res_v)
        print(json.dumps(res_v, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
