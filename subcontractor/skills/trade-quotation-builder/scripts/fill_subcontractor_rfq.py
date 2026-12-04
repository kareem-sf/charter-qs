#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""Populate Main Contractor `RFQ_*.xlsx` Non-Destructively from Confirmed Subcontractor Supply + Install Build-Ups."""

from __future__ import annotations

import argparse
import json
import shutil
import sys
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any

import openpyxl

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_excel_engine import recalculate_and_verify_xlsx, to_decimal  # noqa: E402


def populate_rfq_quote(rfq_in: Path, quote_cfg_json: Path, rfq_out: Path) -> dict[str, Any]:
    cfg = json.loads(quote_cfg_json.read_text(encoding="utf-8-sig"))
    # Markup is on cost (sell = cost x (1 + m)); gross margin is on selling price (sell = cost / (1 - m)).
    # They are different commercial terms, so exactly one must be stated explicitly.
    markup_pct = to_decimal(cfg.get("markup_pct"))
    margin_pct = to_decimal(cfg.get("gross_margin_pct"))
    quotes_list: list[dict[str, Any]] = cfg.get("items") or []
    if (markup_pct is None) == (margin_pct is None) or not quotes_list:
        print(
            "[FAIL] Zero-Assumption Gate: items and exactly one of markup_pct (on cost) or "
            "gross_margin_pct (on selling price) are required.",
            file=sys.stderr,
        )
        sys.exit(3)
    if markup_pct is not None:
        if markup_pct < Decimal("0"):
            print(f"[FAIL] markup_pct={markup_pct} must not be negative.", file=sys.stderr)
            sys.exit(3)
        pricing_basis = f"MARKUP_ON_COST {markup_pct}%"
        mult = Decimal("1") + (markup_pct / Decimal("100"))
    else:
        if not (Decimal("0") <= margin_pct < Decimal("100")):
            print(f"[FAIL] gross_margin_pct={margin_pct} must be at least 0 and below 100.", file=sys.stderr)
            sys.exit(3)
        pricing_basis = f"GROSS_MARGIN_ON_SELLING_PRICE {margin_pct}%"
        mult = Decimal("1") / (Decimal("1") - (margin_pct / Decimal("100")))

    q_by_id = {str(x["master_boq_id"]): x for x in quotes_list}
    rfq_out.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(rfq_in, rfq_out)

    wb = openpyxl.load_workbook(str(rfq_out), data_only=False)
    ws = wb["RFQ_BOQ_Pricing"] if "RFQ_BOQ_Pricing" in wb.sheetnames else wb.active

    grand_offer = Decimal("0.00")
    filled = 0
    unquoted: list[str] = []

    for r in range(2, ws.max_row + 1):
        mid = str(ws.cell(r, 1).value or "").strip()
        if not mid:
            continue
        qty = to_decimal(ws.cell(r, 5).value) or Decimal("0")
        q_item = q_by_id.get(mid)
        if not q_item:
            unquoted.append(mid)
            continue
        sup_dry = to_decimal(q_item.get("supply_dry_cost", "0")) or Decimal("0")
        ins_dry = to_decimal(q_item.get("install_dry_cost", "0")) or Decimal("0")
        sup_sell = (sup_dry * mult).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        ins_sell = (ins_dry * mult).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

        ws.cell(r, 6).value = float(sup_sell)
        ws.cell(r, 7).value = float(ins_sell)
        ws.cell(r, 10).value = str(q_item.get("proposed_brand") or "")
        grand_offer += (qty * (sup_sell + ins_sell)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        filled += 1

    if unquoted:
        print(f"[FAIL] Zero-Blank Subcontractor Gate: {len(unquoted)} RFQ items unpriced: {unquoted[:10]}", file=sys.stderr)
        sys.exit(3)

    wb.save(str(rfq_out))
    recalc = recalculate_and_verify_xlsx(rfq_out)
    return {
        "status": "ok",
        "priced_rfq_workbook": str(rfq_out),
        "items_quoted": filled,
        "pricing_basis": pricing_basis,
        "total_quotation_excl_tax": str(grand_offer),
        "formula_verification": recalc,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Fill Main Contractor RFQ workbook non-destructively.")
    parser.add_argument("--rfq-in", required=True)
    parser.add_argument("--quote-json", required=True)
    parser.add_argument("--out", required=True)
    args = parser.parse_args()
    print(json.dumps(populate_rfq_quote(Path(args.rfq_in), Path(args.quote_json), Path(args.out)), indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
