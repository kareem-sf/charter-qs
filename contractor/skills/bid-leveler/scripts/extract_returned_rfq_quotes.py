#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""Extract Returned Subcontractor RFQ `.xlsx` Workbooks & Detect Stealth Quote Tampering.

Reads returned subcontractor RFQ Excel files produced by `generate_rfq_packages.py`,
compares `Description`, `Unit` and `Quantity` exactly against the baseline RFQ (any difference is flagged),
extracts `Supply Rate + Install Rate` and `Proposed Brand`, and emits the quotes for `audit_and_level_bids.py`.

It never invents commercial facts: currency, FX, VAT basis, loadings and the plug rule are left for the Agent to
cite from each quotation (or confirm with the Engineer) in the leveling config. A line whose rate cannot be read
cleanly (one of supply / install blank, or a zero rate) is passed on with `extraction_flags`, so the leveler asks
for that rate instead of guessing it.
"""

from __future__ import annotations

import argparse
import json
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_excel_engine import to_decimal as _to_decimal_config  # noqa: E402


def to_decimal(val):  # noqa: F811
    """Cell value from an external workbook. Numeric cells are exact; a number typed as text is parsed only when its
    decimal mark is unambiguous ("auto"): '1.250' or '1,250' returns None and is reported, never read as 1.25 or 1250."""
    return _to_decimal_config(val, None, "auto")


def extract_quotes(
    master_rfq_xlsx: Path,
    vendor_files: list[tuple[str, Path]],
    package_code: str,
) -> dict[str, Any]:
    wb_m = openpyxl.load_workbook(str(master_rfq_xlsx), data_only=True)
    if "RFQ_BOQ_Pricing" not in wb_m.sheetnames:
        print(f"[FAIL] Baseline RFQ '{master_rfq_xlsx.name}' missing 'RFQ_BOQ_Pricing' sheet.", file=sys.stderr)
        sys.exit(2)
    ws_m = wb_m["RFQ_BOQ_Pricing"]

    boq_items: list[dict[str, Any]] = []
    baseline_by_id: dict[str, dict[str, Any]] = {}
    lines_without_quantity: list[str] = []
    for r in range(2, ws_m.max_row + 1):
        mid = str(ws_m.cell(r, 1).value or "").strip()
        if not mid:
            continue
        code = str(ws_m.cell(r, 2).value or "").strip()
        desc = str(ws_m.cell(r, 3).value or "").strip()
        unit = str(ws_m.cell(r, 4).value or "").strip()
        qty = to_decimal(ws_m.cell(r, 5).value)
        if qty is None:
            lines_without_quantity.append(mid)  # rate-only line: reported, cannot be levelled on a total
            continue
        item_d = {
            "master_boq_id": mid,
            "item_code": code,
            "description": desc,
            "unit": unit,
            "quantity": str(qty),
        }
        boq_items.append(item_d)
        baseline_by_id[mid] = item_d
    wb_m.close()

    bidders: list[dict[str, Any]] = []
    stealth_tampering_log: list[dict[str, Any]] = []

    for v_name, v_path in vendor_files:
        wb_v = openpyxl.load_workbook(str(v_path), data_only=True)
        wb_vf = openpyxl.load_workbook(str(v_path), data_only=False)
        ws_v = wb_v["RFQ_BOQ_Pricing"] if "RFQ_BOQ_Pricing" in wb_v.sheetnames else wb_v.active
        ws_vf = wb_vf[ws_v.title]

        quoted_items: list[dict[str, Any]] = []
        for r in range(2, ws_v.max_row + 1):
            mid = str(ws_v.cell(r, 1).value or "").strip()
            if mid not in baseline_by_id:
                continue
            base = baseline_by_id[mid]
            v_desc = str(ws_v.cell(r, 3).value or "").strip()
            v_unit = str(ws_v.cell(r, 4).value or "").strip()
            v_qty = to_decimal(ws_v.cell(r, 5).value)
            sup_r = to_decimal(ws_v.cell(r, 6).value)
            ins_r = to_decimal(ws_v.cell(r, 7).value)
            comb_r = to_decimal(ws_v.cell(r, 8).value)
            prt_amt = to_decimal(ws_v.cell(r, 9).value)
            brand = str(ws_v.cell(r, 10).value or "").strip()

            # Exact comparisons; they only flag (the Engineer decides what a difference means).
            if v_unit != base["unit"]:
                stealth_tampering_log.append({"bidder": v_name, "master_boq_id": mid, "type": "UNIT_TAMPERED", "baseline": base["unit"], "vendor": v_unit})
            if v_desc != base["description"]:
                stealth_tampering_log.append({"bidder": v_name, "master_boq_id": mid, "type": "DESCRIPTION_TAMPERED"})
            if v_qty is None or v_qty != Decimal(base["quantity"]):
                stealth_tampering_log.append({"bidder": v_name, "master_boq_id": mid, "type": "QTY_TAMPERED", "baseline": base["quantity"], "vendor": None if v_qty is None else str(v_qty)})

            # Column H is the issued `=F+G` formula; only a value the vendor typed over it is a quoted rate.
            comb_formula = ws_vf.cell(r, 8).value
            comb_typed = not (isinstance(comb_formula, str) and comb_formula.startswith("="))
            raw_cell = ws_v.cell(r, 8).value if (sup_r is None and ins_r is None and comb_typed) else None
            raw_rate: Decimal | str | None = None
            flags: list[str] = []
            if sup_r is not None and ins_r is not None:
                raw_rate = sup_r + ins_r
            elif sup_r is not None or ins_r is not None:
                flags.append("SUPPLY_RATE_BLANK" if sup_r is None else "INSTALL_RATE_BLANK")
            elif comb_typed and comb_r is not None:
                raw_rate = comb_r
            elif raw_cell not in (None, ""):
                raw_rate = str(raw_cell)  # text such as "Incl." / "N/A": the leveler asks what it means
            texts = [str(ws_v.cell(r, c).value).strip() for c in (6, 7)
                     if isinstance(ws_v.cell(r, c).value, str) and str(ws_v.cell(r, c).value).strip()
                     and to_decimal(ws_v.cell(r, c).value) is None]
            if texts:
                # "Incl." typed in the supply or install column: the leveler asks for the rate, never reads it as 0
                raw_rate = None
                flags = [f"NON_NUMERIC_RATE_TEXT: {' | '.join(texts)}"]
            if isinstance(raw_rate, Decimal) and raw_rate == 0:
                flags.append("ZERO_RATE")

            item = {
                "master_boq_id": mid,
                "quoted_unit": v_unit,
                "quoted_qty": None if v_qty is None else str(v_qty),
                "raw_rate": None if raw_rate is None else str(raw_rate),
                "supply_rate": None if sup_r is None else str(sup_r),
                "install_rate": None if ins_r is None else str(ins_r),
                "printed_amount": None if prt_amt is None else str(prt_amt),
                "printed_amount_is_formula": isinstance(ws_vf.cell(r, 9).value, str) and str(ws_vf.cell(r, 9).value).startswith("="),
                "proposed_brand": brand,
            }
            if flags:
                item["extraction_flags"] = flags
            quoted_items.append(item)
        wb_v.close()
        wb_vf.close()

        # currency / fx_to_base / prices_include_vat / loadings are Facts the Agent cites from this quotation.
        bidders.append({
            "name": v_name,
            "source_file": v_path.name,
            "quoted_items": quoted_items,
        })

    return {
        "package_code": package_code,
        "boq_items": boq_items,
        "bidders": bidders,
        "stealth_rfq_tampering_alerts": stealth_tampering_log,
        "lines_without_quantity_not_levelled": lines_without_quantity,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Extract returned subcontractor RFQ .xlsx files into leveling JSON.")
    parser.add_argument("--baseline-rfq", required=True, help="Original unpriced RFQ .xlsx issued by boq-packager")
    parser.add_argument("--vendor", action="append", required=True, help="VendorName=path/to/returned_rfq.xlsx (repeatable)")
    parser.add_argument("--package-code", required=True)
    parser.add_argument("--out-json", required=True)
    args = parser.parse_args()

    v_list: list[tuple[str, Path]] = []
    for v_arg in args.vendor:
        if "=" not in v_arg:
            print(f"[FAIL] --vendor must be 'VendorName=path.xlsx', got: {v_arg}", file=sys.stderr)
            sys.exit(2)
        nm, p_s = v_arg.split("=", 1)
        v_list.append((nm.strip(), Path(p_s.strip())))

    payload = extract_quotes(Path(args.baseline_rfq), v_list, args.package_code)
    out_p = Path(args.out_json)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    out_p.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({"status": "ok", "leveling_json": str(out_p), "vendors_parsed": len(v_list), "tampering_alerts": len(payload["stealth_rfq_tampering_alerts"])}, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
