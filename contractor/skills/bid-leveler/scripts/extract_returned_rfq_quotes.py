#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""Extract Returned Subcontractor RFQ `.xlsx` Workbooks & Detect Stealth Quote Tampering.

Reads returned subcontractor RFQ Excel files produced by `generate_rfq_packages.py`,
verifies that `Master_BOQ_ID`, `Unit`, and `Quantity` were not stealth-modified against the
baseline RFQ / Graph DB, extracts `Supply Rate + Install Rate` and `Proposed Brand`, and emits
a ready-to-level JSON payload for `audit_and_level_bids.py`.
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

from qs_excel_engine import to_decimal  # noqa: E402


def extract_quotes(
    master_rfq_xlsx: Path,
    vendor_files: list[tuple[str, Path]],
    package_code: str,
    plug_strategy: str,
) -> dict[str, Any]:
    wb_m = openpyxl.load_workbook(str(master_rfq_xlsx), data_only=True)
    if "RFQ_BOQ_Pricing" not in wb_m.sheetnames:
        print(f"[FAIL] Baseline RFQ '{master_rfq_xlsx.name}' missing 'RFQ_BOQ_Pricing' sheet.", file=sys.stderr)
        sys.exit(2)
    ws_m = wb_m["RFQ_BOQ_Pricing"]

    boq_items: list[dict[str, Any]] = []
    baseline_by_id: dict[str, dict[str, Any]] = {}
    for r in range(2, ws_m.max_row + 1):
        mid = str(ws_m.cell(r, 1).value or "").strip()
        if not mid:
            continue
        code = str(ws_m.cell(r, 2).value or "").strip()
        desc = str(ws_m.cell(r, 3).value or "").strip()
        unit = str(ws_m.cell(r, 4).value or "").strip()
        qty = to_decimal(ws_m.cell(r, 5).value)
        if qty is None:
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

            if v_unit.lower() != base["unit"].lower():
                stealth_tampering_log.append({"bidder": v_name, "master_boq_id": mid, "type": "UNIT_TAMPERED", "baseline": base["unit"], "vendor": v_unit})
            if v_desc != base["description"]:
                stealth_tampering_log.append({"bidder": v_name, "master_boq_id": mid, "type": "DESCRIPTION_TAMPERED"})
            if v_qty is not None and abs(v_qty - Decimal(base["quantity"])) > Decimal("0.0001"):
                stealth_tampering_log.append({"bidder": v_name, "master_boq_id": mid, "type": "QTY_TAMPERED", "baseline": base["quantity"], "vendor": str(v_qty)})

            raw_rate: Decimal | None = None
            if sup_r is not None or ins_r is not None:
                tot_r = (sup_r or Decimal("0")) + (ins_r or Decimal("0"))
                if tot_r > Decimal("0"):
                    raw_rate = tot_r
            elif comb_r is not None and comb_r > Decimal("0"):
                raw_rate = comb_r

            # If formula was NOT evaluated by Excel before upload, compute printed_amount if overwritten as literal
            amt_f = ws_vf.cell(r, 9).value
            is_literal_amt = amt_f is not None and not (isinstance(amt_f, str) and amt_f.startswith("="))
            eff_prt_amt = str(prt_amt) if (prt_amt is not None and (is_literal_amt or prt_amt > Decimal("0"))) else None

            quoted_items.append({
                "master_boq_id": mid,
                "quoted_qty": str(v_qty) if v_qty is not None else base["quantity"],
                "raw_rate": str(raw_rate) if raw_rate is not None else None,
                "printed_amount": eff_prt_amt,
                "proposed_brand": brand,
            })
        wb_v.close()
        wb_vf.close()

        bidders.append({
            "name": v_name,
            "fx_to_base": "1.0",
            "prices_include_vat": False,
            "quoted_items": quoted_items,
        })

    return {
        "package_code": package_code,
        "plug_rate_strategy": plug_strategy,
        "boq_items": boq_items,
        "bidders": bidders,
        "stealth_rfq_tampering_alerts": stealth_tampering_log,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Extract returned subcontractor RFQ .xlsx files into leveling JSON.")
    parser.add_argument("--baseline-rfq", required=True, help="Original unpriced RFQ .xlsx issued by boq-packager")
    parser.add_argument("--vendor", action="append", required=True, help="VendorName=path/to/returned_rfq.xlsx (repeatable)")
    parser.add_argument("--package-code", required=True)
    parser.add_argument("--plug-strategy", required=True, choices=["MAX_PEER", "AVG_PEER", "CUSTOM"])
    parser.add_argument("--out-json", required=True)
    args = parser.parse_args()

    v_list: list[tuple[str, Path]] = []
    for v_arg in args.vendor:
        if "=" not in v_arg:
            print(f"[FAIL] --vendor must be 'VendorName=path.xlsx', got: {v_arg}", file=sys.stderr)
            sys.exit(2)
        nm, p_s = v_arg.split("=", 1)
        v_list.append((nm.strip(), Path(p_s.strip())))

    payload = extract_quotes(Path(args.baseline_rfq), v_list, args.package_code, args.plug_strategy)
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
