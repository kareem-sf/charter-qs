#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""Audit Main Contractor RFQ `.xlsx` Attendance Matrix & Scope Completeness for Trade Subcontractors."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

import openpyxl

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_excel_engine import to_decimal  # noqa: E402


def audit_rfq(rfq_xlsx: Path) -> dict[str, Any]:
    wb = openpyxl.load_workbook(str(rfq_xlsx), data_only=True)
    attendance_rows: list[dict[str, str]] = []
    sub_obligations: list[str] = []

    if "Instructions_&_Attendance" in wb.sheetnames:
        ws_a = wb["Instructions_&_Attendance"]
        in_att_table = False
        for r in range(1, ws_a.max_row + 1):
            k = str(ws_a.cell(r, 1).value or "").strip()
            v = str(ws_a.cell(r, 2).value or "").strip()
            if k.lower() in ("responsibility / attendance item", "attendance item"):
                in_att_table = True
                continue
            if k and v:
                attendance_rows.append({"item": k, "allocation": v})
                if in_att_table and ("sub" in v.lower() or "مقاول الباطن" in v):
                    sub_obligations.append(f"{k}: {v}")

    ws_b = wb["RFQ_BOQ_Pricing"] if "RFQ_BOQ_Pricing" in wb.sheetnames else wb.active
    items_cnt = 0
    zero_or_missing_qty: list[str] = []
    for r in range(2, ws_b.max_row + 1):
        mid = str(ws_b.cell(r, 1).value or "").strip()
        if not mid:
            continue
        items_cnt += 1
        q = to_decimal(ws_b.cell(r, 5).value)
        if q is None or q <= 0:
            zero_or_missing_qty.append(mid)
    wb.close()

    return {
        "status": "ok",
        "rfq_file": rfq_xlsx.name,
        "line_items_count": items_cnt,
        "subcontractor_cost_obligations_in_attendance": sub_obligations,
        "zero_or_rate_only_items": zero_or_missing_qty,
        "all_header_and_attendance_entries": attendance_rows,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Audit Main Contractor RFQ workbook for Subcontractor risk.")
    parser.add_argument("--rfq", required=True)
    args = parser.parse_args()
    print(json.dumps(audit_rfq(Path(args.rfq)), ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
