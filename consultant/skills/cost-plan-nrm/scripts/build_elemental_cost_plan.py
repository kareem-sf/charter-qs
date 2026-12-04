#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""RICS NRM1 Elemental Cost Plan & GIFA Benchmark Workbook Builder."""

from __future__ import annotations

import argparse
import json
import sys
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any

import openpyxl

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_excel_engine import FILL_NAVY, FONT_FORMULA, FONT_FORMULA_BOLD, FONT_HEADER, auto_fit_columns, recalculate_and_verify_xlsx, to_decimal  # noqa: E402


def build_cost_plan(cfg_path: Path, out_xlsx: Path) -> dict[str, Any]:
    cfg = json.loads(cfg_path.read_text(encoding="utf-8-sig"))
    gifa = to_decimal(cfg.get("gifa_m2"))
    prelim_pct = to_decimal(cfg.get("preliminaries_pct"))
    ohp_pct = to_decimal(cfg.get("ohp_pct"))
    risk_pct = to_decimal(cfg.get("risk_contingency_pct"))
    elements: list[dict[str, Any]] = cfg.get("elements") or []

    if gifa is None or gifa <= Decimal("0") or any(x is None for x in (prelim_pct, ohp_pct, risk_pct)) or not elements:
        print("[FAIL] Zero-Assumption Gate: gifa_m2 (>0), preliminaries_pct, ohp_pct, risk_contingency_pct, and elements are required.", file=sys.stderr)
        sys.exit(3)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NRM1_Elemental_Cost_Plan"
    headers = ["NRM1 Code", "Element Group / Description", "Element Unit", "Element Qty", "Element Rate", "Total Cost", "Cost / m2 GIFA", "% of Base Works"]
    ws.append(headers)
    for c in range(1, len(headers) + 1):
        ws.cell(1, c).font = FONT_HEADER
        ws.cell(1, c).fill = FILL_NAVY

    base_sum = Decimal("0.00")
    last_el_r = len(elements) + 1
    for idx, el in enumerate(elements, start=2):
        eq = to_decimal(el.get("quantity"))
        er = to_decimal(el.get("unit_rate"))
        if eq is None or er is None:
            print(f"[FAIL] Element {el.get('code')} missing quantity or unit_rate.", file=sys.stderr)
            sys.exit(3)
        base_sum += (eq * er).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        ws.append([
            el.get("code", f"E-{idx-1}"),
            el.get("name", ""),
            el.get("unit", "m2"),
            float(eq),
            float(er),
            f"=ROUND(D{idx}*E{idx},2)",
            f"=ROUND(F{idx}/{gifa:f},2)",
            f"=IF($F${last_el_r+1}=0,0,F{idx}/$F${last_el_r+1})",
        ])
        for cc in (4, 5, 6, 7):
            ws.cell(idx, cc).number_format = "#,##0.00"
        ws.cell(idx, 8).number_format = "0.0%"
        ws.cell(idx, 6).font = FONT_FORMULA

    sub_r = last_el_r + 1
    ws.append(["", "SUBTOTAL: BUILDING & EXTERNAL WORKS", "m2 GIFA", float(gifa), "", f"=SUM(F2:F{last_el_r})", f"=ROUND(F{sub_r}/{gifa:f},2)", 1.0])
    ws.cell(sub_r, 6).font = FONT_FORMULA_BOLD
    ws.cell(sub_r, 8).number_format = "0.0%"

    pre_r = sub_r + 1
    ws.append(["9", f"Main Contractor Preliminaries ({prelim_pct}%)", "%", float(prelim_pct), "", f"=ROUND(F{sub_r}*{prelim_pct:f}/100,2)", f"=ROUND(F{pre_r}/{gifa:f},2)", ""])
    ohp_r = pre_r + 1
    ws.append(["10", f"Main Contractor Overheads & Profit ({ohp_pct}%)", "%", float(ohp_pct), "", f"=ROUND((F{sub_r}+F{pre_r})*{ohp_pct:f}/100,2)", f"=ROUND(F{ohp_r}/{gifa:f},2)", ""])
    rsk_r = ohp_r + 1
    ws.append(["11", f"Design & Construction Risk Reserve ({risk_pct}%)", "%", float(risk_pct), "", f"=ROUND((F{sub_r}+F{pre_r}+F{ohp_r})*{risk_pct:f}/100,2)", f"=ROUND(F{rsk_r}/{gifa:f},2)", ""])
    tot_r = rsk_r + 1
    ws.append(["TOTAL", "TOTAL COST LIMIT (EXCL. VAT)", "m2 GIFA", float(gifa), "", f"=SUM(F{sub_r}:F{rsk_r})", f"=ROUND(F{tot_r}/{gifa:f},2)", ""])

    for rr in range(sub_r, tot_r + 1):
        ws.cell(rr, 6).number_format = "#,##0.00"
        ws.cell(rr, 7).number_format = "#,##0.00"
        ws.cell(rr, 6).font = FONT_FORMULA_BOLD if rr in (sub_r, tot_r) else FONT_FORMULA

    auto_fit_columns(ws)
    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_xlsx))
    recalc = recalculate_and_verify_xlsx(out_xlsx)

    prelim_d = (base_sum * prelim_pct / Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    ohp_d = ((base_sum + prelim_d) * ohp_pct / Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    rsk_d = ((base_sum + prelim_d + ohp_d) * risk_pct / Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    tot_d = base_sum + prelim_d + ohp_d + rsk_d

    return {
        "status": "ok",
        "cost_plan_workbook": str(out_xlsx),
        "gifa_m2": str(gifa),
        "base_works_total": str(base_sum),
        "total_cost_limit": str(tot_d),
        "cost_per_m2_gifa": str((tot_d / gifa).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)),
        "formula_verification": recalc,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Build RICS NRM1 Elemental Cost Plan.")
    parser.add_argument("--config-json", required=True)
    parser.add_argument("--out", required=True)
    args = parser.parse_args()
    print(json.dumps(build_cost_plan(Path(args.config_json), Path(args.out)), indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
