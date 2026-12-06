#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""RICS NRM1 Elemental Cost Plan & GIFA Benchmark Workbook Builder.

- Elements are priced as quantity x rate or carried as a stated element total (`amount`).
- Every element code is mapped to an NRM1 group element (0 to 8); group subtotals are live SUMIF formulas.
- Add-ons are an ordered `markups` cascade, each with an explicit base (building works plus any earlier markups), so the
  cost plan reproduces the consultant's own sequence (NRM1 order or a house order) instead of a hard-coded one.
  The legacy `preliminaries_pct` / `ohp_pct` / `risk_contingency_pct` trio is still accepted and maps to
  prelims -> OH&P -> risk, each compounding on everything above it.
- `markup_rounding_decimals` reproduces cost plans that round add-ons to whole currency units.
"""

from __future__ import annotations

import argparse
import json
import sys
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path
from typing import Any

import openpyxl

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_excel_engine import FILL_NAVY, FILL_SECTION, FONT_FORMULA, FONT_FORMULA_BOLD, FONT_HEADER, auto_fit_columns, recalculate_and_verify_xlsx, to_decimal  # noqa: E402

NRM1_GROUPS = {
    "0": "Facilitating works", "1": "Substructure", "2": "Superstructure", "3": "Internal finishes",
    "4": "Fittings, furnishings and equipment", "5": "Services", "6": "Prefabricated buildings and building units",
    "7": "Work to existing buildings", "8": "External works",
}
CENT = Decimal("0.01")


def _fail(msg: str) -> None:
    print(f"[FAIL] Zero-Assumption Gate: {msg}", file=sys.stderr)
    sys.exit(3)


def _group_of(code: str, explicit: Any) -> str | None:
    g = str(explicit).strip() if explicit not in (None, "") else str(code).strip().split(".")[0]
    return g if g in NRM1_GROUPS else None


def build_cost_plan(cfg_path: Path, out_xlsx: Path) -> dict[str, Any]:
    cfg = json.loads(cfg_path.read_text(encoding="utf-8-sig"))
    gifa = to_decimal(cfg.get("gifa_m2"))
    elements: list[dict[str, Any]] = cfg.get("elements") or []
    markups_cfg = cfg.get("markups")
    if markups_cfg is None:
        prelim_pct = to_decimal(cfg.get("preliminaries_pct"))
        ohp_pct = to_decimal(cfg.get("ohp_pct"))
        risk_pct = to_decimal(cfg.get("risk_contingency_pct"))
        if any(x is None for x in (prelim_pct, ohp_pct, risk_pct)):
            _fail("gifa_m2 (>0), elements and either `markups` or preliminaries_pct, ohp_pct, risk_contingency_pct are required.")
        markups_cfg = [
            {"code": "9", "name": "Main Contractor Preliminaries", "pct": str(prelim_pct), "base": ["WORKS"]},
            {"code": "10", "name": "Main Contractor Overheads & Profit", "pct": str(ohp_pct), "base": ["WORKS", "9"]},
            {"code": "13", "name": "Design & Construction Risk Reserve", "pct": str(risk_pct), "base": ["WORKS", "9", "10"]},
        ]
    if gifa is None or gifa <= 0 or not elements:
        _fail("gifa_m2 (>0), preliminaries_pct, ohp_pct, risk_contingency_pct (or markups), and elements are required.")
    m_dec = cfg.get("markup_rounding_decimals", 2)
    if int(m_dec) not in (0, 1, 2):
        _fail("markup_rounding_decimals must be 0, 1 or 2.")
    m_quant = Decimal(1).scaleb(-int(m_dec))
    enforce_nrm = bool(cfg.get("require_nrm1_group_codes", False))

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NRM1_Elemental_Cost_Plan"
    headers = ["NRM1 Code", "Element Group / Description", "Element Unit", "Element Qty", "Element Rate", "Total Cost", "Cost / m2 GIFA", "% of Base Works", "NRM1 Group", "Source"]
    ws.append(headers)
    for c in range(1, len(headers) + 1):
        ws.cell(1, c).font = FONT_HEADER
        ws.cell(1, c).fill = FILL_NAVY

    base_sum = Decimal("0.00")
    last_el_r = len(elements) + 1
    group_totals: dict[str, Decimal] = {}
    unmapped: list[str] = []
    for idx, el in enumerate(elements, start=2):
        code = str(el.get("code", f"E-{idx - 1}"))
        grp = _group_of(code, el.get("nrm1_group"))
        if grp is None:
            unmapped.append(code)
        amount = to_decimal(el.get("amount"))
        eq = to_decimal(el.get("quantity"))
        er = to_decimal(el.get("unit_rate"))
        if amount is None and (eq is None or er is None):
            _fail(f"Element {code} needs quantity and unit_rate, or a stated amount.")
        if amount is None:
            line_total = (eq * er).quantize(CENT, rounding=ROUND_HALF_UP)
            total_cell: Any = f"=ROUND(D{idx}*E{idx},2)"
        else:
            line_total = amount.quantize(CENT, rounding=ROUND_HALF_UP)
            total_cell = float(line_total)
        base_sum += line_total
        if grp is not None:
            group_totals[grp] = group_totals.get(grp, Decimal("0")) + line_total
        ws.append([
            code, el.get("name", ""), el.get("unit", "m2" if amount is None else "item"),
            float(eq) if eq is not None else None, float(er) if er is not None else None,
            total_cell, f"=ROUND(F{idx}/{gifa:f},2)", f"=IF($F${last_el_r + 1}=0,0,F{idx}/$F${last_el_r + 1})",
            grp or "UNMAPPED", el.get("source", ""),
        ])
        for cc in (4, 5, 6, 7):
            ws.cell(idx, cc).number_format = "#,##0.00"
        ws.cell(idx, 8).number_format = "0.0%"
        ws.cell(idx, 6).font = FONT_FORMULA
    if enforce_nrm and unmapped:
        _fail(f"elements {unmapped} are not mapped to an NRM1 group element 0-8; set nrm1_group explicitly.")

    sub_r = last_el_r + 1
    ws.append(["", "SUBTOTAL: BUILDING & EXTERNAL WORKS", "m2 GIFA", float(gifa), "", f"=SUM(F2:F{last_el_r})", f"=ROUND(F{sub_r}/{gifa:f},2)", 1.0])
    ws.cell(sub_r, 6).font = FONT_FORMULA_BOLD
    ws.cell(sub_r, 8).number_format = "0.0%"

    # Ordered markup cascade with explicit bases
    row_of: dict[str, int] = {"WORKS": sub_r}
    val_of: dict[str, Decimal] = {"WORKS": base_sum}
    markup_out = []
    rr = sub_r
    rnd_fn = f"ROUND(%s,{int(m_dec)})"
    for mk in markups_cfg:
        mcode = str(mk.get("code") or "")
        p = to_decimal(mk.get("pct"))
        base = [str(b) for b in (mk.get("base") or [])]
        if not mcode or mcode in row_of or p is None or not base:
            _fail(f"markup {mk!r} needs a unique code, a pct and a non-empty base list.")
        missing = [b for b in base if b not in row_of]
        if missing:
            _fail(f"markup {mcode} base {missing} refers to lines not yet defined (bases must be WORKS or earlier markups).")
        rr += 1
        base_val = sum((val_of[b] for b in base), Decimal("0"))
        val = (base_val * p / Decimal("100")).quantize(m_quant, rounding=ROUND_HALF_UP)
        row_of[mcode] = rr
        val_of[mcode] = val
        base_expr = "+".join(f"F{row_of[b]}" for b in base)
        ws.append([mcode, f"{mk.get('name', '')} ({p}%)", "%", float(p), "", "=" + (rnd_fn % f"({base_expr})*{p:f}/100"), f"=ROUND(F{rr}/{gifa:f},2)", "", "", mk.get("source", "")])
        markup_out.append({"code": mcode, "name": mk.get("name", ""), "pct": str(p), "base": base, "amount": str(val)})
    tot_r = rr + 1
    ws.append(["TOTAL", "TOTAL COST LIMIT (EXCL. VAT)", "m2 GIFA", float(gifa), "", f"=SUM(F{sub_r}:F{rr})", f"=ROUND(F{tot_r}/{gifa:f},2)", ""])
    for r_ in range(sub_r, tot_r + 1):
        ws.cell(r_, 6).number_format = "#,##0.00"
        ws.cell(r_, 7).number_format = "#,##0.00"
        ws.cell(r_, 6).font = FONT_FORMULA_BOLD if r_ in (sub_r, tot_r) else FONT_FORMULA
    auto_fit_columns(ws)

    wg = wb.create_sheet("NRM1_Group_Summary")
    wg.append(["NRM1 Group", "Group Element", "Total Cost", "Cost / m2 GIFA", "% of Building Works"])
    for c in range(1, 6):
        wg.cell(1, c).font = FONT_HEADER
        wg.cell(1, c).fill = FILL_NAVY
    for gi, (g, gname) in enumerate(NRM1_GROUPS.items(), start=2):
        wg.append([g, gname, f"=SUMIF(NRM1_Elemental_Cost_Plan!I2:I{last_el_r},\"{g}\",NRM1_Elemental_Cost_Plan!F2:F{last_el_r})",
                   f"=ROUND(C{gi}/{gifa:f},2)", f"=IF(NRM1_Elemental_Cost_Plan!F{sub_r}=0,0,C{gi}/NRM1_Elemental_Cost_Plan!F{sub_r})"])
        wg.cell(gi, 3).number_format = "#,##0.00"
        wg.cell(gi, 4).number_format = "#,##0.00"
        wg.cell(gi, 5).number_format = "0.0%"
    un_r = len(NRM1_GROUPS) + 2
    wg.append(["UNMAPPED", "Elements without an NRM1 group", f"=SUMIF(NRM1_Elemental_Cost_Plan!I2:I{last_el_r},\"UNMAPPED\",NRM1_Elemental_Cost_Plan!F2:F{last_el_r})", "", ""])
    for c in range(1, 6):
        wg.cell(un_r, c).fill = FILL_SECTION
    auto_fit_columns(wg)

    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_xlsx))
    recalc = recalculate_and_verify_xlsx(out_xlsx)

    tot_d = base_sum + sum((Decimal(m["amount"]) for m in markup_out), Decimal("0"))
    legacy = {m["code"]: m["amount"] for m in markup_out}
    return {
        "status": "ok",
        "cost_plan_workbook": str(out_xlsx),
        "gifa_m2": str(gifa),
        "base_works_total": str(base_sum),
        "nrm1_group_totals": {g: str(v) for g, v in sorted(group_totals.items(), key=lambda kv: int(kv[0]))},
        "unmapped_element_codes": unmapped,
        "markups": markup_out,
        "preliminaries": legacy.get("9"),
        "total_cost_limit": str(tot_d),
        "cost_per_m2_gifa": str((tot_d / gifa).quantize(CENT, rounding=ROUND_HALF_UP)),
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
