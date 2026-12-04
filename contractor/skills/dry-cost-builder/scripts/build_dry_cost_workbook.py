#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "openpyxl>=3.1.2",
# ]
# ///
"""First-Principles Rate Build-Up (M+L+P+S) & Master Dry Cost Workbook Builder.

Enforces:
1. Zero-Blank Gate: refuses to finalize if any BOQ line lacks a confirmed rate/card/PS.
2. Live cross-sheet Excel formulas ('Rate_Analysis_Cards' -> 'Dry_Cost_BOQ' -> 'Executive_Cost_Summary').
3. Pareto 80/20 top cost-driver ranking & pricing assumptions register linked to open RFIs.
"""

from __future__ import annotations

import argparse
import json
import sys
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_excel_engine import (  # noqa: E402
    FILL_ALERT,
    FILL_BEST,
    FILL_INPUT,
    FILL_NAVY,
    FILL_SECTION,
    FONT_FORMULA,
    FONT_FORMULA_BOLD,
    FONT_HEADER,
    FONT_INPUT,
    FONT_LINK,
    GRID_BORDER,
    auto_fit_columns,
    recalculate_and_verify_xlsx,
    to_decimal,
)
from qs_graph_db import TenderGraphDB  # noqa: E402


def build_dry_cost(
    input_json: Path, out_xlsx: Path, db_path: Path | None = None
) -> dict[str, Any]:
    cfg = json.loads(input_json.read_text(encoding="utf-8-sig"))
    items: list[dict[str, Any]] = cfg.get("boq_cost_items") or []
    assumptions: list[dict[str, Any]] = cfg.get("pricing_assumptions") or []
    if not items:
        print("[FAIL] No BOQ cost items provided.", file=sys.stderr)
        sys.exit(2)

    # Zero-Blank Gate
    unpriced = [
        i["master_boq_id"]
        for i in items
        if i.get("cost_route") not in ("SUBCONTRACT", "FIRST_PRINCIPLES", "PROVISIONAL_SUM", "BUDGETARY_PLUG")
    ]
    if unpriced:
        print(
            f"[FAIL] Zero-Blank Gate Blocked: {len(unpriced)} BOQ items have no confirmed cost route: {unpriced[:10]}",
            file=sys.stderr,
        )
        sys.exit(3)

    wb = openpyxl.Workbook()
    ws_sum = wb.active
    ws_sum.title = "Executive_Cost_Summary"
    ws_pareto = wb.create_sheet("Pareto_Top_Items")
    ws_boq = wb.create_sheet("Dry_Cost_BOQ")
    ws_cards = wb.create_sheet("Rate_Analysis_Cards")
    ws_assump = wb.create_sheet("Pricing_Assumptions")

    # 1. Populate Rate_Analysis_Cards (M + L + P + S) with live Excel formulas
    card_headers = [
        "Master_BOQ_ID",
        "Item Code",
        "Material Net",
        "Wastage %",
        "Material Gross (M)",
        "Labor / Gang Output (L)",
        "Plant & Equipment (P)",
        "Specific Testing/Sub (S)",
        "Total Dry Unit Rate",
    ]
    ws_cards.append(card_headers)
    for c in range(1, len(card_headers) + 1):
        ws_cards.cell(1, c).font = FONT_HEADER
        ws_cards.cell(1, c).fill = FILL_NAVY

    card_row_map: dict[str, int] = {}
    computed_item_totals: list[dict[str, Any]] = []

    for item in items:
        if item["cost_route"] != "FIRST_PRINCIPLES":
            continue
        r = ws_cards.max_row + 1
        card_row_map[item["master_boq_id"]] = r
        mat_net = float(to_decimal(item.get("material_net", 0)) or Decimal("0"))
        waste_pct = float(to_decimal(item.get("wastage_pct", 0)) or Decimal("0")) / 100.0

        # Labor: either direct labor_unit_rate OR gang_daily_cost / gang_daily_output
        if item.get("gang_daily_cost") and item.get("gang_daily_output"):
            g_cost = Decimal(str(item["gang_daily_cost"]))
            g_out = Decimal(str(item["gang_daily_output"]))
            labor_val = float((g_cost / g_out).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
        else:
            labor_val = float(to_decimal(item.get("labor_unit_rate", 0)) or Decimal("0"))

        plant_val = float(to_decimal(item.get("plant_unit_rate", 0)) or Decimal("0"))
        spec_val = float(to_decimal(item.get("specific_other_rate", 0)) or Decimal("0"))

        ws_cards.append(
            [
                item["master_boq_id"],
                item.get("item_code", ""),
                mat_net,
                waste_pct,
                f"=C{r}*(1+D{r})",
                labor_val,
                plant_val,
                spec_val,
                f"=SUM(E{r}:H{r})",
            ]
        )
        for c in (3, 6, 7, 8):
            ws_cards.cell(r, c).font = FONT_INPUT
            ws_cards.cell(r, c).fill = FILL_INPUT
            ws_cards.cell(r, c).number_format = "#,##0.00"
        ws_cards.cell(r, 4).font = FONT_INPUT
        ws_cards.cell(r, 4).fill = FILL_INPUT
        ws_cards.cell(r, 4).number_format = "0.0%"
        ws_cards.cell(r, 5).font = FONT_FORMULA
        ws_cards.cell(r, 5).number_format = "#,##0.00"
        ws_cards.cell(r, 9).font = FONT_FORMULA_BOLD
        ws_cards.cell(r, 9).fill = FILL_SECTION
        ws_cards.cell(r, 9).number_format = "#,##0.00"

    # 2. Populate Dry_Cost_BOQ linking live to Rate_Analysis_Cards
    boq_headers = [
        "Master_BOQ_ID",
        "Discipline",
        "Item Code",
        "Description",
        "Cost Route",
        "Unit",
        "Quantity",
        "Dry Unit Rate",
        "Total Dry Cost",
        "RFI / Risk Flag",
    ]
    ws_boq.append(boq_headers)
    for c in range(1, len(boq_headers) + 1):
        ws_boq.cell(1, c).font = FONT_HEADER
        ws_boq.cell(1, c).fill = FILL_NAVY

    grand_dec = Decimal("0.00")
    route_totals: dict[str, Decimal] = {
        "FIRST_PRINCIPLES": Decimal("0"),
        "SUBCONTRACT": Decimal("0"),
        "PROVISIONAL_SUM": Decimal("0"),
        "BUDGETARY_PLUG": Decimal("0"),
    }

    for idx, item in enumerate(items, start=2):
        mid = item["master_boq_id"]
        route = item["cost_route"]
        qty_dec = to_decimal(item.get("quantity", 1)) or Decimal("1")

        if route == "FIRST_PRINCIPLES":
            cr = card_row_map[mid]
            rate_cell_val: Any = f"=Rate_Analysis_Cards!I{cr}"
            rate_font = FONT_LINK
            mat_g = (to_decimal(item.get("material_net", 0)) or Decimal("0")) * (
                Decimal("1") + (to_decimal(item.get("wastage_pct", 0)) or Decimal("0")) / Decimal("100")
            )
            if item.get("gang_daily_cost") and item.get("gang_daily_output"):
                lab_d = Decimal(str(item["gang_daily_cost"])) / Decimal(str(item["gang_daily_output"]))
            else:
                lab_d = to_decimal(item.get("labor_unit_rate", 0)) or Decimal("0")
            plt_d = to_decimal(item.get("plant_unit_rate", 0)) or Decimal("0")
            spc_d = to_decimal(item.get("specific_other_rate", 0)) or Decimal("0")
            py_rate = (mat_g + lab_d + plt_d + spc_d).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        else:
            raw_ur = item.get("unit_rate")
            if raw_ur is None:
                raw_ur = item.get("subcontract_unit_rate") if route == "SUBCONTRACT" else item.get("provisional_sum_amount")
            if raw_ur is None or (to_decimal(raw_ur) or Decimal("0")) <= Decimal("0"):
                print(
                    f"[FAIL] Zero-Blank Gate Blocked: item {mid} ({route}) missing positive unit_rate / subcontract_unit_rate.",
                    file=sys.stderr,
                )
                sys.exit(3)
            py_rate = (to_decimal(raw_ur) or Decimal("0")).quantize(
                Decimal("0.01"), rounding=ROUND_HALF_UP
            )
            rate_cell_val = float(py_rate)
            rate_font = FONT_INPUT

        py_tot = (qty_dec * py_rate).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        grand_dec += py_tot
        route_totals[route] += py_tot
        computed_item_totals.append(
            {
                "master_boq_id": mid,
                "item_code": item.get("item_code", ""),
                "description": item["description"],
                "cost_route": route,
                "unit_rate": str(py_rate),
                "total_dry_cost": str(py_tot),
            }
        )

        ws_boq.append(
            [
                mid,
                item.get("discipline", "General"),
                item.get("item_code", ""),
                item["description"],
                route,
                item.get("unit", "LS"),
                float(qty_dec),
                rate_cell_val,
                f"=G{idx}*H{idx}",
                item.get("rfi_flag", ""),
            ]
        )
        ws_boq.cell(idx, 7).number_format = "#,##0.00"
        ws_boq.cell(idx, 8).font = rate_font
        ws_boq.cell(idx, 8).number_format = "#,##0.00"
        ws_boq.cell(idx, 9).font = FONT_FORMULA
        ws_boq.cell(idx, 9).number_format = "#,##0.00"
        if route == "BUDGETARY_PLUG" or item.get("rfi_flag"):
            ws_boq.cell(idx, 5).fill = FILL_ALERT
            ws_boq.cell(idx, 10).fill = FILL_ALERT
        for c in range(1, len(boq_headers) + 1):
            ws_boq.cell(idx, c).border = GRID_BORDER

    last_boq = 1 + len(items)
    tot_boq_r = last_boq + 1
    ws_boq.cell(tot_boq_r, 8, "TOTAL PROJECT DRY COST (Excl. Prelims & Margin)").font = FONT_FORMULA_BOLD
    ws_boq.cell(tot_boq_r, 8).fill = FILL_SECTION
    ws_boq.cell(tot_boq_r, 9, f"=SUM(I2:I{last_boq})").font = FONT_FORMULA_BOLD
    ws_boq.cell(tot_boq_r, 9).fill = FILL_SECTION
    ws_boq.cell(tot_boq_r, 9).number_format = "#,##0.00"

    # 3. Populate Executive_Cost_Summary using SUMIF formulas over Dry_Cost_BOQ
    ws_sum.append(["Cost Component / Route", "Total Dry Cost", "% Share of Dry Cost"])
    for c in range(1, 4):
        ws_sum.cell(1, c).font = FONT_HEADER
        ws_sum.cell(1, c).fill = FILL_NAVY
    routes_order = ["FIRST_PRINCIPLES", "SUBCONTRACT", "PROVISIONAL_SUM", "BUDGETARY_PLUG"]
    for i_r, r_key in enumerate(routes_order, start=2):
        ws_sum.append(
            [
                r_key,
                f'=SUMIF(Dry_Cost_BOQ!E2:E{last_boq}, "{r_key}", Dry_Cost_BOQ!I2:I{last_boq})',
                f"=IF($B$6>0, B{i_r}/$B$6, 0)",
            ]
        )
        ws_sum.cell(i_r, 2).font = FONT_LINK
        ws_sum.cell(i_r, 2).number_format = "#,##0.00"
        ws_sum.cell(i_r, 3).number_format = "0.0%"
    ws_sum.append(["GRAND TOTAL DRY COST", "=SUM(B2:B5)", "=SUM(C2:C5)"])
    ws_sum.cell(6, 1).font = FONT_FORMULA_BOLD
    ws_sum.cell(6, 2).font = FONT_FORMULA_BOLD
    ws_sum.cell(6, 2).fill = FILL_BEST
    ws_sum.cell(6, 2).number_format = "#,##0.00"
    ws_sum.cell(6, 3).number_format = "0.0%"

    # 4. Populate Pareto_Top_Items (Top items cumulative >= 80% of Dry Cost)
    ws_pareto.append(["Rank", "Master_BOQ_ID", "Description", "Cost Route", "Total Dry Cost", "Cumulative %"])
    for c in range(1, 7):
        ws_pareto.cell(1, c).font = FONT_HEADER
        ws_pareto.cell(1, c).fill = FILL_NAVY
    sorted_items = sorted(computed_item_totals, key=lambda x: Decimal(x["total_dry_cost"]), reverse=True)
    cum = Decimal("0")
    pareto_count = 0
    for rk, it in enumerate(sorted_items, start=1):
        val_d = Decimal(it["total_dry_cost"])
        cum += val_d
        share = float(cum / grand_dec) if grand_dec > 0 else 0.0
        ws_pareto.append([rk, it["master_boq_id"], it["description"], it["cost_route"], float(val_d), share])
        ws_pareto.cell(rk + 1, 5).number_format = "#,##0.00"
        ws_pareto.cell(rk + 1, 6).number_format = "0.0%"
        pareto_count += 1
        if share >= 0.80:
            break

    # 5. Populate Pricing_Assumptions
    ws_assump.append(["Ref ID", "Linked BOQ / RFI", "Confirmed Commercial / Technical Pricing Qualification"])
    for c in range(1, 4):
        ws_assump.cell(1, c).font = FONT_HEADER
        ws_assump.cell(1, c).fill = FILL_NAVY
    for a_i, assump in enumerate(assumptions, start=1):
        ws_assump.append([f"QUAL-{a_i:02d}", assump.get("linked_ref", "General"), assump.get("statement", "")])

    for sheet in (ws_sum, ws_pareto, ws_boq, ws_cards, ws_assump):
        auto_fit_columns(sheet)
    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_xlsx))

    recalc = recalculate_and_verify_xlsx(out_xlsx)

    if db_path and db_path.exists():
        db = TenderGraphDB(db_path)
        with db.conn:
            for it in computed_item_totals:
                db.conn.execute(
                    "UPDATE nodes SET unit_rate = ?, total_amount = ?, confidence_mode = ?, tracking_stage = 'PRICED_DRY_COST' WHERE node_id = ?",
                    (
                        it["unit_rate"],
                        it["total_dry_cost"],
                        "PLUG_ESTIMATE" if it["cost_route"] == "BUDGETARY_PLUG" else "ENGINEER_CONFIRMED",
                        it["master_boq_id"],
                    ),
                )
        db.close()

    return {
        "status": "ok",
        "dry_cost_workbook": str(out_xlsx),
        "grand_total_dry_cost": str(grand_dec),
        "route_breakdown": {k: str(v) for k, v in route_totals.items()},
        "pareto_80pct_drivers_count": pareto_count,
        "formula_verification": recalc,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Build First-Principles Master Dry Cost Workbook.")
    parser.add_argument("--input-json", required=True, help="JSON confirmed dry cost build-up data")
    parser.add_argument("--out", required=True, help="Output Master_Dry_Cost_Workbook.xlsx")
    parser.add_argument("--db", help="Optional path to tender_graph.db")
    args = parser.parse_args()

    res = build_dry_cost(Path(args.input_json), Path(args.out), Path(args.db) if args.db else None)
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
