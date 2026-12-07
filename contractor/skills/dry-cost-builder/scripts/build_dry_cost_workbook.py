#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "openpyxl>=3.1.2",
# ]
# ///
"""First-principles rate build-up (M+L+P+S) and Master Dry Cost Workbook builder.

Every input that changes a dry rate is a Fact (a document citation or an Engineer confirmation, `qs_eitl.py`):
material net rate, wastage %, labour (direct rate, or gang daily cost and gang daily output), plant, specific
items, subcontract rates, provisional sum amounts and plug rates, and each line's quantity and unit. A component
may be given as a Fact itself, or as a bare value inside a line that carries a valid `rate_card_source` (the
rate card or quotation it was read from). A blank component is asked about, never carried as 0. Rates are exact
(no rounding is applied to a cost build-up). The Pareto cut-off is applied only when it is a stated Fact;
otherwise the full ranking is reported.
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

from qs_eitl import FactBook, NeedsEngineer, Question, _source_problem, emit_needs_engineer  # noqa: E402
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
    write_provenance_sheet,
)
from qs_graph_db import TenderGraphDB  # noqa: E402

ROUTES = ("SUBCONTRACT", "FIRST_PRINCIPLES", "PROVISIONAL_SUM", "BUDGETARY_PLUG")


def _component(item: dict[str, Any], key: str, fb: FactBook, why: str, en: str, ar: str) -> Decimal | None:
    """A rate component as a Fact, or a bare value covered by the line's own `rate_card_source`."""
    mid = str(item.get("master_boq_id"))
    field = f"boq_cost_items[{mid}].{key}"
    q = Question(field, why, en, ar, [], "MATERIAL")
    raw = item.get(key)
    if isinstance(raw, dict) and "value" in raw:
        val = FactBook({key: raw}).get(key, q, kind="decimal", minimum=Decimal("0"))
        if val is None:
            fb._miss(q, "is not a sourced non-negative number", None)  # noqa: SLF001
            return None
        fb.used.append({"field": field, "value": str(val), "source": raw["source"]})
        return val
    card = item.get("rate_card_source")
    if raw is None:
        fb._miss(q, "is blank (an explicit 0 must be confirmed too)", None)  # noqa: SLF001
        return None
    if _source_problem(card) is not None:
        fb._miss(q, "was given as a bare value and the line has no valid rate_card_source", None)  # noqa: SLF001
        return None
    d = to_decimal(raw)
    if d is None or d < 0:
        fb._miss(q, f"is not a non-negative number ({raw!r})", None)  # noqa: SLF001
        return None
    fb.used.append({"field": field, "value": str(d), "source": card})
    return d


def _price_items(items: list[dict[str, Any]], fb: FactBook) -> list[dict[str, Any]]:
    priced: list[dict[str, Any]] = []
    for item in items:
        mid = str(item.get("master_boq_id") or "")
        route = item.get("cost_route")
        if route not in ROUTES:
            fb._miss(Question(f"boq_cost_items[{mid}].cost_route", "Decides how the line is priced.",  # noqa: SLF001
                              f"How is line {mid} priced?", f"كيف يُسعّر البند {mid}؟",
                              [{"value": r} for r in ROUTES], "MATERIAL"), f"must be one of {list(ROUTES)} ({route!r})", None)
            continue
        qty = to_decimal(item.get("quantity"))
        # A provisional sum the bill states only as an amount is carried as that amount (quantity not needed).
        ps_amount_only = route == "PROVISIONAL_SUM" and item.get("amount") is not None and item.get("unit_rate") is None
        if qty is None and not ps_amount_only:
            fb._miss(Question(f"boq_cost_items[{mid}].quantity", "A line's cost is quantity x rate.",  # noqa: SLF001
                              f"What is the BOQ quantity of line {mid}?", f"ما كمية البند {mid} في المقايسة؟", [],
                              "MATERIAL"), "is blank", None)
        if not str(item.get("unit") or "").strip() and not ps_amount_only:
            fb._miss(Question(f"boq_cost_items[{mid}].unit", "The rate is per this unit.",  # noqa: SLF001
                              f"What is the BOQ unit of line {mid}?", f"ما وحدة البند {mid} في المقايسة؟", [],
                              "MATERIAL"), "is blank", None)
        comp: dict[str, Decimal | None] = {}
        amount = None
        if ps_amount_only:
            amount = _component(item, "amount", fb, "Provisional sum amount stated in the bill.",
                                f"What amount does the bill state for provisional sum {mid}?",
                                f"ما المبلغ المذكور في المقايسة للمبلغ الاحتياطي {mid}؟")
            priced.append({"item": item, "mid": mid, "route": route, "qty": qty, "rate": None, "comp": comp,
                           "amount": amount})
            continue
        if route == "FIRST_PRINCIPLES":
            comp["material_net"] = _component(item, "material_net", fb, "Material cost per BOQ unit before waste.",
                                              f"What net material rate applies to {mid} (cite the supplier quote)?",
                                              f"ما سعر المواد الصافي للبند {mid} (اذكر عرض المورد)؟")
            comp["wastage_pct"] = _component(item, "wastage_pct", fb, "Waste added to material.",
                                             f"What wastage % applies to {mid}?", f"ما نسبة الهالك للبند {mid}؟")
            if item.get("gang_daily_cost") is not None or item.get("gang_daily_output") is not None:
                g_cost = _component(item, "gang_daily_cost", fb, "Gang cost per day.",
                                    f"What is the daily cost of the gang for {mid}?", f"ما التكلفة اليومية للفرقة للبند {mid}؟")
                g_out = _component(item, "gang_daily_output", fb, "Gang output per day in BOQ units.",
                                   f"What output per day (BOQ units) does the gang achieve on {mid}?",
                                   f"ما الإنتاجية اليومية للفرقة (بوحدة المقايسة) للبند {mid}؟")
                if g_out is not None and g_out == 0:
                    fb._miss(Question(f"boq_cost_items[{mid}].gang_daily_output", "Output per day divides the gang cost.",  # noqa: SLF001
                                      f"Gang output for {mid} is 0; what is the real daily output?",
                                      f"إنتاجية الفرقة للبند {mid} صفر؛ ما الإنتاجية الفعلية؟", [], "MATERIAL"),
                             "must be > 0", None)
                    g_out = None
                comp["labour"] = None if g_cost is None or g_out is None else g_cost / g_out
            else:
                comp["labour"] = _component(item, "labor_unit_rate", fb, "Labour cost per BOQ unit.",
                                            f"What labour rate per unit (or gang cost and output) applies to {mid}?",
                                            f"ما تكلفة العمالة للوحدة (أو تكلفة وإنتاجية الفرقة) للبند {mid}؟")
            comp["plant"] = _component(item, "plant_unit_rate", fb, "Plant cost per BOQ unit.",
                                       f"What plant rate per unit applies to {mid}? (0 must be confirmed)",
                                       f"ما تكلفة المعدات للوحدة للبند {mid}؟ (الصفر يحتاج تأكيداً)")
            comp["specific"] = _component(item, "specific_other_rate", fb, "Testing / specific items per BOQ unit.",
                                          f"What specific / testing rate per unit applies to {mid}? (0 must be confirmed)",
                                          f"ما تكلفة الاختبارات / البنود الخاصة للوحدة للبند {mid}؟ (الصفر يحتاج تأكيداً)")
            rate = None
            if all(v is not None for v in comp.values()):
                rate = comp["material_net"] * (1 + comp["wastage_pct"] / 100) + comp["labour"] + comp["plant"] + comp["specific"]
        else:
            key = {"SUBCONTRACT": "unit_rate", "PROVISIONAL_SUM": "unit_rate", "BUDGETARY_PLUG": "unit_rate"}[route]
            rate = _component(item, key, fb, f"{route} rate per BOQ unit.",
                              f"What {route.lower().replace('_', ' ')} rate applies to {mid} (cite the leveled bid / tender)?",
                              f"ما السعر ({route}) للبند {mid} (اذكر المصدر)؟")
        priced.append({"item": item, "mid": mid, "route": route, "qty": qty, "rate": rate, "comp": comp, "amount": None})
    return priced


def build_dry_cost(
    input_json: Path, out_xlsx: Path, db_path: Path | None = None
) -> dict[str, Any]:
    cfg = json.loads(input_json.read_text(encoding="utf-8-sig"))
    items: list[dict[str, Any]] = cfg.get("boq_cost_items") or []
    assumptions: list[dict[str, Any]] = cfg.get("pricing_assumptions") or []
    if not items:
        raise ValueError("[DATA] No BOQ cost items provided.")
    fb = FactBook(cfg)
    pareto_cut = None
    if cfg.get("pareto_cutoff_pct") is not None:
        pareto_cut = fb.get("pareto_cutoff_pct", Question(
            "pareto_cutoff_pct", "Where the cost-driver list is cut.", "At what cumulative % is the Pareto list cut?",
            "عند أي نسبة تراكمية تُقطع قائمة باريتو؟", [], "PRESENTATION"), kind="percent")
    priced = _price_items(items, fb)
    fb.require_complete()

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

    for pr in priced:
        if pr["route"] != "FIRST_PRINCIPLES":
            continue
        item, comp = pr["item"], pr["comp"]
        r = ws_cards.max_row + 1
        card_row_map[pr["mid"]] = r
        ws_cards.append(
            [
                pr["mid"],
                item.get("item_code", ""),
                float(comp["material_net"]),
                float(comp["wastage_pct"] / 100),
                f"=C{r}*(1+D{r})",
                float(comp["labour"]),
                float(comp["plant"]),
                float(comp["specific"]),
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

    for idx, pr in enumerate(priced, start=2):
        item, mid, route, qty_dec, py_rate = pr["item"], pr["mid"], pr["route"], pr["qty"], pr["rate"]
        if pr.get("amount") is not None:
            rate_cell_val = None
            rate_font = FONT_INPUT
        elif route == "FIRST_PRINCIPLES":
            rate_cell_val: Any = f"=Rate_Analysis_Cards!I{card_row_map[mid]}"
            rate_font = FONT_LINK
        else:
            rate_cell_val = float(py_rate)
            rate_font = FONT_INPUT
        py_tot = pr["amount"] if pr.get("amount") is not None else qty_dec * py_rate
        grand_dec += py_tot
        route_totals[route] += py_tot
        computed_item_totals.append(
            {
                "master_boq_id": mid,
                "item_code": item.get("item_code", ""),
                "description": item.get("description", ""),
                "cost_route": route,
                "unit_rate": None if py_rate is None else str(py_rate),
                "total_dry_cost": str(py_tot),
            }
        )

        ws_boq.append(
            [
                mid,
                item.get("discipline", ""),
                item.get("item_code", ""),
                item.get("description", ""),
                route,
                item.get("unit") or "",
                None if qty_dec is None else float(qty_dec),
                rate_cell_val,
                float(py_tot) if pr.get("amount") is not None else f"=G{idx}*H{idx}",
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

    # 4. Pareto ranking: the full list, cut only at a stated cut-off Fact.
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
        share = cum / grand_dec if grand_dec > 0 else Decimal("0")
        ws_pareto.append([rk, it["master_boq_id"], it["description"], it["cost_route"], float(val_d), float(share)])
        ws_pareto.cell(rk + 1, 5).number_format = "#,##0.00"
        ws_pareto.cell(rk + 1, 6).number_format = "0.0%"
        pareto_count += 1
        if pareto_cut is not None and share * 100 >= pareto_cut:
            break

    # 5. Populate Pricing_Assumptions
    ws_assump.append(["Ref ID", "Linked BOQ / RFI", "Confirmed Commercial / Technical Pricing Qualification"])
    for c in range(1, 4):
        ws_assump.cell(1, c).font = FONT_HEADER
        ws_assump.cell(1, c).fill = FILL_NAVY
    for a_i, assump in enumerate(assumptions, start=1):
        ws_assump.append([f"QUAL-{a_i:02d}", assump.get("linked_ref", ""), assump.get("statement", "")])

    for sheet in (ws_sum, ws_pareto, ws_boq, ws_cards, ws_assump):
        auto_fit_columns(sheet)
        sheet.freeze_panes = "A2"
    write_provenance_sheet(wb, fb.ledger())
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
        "pareto_cutoff_pct": None if pareto_cut is None else str(pareto_cut),
        "pareto_drivers_count": pareto_count,
        "formula_verification": recalc,
        "fact_ledger": fb.ledger(),
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Build First-Principles Master Dry Cost Workbook.")
    parser.add_argument("--input-json", required=True, help="JSON confirmed dry cost build-up data")
    parser.add_argument("--out", required=True, help="Output Master_Dry_Cost_Workbook.xlsx")
    parser.add_argument("--db", help="Optional path to tender_graph.db")
    parser.add_argument("--language", choices=["en", "ar"], help="Engineer's language for the NEEDS_ENGINEER envelope")
    args = parser.parse_args()
    try:
        res = build_dry_cost(Path(args.input_json), Path(args.out), Path(args.db) if args.db else None)
    except NeedsEngineer as err:
        emit_needs_engineer(err, language=args.language)
    except ValueError as err:
        print(f"[FAIL] {err}", file=sys.stderr)
        sys.exit(2)
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
