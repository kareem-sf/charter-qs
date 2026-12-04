#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "openpyxl>=3.1.2",
# ]
# ///
"""Apples-to-Apples Commercial & Technical Bid Leveler -> Live Formula Excel Comparison Matrix.

Normalizes VAT & currency, catches bidder arithmetic errors, applies Engineer-confirmed
Plug-Rate rules (MAX_PEER | AVG_PEER | CUSTOM) and commercial qualification loadings,
and writes live dynamic Excel formulas verified via headless LibreOffice.
"""

from __future__ import annotations

import argparse
import json
import statistics
import sys
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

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
    GRID_BORDER,
    auto_fit_columns,
    recalculate_and_verify_xlsx,
    to_decimal,
)
from qs_graph_db import GraphEdge, GraphNode, TenderGraphDB  # noqa: E402


def level_bids(
    input_json: Path, out_xlsx: Path, db_path: Path | None = None
) -> dict[str, Any]:
    cfg = json.loads(input_json.read_text(encoding="utf-8-sig"))
    pkg_code = cfg["package_code"]
    plug_strategy = cfg.get("plug_rate_strategy")  # MAX_PEER | AVG_PEER | CUSTOM
    if plug_strategy not in ("MAX_PEER", "AVG_PEER", "CUSTOM"):
        print(
            "[FAIL] Zero-Assumption Gate: 'plug_rate_strategy' must be confirmed by Engineer (MAX_PEER | AVG_PEER | CUSTOM).",
            file=sys.stderr,
        )
        sys.exit(3)

    boq_lines: list[dict[str, Any]] = cfg["boq_items"]
    bidders: list[dict[str, Any]] = cfg["bidders"]
    if len(bidders) < 1 or not boq_lines:
        print("[FAIL] Bid leveling requires at least 1 BOQ line and 1 bidder quote.", file=sys.stderr)
        sys.exit(2)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Commercial_Leveling"

    headers = ["Master_BOQ_ID", "Item Code", "Description", "Unit", "Quantity"]
    for b in bidders:
        headers.append(f"{b['name']} Net Rate")
        headers.append(f"{b['name']} Net Amount")
    ws.append(headers)
    for c in range(1, len(headers) + 1):
        cell = ws.cell(1, c)
        cell.font = FONT_HEADER
        cell.fill = FILL_NAVY
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    arithmetic_discrepancies: list[dict[str, Any]] = []
    plugged_cells_log: list[dict[str, Any]] = []

    # Validate all custom_plug_rates entries upfront: never silently turn invalid or negative values into 0
    raw_custom_plugs = cfg.get("custom_plug_rates")
    custom_plugs: dict[str, Decimal] = {}
    if raw_custom_plugs is not None:
        if not isinstance(raw_custom_plugs, dict):
            print(
                "[FAIL] Invalid 'custom_plug_rates': must be a JSON object mapping master_boq_id to non-negative numeric rate.",
                file=sys.stderr,
            )
            sys.exit(3)
        for k, raw_v in raw_custom_plugs.items():
            dv = to_decimal(raw_v)
            if dv is None or dv < Decimal("0"):
                print(
                    f"[FAIL] Invalid custom_plug_rates entry for '{k}': {raw_v!r} (must be a non-negative number).",
                    file=sys.stderr,
                )
                sys.exit(3)
            custom_plugs[str(k)] = dv.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    base_currency = str(cfg.get("base_currency") or "").strip().upper()

    # Pre-normalize bidder net rates (excl VAT, in base currency, unit conversion factor applied)
    quantity_tampering_alerts: list[dict[str, Any]] = []
    normalized_rates: dict[str, dict[str, Decimal | None]] = {b["name"]: {} for b in bidders}
    for b in bidders:
        bidder_currency = str(b.get("currency") or "").strip().upper()
        if "fx_to_base" in b:
            fx = to_decimal(b["fx_to_base"])
            if fx is None or fx <= Decimal("0"):
                print(f"[FAIL] Invalid or zero/negative FX rate for bidder {b['name']}: {b.get('fx_to_base')!r}", file=sys.stderr)
                sys.exit(3)
        elif bidder_currency:
            if base_currency and bidder_currency == base_currency:
                fx = Decimal("1")
            else:
                print(
                    f"[FAIL] Zero-Assumption Gate: bidder '{b['name']}' specifies currency '{bidder_currency}' "
                    f"without confirmed positive fx_to_base.",
                    file=sys.stderr,
                )
                sys.exit(3)
        else:
            fx = Decimal("1")

        vat_inc = bool(b.get("prices_include_vat", False))
        if vat_inc:
            raw_vat = b.get("vat_rate_pct")
            vat_pct = to_decimal(raw_vat)
            if vat_pct is None or vat_pct < Decimal("0") or vat_pct > Decimal("100"):
                print(
                    f"[FAIL] Zero-Assumption Gate: bidder '{b['name']}' has prices_include_vat=True "
                    f"but missing or invalid vat_rate_pct ({raw_vat!r}); must be in [0, 100].",
                    file=sys.stderr,
                )
                sys.exit(3)
            vat_div = Decimal("1") + vat_pct / Decimal("100")
        else:
            vat_div = Decimal("1")

        quote_map = {q["master_boq_id"]: q for q in (b.get("quoted_items") or [])}
        for line in boq_lines:
            mid = line["master_boq_id"]
            qentry = quote_map.get(mid)
            if not qentry or qentry.get("raw_rate") is None:
                normalized_rates[b["name"]][mid] = None
                continue
            raw_r = to_decimal(qentry["raw_rate"])
            raw_uf = qentry.get("unit_conversion_divisor", 1)
            unit_factor = to_decimal(raw_uf)
            if unit_factor is None or unit_factor <= Decimal("0"):
                print(
                    f"[FAIL] Invalid unit_conversion_divisor for bidder '{b['name']}' item {mid}: {raw_uf!r}",
                    file=sys.stderr,
                )
                sys.exit(3)
            if raw_r is None:
                normalized_rates[b["name"]][mid] = None
                continue
            # Detect subcontractor quantity tampering against Master BOQ quantity!
            master_q = to_decimal(line["quantity"])
            if qentry.get("quoted_qty") is not None and master_q is not None:
                sub_q = to_decimal(qentry["quoted_qty"])
                if sub_q is None or abs(sub_q - master_q) > Decimal("0.0001"):
                    quantity_tampering_alerts.append(
                        {
                            "bidder": b["name"],
                            "master_boq_id": mid,
                            "master_qty": str(master_q),
                            "tampered_quoted_qty": str(qentry["quoted_qty"]),
                        }
                    )
            # Check bidder's own printed math if provided
            q_qty = to_decimal(qentry.get("quoted_qty", line["quantity"]))
            q_amt = to_decimal(qentry.get("printed_amount"))
            if q_qty is not None and q_amt is not None:
                exp = (q_qty * raw_r).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
                if abs(exp - q_amt) > Decimal("0.05"):
                    arithmetic_discrepancies.append(
                        {
                            "bidder": b["name"],
                            "master_boq_id": mid,
                            "expected_amount": str(exp),
                            "printed_amount": str(q_amt),
                        }
                    )
            net_rate = ((raw_r / unit_factor) / vat_div * fx).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            normalized_rates[b["name"]][mid] = net_rate

    # Populate line rows + Plug missing items
    resolved_rates: dict[str, dict[str, Decimal]] = {b["name"]: {} for b in bidders}
    for r_idx, line in enumerate(boq_lines, start=2):
        mid = line["master_boq_id"]
        qty_raw = to_decimal(line["quantity"])
        qty_dec = qty_raw if qty_raw is not None else Decimal("0")
        peer_vals = [
            normalized_rates[b["name"]][mid]
            for b in bidders
            if normalized_rates[b["name"]][mid] is not None
        ]
        # Peer statistics stay in exact Decimal so plugged rates never inherit binary-float drift.
        peer_decs: list[Decimal] = [Decimal(v) for v in peer_vals if v is not None]

        row_cells: list[Any] = [mid, line.get("item_code", ""), line["description"], line["unit"], float(qty_dec)]
        ws.append(row_cells)
        ws.cell(r_idx, 5).number_format = "#,##0.00"

        col_cursor = 6
        min_peer = min(peer_decs) if peer_decs else None
        med_peer = statistics.median(peer_decs) if peer_decs else None

        for b in bidders:
            bname = b["name"]
            val = normalized_rates[bname][mid]
            is_plugged = False
            if val is None:
                is_plugged = True
                if plug_strategy == "MAX_PEER" and peer_decs:
                    val = max(peer_decs).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
                elif plug_strategy == "AVG_PEER" and peer_decs:
                    val = (sum(peer_decs) / Decimal(len(peer_decs))).quantize(
                        Decimal("0.01"), rounding=ROUND_HALF_UP
                    )
                elif str(mid) in custom_plugs:
                    val = custom_plugs[str(mid)]
                else:
                    print(
                        f"[FAIL] Item {mid} unquoted by {bname} and no peer/custom plug rate available!",
                        file=sys.stderr,
                    )
                    sys.exit(3)
                plugged_cells_log.append(
                    {"bidder": bname, "master_boq_id": mid, "plugged_rate": str(val), "basis": plug_strategy}
                )

            resolved_rates[bname][mid] = val
            rate_col_let = get_column_letter(col_cursor)
            amt_col_let = get_column_letter(col_cursor + 1)
            rcell = ws.cell(r_idx, col_cursor, float(val))
            acell = ws.cell(r_idx, col_cursor + 1, f"=E{r_idx}*{rate_col_let}{r_idx}")
            rcell.number_format = "#,##0.00"
            acell.number_format = "#,##0.00"
            rcell.font = FONT_INPUT
            acell.font = FONT_FORMULA

            if is_plugged or (med_peer is not None and med_peer > 0 and abs(val - med_peer) / med_peer > Decimal("0.25")):
                rcell.fill = FILL_ALERT
            elif min_peer is not None and abs(val - min_peer) < Decimal("0.005"):
                rcell.fill = FILL_BEST
            else:
                rcell.fill = FILL_INPUT

            col_cursor += 2

        for c in range(1, ws.max_column + 1):
            ws.cell(r_idx, c).border = GRID_BORDER

    last_item_row = 1 + len(boq_lines)
    raw_sub_row = last_item_row + 1
    load_scaff_row = last_item_row + 2
    load_fin_row = last_item_row + 3
    leveled_tot_row = last_item_row + 4

    ws.cell(raw_sub_row, 3, "Base Net Subtotal (Incl. Plugged Missing Lines)").font = FONT_FORMULA_BOLD
    ws.cell(load_scaff_row, 3, "Commercial Loading: Exclusions (Scaffolding / Logistics / Testing)").font = FONT_FORMULA
    ws.cell(load_fin_row, 3, "Commercial Loading: Payment Terms / Advance Financing Cost").font = FONT_FORMULA
    ws.cell(leveled_tot_row, 3, "TRUE LEVELED APPLES-TO-APPLES TOTAL (Excl. VAT)").font = FONT_FORMULA_BOLD
    ws.cell(leveled_tot_row, 3).fill = FILL_SECTION

    leveled_ranking: list[dict[str, Any]] = []
    col_cursor = 6
    for b in bidders:
        amt_let = get_column_letter(col_cursor + 1)
        exclusions_raw = to_decimal(b.get("confirmed_exclusions_loading", 0))
        exclusions_dec = exclusions_raw if exclusions_raw is not None else Decimal("0")
        financing_raw = to_decimal(b.get("confirmed_financing_loading", 0))
        financing_dec = financing_raw if financing_raw is not None else Decimal("0")
        exclusions_loading = float(exclusions_dec)
        financing_loading = float(financing_dec)

        ws.cell(raw_sub_row, col_cursor + 1, f"=SUM({amt_let}2:{amt_let}{last_item_row})").font = FONT_FORMULA_BOLD
        ws.cell(raw_sub_row, col_cursor + 1).number_format = "#,##0.00"

        c_ex = ws.cell(load_scaff_row, col_cursor + 1, exclusions_loading)
        c_ex.font = FONT_INPUT
        c_ex.fill = FILL_INPUT
        c_ex.number_format = "#,##0.00"

        c_fn = ws.cell(load_fin_row, col_cursor + 1, financing_loading)
        c_fn.font = FONT_INPUT
        c_fn.fill = FILL_INPUT
        c_fn.number_format = "#,##0.00"

        c_tot = ws.cell(
            leveled_tot_row,
            col_cursor + 1,
            f"=SUM({amt_let}{raw_sub_row}:{amt_let}{load_fin_row})",
        )
        c_tot.font = FONT_FORMULA_BOLD
        c_tot.fill = FILL_SECTION
        c_tot.number_format = "#,##0.00"

        # Compute deterministic Python total in parallel for JSON summary (using resolved_rates to avoid Decimal('0') falsy traps)
        py_sub = sum(
            (
                (to_decimal(line["quantity"]) if to_decimal(line["quantity"]) is not None else Decimal("0"))
                * resolved_rates[b["name"]][line["master_boq_id"]]
            )
            for line in boq_lines
        )
        py_leveled = (py_sub + exclusions_dec + financing_dec).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

        leveled_ranking.append(
            {
                "bidder": b["name"],
                "avl_status": b.get("avl_status", "UNVERIFIED"),
                "base_with_plugs": str(py_sub.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)),
                "commercial_loadings": str((exclusions_dec + financing_dec).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)),
                "leveled_total_excl_vat": str(py_leveled),
            }
        )
        col_cursor += 2

    leveled_ranking.sort(key=lambda x: Decimal(x["leveled_total_excl_vat"]))

    # Sheet 2: Technical & AVL Compliance Matrix
    ws_tech = wb.create_sheet("Technical_&_AVL_Compliance")
    ws_tech.append(["Bidder Name", "Proposed Brand / Origin", "AVL Compliance", "Payment Terms", "Validity", "Key Exclusions"])
    for c in range(1, 7):
        ws_tech.cell(1, c).font = FONT_HEADER
        ws_tech.cell(1, c).fill = FILL_NAVY
    for b in bidders:
        ws_tech.append(
            [
                b["name"],
                b.get("proposed_brand", ""),
                b.get("avl_status", "CHECK_REQUIRED"),
                b.get("payment_terms", ""),
                b.get("validity", ""),
                "; ".join(b.get("exclusions") or []),
            ]
        )

    auto_fit_columns(ws)
    auto_fit_columns(ws_tech)
    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_xlsx))

    recalc = recalculate_and_verify_xlsx(out_xlsx)

    # Persist selected winner rates into graph if Engineer designated selected_winner
    selected_winner = cfg.get("selected_winner")
    if selected_winner and db_path and db_path.exists():
        db = TenderGraphDB(db_path)
        win_obj = next((b for b in bidders if b["name"] == selected_winner), None)
        if win_obj:
            vid = f"VENDOR:{selected_winner.replace(' ', '_')}"
            db.upsert_nodes(
                [
                    GraphNode(
                        node_id=vid,
                        node_type="VENDOR",
                        title=f"Selected Bidder: {selected_winner} ({pkg_code})",
                        body=f"AVL: {win_obj.get('avl_status', 'OK')} | Payment: {win_obj.get('payment_terms', '')}",
                        package_code=pkg_code,
                        confidence_mode="ENGINEER_CONFIRMED",
                        source_file=out_xlsx.name,
                        source_locator="Commercial_Leveling",
                    )
                ]
            )
            edges: list[GraphEdge] = []
            for line in boq_lines:
                mid = line["master_boq_id"]
                rval = normalized_rates[selected_winner][mid]
                if rval is not None:
                    edges.append(
                        GraphEdge(
                            source_id=mid,
                            target_id=vid,
                            edge_type="QUOTED_BY",
                            reason=f"Selected leveled unit rate {rval}",
                            confidence_mode="ENGINEER_CONFIRMED",
                        )
                    )
                    with db.conn:
                        db.conn.execute(
                            "UPDATE nodes SET unit_rate = ?, tracking_stage = CASE WHEN tracking_stage != 'PRICED_DRY_COST' THEN 'QUOTED' ELSE tracking_stage END WHERE node_id = ?",
                            (str(rval), mid),
                        )
            db.upsert_edges(edges)
        db.close()

    return {
        "status": "ok",
        "package_code": pkg_code,
        "comparison_workbook": str(out_xlsx),
        "leveled_ranking": leveled_ranking,
        "bidder_arithmetic_errors_caught": arithmetic_discrepancies,
        "quantity_tampering_caught": quantity_tampering_alerts,
        "plugged_items_log": plugged_cells_log,
        "formula_verification": recalc,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Build Apples-to-Apples Bid Comparison Excel Matrix.")
    parser.add_argument("--input-json", required=True, help="JSON leveling configuration & normalized quotes")
    parser.add_argument("--out", required=True, help="Output .xlsx path")
    parser.add_argument("--db", help="Optional path to tender_graph.db")
    args = parser.parse_args()

    res = level_bids(Path(args.input_json), Path(args.out), Path(args.db) if args.db else None)
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
