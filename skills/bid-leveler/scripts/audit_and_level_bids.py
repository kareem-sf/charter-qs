#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "openpyxl>=3.1.2",
# ]
# ///
"""Apples-to-Apples Commercial & Technical Bid Leveler -> Live Formula Excel Comparison Matrix.

Normalizes VAT & currency, catches bidder arithmetic errors and stealth unit/qty/description tampering,
applies Engineer-confirmed Plug-Rate rules (MAX_PEER | AVG_PEER | CUSTOM) and commercial qualification
loadings, persists complete package rates (including `PLUG_ESTIMATE` items) to `tender_graph.db`, and
writes live dynamic Excel formulas verified via headless LibreOffice.
"""

from __future__ import annotations

import argparse
import json
import os
import shutil
import statistics
import sys
import tempfile
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_core_math import (  # noqa: E402
    excel_number_format,
    quantize_dec,
    resolve_currency_decimals,
    resolve_rate_decimals,
    to_decimal,
)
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
)
from qs_graph_db import GraphEdge, GraphNode, TenderGraphDB  # noqa: E402


def _norm_unit(val: Any) -> str:
    return "".join(str(val or "").lower().split())


def _norm_ws(val: Any) -> str:
    return " ".join(str(val or "").split())


def _append_row_safe_text(
    ws: Any,
    row_vals: list[Any],
    formula_cols: set[int] | frozenset[int] = frozenset(),
) -> int:
    ws.append(row_vals)
    r_idx = ws.max_row
    for c_idx, val in enumerate(row_vals, start=1):
        if c_idx not in formula_cols and isinstance(val, str) and val.startswith("="):
            ws.cell(r_idx, c_idx).data_type = "s"
    return r_idx


def _set_text_cell_safe(ws: Any, row: int, col: int, val: Any) -> Any:
    cell = ws.cell(row, col, val)
    if isinstance(val, str) and val.startswith("="):
        cell.data_type = "s"
    return cell


def _atomic_verify_and_save_workbook(wb: openpyxl.Workbook, out_xlsx: Path) -> dict[str, Any]:
    with tempfile.TemporaryDirectory() as tmp_dir:
        staged_xlsx = Path(tmp_dir) / out_xlsx.name
        wb.save(str(staged_xlsx))
        wb.close()
        recalc = recalculate_and_verify_xlsx(staged_xlsx)
        if recalc.get("status") != "ok":
            print(
                f"[FAIL] Formula verification failed on staged workbook '{out_xlsx.name}': {recalc}",
                file=sys.stderr,
            )
            sys.exit(3)
        out_xlsx.parent.mkdir(parents=True, exist_ok=True)
        tmp_commit = out_xlsx.parent / f".{out_xlsx.name}.{os.getpid()}.tmp"
        shutil.copy2(staged_xlsx, tmp_commit)
        os.replace(tmp_commit, out_xlsx)
    return recalc


def _collect_bidder_brands(b: dict[str, Any]) -> list[str]:
    collected_brands: list[str] = []
    seen_brands_cf: set[str] = set()

    def _add_brand(raw_b: Any) -> None:
        if not raw_b:
            return
        if isinstance(raw_b, list):
            for item_b in raw_b:
                _add_brand(item_b)
            return
        s_b = str(raw_b).strip()
        if s_b and s_b.casefold() not in seen_brands_cf:
            seen_brands_cf.add(s_b.casefold())
            collected_brands.append(s_b)

    _add_brand(b.get("proposed_brand"))
    _add_brand(b.get("proposed_brands"))
    for q_item in b.get("quoted_items") or []:
        if isinstance(q_item, dict):
            _add_brand(q_item.get("proposed_brand"))
    return collected_brands


def level_bids(
    input_json: Path, out_xlsx: Path, db_path: Path | None = None
) -> dict[str, Any]:
    cfg = json.loads(input_json.read_text(encoding="utf-8-sig"))
    pkg_code = str(cfg.get("package_code") or "").strip()
    if not pkg_code:
        print("[FAIL] Missing 'package_code' in bid leveling configuration.", file=sys.stderr)
        sys.exit(3)

    plug_strategy = cfg.get("plug_rate_strategy")  # MAX_PEER | AVG_PEER | CUSTOM
    if plug_strategy not in ("MAX_PEER", "AVG_PEER", "CUSTOM"):
        print(
            "[FAIL] Zero-Assumption Gate: 'plug_rate_strategy' must be confirmed by Engineer (MAX_PEER | AVG_PEER | CUSTOM).",
            file=sys.stderr,
        )
        sys.exit(3)

    boq_lines: list[dict[str, Any]] = cfg.get("boq_items") or []
    bidders: list[dict[str, Any]] = cfg.get("bidders") or []
    if len(bidders) < 1 or not boq_lines:
        print("[FAIL] Bid leveling requires at least 1 BOQ line and 1 bidder quote.", file=sys.stderr)
        sys.exit(2)

    # Validate unique BOQ master_boq_ids and unique bidder names upfront
    seen_boq_ids: set[str] = set()
    for line in boq_lines:
        mid = str(line.get("master_boq_id") or "").strip()
        if not mid:
            print("[FAIL] Every boq_items entry must have a non-empty 'master_boq_id'.", file=sys.stderr)
            sys.exit(3)
        if mid in seen_boq_ids:
            print(f"[FAIL] Duplicate master_boq_id '{mid}' in boq_items.", file=sys.stderr)
            sys.exit(3)
        seen_boq_ids.add(mid)

    seen_bidder_names: set[str] = set()
    for b in bidders:
        bname = str(b.get("name") or "").strip()
        if not bname:
            print("[FAIL] Every bidder must have a non-empty 'name'.", file=sys.stderr)
            sys.exit(3)
        b_cf = bname.casefold()
        if b_cf in seen_bidder_names:
            print(f"[FAIL] [DUPLICATE_BIDDER_NAME] Duplicate bidder name '{bname}' in bidders list.", file=sys.stderr)
            sys.exit(3)
        seen_bidder_names.add(b_cf)

    base_currency = str(cfg.get("currency") or cfg.get("base_currency") or "").strip().upper()
    dp = resolve_currency_decimals(base_currency or None, cfg.get("currency_decimals"))
    rdp = resolve_rate_decimals(dp, cfg.get("rate_decimals"))
    amt_fmt = excel_number_format(dp)
    rate_fmt = excel_number_format(rdp)
    arith_tol = max(Decimal("0.05"), (Decimal(10) ** (-dp)) * Decimal("5")) if dp > 0 else Decimal("1")
    ui_labels: dict[str, str] = cfg.get("ui_labels") or {}
    rtl = bool(cfg.get("rtl", False))

    selected_winner = cfg.get("selected_winner")
    if selected_winner is not None and str(selected_winner).strip() != "":
        selected_winner = str(selected_winner).strip()
        if not any(b["name"] == selected_winner for b in bidders):
            print(
                f"[FAIL] 'selected_winner' ('{selected_winner}') does not match any bidder in bidders list.",
                file=sys.stderr,
            )
            sys.exit(3)
    else:
        selected_winner = None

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
            custom_plugs[str(k)] = quantize_dec(dv, rdp)

    arithmetic_discrepancies: list[dict[str, Any]] = []
    plugged_cells_log: list[dict[str, Any]] = []
    zero_rate_items_log: list[dict[str, Any]] = []
    quantity_tampering_alerts: list[dict[str, Any]] = []
    stealth_tampering_alerts: list[dict[str, Any]] = []
    seen_tamper_keys: set[tuple[str, str, str]] = set()
    require_zero_confirm = bool(cfg.get("require_zero_rate_confirmation", False))
    avl_set = {str(x).strip().casefold() for x in (cfg.get("approved_vendor_list") or []) if str(x).strip()}

    brands_by_bidder: dict[str, list[str]] = {}
    ranking_avl_by_bidder: dict[str, str] = {}
    tech_avl_by_bidder: dict[str, str] = {}
    for b in bidders:
        bname = b["name"]
        c_brands = _collect_bidder_brands(b)
        brands_by_bidder[bname] = c_brands
        raw_avl = b.get("avl_status")
        if raw_avl is not None and str(raw_avl).strip() != "":
            explicit_avl = str(raw_avl).strip()
            ranking_avl_by_bidder[bname] = explicit_avl
            tech_avl_by_bidder[bname] = explicit_avl
        elif avl_set:
            if not c_brands:
                computed_avl = "BRAND_NOT_STATED"
            elif all(br.casefold() in avl_set for br in c_brands):
                computed_avl = "APPROVED_AVL"
            else:
                computed_avl = "NON_AVL_PROPOSED"
            ranking_avl_by_bidder[bname] = computed_avl
            tech_avl_by_bidder[bname] = computed_avl
        else:
            ranking_avl_by_bidder[bname] = "UNVERIFIED"
            tech_avl_by_bidder[bname] = "CHECK_REQUIRED"

    def _record_tamper(alert: dict[str, Any]) -> None:
        key = (str(alert.get("bidder", "")), str(alert.get("master_boq_id", "")), str(alert.get("type", "")))
        if key not in seen_tamper_keys:
            seen_tamper_keys.add(key)
            stealth_tampering_alerts.append(alert)

    for pre_alert in cfg.get("stealth_rfq_tampering_alerts") or []:
        if isinstance(pre_alert, dict):
            _record_tamper(pre_alert)

    # Pre-normalize bidder net rates (excl VAT, in base currency, unit conversion factor applied)
    normalized_rates: dict[str, dict[str, Decimal | None]] = {b["name"]: {} for b in bidders}
    tampered_cells: set[tuple[str, str]] = set()

    for b in bidders:
        bname = b["name"]
        bidder_currency = str(b.get("currency") or "").strip().upper()
        if "fx_to_base" in b:
            fx = to_decimal(b["fx_to_base"])
            if fx is None or fx <= Decimal("0"):
                print(f"[FAIL] Invalid or zero/negative FX rate for bidder {bname}: {b.get('fx_to_base')!r}", file=sys.stderr)
                sys.exit(3)
        elif bidder_currency:
            if base_currency and bidder_currency == base_currency:
                fx = Decimal("1")
            else:
                print(
                    f"[FAIL] Zero-Assumption Gate: bidder '{bname}' specifies currency '{bidder_currency}' "
                    f"without confirmed positive fx_to_base.",
                    file=sys.stderr,
                )
                sys.exit(3)
        else:
            fx = Decimal("1")

        if "prices_include_vat" not in b or not isinstance(b["prices_include_vat"], bool):
            print(
                f"[FAIL] Zero-Assumption Gate: bidder '{bname}' missing explicit boolean 'prices_include_vat'.",
                file=sys.stderr,
            )
            sys.exit(3)
        vat_inc = b["prices_include_vat"]
        if vat_inc:
            raw_vat = b.get("vat_rate_pct")
            vat_pct = to_decimal(raw_vat)
            if vat_pct is None or vat_pct < Decimal("0") or vat_pct > Decimal("100"):
                print(
                    f"[FAIL] Zero-Assumption Gate: bidder '{bname}' has prices_include_vat=True "
                    f"but missing or invalid vat_rate_pct ({raw_vat!r}); must be in [0, 100].",
                    file=sys.stderr,
                )
                sys.exit(3)
            vat_div = Decimal("1") + vat_pct / Decimal("100")
        else:
            vat_div = Decimal("1")

        quote_map: dict[str, dict[str, Any]] = {}
        for q in b.get("quoted_items") or []:
            q_mid = str(q.get("master_boq_id") or "").strip()
            if not q_mid:
                print(f"[FAIL] Quoted item for bidder '{bname}' missing 'master_boq_id'.", file=sys.stderr)
                sys.exit(3)
            if q_mid in quote_map:
                print(
                    f"[FAIL] [DUPLICATE_QUOTED_ITEM] Bidder '{bname}' contains duplicate master_boq_id '{q_mid}' in quoted_items.",
                    file=sys.stderr,
                )
                sys.exit(3)
            quote_map[q_mid] = q

        for line in boq_lines:
            mid = line["master_boq_id"]
            qentry = quote_map.get(mid)
            if not qentry:
                normalized_rates[bname][mid] = None
                continue

            # 1. Stealth unit tampering check & Zero-Assumption unit conversion gate
            base_u = str(line.get("unit") or "").strip()
            has_q_unit = "quoted_unit" in qentry and qentry["quoted_unit"] is not None and str(qentry["quoted_unit"]).strip() != ""
            if has_q_unit and base_u and _norm_unit(qentry["quoted_unit"]) != _norm_unit(base_u):
                v_u = str(qentry["quoted_unit"]).strip()
                _record_tamper(
                    {
                        "bidder": bname,
                        "master_boq_id": mid,
                        "type": "UNIT_TAMPERED",
                        "baseline": base_u,
                        "vendor": v_u,
                    }
                )
                tampered_cells.add((bname, mid))
                has_explicit_div = "unit_conversion_divisor" in qentry and qentry["unit_conversion_divisor"] is not None
                tamper_ack = bool(
                    qentry.get("tamper_acknowledged")
                    or b.get("tamper_acknowledged")
                    or cfg.get("tamper_acknowledged")
                )
                if not has_explicit_div and not tamper_ack:
                    print(
                        f"[FAIL] [UNRESOLVED_UNIT_TAMPERING] Bidder '{bname}' item '{mid}' quoted unit '{v_u}' "
                        f"differs from baseline BOQ unit '{base_u}' without confirmed 'unit_conversion_divisor' "
                        "or 'tamper_acknowledged: true'.",
                        file=sys.stderr,
                    )
                    sys.exit(3)

            # 2. Stealth description tampering check
            base_desc = str(line.get("description") or "").strip()
            has_q_desc = (
                "quoted_description" in qentry
                and qentry["quoted_description"] is not None
                and str(qentry["quoted_description"]).strip() != ""
            )
            if has_q_desc and base_desc and _norm_ws(qentry["quoted_description"]) != _norm_ws(base_desc):
                _record_tamper(
                    {
                        "bidder": bname,
                        "master_boq_id": mid,
                        "type": "DESCRIPTION_TAMPERED",
                        "baseline": base_desc[:200],
                        "vendor": str(qentry["quoted_description"]).strip()[:200],
                    }
                )
                tampered_cells.add((bname, mid))

            # 3. Stealth quantity tampering check against Master BOQ quantity
            master_q = to_decimal(line.get("quantity"))
            if qentry.get("quoted_qty") is not None and master_q is not None:
                sub_q = to_decimal(qentry["quoted_qty"])
                if sub_q is None or abs(sub_q - master_q) > Decimal("0.0001"):
                    quantity_tampering_alerts.append(
                        {
                            "bidder": bname,
                            "master_boq_id": mid,
                            "master_qty": str(master_q),
                            "tampered_quoted_qty": str(qentry["quoted_qty"]),
                        }
                    )
                    _record_tamper(
                        {
                            "bidder": bname,
                            "master_boq_id": mid,
                            "type": "QTY_TAMPERED",
                            "baseline": str(master_q),
                            "vendor": str(qentry["quoted_qty"]),
                        }
                    )
                    tampered_cells.add((bname, mid))

            if qentry.get("raw_rate") is None:
                normalized_rates[bname][mid] = None
                continue

            raw_r = to_decimal(qentry["raw_rate"])
            if raw_r is None or raw_r < Decimal("0"):
                print(
                    f"[FAIL] Invalid or negative raw_rate for bidder '{bname}' item '{mid}': {qentry.get('raw_rate')!r}",
                    file=sys.stderr,
                )
                sys.exit(3)

            if raw_r == Decimal("0"):
                conf_zero = bool(qentry.get("confirmed_zero_rate", False))
                if require_zero_confirm and not conf_zero:
                    print(
                        f"[FAIL] [UNCONFIRMED_ZERO_RATE] Bidder '{bname}' quoted 0 rate on item '{mid}' "
                        "without explicit 'confirmed_zero_rate': true.",
                        file=sys.stderr,
                    )
                    sys.exit(3)
                zero_rate_items_log.append(
                    {
                        "bidder": bname,
                        "master_boq_id": mid,
                        "confirmed_zero_rate": conf_zero,
                    }
                )

            raw_uf = qentry.get("unit_conversion_divisor", 1)
            unit_factor = to_decimal(raw_uf)
            if unit_factor is None or unit_factor <= Decimal("0"):
                print(
                    f"[FAIL] Invalid unit_conversion_divisor for bidder '{bname}' item {mid}: {raw_uf!r}",
                    file=sys.stderr,
                )
                sys.exit(3)

            # Check bidder's own printed math if provided
            q_qty = to_decimal(qentry.get("quoted_qty", line.get("quantity")))
            q_amt = to_decimal(qentry.get("printed_amount"))
            if q_qty is not None and q_amt is not None:
                exp = quantize_dec(q_qty * raw_r, dp)
                if abs(exp - q_amt) > arith_tol:
                    arithmetic_discrepancies.append(
                        {
                            "bidder": bname,
                            "master_boq_id": mid,
                            "expected_amount": str(exp),
                            "printed_amount": str(quantize_dec(q_amt, dp)),
                        }
                    )

            net_rate = quantize_dec(((raw_r / unit_factor) / vat_div) * fx, rdp)
            normalized_rates[bname][mid] = net_rate

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Commercial_Leveling"

    cur_tag = f" ({base_currency})" if base_currency else ""
    headers = [
        ui_labels.get("col_master_id", "Master_BOQ_ID"),
        ui_labels.get("col_code", "Item Code"),
        ui_labels.get("col_desc", "Description"),
        ui_labels.get("col_unit", "Unit"),
        ui_labels.get("col_qty", "Quantity"),
    ]
    for b in bidders:
        headers.append(f"{b['name']} {ui_labels.get('net_rate_suffix', f'Net Rate{cur_tag}')}")
        headers.append(f"{b['name']} {ui_labels.get('net_amount_suffix', f'Net Amount{cur_tag}')}")
    _append_row_safe_text(ws, headers)
    for c in range(1, len(headers) + 1):
        cell = ws.cell(1, c)
        cell.font = FONT_HEADER
        cell.fill = FILL_NAVY
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Populate line rows + Plug missing items
    resolved_rates: dict[str, dict[str, Decimal]] = {b["name"]: {} for b in bidders}
    for r_idx, line in enumerate(boq_lines, start=2):
        mid = line["master_boq_id"]
        qty_raw = to_decimal(line.get("quantity"))
        qty_dec = qty_raw if qty_raw is not None else Decimal("0")
        peer_decs: list[Decimal] = [
            Decimal(normalized_rates[b["name"]][mid])  # type: ignore[arg-type]
            for b in bidders
            if normalized_rates[b["name"]][mid] is not None
        ]

        row_cells: list[Any] = [
            mid,
            line.get("item_code", ""),
            line.get("description", ""),
            line.get("unit", ""),
            qty_dec,
        ]
        _append_row_safe_text(ws, row_cells)
        ws.cell(r_idx, 5).number_format = "#,##0.00"

        col_cursor = 6
        min_peer = min(peer_decs) if peer_decs else None
        med_peer = statistics.median(peer_decs) if peer_decs else None
        min_tol = (Decimal(10) ** (-rdp)) / Decimal("2") if rdp > 0 else Decimal("0")

        for b in bidders:
            bname = b["name"]
            val = normalized_rates[bname][mid]
            is_plugged = False
            if val is None:
                is_plugged = True
                if plug_strategy == "MAX_PEER" and peer_decs:
                    val = quantize_dec(max(peer_decs), rdp)
                elif plug_strategy == "AVG_PEER" and peer_decs:
                    val = quantize_dec(sum(peer_decs) / Decimal(len(peer_decs)), rdp)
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
            rcell = ws.cell(r_idx, col_cursor, val)
            acell = ws.cell(r_idx, col_cursor + 1, f"=ROUND(E{r_idx}*{rate_col_let}{r_idx},{dp})")
            rcell.number_format = rate_fmt
            acell.number_format = amt_fmt
            rcell.font = FONT_INPUT
            acell.font = FONT_FORMULA

            if (
                is_plugged
                or (bname, mid) in tampered_cells
                or (med_peer is not None and med_peer > 0 and abs(val - med_peer) / med_peer > Decimal("0.25"))
            ):
                rcell.fill = FILL_ALERT
            elif min_peer is not None and abs(val - min_peer) <= min_tol:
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

    _set_text_cell_safe(
        ws,
        raw_sub_row,
        3,
        ui_labels.get("row_base_subtotal", "Base Net Subtotal (Incl. Plugged Missing Lines)"),
    ).font = FONT_FORMULA_BOLD
    _set_text_cell_safe(
        ws,
        load_scaff_row,
        3,
        ui_labels.get("row_exclusions_loading", "Commercial Loading: Exclusions (Scaffolding / Logistics / Testing)"),
    ).font = FONT_FORMULA
    _set_text_cell_safe(
        ws,
        load_fin_row,
        3,
        ui_labels.get("row_financing_loading", "Commercial Loading: Payment Terms / Advance Financing Cost"),
    ).font = FONT_FORMULA
    _set_text_cell_safe(
        ws,
        leveled_tot_row,
        3,
        ui_labels.get("row_leveled_total", "TRUE LEVELED APPLES-TO-APPLES TOTAL (Excl. VAT)"),
    ).font = FONT_FORMULA_BOLD
    ws.cell(leveled_tot_row, 3).fill = FILL_SECTION

    leveled_ranking: list[dict[str, Any]] = []
    col_cursor = 6
    for b in bidders:
        bname = b["name"]
        amt_let = get_column_letter(col_cursor + 1)

        raw_ex_load = b.get("confirmed_exclusions_loading", 0)
        exclusions_raw = to_decimal(raw_ex_load) if raw_ex_load is not None else Decimal("0")
        if exclusions_raw is None:
            print(f"[FAIL] Invalid confirmed_exclusions_loading for bidder '{bname}': {raw_ex_load!r}", file=sys.stderr)
            sys.exit(3)
        exclusions_dec = quantize_dec(exclusions_raw, dp)

        raw_fin_load = b.get("confirmed_financing_loading", 0)
        financing_raw = to_decimal(raw_fin_load) if raw_fin_load is not None else Decimal("0")
        if financing_raw is None:
            print(f"[FAIL] Invalid confirmed_financing_loading for bidder '{bname}': {raw_fin_load!r}", file=sys.stderr)
            sys.exit(3)
        financing_dec = quantize_dec(financing_raw, dp)

        ws.cell(raw_sub_row, col_cursor + 1, f"=SUM({amt_let}2:{amt_let}{last_item_row})").font = FONT_FORMULA_BOLD
        ws.cell(raw_sub_row, col_cursor + 1).number_format = amt_fmt

        c_ex = ws.cell(load_scaff_row, col_cursor + 1, exclusions_dec)
        c_ex.font = FONT_INPUT
        c_ex.fill = FILL_INPUT
        c_ex.number_format = amt_fmt

        c_fn = ws.cell(load_fin_row, col_cursor + 1, financing_dec)
        c_fn.font = FONT_INPUT
        c_fn.fill = FILL_INPUT
        c_fn.number_format = amt_fmt

        c_tot = ws.cell(
            leveled_tot_row,
            col_cursor + 1,
            f"=SUM({amt_let}{raw_sub_row}:{amt_let}{load_fin_row})",
        )
        c_tot.font = FONT_FORMULA_BOLD
        c_tot.fill = FILL_SECTION
        c_tot.number_format = amt_fmt

        # Compute deterministic Python total matching =ROUND(E*Rate, dp) line-by-line
        py_sub = sum(
            (
                quantize_dec(
                    (to_decimal(line.get("quantity")) if to_decimal(line.get("quantity")) is not None else Decimal("0"))
                    * resolved_rates[bname][line["master_boq_id"]],
                    dp,
                )
                for line in boq_lines
            ),
            quantize_dec(Decimal("0"), dp),
        )
        py_loadings = quantize_dec(exclusions_dec + financing_dec, dp)
        py_leveled = quantize_dec(py_sub + py_loadings, dp)

        leveled_ranking.append(
            {
                "bidder": bname,
                "avl_status": ranking_avl_by_bidder[bname],
                "base_with_plugs": str(quantize_dec(py_sub, dp)),
                "commercial_loadings": str(py_loadings),
                "leveled_total_excl_vat": str(py_leveled),
            }
        )
        col_cursor += 2

    leveled_ranking.sort(key=lambda x: Decimal(x["leveled_total_excl_vat"]))

    # Sheet 2: Technical & AVL Compliance Matrix (aggregating top-level + per-item proposed brands)
    ws_tech = wb.create_sheet("Technical_&_AVL_Compliance")
    _append_row_safe_text(
        ws_tech,
        [
            ui_labels.get("tech_bidder", "Bidder Name"),
            ui_labels.get("tech_brands", "Proposed Brand / Origin"),
            ui_labels.get("tech_avl", "AVL Compliance"),
            ui_labels.get("tech_payment", "Payment Terms"),
            ui_labels.get("tech_validity", "Validity"),
            ui_labels.get("tech_exclusions", "Key Exclusions"),
        ],
    )
    for c in range(1, 7):
        ws_tech.cell(1, c).font = FONT_HEADER
        ws_tech.cell(1, c).fill = FILL_NAVY

    for b in bidders:
        bname = b["name"]
        collected_brands = brands_by_bidder[bname]
        _append_row_safe_text(
            ws_tech,
            [
                bname,
                "; ".join(collected_brands),
                tech_avl_by_bidder[bname],
                b.get("payment_terms", ""),
                b.get("validity", ""),
                "; ".join(str(x) for x in (b.get("exclusions") or [])),
            ],
        )

    auto_fit_columns(ws, rtl=rtl)
    auto_fit_columns(ws_tech, rtl=rtl)
    recalc = _atomic_verify_and_save_workbook(wb, out_xlsx)

    # Persist selected winner rates (ALL package items, including plugged items!) into graph
    if selected_winner and db_path and db_path.exists():
        db = TenderGraphDB(db_path)
        win_obj = next((b for b in bidders if b["name"] == selected_winner), None)
        if win_obj:
            vid = f"VENDOR:{selected_winner.replace(' ', '_')}"
            win_avl = ranking_avl_by_bidder.get(selected_winner, win_obj.get("avl_status", "OK"))
            db.upsert_nodes(
                [
                    GraphNode(
                        node_id=vid,
                        node_type="VENDOR",
                        title=f"Selected Bidder: {selected_winner} ({pkg_code})",
                        body=f"AVL: {win_avl} | Payment: {win_obj.get('payment_terms', '')}",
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
                rval = resolved_rates[selected_winner][mid]
                was_plugged = normalized_rates[selected_winner][mid] is None
                conf_mode = "PLUG_ESTIMATE" if was_plugged else "ENGINEER_CONFIRMED"
                q_dec = to_decimal(line.get("quantity"))
                tot_str = str(quantize_dec(q_dec * rval, dp)) if q_dec is not None else None
                edges.append(
                    GraphEdge(
                        source_id=mid,
                        target_id=vid,
                        edge_type="QUOTED_BY",
                        reason=(
                            f"Selected leveled unit rate {rval} (plugged via {plug_strategy})"
                            if was_plugged
                            else f"Selected leveled unit rate {rval}"
                        ),
                        confidence_mode=conf_mode,
                    )
                )
                with db.conn:
                    db.conn.execute(
                        "UPDATE nodes SET unit_rate = ?, total_amount = COALESCE(?, total_amount), "
                        "confidence_mode = ?, "
                        "tracking_stage = CASE WHEN tracking_stage NOT IN ('PRICED_DRY_COST', 'PROVISIONAL_SUM') THEN 'QUOTED' ELSE tracking_stage END "
                        "WHERE node_id = ?",
                        (str(rval), tot_str, conf_mode, mid),
                    )
            db.upsert_edges(edges)
        db.close()

    return {
        "status": "ok",
        "package_code": pkg_code,
        "currency": base_currency,
        "currency_decimals": dp,
        "rate_decimals": rdp,
        "comparison_workbook": str(out_xlsx),
        "leveled_ranking": leveled_ranking,
        "bidder_arithmetic_errors_caught": arithmetic_discrepancies,
        "quantity_tampering_caught": quantity_tampering_alerts,
        "stealth_rfq_tampering_alerts": stealth_tampering_alerts,
        "plugged_items_log": plugged_cells_log,
        "zero_rate_items_log": zero_rate_items_log,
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
