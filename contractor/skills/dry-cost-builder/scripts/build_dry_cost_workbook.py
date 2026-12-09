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
2. Exact zero-qty & `RATE_ONLY` preservation (`extension = 0`, never coercing `0` to `1`) and
   non-doubling multi-qty `PROVISIONAL_SUM` allowance resolution.
3. Strict `Decimal` validation on all `FIRST_PRINCIPLES` fields (`gang_daily_output > 0`, `daily_output > 0`).
4. Live cross-sheet Excel formulas ('Rate_Analysis_Cards' -> 'Dry_Cost_BOQ' -> 'Executive_Cost_Summary')
   aligned with ISO-4217 `currency_decimals` & `rate_decimals`.
"""

from __future__ import annotations

import argparse
import json
import os
import shutil
import sys
import tempfile
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl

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
    FONT_LINK,
    GRID_BORDER,
    auto_fit_columns,
    recalculate_and_verify_xlsx,
)
from qs_graph_db import TenderGraphDB  # noqa: E402

_ALLOWED_ROUTES = ("FIRST_PRINCIPLES", "SUBCONTRACT", "PROVISIONAL_SUM", "BUDGETARY_PLUG", "RATE_ONLY")


def _parse_dec_field(
    container: dict[str, Any],
    key: str,
    mid: str,
    must_be_positive: bool = False,
) -> Decimal | None:
    if key not in container or container[key] is None:
        return None
    raw = container[key]
    if isinstance(raw, str) and raw.strip() == "":
        return None
    d = to_decimal(raw)
    if d is None:
        print(f"[FAIL] Invalid numeric value for '{key}' on item '{mid}': {raw!r}", file=sys.stderr)
        sys.exit(3)
    if must_be_positive and d <= Decimal("0"):
        print(f"[FAIL] Field '{key}' on item '{mid}' must be > 0, got {d}.", file=sys.stderr)
        sys.exit(3)
    if not must_be_positive and d < Decimal("0"):
        print(f"[FAIL] Field '{key}' on item '{mid}' must be >= 0, got {d}.", file=sys.stderr)
        sys.exit(3)
    return d


def _first_present_dec(
    containers: list[dict[str, Any]],
    keys: tuple[str, ...],
    mid: str,
    must_be_positive: bool = False,
) -> Decimal | None:
    for c in containers:
        for k in keys:
            val = _parse_dec_field(c, k, mid, must_be_positive=must_be_positive)
            if val is not None:
                return val
    return None


def _has_fp_inputs(item: dict[str, Any]) -> bool:
    fp_keys = (
        "material_net",
        "base_price",
        "material",
        "materials",
        "wastage_pct",
        "conversion_factor",
        "gang_daily_cost",
        "gang_daily_output",
        "labor_unit_rate",
        "direct_unit_cost",
        "labor",
        "plant_unit_rate",
        "plant_daily_cost",
        "daily_cost",
        "plant",
        "specific_other_rate",
        "sub_unit_rate",
    )
    return any(item.get(k) is not None for k in fp_keys)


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


def build_dry_cost(
    input_json: Path, out_xlsx: Path, db_path: Path | None = None
) -> dict[str, Any]:
    cfg = json.loads(input_json.read_text(encoding="utf-8-sig"))
    items: list[dict[str, Any]] = cfg.get("boq_cost_items") or cfg.get("items") or []
    assumptions: list[dict[str, Any]] = cfg.get("pricing_assumptions") or []
    if not items:
        print("[FAIL] No BOQ cost items provided.", file=sys.stderr)
        sys.exit(2)

    currency = str(cfg.get("currency") or "").strip().upper()
    dp = resolve_currency_decimals(currency or None, cfg.get("currency_decimals"))
    rdp = resolve_rate_decimals(dp, cfg.get("rate_decimals"))
    amt_fmt = excel_number_format(dp)
    rate_fmt = excel_number_format(rdp)
    ui_labels: dict[str, str] = cfg.get("ui_labels") or {}
    rtl = bool(cfg.get("rtl", False))

    # Normalize route & row_kind per item + enforce Zero-Blank Gate upfront
    seen_ids: set[str] = set()
    unpriced: list[str] = []
    normalized_items: list[tuple[dict[str, Any], str, str, bool]] = []

    for item in items:
        mid = str(item.get("master_boq_id") or "").strip()
        if not mid:
            print("[FAIL] Every boq_cost_items entry must have a non-empty 'master_boq_id'.", file=sys.stderr)
            sys.exit(3)
        if mid in seen_ids:
            print(f"[FAIL] Duplicate master_boq_id '{mid}' in boq_cost_items.", file=sys.stderr)
            sys.exit(3)
        seen_ids.add(mid)

        raw_rk = str(item.get("row_kind") or "").strip().upper()
        raw_pm = str(item.get("pricing_method") or "").strip().upper()
        raw_cr = str(item.get("cost_route") or "").strip().upper()

        is_ps = raw_rk == "PROVISIONAL_SUM" or raw_pm == "PROVISIONAL_SUM" or raw_cr == "PROVISIONAL_SUM"
        is_ro = not is_ps and (raw_rk == "RATE_ONLY" or raw_pm == "RATE_ONLY" or raw_cr == "RATE_ONLY")
        eff_rk = "PROVISIONAL_SUM" if is_ps else ("RATE_ONLY" if is_ro else "MEASURED_ITEM")

        route = raw_cr or raw_pm
        if is_ps:
            route = "PROVISIONAL_SUM"
        if route not in _ALLOWED_ROUTES:
            unpriced.append(mid)
            continue

        use_fp_card = route == "FIRST_PRINCIPLES" or (route == "RATE_ONLY" and _has_fp_inputs(item))
        if route == "RATE_ONLY":
            eff_route = "FIRST_PRINCIPLES" if use_fp_card else "SUBCONTRACT"
        else:
            eff_route = route

        normalized_items.append((item, eff_route, eff_rk, use_fp_card))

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

    # 1. Populate Rate_Analysis_Cards (M + L + P + S) with strict validation & live Excel formulas
    card_headers = [
        ui_labels.get("card_master_id", "Master_BOQ_ID"),
        ui_labels.get("card_code", "Item Code"),
        ui_labels.get("card_mat_net", "Material Net"),
        ui_labels.get("card_wastage", "Wastage %"),
        ui_labels.get("card_mat_gross", "Material Gross (M)"),
        ui_labels.get("card_labor", "Labor / Gang Output (L)"),
        ui_labels.get("card_plant", "Plant & Equipment (P)"),
        ui_labels.get("card_sub", "Specific Testing/Sub (S)"),
        ui_labels.get("card_total", "Total Dry Unit Rate"),
    ]
    _append_row_safe_text(ws_cards, card_headers)
    for c in range(1, len(card_headers) + 1):
        ws_cards.cell(1, c).font = FONT_HEADER
        ws_cards.cell(1, c).fill = FILL_NAVY

    card_row_map: dict[str, int] = {}
    card_rate_map: dict[str, Decimal] = {}

    for item, eff_route, _eff_rk, use_fp_card in normalized_items:
        if not use_fp_card:
            continue
        mid = str(item["master_boq_id"])
        mat_obj = item.get("material") if isinstance(item.get("material"), dict) else {}
        lab_obj = item.get("labor") if isinstance(item.get("labor"), dict) else {}
        plt_obj = item.get("plant") if isinstance(item.get("plant"), dict) else {}
        sub_obj = item.get("subcontract") if isinstance(item.get("subcontract"), dict) else {}

        if "material" in item and item["material"] is not None and not isinstance(item["material"], dict):
            _ = _parse_dec_field(item, "material", mid)
        if "labor" in item and item["labor"] is not None and not isinstance(item["labor"], dict):
            _ = _parse_dec_field(item, "labor", mid)
        if "plant" in item and item["plant"] is not None and not isinstance(item["plant"], dict):
            _ = _parse_dec_field(item, "plant", mid)

        # Material (M): single `material` / top-level fields and/or plural `materials` list
        has_single_mat = bool(mat_obj) or any(
            item.get(k) is not None and str(item.get(k)).strip() != ""
            for k in ("material_net", "base_price", "unit_price")
        ) or ("material" in item and item["material"] is not None and not isinstance(item["material"], dict))

        single_mat_net = Decimal("0")
        single_mat_gross = Decimal("0")
        single_waste_frac = Decimal("0")
        if has_single_mat:
            base_mat = _first_present_dec([item, mat_obj], ("material_net", "base_price", "unit_price"), mid)
            if base_mat is None and mat_obj:
                base_mat = _first_present_dec([mat_obj], ("direct_unit_cost",), mid)
            if base_mat is None and "material" in item and item["material"] is not None and not isinstance(item["material"], dict):
                base_mat = _parse_dec_field(item, "material", mid)
            base_mat = base_mat or Decimal("0")
            conv_fac = (
                _first_present_dec([item, mat_obj], ("conversion_factor",), mid, must_be_positive=True)
                or Decimal("1")
            )
            waste_pct = (
                _first_present_dec([item, mat_obj], ("wastage_pct",), mid)
                or Decimal("0")
            )
            single_mat_net = quantize_dec(base_mat * conv_fac, rdp)
            single_waste_frac = waste_pct / Decimal("100")
            single_mat_gross = quantize_dec(single_mat_net * (Decimal("1") + single_waste_frac), rdp)

        if "materials" in item and item["materials"] is not None:
            raw_mats = item["materials"]
            if not isinstance(raw_mats, list) or len(raw_mats) == 0:
                print(
                    f"[FAIL] FIRST_PRINCIPLES item '{mid}' field 'materials' must be a non-empty list of material component objects.",
                    file=sys.stderr,
                )
                sys.exit(3)
            sum_comp_net = single_mat_net if has_single_mat else Decimal("0")
            sum_comp_gross = single_mat_gross if has_single_mat else Decimal("0")
            for m_idx, m_comp in enumerate(raw_mats, start=1):
                if not isinstance(m_comp, dict) or not m_comp:
                    print(
                        f"[FAIL] Malformed entry #{m_idx} in 'materials' on item '{mid}': expected non-empty JSON object.",
                        file=sys.stderr,
                    )
                    sys.exit(3)
                base_p = _first_present_dec(
                    [m_comp],
                    ("material_net", "base_price", "unit_price", "direct_unit_cost"),
                    mid,
                )
                if base_p is None:
                    print(
                        f"[FAIL] Malformed entry #{m_idx} in 'materials' on item '{mid}': missing valid base_price / material_net / unit_price.",
                        file=sys.stderr,
                    )
                    sys.exit(3)
                if "conversion_factor" in m_comp and m_comp["conversion_factor"] is not None and str(m_comp["conversion_factor"]).strip() == "":
                    print(
                        f"[FAIL] Blank 'conversion_factor' in 'materials' entry #{m_idx} on item '{mid}'.",
                        file=sys.stderr,
                    )
                    sys.exit(3)
                conv_f = (
                    _first_present_dec([m_comp], ("conversion_factor",), mid, must_be_positive=True)
                    or Decimal("1")
                )
                if "wastage_pct" in m_comp and m_comp["wastage_pct"] is not None and str(m_comp["wastage_pct"]).strip() == "":
                    print(
                        f"[FAIL] Blank 'wastage_pct' in 'materials' entry #{m_idx} on item '{mid}'.",
                        file=sys.stderr,
                    )
                    sys.exit(3)
                waste_p = _first_present_dec([m_comp], ("wastage_pct",), mid) or Decimal("0")
                comp_net = quantize_dec(base_p * conv_f, rdp)
                comp_gross = quantize_dec(comp_net * (Decimal("1") + waste_p / Decimal("100")), rdp)
                sum_comp_net = quantize_dec(sum_comp_net + comp_net, rdp)
                sum_comp_gross = quantize_dec(sum_comp_gross + comp_gross, rdp)

            mat_net_dec = sum_comp_net
            mat_gross_dec = sum_comp_gross
            if mat_net_dec > Decimal("0"):
                raw_wf = (mat_gross_dec / mat_net_dec) - Decimal("1")
                wf_q12 = quantize_dec(raw_wf, 12)
                waste_frac_dec = (
                    wf_q12.normalize()
                    if quantize_dec(mat_net_dec * (Decimal("1") + wf_q12), rdp) == mat_gross_dec
                    else raw_wf
                )
            else:
                waste_frac_dec = Decimal("0")
        else:
            mat_net_dec = single_mat_net
            waste_frac_dec = single_waste_frac
            mat_gross_dec = single_mat_gross

        # Labor (L): gang_daily_cost / gang_daily_output OR labor_unit_rate / direct_unit_cost
        g_cost = _first_present_dec([item, lab_obj], ("gang_daily_cost",), mid)
        if g_cost is None and lab_obj:
            g_cost = _parse_dec_field(lab_obj, "daily_cost", mid)

        has_g_out_key = (
            ("gang_daily_output" in item and item["gang_daily_output"] is not None and str(item["gang_daily_output"]).strip() != "")
            or ("gang_daily_output" in lab_obj and lab_obj["gang_daily_output"] is not None and str(lab_obj["gang_daily_output"]).strip() != "")
            or ("daily_output" in lab_obj and lab_obj["daily_output"] is not None and str(lab_obj["daily_output"]).strip() != "")
        )
        g_out: Decimal | None = None
        if has_g_out_key:
            g_out = _first_present_dec(
                [item, lab_obj],
                ("gang_daily_output", "daily_output"),
                mid,
                must_be_positive=True,
            )

        if g_cost is not None and g_cost > Decimal("0"):
            if g_out is None or g_out <= Decimal("0"):
                print(
                    f"[FAIL] FIRST_PRINCIPLES item '{mid}' specifies positive gang_daily_cost ({g_cost}) "
                    "without gang_daily_output > 0.",
                    file=sys.stderr,
                )
                sys.exit(3)
            lab_dec = quantize_dec(g_cost / g_out, rdp)
        else:
            l_ur = _first_present_dec([item], ("labor_unit_rate", "direct_unit_cost"), mid)
            if l_ur is None and lab_obj:
                l_ur = _first_present_dec([lab_obj], ("labor_unit_rate", "direct_unit_cost", "unit_rate"), mid)
            lab_dec = quantize_dec(l_ur or Decimal("0"), rdp)

        # Plant (P): plant_daily_cost / plant_daily_output (or daily_cost / daily_output) OR plant_unit_rate / direct_unit_cost
        p_cost = _first_present_dec([item, plt_obj], ("plant_daily_cost", "daily_cost"), mid)
        has_p_out_key = any(
            (k in c and c[k] is not None and str(c[k]).strip() != "")
            for c in (item, plt_obj)
            for k in ("plant_daily_output", "daily_output")
        )
        p_out: Decimal | None = None
        if has_p_out_key:
            p_out = _first_present_dec(
                [item, plt_obj],
                ("plant_daily_output", "daily_output"),
                mid,
                must_be_positive=True,
            )

        if p_cost is not None and p_cost > Decimal("0"):
            if p_out is None or p_out <= Decimal("0"):
                print(
                    f"[FAIL] FIRST_PRINCIPLES item '{mid}' specifies positive daily_cost ({p_cost}) "
                    "without daily_output > 0.",
                    file=sys.stderr,
                )
                sys.exit(3)
            plt_dec = quantize_dec(p_cost / p_out, rdp)
        else:
            p_ur = _first_present_dec([item], ("plant_unit_rate",), mid)
            if p_ur is None and plt_obj:
                p_ur = _first_present_dec([plt_obj], ("plant_unit_rate", "direct_unit_cost", "unit_rate"), mid)
            plt_dec = quantize_dec(p_ur or Decimal("0"), rdp)

        # Specific Sub / Testing (S) — top-level `unit_rate` / `subcontract_unit_rate` belong to SUBCONTRACT route
        s_ur = _first_present_dec([item], ("specific_other_rate", "sub_unit_rate"), mid)
        if s_ur is None and sub_obj:
            s_ur = _first_present_dec(
                [sub_obj],
                ("specific_other_rate", "sub_unit_rate", "subcontract_unit_rate", "unit_rate"),
                mid,
            )
        spc_dec = quantize_dec(s_ur or Decimal("0"), rdp)

        py_card_rate = quantize_dec(mat_gross_dec + lab_dec + plt_dec + spc_dec, rdp)
        if py_card_rate <= Decimal("0") and not bool(item.get("confirmed_zero_rate", False)):
            print(
                f"[FAIL] Zero-Blank Gate Blocked: FIRST_PRINCIPLES item '{mid}' evaluates to {py_card_rate} <= 0 "
                "without explicit 'confirmed_zero_rate': true.",
                file=sys.stderr,
            )
            sys.exit(3)

        r = ws_cards.max_row + 1
        card_row_map[mid] = r
        card_rate_map[mid] = py_card_rate

        _append_row_safe_text(
            ws_cards,
            [
                mid,
                item.get("item_code", ""),
                mat_net_dec,
                waste_frac_dec,
                f"=ROUND(C{r}*(1+D{r}),{rdp})",
                lab_dec,
                plt_dec,
                spc_dec,
                f"=ROUND(SUM(E{r}:H{r}),{rdp})",
            ],
            formula_cols={5, 9},
        )
        for c in (3, 6, 7, 8):
            ws_cards.cell(r, c).font = FONT_INPUT
            ws_cards.cell(r, c).fill = FILL_INPUT
            ws_cards.cell(r, c).number_format = rate_fmt
        ws_cards.cell(r, 4).font = FONT_INPUT
        ws_cards.cell(r, 4).fill = FILL_INPUT
        ws_cards.cell(r, 4).number_format = "0.0%"
        ws_cards.cell(r, 5).font = FONT_FORMULA
        ws_cards.cell(r, 5).number_format = rate_fmt
        ws_cards.cell(r, 9).font = FONT_FORMULA_BOLD
        ws_cards.cell(r, 9).fill = FILL_SECTION
        ws_cards.cell(r, 9).number_format = rate_fmt

    # 2. Populate Dry_Cost_BOQ linking live to Rate_Analysis_Cards
    cur_suf = f" ({currency})" if currency else ""
    boq_headers = [
        ui_labels.get("col_master_id", "Master_BOQ_ID"),
        ui_labels.get("col_discipline", "Discipline"),
        ui_labels.get("col_code", "Item Code"),
        ui_labels.get("col_desc", "Description"),
        ui_labels.get("col_route", "Cost Route"),
        ui_labels.get("col_unit", "Unit"),
        ui_labels.get("col_qty", "Quantity"),
        ui_labels.get("col_rate", f"Dry Unit Rate{cur_suf}"),
        ui_labels.get("col_total", f"Total Dry Cost{cur_suf}"),
        ui_labels.get("col_rfi", "RFI / Risk Flag"),
    ]
    _append_row_safe_text(ws_boq, boq_headers)
    for c in range(1, len(boq_headers) + 1):
        ws_boq.cell(1, c).font = FONT_HEADER
        ws_boq.cell(1, c).fill = FILL_NAVY

    zero_amt = quantize_dec(Decimal("0"), dp)
    grand_dec = zero_amt
    route_totals: dict[str, Decimal] = {
        "FIRST_PRINCIPLES": zero_amt,
        "SUBCONTRACT": zero_amt,
        "PROVISIONAL_SUM": zero_amt,
        "BUDGETARY_PLUG": zero_amt,
    }
    computed_item_totals: list[dict[str, Any]] = []

    for idx, (item, route, row_kind, use_fp_card) in enumerate(normalized_items, start=2):
        mid = str(item["master_boq_id"])

        if row_kind == "PROVISIONAL_SUM":
            # Resolve fixed allowance from provisional_sum_amount / dry_amount / amount / total_dry_cost FIRST
            raw_fixed = None
            for k_ps in ("provisional_sum_amount", "dry_amount", "amount", "total_dry_cost"):
                if item.get(k_ps) is not None and str(item.get(k_ps)).strip() != "":
                    raw_fixed = item.get(k_ps)
                    break

            raw_q = item.get("quantity")
            if raw_q is not None and str(raw_q).strip() != "":
                q_parsed = to_decimal(raw_q)
                if q_parsed is None or q_parsed < Decimal("0"):
                    print(f"[FAIL] Invalid quantity on PROVISIONAL_SUM '{mid}': {raw_q!r}", file=sys.stderr)
                    sys.exit(3)
            else:
                q_parsed = None

            if raw_fixed is not None:
                ps_dec = to_decimal(raw_fixed)
                if ps_dec is None or ps_dec <= Decimal("0"):
                    print(
                        f"[FAIL] [INVALID_PROVISIONAL_SUM] Item '{mid}' has invalid or non-positive provisional sum allowance: {raw_fixed!r}",
                        file=sys.stderr,
                    )
                    sys.exit(3)
                qty_dec = q_parsed if (q_parsed is not None and q_parsed > Decimal("0")) else Decimal("1")
                py_tot = quantize_dec(ps_dec, dp)
                if py_tot <= Decimal("0"):
                    print(f"[FAIL] [INVALID_PROVISIONAL_SUM] Item '{mid}' provisional sum rounds to <= 0.", file=sys.stderr)
                    sys.exit(3)
                py_rate = quantize_dec(py_tot / qty_dec, rdp)
                rate_cell_val: Any = py_rate
                rate_font = FONT_INPUT
                if quantize_dec(qty_dec * py_rate, dp) == py_tot:
                    amt_cell_val: Any = f"=ROUND(G{idx}*H{idx},{dp})"
                else:
                    amt_cell_val = py_tot
            else:
                qty_dec = q_parsed if q_parsed is not None else Decimal("1")
                if qty_dec <= Decimal("0"):
                    print(
                        f"[FAIL] [INVALID_PROVISIONAL_SUM] Item '{mid}' has non-positive quantity without fixed provisional_sum_amount.",
                        file=sys.stderr,
                    )
                    sys.exit(3)
                raw_ur = item.get("dry_unit_rate") if item.get("dry_unit_rate") is not None else item.get("unit_rate")
                ur_dec = to_decimal(raw_ur)
                if ur_dec is None or ur_dec <= Decimal("0"):
                    print(
                        f"[FAIL] [INVALID_PROVISIONAL_SUM] Item '{mid}' missing positive provisional_sum_amount or unit_rate.",
                        file=sys.stderr,
                    )
                    sys.exit(3)
                py_rate = quantize_dec(ur_dec, rdp)
                py_tot = quantize_dec(qty_dec * py_rate, dp)
                if py_tot <= Decimal("0"):
                    print(f"[FAIL] [INVALID_PROVISIONAL_SUM] Item '{mid}' evaluates to <= 0.", file=sys.stderr)
                    sys.exit(3)
                rate_cell_val = py_rate
                rate_font = FONT_INPUT
                amt_cell_val = f"=ROUND(G{idx}*H{idx},{dp})"
        else:
            if use_fp_card:
                cr = card_row_map[mid]
                rate_cell_val = f"=Rate_Analysis_Cards!I{cr}"
                rate_font = FONT_LINK
                py_rate = card_rate_map[mid]
            else:
                raw_ur = (
                    item.get("dry_unit_rate")
                    if item.get("dry_unit_rate") is not None
                    else (
                        item.get("unit_rate")
                        if item.get("unit_rate") is not None
                        else item.get("subcontract_unit_rate")
                    )
                )
                ur_dec = to_decimal(raw_ur)
                confirmed_zero = bool(item.get("confirmed_zero_rate", False))
                if ur_dec is None or ur_dec < Decimal("0") or (ur_dec == Decimal("0") and not confirmed_zero):
                    print(
                        f"[FAIL] Zero-Blank Gate Blocked: item {mid} ({route}) missing positive unit_rate / subcontract_unit_rate.",
                        file=sys.stderr,
                    )
                    sys.exit(3)
                py_rate = quantize_dec(ur_dec, rdp)
                rate_cell_val = py_rate
                rate_font = FONT_INPUT

            if row_kind == "RATE_ONLY":
                raw_q = item.get("quantity")
                if raw_q is not None and str(raw_q).strip() != "" and to_decimal(raw_q) is None:
                    print(f"[FAIL] Invalid quantity token on RATE_ONLY item '{mid}': {raw_q!r}", file=sys.stderr)
                    sys.exit(3)
                qty_dec = Decimal("0")
                py_tot = zero_amt
                amt_cell_val = "=0"
            else:
                raw_q = item.get("quantity")
                if raw_q is None or (isinstance(raw_q, str) and raw_q.strip() == ""):
                    print(f"[FAIL] Zero-Blank Gate Blocked: measured item '{mid}' missing quantity.", file=sys.stderr)
                    sys.exit(3)
                q_parsed = to_decimal(raw_q)
                if q_parsed is None:
                    print(f"[FAIL] Invalid non-numeric quantity on item '{mid}': {raw_q!r}", file=sys.stderr)
                    sys.exit(3)
                qty_dec = q_parsed  # Exact Decimal("0") preserved when quantity == 0!
                py_tot = quantize_dec(qty_dec * py_rate, dp)
                amt_cell_val = f"=ROUND(G{idx}*H{idx},{dp})"

        grand_dec = quantize_dec(grand_dec + py_tot, dp)
        route_totals[route] = quantize_dec(route_totals[route] + py_tot, dp)
        computed_item_totals.append(
            {
                "master_boq_id": mid,
                "row_kind": row_kind,
                "item_code": item.get("item_code", ""),
                "description": item.get("description", ""),
                "cost_route": route,
                "quantity": str(qty_dec),
                "unit_rate": str(py_rate),
                "dry_unit_rate": str(py_rate),
                "total_dry_cost": str(py_tot),
            }
        )

        _append_row_safe_text(
            ws_boq,
            [
                mid,
                item.get("discipline", "General"),
                item.get("item_code", ""),
                item.get("description", ""),
                route,
                item.get("unit", "LS"),
                qty_dec,
                rate_cell_val,
                amt_cell_val,
                item.get("rfi_flag", ""),
            ],
            formula_cols={8, 9},
        )
        ws_boq.cell(idx, 7).number_format = "#,##0.00"
        ws_boq.cell(idx, 8).font = rate_font
        ws_boq.cell(idx, 8).number_format = rate_fmt
        ws_boq.cell(idx, 9).font = FONT_FORMULA if isinstance(amt_cell_val, str) and amt_cell_val.startswith("=") else FONT_INPUT
        ws_boq.cell(idx, 9).number_format = amt_fmt
        if route == "BUDGETARY_PLUG" or item.get("rfi_flag"):
            ws_boq.cell(idx, 5).fill = FILL_ALERT
            ws_boq.cell(idx, 10).fill = FILL_ALERT
        for c in range(1, len(boq_headers) + 1):
            ws_boq.cell(idx, c).border = GRID_BORDER

    last_boq = 1 + len(normalized_items)
    tot_boq_r = last_boq + 1
    _set_text_cell_safe(
        ws_boq,
        tot_boq_r,
        8,
        ui_labels.get("total_dry_cost_label", "TOTAL PROJECT DRY COST (Excl. Prelims & Margin)"),
    ).font = FONT_FORMULA_BOLD
    ws_boq.cell(tot_boq_r, 8).fill = FILL_SECTION
    ws_boq.cell(tot_boq_r, 9, f"=SUM(I2:I{last_boq})").font = FONT_FORMULA_BOLD
    ws_boq.cell(tot_boq_r, 9).fill = FILL_SECTION
    ws_boq.cell(tot_boq_r, 9).number_format = amt_fmt

    # 3. Populate Executive_Cost_Summary using SUMIF formulas over Dry_Cost_BOQ
    _append_row_safe_text(
        ws_sum,
        [
            ui_labels.get("sum_route", "Cost Component / Route"),
            ui_labels.get("sum_total", f"Total Dry Cost{cur_suf}"),
            ui_labels.get("sum_share", "% Share of Dry Cost"),
        ],
    )
    for c in range(1, 4):
        ws_sum.cell(1, c).font = FONT_HEADER
        ws_sum.cell(1, c).fill = FILL_NAVY
    routes_order = ["FIRST_PRINCIPLES", "SUBCONTRACT", "PROVISIONAL_SUM", "BUDGETARY_PLUG"]
    for i_r, r_key in enumerate(routes_order, start=2):
        _append_row_safe_text(
            ws_sum,
            [
                r_key,
                f'=SUMIF(Dry_Cost_BOQ!E2:E{last_boq}, "{r_key}", Dry_Cost_BOQ!I2:I{last_boq})',
                f"=IF($B$6>0, B{i_r}/$B$6, 0)",
            ],
            formula_cols={2, 3},
        )
        ws_sum.cell(i_r, 2).font = FONT_LINK
        ws_sum.cell(i_r, 2).number_format = amt_fmt
        ws_sum.cell(i_r, 3).number_format = "0.0%"
    _append_row_safe_text(
        ws_sum,
        [
            ui_labels.get("grand_total_label", "GRAND TOTAL DRY COST"),
            "=SUM(B2:B5)",
            "=SUM(C2:C5)",
        ],
        formula_cols={2, 3},
    )
    ws_sum.cell(6, 1).font = FONT_FORMULA_BOLD
    ws_sum.cell(6, 2).font = FONT_FORMULA_BOLD
    ws_sum.cell(6, 2).fill = FILL_BEST
    ws_sum.cell(6, 2).number_format = amt_fmt
    ws_sum.cell(6, 3).number_format = "0.0%"

    # 4. Populate Pareto_Top_Items (Top items cumulative >= 80% of Dry Cost)
    _append_row_safe_text(
        ws_pareto,
        [
            ui_labels.get("pareto_rank", "Rank"),
            ui_labels.get("pareto_id", "Master_BOQ_ID"),
            ui_labels.get("pareto_desc", "Description"),
            ui_labels.get("pareto_route", "Cost Route"),
            ui_labels.get("pareto_cost", f"Total Dry Cost{cur_suf}"),
            ui_labels.get("pareto_cum", "Cumulative %"),
        ],
    )
    for c in range(1, 7):
        ws_pareto.cell(1, c).font = FONT_HEADER
        ws_pareto.cell(1, c).fill = FILL_NAVY
    sorted_items = sorted(computed_item_totals, key=lambda x: Decimal(x["total_dry_cost"]), reverse=True)
    cum = Decimal("0")
    pareto_count = 0
    for rk, it in enumerate(sorted_items, start=1):
        val_d = Decimal(it["total_dry_cost"])
        cum += val_d
        share_dec = (cum / grand_dec) if grand_dec > Decimal("0") else Decimal("0")
        _append_row_safe_text(ws_pareto, [rk, it["master_boq_id"], it["description"], it["cost_route"], val_d, float(share_dec)])
        ws_pareto.cell(rk + 1, 5).number_format = amt_fmt
        ws_pareto.cell(rk + 1, 6).number_format = "0.0%"
        pareto_count += 1
        if share_dec >= Decimal("0.80"):
            break

    # 5. Populate Pricing_Assumptions
    _append_row_safe_text(
        ws_assump,
        [
            ui_labels.get("assump_ref", "Ref ID"),
            ui_labels.get("assump_link", "Linked BOQ / RFI"),
            ui_labels.get("assump_stmt", "Confirmed Commercial / Technical Pricing Qualification"),
        ],
    )
    for c in range(1, 4):
        ws_assump.cell(1, c).font = FONT_HEADER
        ws_assump.cell(1, c).fill = FILL_NAVY
    for a_i, assump in enumerate(assumptions, start=1):
        _append_row_safe_text(ws_assump, [f"QUAL-{a_i:02d}", assump.get("linked_ref", "General"), assump.get("statement", "")])

    for sheet in (ws_sum, ws_pareto, ws_boq, ws_cards, ws_assump):
        auto_fit_columns(sheet, rtl=rtl)

    recalc = _atomic_verify_and_save_workbook(wb, out_xlsx)

    if db_path and db_path.exists():
        db = TenderGraphDB(db_path)
        with db.conn:
            for it in computed_item_totals:
                target_stage = (
                    "PROVISIONAL_SUM"
                    if it["row_kind"] == "PROVISIONAL_SUM"
                    else ("RATE_ONLY" if it["row_kind"] == "RATE_ONLY" else "PRICED_DRY_COST")
                )
                db.conn.execute(
                    "UPDATE nodes SET unit_rate = ?, total_amount = ?, confidence_mode = ?, "
                    "tracking_stage = CASE WHEN tracking_stage IN ('PROVISIONAL_SUM', 'RATE_ONLY') THEN tracking_stage ELSE ? END "
                    "WHERE node_id = ?",
                    (
                        it["unit_rate"],
                        it["total_dry_cost"],
                        "PLUG_ESTIMATE" if it["cost_route"] == "BUDGETARY_PLUG" else "ENGINEER_CONFIRMED",
                        target_stage,
                        it["master_boq_id"],
                    ),
                )
        db.close()

    return {
        "status": "ok",
        "dry_cost_workbook": str(out_xlsx),
        "currency": currency,
        "currency_decimals": dp,
        "rate_decimals": rdp,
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
