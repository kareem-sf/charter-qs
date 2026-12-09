#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""Populate Main Contractor `RFQ_*.xlsx`/`.xlsm` Non-Destructively from Confirmed Subcontractor Dry-Cost Build-Ups."""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import sys
import tempfile
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import column_index_from_string, get_column_letter

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_core_math import (  # noqa: E402
    quantize_dec,
    resolve_currency_decimals,
    resolve_rate_decimals,
    to_decimal,
)
from qs_excel_engine import (  # noqa: E402
    extract_formula_str,
    parse_boq_with_schema,
    probe_workbook_structure,
    recalculate_and_verify_xlsx,
    resolve_uncached_cell,
)


def _col_idx(val: Any) -> int:
    if val is None or val == "":
        return 0
    if isinstance(val, int):
        return val
    s = str(val).strip()
    if s.isdigit():
        return int(s)
    return column_index_from_string(s)


def _is_verified_charterqs_rfq(wb_f: Any) -> bool:
    if "RFQ_BOQ_Pricing" not in wb_f.sheetnames:
        return False
    ws = wb_f["RFQ_BOQ_Pricing"]
    if (ws.max_column or 0) < 10:
        return False
    h1 = re.sub(r"[\s_-]+", " ", str(ws.cell(1, 1).value or "").lower()).strip()
    h5 = re.sub(r"[\s_-]+", " ", str(ws.cell(1, 5).value or "").lower()).strip()
    h6 = re.sub(r"[\s_-]+", " ", str(ws.cell(1, 6).value or "").lower()).strip()
    h7 = re.sub(r"[\s_-]+", " ", str(ws.cell(1, 7).value or "").lower()).strip()
    if h1 not in ("master id", "master boq id"):
        return False
    if not any(k in h5 for k in ("qty", "quantity", "كمي")):
        return False
    if not any(k in h6 for k in ("supply", "توريد")):
        return False
    if not any(k in h7 for k in ("install", "تركيب")):
        return False
    return True


def _select_schema(raw_sc: dict[str, Any], rfq_xlsx: Path) -> dict[str, Any]:
    excel_map = raw_sc.get("excel_schemas")
    if isinstance(excel_map, dict) and excel_map:
        if rfq_xlsx.name in excel_map:
            return excel_map[rfq_xlsx.name]
        first_sc = next(iter(excel_map.values()))
        if isinstance(first_sc, dict):
            return first_sc
    return raw_sc


def _parse_nonneg_dry_cost(q_item: dict[str, Any], field: str, item_ref: str) -> tuple[Decimal | None, bool]:
    if field not in q_item:
        return None, False
    raw = q_item.get(field)
    if raw is None:
        print(
            f"[FAIL] Zero-Assumption Gate: item '{item_ref}' has null '{field}'.",
            file=sys.stderr,
        )
        sys.exit(3)
    d = to_decimal(raw)
    if d is None or d < Decimal("0"):
        print(
            f"[FAIL] Zero-Assumption Gate: item '{item_ref}' has invalid or negative '{field}'={raw!r}.",
            file=sys.stderr,
        )
        sys.exit(3)
    return d, True


def _resolve_item_selling_rates(
    q_item: dict[str, Any],
    item_ref: str,
    *,
    is_split_cols: bool,
    mult: Decimal,
    rate_dp: int,
) -> tuple[Decimal | None, Decimal | None, Decimal | None]:
    """Validate dry costs & confirmed_zero_rate gate, returning (sup_sell, ins_sell, combined_sell)."""
    sup_dry, has_sup = _parse_nonneg_dry_cost(q_item, "supply_dry_cost", item_ref)
    ins_dry, has_ins = _parse_nonneg_dry_cost(q_item, "install_dry_cost", item_ref)
    unit_dry, has_unit = _parse_nonneg_dry_cost(q_item, "unit_dry_cost", item_ref)

    if is_split_cols:
        if not (has_sup and has_ins):
            print(
                f"[FAIL] Zero-Assumption Gate: split Supply/Install RFQ item '{item_ref}' requires explicit "
                "'supply_dry_cost' and 'install_dry_cost'.",
                file=sys.stderr,
            )
            sys.exit(3)
        assert sup_dry is not None and ins_dry is not None
        total_dry = sup_dry + ins_dry
        if total_dry == Decimal("0") and q_item.get("confirmed_zero_rate") is not True:
            print(
                f"[FAIL] [UNCONFIRMED_ZERO_QUOTE] Item '{item_ref}' has 0 total dry cost without "
                "'confirmed_zero_rate': true.",
                file=sys.stderr,
            )
            sys.exit(3)
        sup_sell = quantize_dec(sup_dry * mult, rate_dp)
        ins_sell = quantize_dec(ins_dry * mult, rate_dp)
        return sup_sell, ins_sell, sup_sell + ins_sell

    # Single combined rate_col mode
    if has_unit:
        assert unit_dry is not None
        total_dry = unit_dry
    elif has_sup and has_ins:
        assert sup_dry is not None and ins_dry is not None
        total_dry = sup_dry + ins_dry
    elif has_sup and not has_ins:
        assert sup_dry is not None
        total_dry = sup_dry
    elif has_ins and not has_sup:
        assert ins_dry is not None
        total_dry = ins_dry
    else:
        print(
            f"[FAIL] Zero-Assumption Gate: RFQ item '{item_ref}' requires 'unit_dry_cost' "
            "(or 'supply_dry_cost' + 'install_dry_cost').",
            file=sys.stderr,
        )
        sys.exit(3)

    if total_dry == Decimal("0") and q_item.get("confirmed_zero_rate") is not True:
        print(
            f"[FAIL] [UNCONFIRMED_ZERO_QUOTE] Item '{item_ref}' has 0 total dry cost without "
            "'confirmed_zero_rate': true.",
            file=sys.stderr,
        )
        sys.exit(3)
    comb_sell = quantize_dec(total_dry * mult, rate_dp)
    return None, None, comb_sell


def populate_rfq_quote(
    rfq_in: Path,
    quote_cfg_json: Path,
    rfq_out: Path,
    schema_json: Path | None = None,
) -> dict[str, Any]:
    cfg = json.loads(quote_cfg_json.read_text(encoding="utf-8-sig"))

    sc: dict[str, Any] | None = None
    if schema_json is not None:
        sc = _select_schema(json.loads(schema_json.read_text(encoding="utf-8-sig")), rfq_in)
    elif isinstance(cfg.get("rfq_schema"), dict):
        sc = _select_schema(cfg["rfq_schema"], rfq_in)

    currency_raw = cfg.get("currency") or (sc.get("currency") if sc else None)
    currency = str(currency_raw).strip().upper() if currency_raw is not None and str(currency_raw).strip() else None
    explicit_cdp = cfg.get("currency_decimals") if "currency_decimals" in cfg else (sc.get("currency_decimals") if sc else None)
    explicit_rdp = cfg.get("rate_decimals") if "rate_decimals" in cfg else (sc.get("rate_decimals") if sc else None)
    try:
        amt_dp = resolve_currency_decimals(currency, explicit_cdp)
        rate_dp = resolve_rate_decimals(amt_dp, explicit_rdp)
    except ValueError as exc:
        print(f"[FAIL] Invalid currency/rate decimals configuration: {exc}", file=sys.stderr)
        sys.exit(3)

    has_markup = "markup_pct" in cfg and cfg.get("markup_pct") is not None
    has_margin = "gross_margin_pct" in cfg and cfg.get("gross_margin_pct") is not None
    markup_pct = to_decimal(cfg.get("markup_pct")) if has_markup else None
    margin_pct = to_decimal(cfg.get("gross_margin_pct")) if has_margin else None
    if (has_markup and markup_pct is None) or (has_margin and margin_pct is None):
        print("[FAIL] Zero-Assumption Gate: markup_pct / gross_margin_pct must be valid numeric percentages.", file=sys.stderr)
        sys.exit(3)

    quotes_list: list[dict[str, Any]] = cfg.get("items") if isinstance(cfg.get("items"), list) else []
    if (markup_pct is None) == (margin_pct is None) or not quotes_list:
        print(
            "[FAIL] Zero-Assumption Gate: items and exactly one of markup_pct (on cost) or "
            "gross_margin_pct (on selling price) are required.",
            file=sys.stderr,
        )
        sys.exit(3)

    if markup_pct is not None:
        if markup_pct < Decimal("0"):
            print(f"[FAIL] markup_pct={markup_pct} must not be negative.", file=sys.stderr)
            sys.exit(3)
        pricing_basis = f"MARKUP_ON_COST {markup_pct}%"
        mult = Decimal("1") + (markup_pct / Decimal("100"))
    else:
        assert margin_pct is not None
        if not (Decimal("0") <= margin_pct < Decimal("100")):
            print(f"[FAIL] gross_margin_pct={margin_pct} must be at least 0 and below 100.", file=sys.stderr)
            sys.exit(3)
        pricing_basis = f"GROSS_MARGIN_ON_SELLING_PRICE {margin_pct}%"
        mult = Decimal("1") / (Decimal("1") - (margin_pct / Decimal("100")))

    # Index subcontractor quote entries by master_boq_id, (sheet, code), code, (sheet, row), and row
    q_by_master_id: dict[str, dict[str, Any]] = {}
    q_by_sheet_code: dict[tuple[str, str], dict[str, Any]] = {}
    q_by_code: dict[str, list[dict[str, Any]]] = {}
    q_by_sheet_row: dict[tuple[str, int], dict[str, Any]] = {}
    q_by_row: dict[int, list[dict[str, Any]]] = {}

    for idx_q, q_it in enumerate(quotes_list, start=1):
        if not isinstance(q_it, dict):
            print(f"[FAIL] Quote item #{idx_q} must be a JSON object.", file=sys.stderr)
            sys.exit(3)
        q_sheet = str(q_it.get("sheet_name") or "").strip()
        q_mid = str(q_it.get("master_boq_id") or "").strip()
        q_code = str(q_it.get("item_code") or q_it.get("code") or "").strip()
        q_row_raw = q_it.get("row_number")

        if q_mid:
            if q_mid in q_by_master_id:
                print(f"[FAIL] Duplicate master_boq_id '{q_mid}' in quote items.", file=sys.stderr)
                sys.exit(3)
            q_by_master_id[q_mid] = q_it
        if q_code:
            if q_sheet:
                q_by_sheet_code[(q_sheet, q_code)] = q_it
            q_by_code.setdefault(q_code, []).append(q_it)
        if q_row_raw is not None and not isinstance(q_row_raw, bool):
            try:
                r_int = int(str(q_row_raw).strip())
            except ValueError:
                print(f"[FAIL] Invalid row_number={q_row_raw!r} in quote item #{idx_q}.", file=sys.stderr)
                sys.exit(3)
            if q_sheet:
                q_by_sheet_row[(q_sheet, r_int)] = q_it
            q_by_row.setdefault(r_int, []).append(q_it)

    keep_vba = rfq_in.suffix.lower() == ".xlsm"
    wb_v = openpyxl.load_workbook(str(rfq_in), data_only=True)
    wb_f = openpyxl.load_workbook(str(rfq_in), data_only=False, keep_vba=keep_vba)

    # Plan all target cell writes BEFORE modifying the staged copy
    # Tuple: (sheet_name, row_num, qty_dec, sup_col, ins_col, rate_col, brand_col, notes_col, q_item, item_ref)
    planned_targets: list[tuple[str, int, Decimal, int, int, int, int, int, dict[str, Any], str]] = []
    unquoted: list[str] = []

    try:
        if sc is None:
            if not _is_verified_charterqs_rfq(wb_f):
                print(
                    f"[FAIL] [AGENT_SCHEMA_REQUIRED] Refusing blind overwrite of columns 6/7/10 on non-CharterQS "
                    f"RFQ workbook '{rfq_in.name}'. Run with --probe-only and supply --schema-json.",
                    file=sys.stderr,
                )
                sys.exit(3)

            ws_f = wb_f["RFQ_BOQ_Pricing"]
            for r in range(2, (ws_f.max_row or 0) + 1):
                mid_val = resolve_uncached_cell(wb_v, wb_f, "RFQ_BOQ_Pricing", r, 1)
                mid = str(mid_val or "").strip()
                if not mid:
                    continue
                qty_raw = resolve_uncached_cell(wb_v, wb_f, "RFQ_BOQ_Pricing", r, 5)
                qty_dec = to_decimal(qty_raw) or Decimal("0")
                q_item = q_by_master_id.get(mid)
                if q_item is None:
                    unquoted.append(mid)
                    continue
                planned_targets.append(("RFQ_BOQ_Pricing", r, qty_dec, 6, 7, 0, 10, 0, q_item, mid))
        else:
            raw_boq_specs: list[dict[str, Any]] = list(sc.get("boq_sheets") or [])
            if not raw_boq_specs:
                for s_entry in sc.get("sheets") or []:
                    if isinstance(s_entry, dict) and str(s_entry.get("sheet_role", "BOQ_BILL")).upper() == "BOQ_BILL":
                        raw_boq_specs.append(s_entry)
            if not raw_boq_specs:
                print(
                    "[FAIL] [AGENT_SCHEMA_REQUIRED] Schema must specify at least one BOQ pricing sheet.",
                    file=sys.stderr,
                )
                sys.exit(3)

            norm_boq_sheets: list[dict[str, Any]] = []
            col_meta_by_sheet: dict[str, dict[str, int]] = {}
            for bs in raw_boq_specs:
                sname = str(bs.get("sheet_name") or "").strip()
                if not sname or sname not in wb_f.sheetnames:
                    print(f"[FAIL] Sheet '{sname}' in schema not found in '{rfq_in.name}'.", file=sys.stderr)
                    sys.exit(3)
                raw_cols = dict(bs.get("columns") or {})
                mid_c = _col_idx(raw_cols.get("master_id_col", bs.get("master_id_col", 0)))
                code_c = _col_idx(raw_cols.get("code_col", bs.get("code_col", 0)))
                desc_c = _col_idx(raw_cols.get("description_col", bs.get("description_col", 0)))
                unit_c = _col_idx(raw_cols.get("unit_col", bs.get("unit_col", 0)))
                qty_c = _col_idx(raw_cols.get("qty_col", bs.get("qty_col", 0)))
                sup_c = _col_idx(raw_cols.get("supply_rate_col", bs.get("supply_rate_col", 0)))
                ins_c = _col_idx(raw_cols.get("install_rate_col", bs.get("install_rate_col", 0)))
                rate_c = _col_idx(raw_cols.get("rate_col", bs.get("rate_col", 0)))
                amt_c = _col_idx(raw_cols.get("amount_col", bs.get("amount_col", 0)))
                brand_c = _col_idx(raw_cols.get("brand_col", bs.get("brand_col", 0)))
                notes_c = _col_idx(raw_cols.get("notes_col", raw_cols.get("remarks_col", bs.get("notes_col", 0))))

                has_split = sup_c > 0 and ins_c > 0
                has_single = rate_c > 0 and not has_split
                if not (has_split or has_single) or ((sup_c > 0) != (ins_c > 0)):
                    print(
                        f"[FAIL] Sheet '{sname}' schema must define either both ('supply_rate_col' + 'install_rate_col') "
                        "or a single 'rate_col'.",
                        file=sys.stderr,
                    )
                    sys.exit(3)

                col_meta_by_sheet[sname] = {
                    "mid_c": mid_c,
                    "sup_c": sup_c,
                    "ins_c": ins_c,
                    "rate_c": rate_c,
                    "brand_c": brand_c,
                    "notes_c": notes_c,
                }
                norm_boq_sheets.append({
                    **bs,
                    "sheet_name": sname,
                    "sheet_role": "BOQ_BILL",
                    "columns": {
                        **raw_cols,
                        "code_col": code_c if code_c > 0 else mid_c,
                        "description_col": desc_c,
                        "unit_col": unit_c,
                        "qty_col": qty_c,
                        "rate_col": rate_c if has_single else sup_c,
                        "amount_col": amt_c,
                    },
                })

            boq_contract = {
                "currency": currency,
                "currency_decimals": amt_dp,
                "sheets": norm_boq_sheets,
            }
            rep = parse_boq_with_schema(rfq_in, boq_contract, include_hidden_rows=False)
            single_sheet_mode = len(norm_boq_sheets) == 1

            for row in rep.rows:
                if row.row_kind not in ("MEASURED_ITEM", "RATE_ONLY"):
                    continue
                cmeta = col_meta_by_sheet[row.sheet_name]
                explicit_mid = (
                    str(resolve_uncached_cell(wb_v, wb_f, row.sheet_name, row.row_number, cmeta["mid_c"]) or "").strip()
                    if cmeta["mid_c"] > 0
                    else ""
                )
                item_ref = explicit_mid or row.item_code or row.master_boq_id
                qty_dec = (to_decimal(row.quantity) or Decimal("0")) if row.quantity is not None else Decimal("0")

                q_item: dict[str, Any] | None = None
                if explicit_mid and explicit_mid in q_by_master_id:
                    q_item = q_by_master_id[explicit_mid]
                elif row.master_boq_id in q_by_master_id:
                    q_item = q_by_master_id[row.master_boq_id]
                elif row.item_code and (row.sheet_name, row.item_code) in q_by_sheet_code:
                    q_item = q_by_sheet_code[(row.sheet_name, row.item_code)]
                elif row.item_code and row.item_code in q_by_master_id:
                    q_item = q_by_master_id[row.item_code]
                elif row.item_code and len(q_by_code.get(row.item_code, [])) == 1:
                    q_item = q_by_code[row.item_code][0]
                elif (row.sheet_name, row.row_number) in q_by_sheet_row:
                    q_item = q_by_sheet_row[(row.sheet_name, row.row_number)]
                elif single_sheet_mode and len(q_by_row.get(row.row_number, [])) == 1:
                    q_item = q_by_row[row.row_number][0]

                if q_item is None:
                    unquoted.append(item_ref)
                    continue

                planned_targets.append(
                    (
                        row.sheet_name,
                        row.row_number,
                        qty_dec,
                        cmeta["sup_c"],
                        cmeta["ins_c"],
                        cmeta["rate_c"],
                        cmeta["brand_c"],
                        cmeta["notes_c"],
                        q_item,
                        item_ref,
                    )
                )
    finally:
        wb_v.close()
        wb_f.close()

    if unquoted:
        print(
            f"[FAIL] Zero-Blank Subcontractor Gate: {len(unquoted)} RFQ items unpriced: {unquoted[:10]}",
            file=sys.stderr,
        )
        sys.exit(3)

    if not planned_targets:
        print("[FAIL] Zero actionable RFQ items matched in workbook.", file=sys.stderr)
        sys.exit(3)

    # Validate dry costs & compute exact selling rates upfront before staging file writes
    validated_writes: list[
        tuple[str, int, Decimal, int, int, int, int, int, Decimal | None, Decimal | None, Decimal, dict[str, Any]]
    ] = []
    seen_row_coords: set[tuple[str, int]] = set()

    for sname, r_num, qty_dec, sup_c, ins_c, rate_c, brand_c, notes_c, q_item, item_ref in planned_targets:
        if (sname, r_num) in seen_row_coords:
            print(f"[FAIL] Duplicate target row write {sname}!R{r_num}.", file=sys.stderr)
            sys.exit(3)
        seen_row_coords.add((sname, r_num))
        is_split = sup_c > 0 and ins_c > 0
        sup_sell, ins_sell, comb_sell = _resolve_item_selling_rates(
            q_item, item_ref, is_split_cols=is_split, mult=mult, rate_dp=rate_dp
        )
        assert comb_sell is not None
        validated_writes.append(
            (sname, r_num, qty_dec, sup_c, ins_c, rate_c, brand_c, notes_c, sup_sell, ins_sell, comb_sell, q_item)
        )

    grand_offer = Decimal("0")
    filled = 0

    with tempfile.TemporaryDirectory() as stage_dir:
        staged_path = Path(stage_dir) / rfq_out.name
        shutil.copy2(rfq_in, staged_path)

        wb_edit = openpyxl.load_workbook(str(staged_path), data_only=False, keep_vba=keep_vba)
        written_cells: set[tuple[str, int, int]] = set()

        try:
            for (
                sname,
                r_num,
                qty_dec,
                sup_c,
                ins_c,
                rate_c,
                brand_c,
                notes_c,
                sup_sell,
                ins_sell,
                comb_sell,
                q_item,
            ) in validated_writes:
                ws = wb_edit[sname]
                if sup_c > 0 and ins_c > 0:
                    c_sup = ws.cell(r_num, sup_c)
                    c_ins = ws.cell(r_num, ins_c)
                    if isinstance(c_sup, MergedCell) or isinstance(c_ins, MergedCell):
                        print(
                            f"[FAIL] Target rate cell on {sname}!R{r_num} is a non-anchor MergedCell.",
                            file=sys.stderr,
                        )
                        sys.exit(3)
                    c_sup.value = sup_sell
                    c_ins.value = ins_sell
                    written_cells.add((sname, r_num, sup_c))
                    written_cells.add((sname, r_num, ins_c))
                else:
                    c_rate = ws.cell(r_num, rate_c)
                    if isinstance(c_rate, MergedCell):
                        print(
                            f"[FAIL] Target rate cell on {sname}!R{r_num} is a non-anchor MergedCell.",
                            file=sys.stderr,
                        )
                        sys.exit(3)
                    c_rate.value = comb_sell
                    written_cells.add((sname, r_num, rate_c))

                brand_txt = str(q_item.get("proposed_brand") or "").strip()
                if brand_c > 0 and brand_txt:
                    c_br = ws.cell(r_num, brand_c)
                    if not isinstance(c_br, MergedCell):
                        c_br.value = brand_txt
                        if brand_txt.startswith("="):
                            c_br.data_type = "s"
                        written_cells.add((sname, r_num, brand_c))

                notes_txt = str(q_item.get("notes") or q_item.get("remarks") or "").strip()
                if notes_c > 0 and notes_txt and notes_c != brand_c:
                    c_nt = ws.cell(r_num, notes_c)
                    if not isinstance(c_nt, MergedCell):
                        c_nt.value = notes_txt
                        if notes_txt.startswith("="):
                            c_nt.data_type = "s"
                        written_cells.add((sname, r_num, notes_c))

                grand_offer += quantize_dec(qty_dec * comb_sell, amt_dp)
                filled += 1

            wb_edit.save(str(staged_path))
        finally:
            wb_edit.close()

        # Cell-by-cell Zero-Mutation Integrity Audit across ALL sheets (visible & hidden)
        wb_orig_chk = openpyxl.load_workbook(str(rfq_in), data_only=False, keep_vba=keep_vba)
        wb_new_chk = openpyxl.load_workbook(str(staged_path), data_only=False, keep_vba=keep_vba)
        mutated_non_target: list[str] = []
        try:
            if wb_orig_chk.sheetnames != wb_new_chk.sheetnames:
                mutated_non_target.append("WORKBOOK_SHEETNAMES_ALTERED")
            else:
                for sname in wb_orig_chk.sheetnames:
                    ws_o = wb_orig_chk[sname]
                    ws_n = wb_new_chk[sname]
                    max_rr = max(ws_o.max_row or 0, ws_n.max_row or 0)
                    max_cc = max(ws_o.max_column or 0, ws_n.max_column or 0)
                    if max_rr == 0 or max_cc == 0:
                        continue
                    for rr, (o_row, n_row) in enumerate(
                        zip(
                            ws_o.iter_rows(min_row=1, max_row=max_rr, max_col=max_cc, values_only=True),
                            ws_n.iter_rows(min_row=1, max_row=max_rr, max_col=max_cc, values_only=True),
                        ),
                        start=1,
                    ):
                        for cc, (vo, vn) in enumerate(zip(o_row, n_row), start=1):
                            if (sname, rr, cc) in written_cells:
                                continue
                            fo, fn = extract_formula_str(vo), extract_formula_str(vn)
                            if (fo or fn) and fo == fn:
                                continue
                            if vo != vn:
                                mutated_non_target.append(
                                    f"{sname}!{get_column_letter(cc)}{rr}: {vo!r} -> {vn!r}"
                                )
        finally:
            wb_orig_chk.close()
            wb_new_chk.close()

        if mutated_non_target:
            print(
                f"[FAIL] [RFQ_ZERO_MUTATION_VIOLATION] Non-target cells were altered: {mutated_non_target[:5]}",
                file=sys.stderr,
            )
            sys.exit(3)

        recalc = recalculate_and_verify_xlsx(staged_path, visible_only=True)
        if recalc.get("status") != "ok":
            print(
                f"[FAIL] Formula verification failed on priced RFQ '{rfq_out}': {recalc}",
                file=sys.stderr,
            )
            sys.exit(3)

        rfq_out.parent.mkdir(parents=True, exist_ok=True)
        tmp_commit = rfq_out.parent / f".{rfq_out.name}.{os.getpid()}.tmp"
        shutil.copy2(staged_path, tmp_commit)
        os.replace(tmp_commit, rfq_out)

    grand_offer = quantize_dec(grand_offer, amt_dp)

    return {
        "status": "ok",
        "priced_rfq_workbook": str(rfq_out),
        "currency": currency,
        "currency_decimals": amt_dp,
        "rate_decimals": rate_dp,
        "items_quoted": filled,
        "mutated_non_target_cells_count": 0,
        "pricing_basis": pricing_basis,
        "total_quotation_excl_tax": str(grand_offer),
        "formula_verification": recalc,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Fill Main Contractor RFQ workbook non-destructively.")
    parser.add_argument("--rfq-in", required=True, help="Path to Main Contractor RFQ .xlsx/.xlsm")
    parser.add_argument("--probe-only", action="store_true", help="Pass 1 structural X-ray of external RFQ workbook")
    parser.add_argument("--quote-json", help="Subcontractor dry-cost build-up & markup/margin JSON")
    parser.add_argument("--schema-json", help="Optional RFQ schema JSON for external Main Contractor RFQs")
    parser.add_argument("--out", help="Output path for priced RFQ .xlsx/.xlsm")
    args = parser.parse_args()

    rfq_in_path = Path(args.rfq_in)
    if args.probe_only:
        print(json.dumps(probe_workbook_structure(rfq_in_path), ensure_ascii=False, indent=2))
        return

    if not args.quote_json or not args.out:
        parser.error("the following arguments are required when not --probe-only: --quote-json, --out")

    res = populate_rfq_quote(
        rfq_in_path,
        Path(args.quote_json),
        Path(args.out),
        Path(args.schema_json) if args.schema_json else None,
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
