#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""Extract Returned Subcontractor RFQ `.xlsx` Workbooks & Arbitrary External Vendor Quotes.

Supports:
1. `--probe-only --rfq <xlsx>`: Pass-1 Zero-Hardcode structural X-ray (`probe_workbook_structure`).
2. CharterQS `RFQ_BOQ_Pricing` round-trip extraction (verifying header structure; exits `3` with
   `[AGENT_SCHEMA_REQUIRED]` if `RFQ_BOQ_Pricing` is absent and `--schema-json` was not provided).
3. `--schema-json <path>`: Schema-bound extraction from ANY external vendor quotation workbook layout.
4. Uncached formula evaluation (`resolve_uncached_cell`), blank vs explicit `0.00` rate preservation,
   Col-8 combined-rate overwrite protection, duplicate `master_boq_id` & omitted baseline row detection,
   and strict Zero-Assumption FX/VAT omission unless explicitly supplied on CLI or schema.
"""

from __future__ import annotations

import argparse
import json
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_core_math import to_decimal  # noqa: E402
from qs_excel_engine import (  # noqa: E402
    extract_formula_str,
    probe_workbook_structure,
    resolve_uncached_cell,
)


def _col_idx(raw_col: Any) -> int:
    if raw_col is None or raw_col == "" or isinstance(raw_col, bool):
        return 0
    if isinstance(raw_col, int):
        return max(0, raw_col)
    s = str(raw_col).strip()
    if not s:
        return 0
    if s.isdigit():
        return int(s)
    if s.isalpha():
        return column_index_from_string(s)
    return 0


def _norm_ws(text: Any) -> str:
    return " ".join(str(text or "").split())


def _norm_unit(text: Any) -> str:
    return "".join(str(text or "").lower().split())


def _is_cell_blank(ws_v: Any, ws_f: Any, r: int, c: int) -> bool:
    if c <= 0:
        return True
    fv = ws_f.cell(r, c).value
    vv = ws_v.cell(r, c).value
    f_empty = fv is None or (isinstance(fv, str) and fv.strip() == "")
    v_empty = vv is None or (isinstance(vv, str) and vv.strip() == "")
    return f_empty and v_empty


def _load_baseline_from_rfq(master_rfq_xlsx: Path) -> list[dict[str, Any]]:
    if not master_rfq_xlsx.exists():
        print(f"[FAIL] Baseline RFQ file not found: {master_rfq_xlsx}", file=sys.stderr)
        sys.exit(2)
    wb_v = openpyxl.load_workbook(str(master_rfq_xlsx), data_only=True)
    wb_f = openpyxl.load_workbook(str(master_rfq_xlsx), data_only=False)
    if "RFQ_BOQ_Pricing" not in wb_v.sheetnames:
        wb_v.close()
        wb_f.close()
        print(f"[FAIL] Baseline RFQ '{master_rfq_xlsx.name}' missing 'RFQ_BOQ_Pricing' sheet.", file=sys.stderr)
        sys.exit(2)
    ws_v = wb_v["RFQ_BOQ_Pricing"]
    boq_items: list[dict[str, Any]] = []
    for r in range(2, ws_v.max_row + 1):
        mid_val = resolve_uncached_cell(wb_v, wb_f, "RFQ_BOQ_Pricing", r, 1)
        mid = str(mid_val or "").strip()
        if not mid:
            continue
        code = str(resolve_uncached_cell(wb_v, wb_f, "RFQ_BOQ_Pricing", r, 2) or "").strip()
        desc = str(resolve_uncached_cell(wb_v, wb_f, "RFQ_BOQ_Pricing", r, 3) or "").strip()
        unit = str(resolve_uncached_cell(wb_v, wb_f, "RFQ_BOQ_Pricing", r, 4) or "").strip()
        qty_raw = resolve_uncached_cell(wb_v, wb_f, "RFQ_BOQ_Pricing", r, 5)
        qty = to_decimal(qty_raw)
        if qty is None:
            continue
        boq_items.append(
            {
                "master_boq_id": mid,
                "item_code": code,
                "description": desc,
                "unit": unit,
                "quantity": str(qty),
            }
        )
    wb_v.close()
    wb_f.close()
    return boq_items


def _load_baseline_from_json(baseline_json: Path) -> list[dict[str, Any]]:
    if not baseline_json.exists():
        print(f"[FAIL] Baseline JSON file not found: {baseline_json}", file=sys.stderr)
        sys.exit(2)
    raw = json.loads(baseline_json.read_text(encoding="utf-8-sig"))
    if isinstance(raw, list):
        src_rows = raw
    elif isinstance(raw, dict):
        src_rows = raw.get("boq_items") or raw.get("rows") or raw.get("boq_cost_items") or []
    else:
        src_rows = []

    boq_items: list[dict[str, Any]] = []
    for row in src_rows:
        if not isinstance(row, dict):
            continue
        rk = str(row.get("row_kind") or "MEASURED_ITEM").upper()
        if rk not in ("MEASURED_ITEM", "RATE_ONLY"):
            continue
        mid = str(row.get("master_boq_id") or "").strip()
        if not mid:
            continue
        qty_d = to_decimal(row.get("quantity"))
        qty_str = str(qty_d) if qty_d is not None else "0"
        desc = str(
            row.get("description")
            or row.get("full_inherited_description")
            or row.get("raw_description")
            or ""
        ).strip()
        boq_items.append(
            {
                "master_boq_id": mid,
                "item_code": str(row.get("item_code") or "").strip(),
                "description": desc,
                "unit": str(row.get("unit") or "").strip(),
                "quantity": qty_str,
            }
        )
    return boq_items


def _resolve_vendor_sheet_specs(
    wb_v: Any,
    v_name: str,
    v_path: Path,
    raw_schema: dict[str, Any] | None,
) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    if raw_schema is None:
        if "RFQ_BOQ_Pricing" not in wb_v.sheetnames:
            print(
                f"[FAIL] [AGENT_SCHEMA_REQUIRED] Vendor workbook '{v_path.name}' lacks CharterQS "
                f"'RFQ_BOQ_Pricing' sheet. Run `--probe-only --rfq \"{v_path}\"` and pass `--schema-json`.",
                file=sys.stderr,
            )
            sys.exit(3)
        ws_chk = wb_v["RFQ_BOQ_Pricing"]
        non_empty_hdrs = sum(
            1
            for cc in range(1, min(11, (ws_chk.max_column or 0) + 1))
            if ws_chk.cell(1, cc).value is not None and str(ws_chk.cell(1, cc).value).strip() != ""
        )
        col1_hdr = str(ws_chk.cell(1, 1).value or "").strip()
        if (ws_chk.max_column or 0) < 8 or not col1_hdr or non_empty_hdrs < 6:
            print(
                f"[FAIL] [AGENT_SCHEMA_REQUIRED] Sheet 'RFQ_BOQ_Pricing' in '{v_path.name}' does not match "
                f"CharterQS RFQ header structure. Run `--probe-only --rfq \"{v_path}\"` and pass `--schema-json`.",
                file=sys.stderr,
            )
            sys.exit(3)
        return (
            [
                {
                    "sheet_name": "RFQ_BOQ_Pricing",
                    "data_start_row": 2,
                    "data_end_row": None,
                    "master_id_col": 1,
                    "code_col": 2,
                    "description_col": 3,
                    "unit_col": 4,
                    "qty_col": 5,
                    "supply_rate_col": 6,
                    "install_rate_col": 7,
                    "rate_col": 8,
                    "amount_col": 9,
                    "brand_col": 10,
                    "notes_col": 0,
                    "decimal_comma_mode": "auto",
                    "subtotal_phrases": ["total package", "grand total", "sub-total", "subtotal"],
                }
            ],
            {},
        )

    v_schema = (
        (raw_schema.get("vendor_schemas") or {}).get(v_name)
        or (raw_schema.get("excel_schemas") or {}).get(v_path.name)
        or raw_schema
    )
    raw_sheets = v_schema.get("sheets")
    if isinstance(raw_sheets, list) and raw_sheets:
        sheet_entries = raw_sheets
    else:
        default_sname = v_schema.get("sheet_name")
        if not default_sname:
            vis = [s for s in wb_v.sheetnames if wb_v[s].sheet_state == "visible"]
            default_sname = vis[0] if vis else wb_v.sheetnames[0]
        sheet_entries = [{**v_schema, "sheet_name": default_sname}]

    normalized_specs: list[dict[str, Any]] = []
    for entry in sheet_entries:
        sname = str(entry.get("sheet_name") or "").strip()
        if sname not in wb_v.sheetnames:
            print(
                f"[FAIL] [AGENT_SCHEMA_REQUIRED] Sheet '{sname}' from --schema-json not found in '{v_path.name}'.",
                file=sys.stderr,
            )
            sys.exit(3)
        cols = entry.get("columns") or {}

        def _pick(*keys: str) -> int:
            for k in keys:
                val = entry.get(k) if entry.get(k) is not None else cols.get(k)
                idx = _col_idx(val)
                if idx > 0:
                    return idx
            return 0

        mid_c = _pick("master_id_col", "master_boq_id_col", "id_col")
        code_c = _pick("code_col", "item_code_col")
        desc_c = _pick("description_col", "desc_col")
        unit_c = _pick("unit_col")
        qty_c = _pick("qty_col", "quantity_col")
        sup_c = _pick("supply_rate_col", "supply_col")
        ins_c = _pick("install_rate_col", "install_col")
        rate_c = _pick("rate_col", "unit_rate_col", "combined_rate_col")
        amt_c = _pick("amount_col", "total_col")
        brand_c = _pick("brand_col", "proposed_brand_col")
        notes_c = _pick("notes_col", "remarks_col")

        if (mid_c <= 0 and code_c <= 0 and desc_c <= 0) or (rate_c <= 0 and sup_c <= 0 and ins_c <= 0):
            print(
                f"[FAIL] [AGENT_SCHEMA_REQUIRED] Schema for '{v_path.name}' sheet '{sname}' must map at least "
                "an identifier column (master_id_col / code_col / description_col) and a pricing column "
                "(rate_col or supply_rate_col / install_rate_col).",
                file=sys.stderr,
            )
            sys.exit(3)

        sem = entry.get("row_semantics") or v_schema.get("row_semantics") or {}
        dec_mode = str(
            entry.get("decimal_comma_mode")
            or sem.get("decimal_comma_mode")
            or v_schema.get("decimal_comma_mode")
            or "auto"
        ).lower()
        sub_phrases = [
            str(x).strip().lower()
            for x in (
                entry.get("subtotal_phrases")
                or sem.get("subtotal_phrases")
                or ["total package", "grand total", "sub-total", "subtotal"]
            )
            if str(x).strip()
        ]

        normalized_specs.append(
            {
                "sheet_name": sname,
                "data_start_row": int(entry.get("data_start_row") or 2),
                "data_end_row": int(entry["data_end_row"]) if entry.get("data_end_row") else None,
                "master_id_col": mid_c,
                "code_col": code_c,
                "description_col": desc_c,
                "unit_col": unit_c,
                "qty_col": qty_c,
                "supply_rate_col": sup_c,
                "install_rate_col": ins_c,
                "rate_col": rate_c,
                "amount_col": amt_c,
                "brand_col": brand_c,
                "notes_col": notes_c,
                "decimal_comma_mode": dec_mode,
                "subtotal_phrases": sub_phrases,
            }
        )

    return normalized_specs, v_schema


def extract_quotes(
    vendor_files: list[tuple[str, Path]],
    master_rfq_xlsx: Path | None = None,
    baseline_json: Path | None = None,
    schema_json: Path | None = None,
    package_code: str | None = None,
    plug_strategy: str | None = None,
    base_currency: str | None = None,
    cli_currency: str | None = None,
    cli_fx_to_base: str | None = None,
    cli_prices_include_vat: bool | None = None,
    cli_vat_rate_pct: str | None = None,
) -> dict[str, Any]:
    raw_schema: dict[str, Any] | None = None
    if schema_json is not None:
        if not schema_json.exists():
            print(f"[FAIL] Schema JSON file not found: {schema_json}", file=sys.stderr)
            sys.exit(2)
        raw_schema = json.loads(schema_json.read_text(encoding="utf-8-sig"))

    boq_items: list[dict[str, Any]] = []
    if master_rfq_xlsx is not None:
        boq_items = _load_baseline_from_rfq(master_rfq_xlsx)
    elif baseline_json is not None:
        boq_items = _load_baseline_from_json(baseline_json)

    has_explicit_baseline = bool(boq_items)
    baseline_by_id: dict[str, dict[str, Any]] = {b["master_boq_id"]: b for b in boq_items}
    code_counts: dict[str, int] = {}
    for b in boq_items:
        c_key = b["item_code"].strip().casefold()
        if c_key:
            code_counts[c_key] = code_counts.get(c_key, 0) + 1
    baseline_by_unique_code: dict[str, dict[str, Any]] = {
        b["item_code"].strip().casefold(): b
        for b in boq_items
        if b["item_code"].strip() and code_counts.get(b["item_code"].strip().casefold()) == 1
    }

    synthesized_items_by_id: dict[str, dict[str, Any]] = {}
    bidders: list[dict[str, Any]] = []
    stealth_tampering_log: list[dict[str, Any]] = []
    duplicate_id_alerts: list[dict[str, Any]] = []
    omitted_baseline_items: list[dict[str, Any]] = []

    for v_name, v_path in vendor_files:
        if not v_path.exists():
            print(f"[FAIL] Vendor workbook not found: {v_path}", file=sys.stderr)
            sys.exit(2)

        wb_v = openpyxl.load_workbook(str(v_path), data_only=True)
        wb_f = openpyxl.load_workbook(str(v_path), data_only=False)
        try:
            sheet_specs, v_meta = _resolve_vendor_sheet_specs(wb_v, v_name, v_path, raw_schema)
            quoted_items: list[dict[str, Any]] = []
            seen_ids_for_vendor: dict[str, str] = {}

            for spec in sheet_specs:
                sname = spec["sheet_name"]
                ws_v = wb_v[sname]
                ws_f = wb_f[sname]
                max_r = max(ws_v.max_row or 0, ws_f.max_row or 0)
                start_r = spec["data_start_row"]
                end_r = min(max_r, spec["data_end_row"]) if spec["data_end_row"] else max_r
                dec_mode = spec["decimal_comma_mode"]

                mid_c = spec["master_id_col"]
                code_c = spec["code_col"]
                desc_c = spec["description_col"]
                unit_c = spec["unit_col"]
                qty_c = spec["qty_col"]
                sup_c = spec["supply_rate_col"]
                ins_c = spec["install_rate_col"]
                rate_c = spec["rate_col"]
                amt_c = spec["amount_col"]
                brand_c = spec["brand_col"]
                notes_c = spec["notes_col"]

                sup_let = get_column_letter(sup_c) if sup_c > 0 else ""
                ins_let = get_column_letter(ins_c) if ins_c > 0 else ""

                for r in range(start_r, end_r + 1):
                    raw_mid = (
                        str(resolve_uncached_cell(wb_v, wb_f, sname, r, mid_c) or "").strip()
                        if mid_c > 0
                        else ""
                    )
                    raw_code = (
                        str(resolve_uncached_cell(wb_v, wb_f, sname, r, code_c) or "").strip()
                        if code_c > 0
                        else ""
                    )
                    v_desc = (
                        str(resolve_uncached_cell(wb_v, wb_f, sname, r, desc_c) or "").strip()
                        if desc_c > 0
                        else ""
                    )
                    v_unit = (
                        str(resolve_uncached_cell(wb_v, wb_f, sname, r, unit_c) or "").strip()
                        if unit_c > 0
                        else ""
                    )
                    v_qty = (
                        to_decimal(
                            resolve_uncached_cell(wb_v, wb_f, sname, r, qty_c),
                            decimal_comma_mode=dec_mode,
                        )
                        if qty_c > 0
                        else None
                    )

                    # Match or synthesize master_boq_id
                    mid = ""
                    if has_explicit_baseline:
                        if raw_mid and raw_mid in baseline_by_id:
                            mid = raw_mid
                        elif raw_code and raw_code.casefold() in baseline_by_unique_code:
                            mid = baseline_by_unique_code[raw_code.casefold()]["master_boq_id"]
                        elif raw_mid and raw_mid.casefold() in baseline_by_unique_code:
                            mid = baseline_by_unique_code[raw_mid.casefold()]["master_boq_id"]
                        else:
                            continue
                    else:
                        if not raw_mid and not raw_code and not v_desc:
                            continue
                        probe_low = f"{raw_mid} {raw_code} {v_desc}".strip().lower()
                        if v_qty is None and not v_unit and any(sp in probe_low for sp in spec["subtotal_phrases"]):
                            continue
                        mid = raw_mid or (f"EXT-{raw_code}" if raw_code else f"EXT-{sname}-R{r:04d}")

                    locator = f"{sname}!R{r}"
                    if mid in seen_ids_for_vendor:
                        duplicate_id_alerts.append(
                            {
                                "bidder": v_name,
                                "master_boq_id": mid,
                                "first_row": seen_ids_for_vendor[mid],
                                "duplicate_row": locator,
                            }
                        )
                    else:
                        seen_ids_for_vendor[mid] = locator

                    base = baseline_by_id.get(mid)
                    if base is not None:
                        if unit_c > 0 and _norm_unit(v_unit) != _norm_unit(base["unit"]):
                            stealth_tampering_log.append(
                                {
                                    "bidder": v_name,
                                    "master_boq_id": mid,
                                    "type": "UNIT_TAMPERED",
                                    "baseline": base["unit"],
                                    "vendor": v_unit,
                                }
                            )
                        if desc_c > 0 and _norm_ws(v_desc) != _norm_ws(base["description"]):
                            stealth_tampering_log.append(
                                {
                                    "bidder": v_name,
                                    "master_boq_id": mid,
                                    "type": "DESCRIPTION_TAMPERED",
                                }
                            )
                        if qty_c > 0 and v_qty is not None and abs(v_qty - Decimal(base["quantity"])) > Decimal("0.0001"):
                            stealth_tampering_log.append(
                                {
                                    "bidder": v_name,
                                    "master_boq_id": mid,
                                    "type": "QTY_TAMPERED",
                                    "baseline": base["quantity"],
                                    "vendor": str(v_qty),
                                }
                            )

                    sup_blank = _is_cell_blank(ws_v, ws_f, r, sup_c)
                    ins_blank = _is_cell_blank(ws_v, ws_f, r, ins_c)
                    comb_blank = _is_cell_blank(ws_v, ws_f, r, rate_c)

                    sup_dec = (
                        to_decimal(
                            resolve_uncached_cell(wb_v, wb_f, sname, r, sup_c),
                            decimal_comma_mode=dec_mode,
                        )
                        if (sup_c > 0 and not sup_blank)
                        else None
                    )
                    ins_dec = (
                        to_decimal(
                            resolve_uncached_cell(wb_v, wb_f, sname, r, ins_c),
                            decimal_comma_mode=dec_mode,
                        )
                        if (ins_c > 0 and not ins_blank)
                        else None
                    )
                    comb_formula = extract_formula_str(ws_f.cell(r, rate_c).value) if rate_c > 0 else ""
                    comb_dec = (
                        to_decimal(
                            resolve_uncached_cell(wb_v, wb_f, sname, r, rate_c),
                            decimal_comma_mode=dec_mode,
                        )
                        if (rate_c > 0 and not comb_blank)
                        else None
                    )

                    is_template_comb = False
                    if sup_c > 0 and ins_c > 0 and comb_formula:
                        norm_f = comb_formula.upper().replace(" ", "").replace("$", "")
                        template_forms = {
                            f"={sup_let}{r}+{ins_let}{r}",
                            f"=+{sup_let}{r}+{ins_let}{r}",
                            f"={ins_let}{r}+{sup_let}{r}",
                            f"=SUM({sup_let}{r}:{ins_let}{r})",
                            f"=SUM({sup_let}{r},{ins_let}{r})",
                        }
                        is_template_comb = norm_f in template_forms

                    raw_rate: Decimal | None = None
                    is_quoted = False

                    if rate_c > 0 and not comb_blank and not is_template_comb and comb_dec is not None:
                        # Vendor explicitly entered a literal number or custom formula into Unit Rate (Col 8)
                        raw_rate = comb_dec
                        is_quoted = True
                    elif (
                        rate_c > 0
                        and comb_dec is not None
                        and comb_dec > Decimal("0")
                        and ((sup_dec or Decimal("0")) + (ins_dec or Decimal("0")) == Decimal("0"))
                    ):
                        # Supply & Install are blank/0 while Combined Unit Rate > 0
                        raw_rate = comb_dec
                        is_quoted = True
                    elif (sup_c > 0 and not sup_blank) or (ins_c > 0 and not ins_blank):
                        # Vendor populated Supply and/or Install (including explicit 0.00 quotes!)
                        if sup_dec is not None or ins_dec is not None:
                            raw_rate = (sup_dec or Decimal("0")) + (ins_dec or Decimal("0"))
                            is_quoted = True

                    if not has_explicit_baseline:
                        if not is_quoted and v_qty is None:
                            # Skip section headers / notes in schema-mode when no baseline was supplied
                            seen_ids_for_vendor.pop(mid, None)
                            continue
                        if mid not in synthesized_items_by_id:
                            synthesized_items_by_id[mid] = {
                                "master_boq_id": mid,
                                "item_code": raw_code,
                                "description": v_desc or raw_code or mid,
                                "unit": v_unit,
                                "quantity": str(v_qty) if v_qty is not None else "0",
                            }

                    if not is_quoted or raw_rate is None:
                        if base is not None:
                            omitted_baseline_items.append(
                                {
                                    "bidder": v_name,
                                    "master_boq_id": mid,
                                    "reason": "UNQUOTED_BLANK_RATE",
                                    "row": locator,
                                }
                            )
                        continue

                    amt_blank = _is_cell_blank(ws_v, ws_f, r, amt_c)
                    prt_amt = (
                        to_decimal(
                            resolve_uncached_cell(wb_v, wb_f, sname, r, amt_c),
                            decimal_comma_mode=dec_mode,
                        )
                        if (amt_c > 0 and not amt_blank)
                        else None
                    )
                    amt_formula = extract_formula_str(ws_f.cell(r, amt_c).value) if amt_c > 0 else ""
                    is_literal_amt = amt_c > 0 and not amt_blank and not bool(amt_formula)
                    eff_prt_amt = (
                        str(prt_amt)
                        if (prt_amt is not None and (is_literal_amt or prt_amt != Decimal("0") or raw_rate == Decimal("0")))
                        else None
                    )

                    brand = (
                        str(resolve_uncached_cell(wb_v, wb_f, sname, r, brand_c) or "").strip()
                        if brand_c > 0
                        else ""
                    )
                    notes = (
                        str(resolve_uncached_cell(wb_v, wb_f, sname, r, notes_c) or "").strip()
                        if notes_c > 0
                        else ""
                    )

                    q_entry: dict[str, Any] = {
                        "master_boq_id": mid,
                        "quoted_qty": str(v_qty) if v_qty is not None else (base["quantity"] if base else "0"),
                        "raw_rate": str(raw_rate),
                        "printed_amount": eff_prt_amt,
                        "proposed_brand": brand,
                    }
                    if unit_c > 0 and v_unit:
                        q_entry["quoted_unit"] = v_unit
                    if desc_c > 0 and v_desc:
                        q_entry["quoted_description"] = v_desc
                    if sup_dec is not None:
                        q_entry["supply_rate"] = str(sup_dec)
                    if ins_dec is not None:
                        q_entry["install_rate"] = str(ins_dec)
                    if notes:
                        q_entry["notes"] = notes
                    quoted_items.append(q_entry)

            if has_explicit_baseline:
                for base_mid in baseline_by_id:
                    if base_mid not in seen_ids_for_vendor:
                        omitted_baseline_items.append(
                            {
                                "bidder": v_name,
                                "master_boq_id": base_mid,
                                "reason": "ROW_OMITTED_FROM_SHEET",
                            }
                        )
        finally:
            wb_v.close()
            wb_f.close()

        bidder_obj: dict[str, Any] = {
            "name": v_name,
            "quoted_items": quoted_items,
        }
        # Zero-Assumption FX/VAT Gate: only emit FX/VAT/currency fields when explicitly provided on CLI or vendor schema
        eff_cur = cli_currency if cli_currency is not None else v_meta.get("currency")
        if eff_cur is not None and str(eff_cur).strip() != "":
            bidder_obj["currency"] = str(eff_cur).strip().upper()

        eff_fx = cli_fx_to_base if cli_fx_to_base is not None else v_meta.get("fx_to_base")
        if eff_fx is not None and str(eff_fx).strip() != "":
            bidder_obj["fx_to_base"] = str(eff_fx).strip()

        if cli_prices_include_vat is not None:
            bidder_obj["prices_include_vat"] = cli_prices_include_vat
        elif "prices_include_vat" in v_meta and v_meta["prices_include_vat"] is not None:
            bidder_obj["prices_include_vat"] = bool(v_meta["prices_include_vat"])

        eff_vat = cli_vat_rate_pct if cli_vat_rate_pct is not None else v_meta.get("vat_rate_pct")
        if eff_vat is not None and str(eff_vat).strip() != "":
            bidder_obj["vat_rate_pct"] = str(eff_vat).strip()

        bidders.append(bidder_obj)

    final_boq_items = boq_items if has_explicit_baseline else list(synthesized_items_by_id.values())
    eff_pkg = package_code or ((raw_schema or {}).get("package_code")) or "PKG-01"
    eff_plug = plug_strategy or ((raw_schema or {}).get("plug_rate_strategy"))
    eff_base_cur = base_currency or ((raw_schema or {}).get("base_currency"))

    payload: dict[str, Any] = {
        "package_code": str(eff_pkg),
        "boq_items": final_boq_items,
        "bidders": bidders,
        "stealth_rfq_tampering_alerts": stealth_tampering_log,
        "duplicate_id_alerts": duplicate_id_alerts,
        "omitted_baseline_items": omitted_baseline_items,
    }
    if eff_plug:
        payload["plug_rate_strategy"] = str(eff_plug)
    if eff_base_cur:
        payload["base_currency"] = str(eff_base_cur).strip().upper()

    return payload


def _parse_bool_flag(raw: str | None) -> bool | None:
    if raw is None:
        return None
    s = raw.strip().lower()
    if s in ("true", "1", "yes"):
        return True
    if s in ("false", "0", "no"):
        return False
    raise ValueError(f"Invalid boolean token: {raw!r}")


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Extract returned subcontractor RFQ .xlsx files or schema-bound external vendor quotes."
    )
    parser.add_argument("--probe-only", action="store_true", help="Run Pass-1 structural workbook probe only")
    parser.add_argument("--rfq", help="Vendor quotation .xlsx path (for --probe-only or single-vendor extraction)")
    parser.add_argument("--vendor-name", "--bidder-name", dest="vendor_name", help="Vendor/bidder name when using --rfq for single-vendor extraction")
    parser.add_argument("--baseline-rfq", help="Original unpriced RFQ .xlsx issued by boq-packager")
    parser.add_argument("--baseline-json", help="Optional baseline BOQ items JSON for omitted/tamper verification")
    parser.add_argument("--schema-json", help="Optional WorkbookSchemaContract JSON for external vendor quote layouts")
    parser.add_argument("--vendor", action="append", default=[], help="VendorName=path/to/returned_rfq.xlsx (repeatable)")
    parser.add_argument("--package-code", help="Package code (e.g. WP-23)")
    parser.add_argument("--plug-strategy", choices=["MAX_PEER", "AVG_PEER", "CUSTOM"], help="Confirmed plug-rate rule")
    parser.add_argument("--base-currency", help="Optional base tender currency (ISO-4217)")
    parser.add_argument("--currency", help="Optional explicit bidder quotation currency (ISO-4217)")
    parser.add_argument("--fx-to-base", help="Optional explicit confirmed FX conversion multiplier to base currency")
    parser.add_argument(
        "--prices-include-vat",
        choices=["true", "false", "True", "False", "1", "0"],
        help="Optional explicit flag whether vendor prices include VAT",
    )
    parser.add_argument("--vat-rate-pct", help="Optional explicit confirmed VAT percentage")
    parser.add_argument("--out-json", help="Output leveling JSON path (prints full JSON to stdout if omitted)")
    args = parser.parse_args()

    if args.probe_only:
        target_rfq = args.rfq or args.baseline_rfq
        if not target_rfq and args.vendor:
            first_v = args.vendor[0]
            target_rfq = first_v.split("=", 1)[1].strip() if "=" in first_v else first_v.strip()
        if not target_rfq:
            parser.error("--probe-only requires --rfq <xlsx>.")
        p_rfq = Path(target_rfq)
        if not p_rfq.exists():
            print(f"[FAIL] Workbook not found: {p_rfq}", file=sys.stderr)
            sys.exit(2)
        print(json.dumps(probe_workbook_structure(p_rfq), ensure_ascii=False, indent=2))
        return

    v_list: list[tuple[str, Path]] = []
    for v_arg in args.vendor:
        if "=" not in v_arg:
            print(f"[FAIL] --vendor must be 'VendorName=path.xlsx', got: {v_arg}", file=sys.stderr)
            sys.exit(2)
        nm, p_s = v_arg.split("=", 1)
        v_list.append((nm.strip(), Path(p_s.strip())))

    if args.rfq:
        rfq_p = Path(args.rfq)
        v_nm = (args.vendor_name or rfq_p.stem).strip()
        v_list.append((v_nm, rfq_p))

    if not v_list:
        parser.error("At least one --vendor 'Name=path.xlsx' (or --rfq <xlsx>) is required.")

    payload = extract_quotes(
        vendor_files=v_list,
        master_rfq_xlsx=Path(args.baseline_rfq) if args.baseline_rfq else None,
        baseline_json=Path(args.baseline_json) if args.baseline_json else None,
        schema_json=Path(args.schema_json) if args.schema_json else None,
        package_code=args.package_code,
        plug_strategy=args.plug_strategy,
        base_currency=args.base_currency,
        cli_currency=args.currency,
        cli_fx_to_base=args.fx_to_base,
        cli_prices_include_vat=_parse_bool_flag(args.prices_include_vat),
        cli_vat_rate_pct=args.vat_rate_pct,
    )

    if args.out_json:
        out_p = Path(args.out_json)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        print(
            json.dumps(
                {
                    "status": "ok",
                    "leveling_json": str(out_p),
                    "vendors_parsed": len(v_list),
                    "tampering_alerts": len(payload["stealth_rfq_tampering_alerts"]),
                    "duplicate_id_alerts": len(payload["duplicate_id_alerts"]),
                    "omitted_baseline_items": len(payload["omitted_baseline_items"]),
                },
                ensure_ascii=False,
                indent=2,
            )
        )
    else:
        print(json.dumps(payload, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
