#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""PQS Multi-Contractor Tender Evaluation, Two-Pass BOQ Ingestion, Discount Math & Unbalanced Bid Detector."""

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
    FILL_NAVY,
    FILL_SECTION,
    FONT_FORMULA,
    FONT_FORMULA_BOLD,
    FONT_HEADER,
    auto_fit_columns,
    parse_boq_with_schema,
    probe_workbook_structure,
    recalculate_and_verify_xlsx,
    resolve_uncached_cell,
)


def _fmt_dec_literal(val: Decimal) -> str:
    s = f"{val:f}"
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    return s or "0"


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


def _resolve_path(raw_p: str | Path, base_dir: Path | None) -> Path:
    p = Path(raw_p)
    if p.is_absolute() or p.exists() or base_dir is None:
        return p
    cand = base_dir / p
    return cand if cand.exists() else p


def _select_workbook_schema(raw_schema: dict[str, Any], xlsx_path: Path) -> dict[str, Any]:
    excel_map = raw_schema.get("excel_schemas")
    if isinstance(excel_map, dict) and excel_map:
        if xlsx_path.name in excel_map:
            return excel_map[xlsx_path.name]
        first_sc = next(iter(excel_map.values()))
        if isinstance(first_sc, dict):
            return first_sc
    return raw_schema


def _extract_boq_workbook_data(
    xlsx_path: Path,
    raw_schema: dict[str, Any],
    *,
    is_pte: bool,
    contractor_label: str = "",
    early_ids: set[str] | None = None,
    early_codes: set[str] | None = None,
    early_sheets: set[str] | None = None,
) -> tuple[list[dict[str, Any]], dict[str, str], dict[tuple[str, int], str], Decimal]:
    """Parse a PTE or Contractor BOQ .xlsx using WorkbookSchemaContract and validate rate cells."""
    wb_sc = _select_workbook_schema(raw_schema, xlsx_path)
    rep = parse_boq_with_schema(xlsx_path, wb_sc, include_hidden_rows=False)
    spec_by_name = {str(s["sheet_name"]): s for s in (wb_sc.get("sheets") or []) if "sheet_name" in s}

    wb_f = openpyxl.load_workbook(str(xlsx_path), data_only=False)
    wb_v = openpyxl.load_workbook(str(xlsx_path), data_only=True)

    pte_rows_out: list[dict[str, Any]] = []
    rates_by_id: dict[str, str] = {}
    rates_by_coord: dict[tuple[str, int], str] = {}
    ps_sum = Decimal("0")

    e_ids = early_ids or set()
    e_codes = early_codes or set()
    e_sheets = early_sheets or set()

    try:
        for r in rep.rows:
            if r.row_kind == "PROVISIONAL_SUM":
                if r.amount is not None:
                    ad = to_decimal(r.amount)
                    if ad is not None and ad > Decimal("0"):
                        ps_sum += ad
                continue
            if r.row_kind != "MEASURED_ITEM":
                continue

            s_spec = spec_by_name.get(r.sheet_name) or spec_by_name.get(r.sheet_name.strip()) or {}
            cols_cfg = s_spec.get("columns") or {}
            rc = int(cols_cfg.get("rate_col") or 0)
            sem = s_spec.get("row_semantics") or {}
            null_toks = {str(t).strip().lower() for t in (sem.get("null_tokens") or []) if str(t).strip()}

            rate_dec: Decimal | None = to_decimal(r.rate) if r.rate is not None else None
            if rate_dec is None and rc > 0:
                raw_cell = resolve_uncached_cell(wb_v, wb_f, r.sheet_name, r.row_number, rc)
                if raw_cell is not None and str(raw_cell).strip() != "":
                    raw_s = str(raw_cell).strip()
                    if raw_s.lower() not in null_toks:
                        parsed_raw = to_decimal(raw_cell)
                        if parsed_raw is None:
                            who = "PTE" if is_pte else f"contractor '{contractor_label}'"
                            print(
                                f"[FAIL] [NEGATIVE_OR_INVALID_SUBMITTED_RATE] Invalid non-numeric rate {raw_cell!r} "
                                f"in {who} at {r.sheet_name}!R{r.row_number} ({r.master_boq_id}).",
                                file=sys.stderr,
                            )
                            sys.exit(3)
                        rate_dec = parsed_raw

            if rate_dec is not None and rate_dec < Decimal("0"):
                who = "PTE" if is_pte else f"contractor '{contractor_label}'"
                print(
                    f"[FAIL] [NEGATIVE_OR_INVALID_SUBMITTED_RATE] Negative rate {rate_dec} "
                    f"in {who} at {r.sheet_name}!R{r.row_number} ({r.master_boq_id}).",
                    file=sys.stderr,
                )
                sys.exit(3)

            if is_pte:
                if r.quantity is None or to_decimal(r.quantity) is None or (to_decimal(r.quantity) or Decimal("-1")) < Decimal("0"):
                    print(
                        f"[FAIL] Invalid or missing PTE quantity at {r.sheet_name}!R{r.row_number} ({r.master_boq_id}).",
                        file=sys.stderr,
                    )
                    sys.exit(3)
                if rate_dec is None:
                    print(
                        f"[FAIL] Unpriced PTE measured item at {r.sheet_name}!R{r.row_number} ({r.master_boq_id}).",
                        file=sys.stderr,
                    )
                    sys.exit(3)
                is_early = bool(
                    r.master_boq_id in e_ids
                    or (r.item_code and r.item_code in e_codes)
                    or r.sheet_name in e_sheets
                )
                pte_rows_out.append(
                    {
                        "master_boq_id": r.master_boq_id,
                        "item_code": r.item_code,
                        "description": r.raw_description,
                        "unit": r.unit,
                        "quantity": r.quantity,
                        "pte_unit_rate": str(rate_dec),
                        "is_early_cashflow_stage": is_early,
                        "_coord": (r.sheet_name, r.row_number),
                    }
                )
            else:
                if rate_dec is not None:
                    rates_by_id[r.master_boq_id] = str(rate_dec)
                    rates_by_coord[(r.sheet_name, r.row_number)] = str(rate_dec)
    finally:
        wb_f.close()
        wb_v.close()

    return pte_rows_out, rates_by_id, rates_by_coord, ps_sum


def evaluate_tenders(
    cfg_path: Path | None,
    out_xlsx: Path,
    *,
    pte_boq_cli: Path | None = None,
    contractor_boqs_cli: list[str] | None = None,
    schema_json_cli: Path | None = None,
) -> dict[str, Any]:
    cfg: dict[str, Any] = {}
    base_dir: Path | None = None
    if cfg_path is not None:
        cfg = json.loads(cfg_path.read_text(encoding="utf-8-sig"))
        base_dir = cfg_path.parent

    currency_raw = cfg.get("currency")
    currency = str(currency_raw).strip().upper() if currency_raw is not None and str(currency_raw).strip() else None
    try:
        dp = resolve_currency_decimals(currency, cfg.get("currency_decimals"))
        rdp = resolve_rate_decimals(dp, cfg.get("rate_decimals"))
    except ValueError as exc:
        print(f"[FAIL] Invalid currency precision configuration: {exc}", file=sys.stderr)
        sys.exit(3)

    amt_fmt = excel_number_format(dp)
    rate_fmt = excel_number_format(rdp)
    contract_framework = str(cfg.get("contract_framework") or "FIDIC").strip() or "FIDIC"
    rtl = bool(cfg.get("rtl", False))
    ui: dict[str, str] = cfg.get("ui_labels") if isinstance(cfg.get("ui_labels"), dict) else {}

    boq_schema: dict[str, Any] | None = None
    if schema_json_cli is not None:
        boq_schema = json.loads(schema_json_cli.read_text(encoding="utf-8-sig"))
    elif isinstance(cfg.get("boq_schema"), dict):
        boq_schema = cfg["boq_schema"]
    elif cfg.get("schema_json_path"):
        sc_p = _resolve_path(str(cfg["schema_json_path"]), base_dir)
        boq_schema = json.loads(sc_p.read_text(encoding="utf-8-sig"))

    early_ids = {str(x) for x in (cfg.get("early_stage_master_ids") or [])}
    early_codes = {str(x) for x in (cfg.get("early_stage_item_codes") or [])}
    early_sheets = {str(x) for x in (cfg.get("early_stage_sheets") or [])}

    pte_boq_path: Path | None = pte_boq_cli
    if pte_boq_path is None and cfg.get("pte_boq_path"):
        pte_boq_path = _resolve_path(str(cfg["pte_boq_path"]), base_dir)

    pte_items: list[dict[str, Any]] = list(cfg.get("pte_items") or [])
    inferred_ps = Decimal("0")
    if pte_boq_path is not None:
        if not boq_schema:
            print(
                "[FAIL] [AGENT_SCHEMA_REQUIRED] Evaluating .xlsx BOQ workbooks requires --schema-json or 'boq_schema'.",
                file=sys.stderr,
            )
            sys.exit(3)
        extracted_pte, _, _, inferred_ps = _extract_boq_workbook_data(
            pte_boq_path,
            boq_schema,
            is_pte=True,
            early_ids=early_ids,
            early_codes=early_codes,
            early_sheets=early_sheets,
        )
        if not pte_items:
            pte_items = extracted_pte

    if "provisional_sum_total" in cfg and cfg.get("provisional_sum_total") is not None:
        ps_parsed = to_decimal(cfg.get("provisional_sum_total"))
        if ps_parsed is None or ps_parsed < Decimal("0"):
            print(
                f"[FAIL] Invalid provisional_sum_total: {cfg.get('provisional_sum_total')!r} (must be >= 0).",
                file=sys.stderr,
            )
            sys.exit(3)
        provisional_sum = quantize_dec(ps_parsed, dp)
    else:
        provisional_sum = quantize_dec(inferred_ps, dp)

    unbalanced_ratio_limit = to_decimal(cfg.get("unbalanced_rate_ratio_limit", "1.50"))
    if unbalanced_ratio_limit is None or unbalanced_ratio_limit <= Decimal("0"):
        print("[FAIL] unbalanced_rate_ratio_limit must be a positive number.", file=sys.stderr)
        sys.exit(3)

    min_ratio_configured = "min_unbalanced_rate_ratio_limit" in cfg and cfg.get("min_unbalanced_rate_ratio_limit") is not None
    min_unbalanced_ratio_limit = (
        to_decimal(cfg.get("min_unbalanced_rate_ratio_limit")) if min_ratio_configured else Decimal("0")
    )
    if (
        min_unbalanced_ratio_limit is None
        or min_unbalanced_ratio_limit < Decimal("0")
        or min_unbalanced_ratio_limit >= unbalanced_ratio_limit
    ):
        print(
            "[FAIL] min_unbalanced_rate_ratio_limit must be >= 0 and strictly less than unbalanced_rate_ratio_limit.",
            file=sys.stderr,
        )
        sys.exit(3)

    frontload_delta_limit_pct = to_decimal(cfg.get("frontload_share_delta_limit_pct", "8.0"))
    if frontload_delta_limit_pct is None or frontload_delta_limit_pct < Decimal("0"):
        print("[FAIL] frontload_share_delta_limit_pct must be >= 0.", file=sys.stderr)
        sys.exit(3)

    contractors: list[dict[str, Any]] = [dict(c) for c in (cfg.get("contractors") or []) if isinstance(c, dict)]
    contractors_by_name: dict[str, dict[str, Any]] = {
        str(c["name"]).strip(): c for c in contractors if c.get("name") and str(c["name"]).strip()
    }

    extra_boq_map: list[tuple[str, Path]] = []
    if isinstance(cfg.get("contractor_boq_paths"), dict):
        for bname, bpath in cfg["contractor_boq_paths"].items():
            extra_boq_map.append((str(bname).strip(), _resolve_path(str(bpath), base_dir)))
    for cli_spec in contractor_boqs_cli or []:
        if "=" not in cli_spec:
            print(
                f"[FAIL] Invalid --contractor-boq '{cli_spec}' (expected 'ContractorName=path/to/boq.xlsx').",
                file=sys.stderr,
            )
            sys.exit(3)
        bname, bpath = cli_spec.split("=", 1)
        extra_boq_map.append((bname.strip(), Path(bpath.strip())))

    for bname, bpath in extra_boq_map:
        if not bname:
            print("[FAIL] Contractor name in contractor_boq_paths / --contractor-boq must not be empty.", file=sys.stderr)
            sys.exit(3)
        if bname in contractors_by_name:
            contractors_by_name[bname]["boq_path"] = str(bpath)
        else:
            new_c = {"name": bname, "boq_path": str(bpath)}
            contractors.append(new_c)
            contractors_by_name[bname] = new_c

    if not pte_items or not contractors:
        print("[FAIL] Zero-Assumption Gate: non-empty pte_items and contractors are required.", file=sys.stderr)
        sys.exit(3)

    pte_measured_total = Decimal("0")
    pte_early_total = Decimal("0")
    pte_ordered: list[dict[str, Any]] = []
    pte_by_id: dict[str, dict[str, Any]] = {}

    for idx_it, it in enumerate(pte_items, start=1):
        if not isinstance(it, dict) or not str(it.get("master_boq_id") or "").strip():
            print(f"[FAIL] PTE item #{idx_it} is missing a valid 'master_boq_id'.", file=sys.stderr)
            sys.exit(3)
        mid = str(it["master_boq_id"]).strip()
        if mid in pte_by_id:
            print(f"[FAIL] [DUPLICATE_MASTER_BOQ_ID] Duplicate master_boq_id '{mid}' in pte_items.", file=sys.stderr)
            sys.exit(3)
        if "quantity" not in it or it.get("quantity") is None:
            print(f"[FAIL] PTE item '{mid}' is missing 'quantity'.", file=sys.stderr)
            sys.exit(3)
        if "pte_unit_rate" not in it or it.get("pte_unit_rate") is None:
            print(f"[FAIL] PTE item '{mid}' is missing 'pte_unit_rate'.", file=sys.stderr)
            sys.exit(3)
        q = to_decimal(it.get("quantity"))
        pr = to_decimal(it.get("pte_unit_rate"))
        if q is None or q < Decimal("0") or pr is None or pr < Decimal("0"):
            print(
                f"[FAIL] PTE item '{mid}' requires non-negative numeric quantity ({it.get('quantity')!r}) "
                f"and pte_unit_rate ({it.get('pte_unit_rate')!r}).",
                file=sys.stderr,
            )
            sys.exit(3)

        amt = quantize_dec(q * pr, dp)
        is_early = bool(it.get("is_early_cashflow_stage", False))
        pte_measured_total += amt
        if is_early:
            pte_early_total += amt
        entry = {
            **it,
            "master_boq_id": mid,
            "qty_dec": q,
            "pte_rate_dec": pr,
            "pte_amt_dec": amt,
            "is_early": is_early,
        }
        pte_by_id[mid] = entry
        pte_ordered.append(entry)

    pte_measured_total = quantize_dec(pte_measured_total, dp)
    pte_grand_total = quantize_dec(pte_measured_total + provisional_sum, dp)
    pte_early_share_pct = (
        (pte_early_total / pte_measured_total * Decimal("100"))
        if pte_measured_total > Decimal("0")
        else Decimal("0")
    )

    seen_contractor_names: set[str] = set()
    evaluations: list[dict[str, Any]] = []

    for c in contractors:
        cname = str(c.get("name") or "").strip()
        if not cname or cname in seen_contractor_names:
            print(f"[FAIL] Invalid or duplicate contractor name: {c.get('name')!r}.", file=sys.stderr)
            sys.exit(3)
        seen_contractor_names.add(cname)

        if "discount_pct" in c and c.get("discount_pct") is not None:
            disc_pct = to_decimal(c["discount_pct"])
            if disc_pct is None or disc_pct < Decimal("0") or disc_pct >= Decimal("100"):
                print(
                    f"[FAIL] Invalid discount_pct for contractor '{cname}': {c['discount_pct']!r} "
                    f"(must be >= 0 and < 100).",
                    file=sys.stderr,
                )
                sys.exit(3)
        else:
            disc_pct = Decimal("0")

        if "lump_sum_discount" in c and c.get("lump_sum_discount") is not None:
            lump_disc_raw = to_decimal(c["lump_sum_discount"])
            if lump_disc_raw is None or lump_disc_raw < Decimal("0"):
                print(
                    f"[FAIL] Invalid lump_sum_discount for contractor '{cname}': {c['lump_sum_discount']!r} "
                    "(must be a non-negative amount).",
                    file=sys.stderr,
                )
                sys.exit(3)
            lump_disc = quantize_dec(lump_disc_raw, dp)
        else:
            lump_disc = quantize_dec(Decimal("0"), dp)

        apply_disc_to_ps = bool(c.get("discount_applies_to_provisional_sum", False))

        stated_readout_total: Decimal | None = None
        if "opening_readout_total" in c and c.get("opening_readout_total") is not None:
            stated_readout_total = to_decimal(c["opening_readout_total"])
            if stated_readout_total is None or stated_readout_total < Decimal("0"):
                print(
                    f"[FAIL] Invalid opening_readout_total for contractor '{cname}': {c['opening_readout_total']!r}.",
                    file=sys.stderr,
                )
                sys.exit(3)

        raw_submitted_dict: dict[str, Any] = dict(c.get("submitted_rates") or {})
        coord_rates: dict[tuple[str, int], str] = {}
        if c.get("boq_path"):
            if not boq_schema:
                print(
                    f"[FAIL] [AGENT_SCHEMA_REQUIRED] Contractor '{cname}' specifies boq_path without --schema-json / boq_schema.",
                    file=sys.stderr,
                )
                sys.exit(3)
            c_boq_p = _resolve_path(str(c["boq_path"]), base_dir)
            _, wb_rates_by_id, coord_rates, _ = _extract_boq_workbook_data(
                c_boq_p, boq_schema, is_pte=False, contractor_label=cname
            )
            merged_rates = dict(wb_rates_by_id)
            merged_rates.update(raw_submitted_dict)
            raw_submitted_dict = merged_rates

        rates_map: dict[str, Decimal] = {}
        for rk_id, rv in raw_submitted_dict.items():
            if rv is None or (isinstance(rv, str) and not rv.strip()):
                continue
            sr_d = to_decimal(rv)
            if sr_d is None or sr_d < Decimal("0"):
                print(
                    f"[FAIL] [NEGATIVE_OR_INVALID_SUBMITTED_RATE] Contractor '{cname}' item '{rk_id}' "
                    f"has invalid/negative rate {rv!r}.",
                    file=sys.stderr,
                )
                sys.exit(3)
            rates_map[str(rk_id)] = sr_d

        # Coordinate fallback if PTE and Contractor workbooks had workbook_prefix differences
        if coord_rates:
            for pinfo in pte_ordered:
                mid = pinfo["master_boq_id"]
                if mid not in rates_map and pinfo.get("_coord") in coord_rates:
                    sr_fb = to_decimal(coord_rates[pinfo["_coord"]])
                    if sr_fb is not None:
                        rates_map[mid] = sr_fb

        raw_measured_sum = Decimal("0")
        early_sum = Decimal("0")
        unbalanced_items: list[dict[str, Any]] = []
        missing_items: list[str] = []
        penny_rate_items: list[str] = []
        penny_threshold = min_unbalanced_ratio_limit if min_unbalanced_ratio_limit > Decimal("0") else Decimal("0.25")

        for pinfo in pte_ordered:
            mid = pinfo["master_boq_id"]
            sr = rates_map.get(mid)
            if sr is None:
                missing_items.append(mid)
                continue
            ext = quantize_dec(pinfo["qty_dec"] * sr, dp)
            raw_measured_sum += ext
            if pinfo["is_early"]:
                early_sum += ext
            if pinfo["pte_rate_dec"] > Decimal("0"):
                ratio = sr / pinfo["pte_rate_dec"]
                if sr == Decimal("0") or ratio < penny_threshold:
                    penny_rate_items.append(mid)
                if ratio > unbalanced_ratio_limit:
                    unbalanced_items.append({
                        "master_boq_id": mid,
                        "submitted_rate": str(sr),
                        "pte_rate": str(pinfo["pte_rate_dec"]),
                        "ratio_to_pte": str(quantize_dec(ratio, 2)),
                        "direction": "HIGH_RATE",
                    })
                elif min_ratio_configured and min_unbalanced_ratio_limit > Decimal("0") and ratio < min_unbalanced_ratio_limit:
                    unbalanced_items.append({
                        "master_boq_id": mid,
                        "submitted_rate": str(sr),
                        "pte_rate": str(pinfo["pte_rate_dec"]),
                        "ratio_to_pte": str(quantize_dec(ratio, 2)),
                        "direction": "ABNORMALLY_LOW_OR_PENNY_RATE",
                    })

        raw_measured_sum = quantize_dec(raw_measured_sum, dp)
        disc_factor = Decimal("1") - (disc_pct / Decimal("100"))
        after_pct_measured = quantize_dec(raw_measured_sum * disc_factor, dp)
        net_measured = max(quantize_dec(Decimal("0"), dp), quantize_dec(after_pct_measured - lump_disc, dp))
        net_ps = (
            quantize_dec(provisional_sum * disc_factor, dp)
            if apply_disc_to_ps
            else provisional_sum
        )
        corrected_net_total = quantize_dec(net_measured + net_ps, dp)

        arith_correction = (
            quantize_dec(corrected_net_total - stated_readout_total, dp)
            if stated_readout_total is not None
            else quantize_dec(Decimal("0"), dp)
        )
        early_share_pct = (
            (early_sum / raw_measured_sum * Decimal("100"))
            if raw_measured_sum > Decimal("0")
            else Decimal("0")
        )
        frontload_excess_pct = early_share_pct - pte_early_share_pct
        is_frontloaded = frontload_excess_pct > frontload_delta_limit_pct

        variance_vs_pte_pct = (
            quantize_dec((corrected_net_total - pte_grand_total) / pte_grand_total * Decimal("100"), 2)
            if pte_grand_total > Decimal("0")
            else Decimal("0.00")
        )
        is_complete = not missing_items

        evaluations.append({
            "contractor": cname,
            "raw_measured_sum": str(raw_measured_sum),
            "discount_pct": str(disc_pct),
            "lump_sum_discount": str(lump_disc),
            "net_discounted_measured_sum": str(net_measured),
            "corrected_net_total": str(corrected_net_total),
            "arithmetic_correction_delta": str(arith_correction),
            "variance_vs_pte_pct": str(variance_vs_pte_pct),
            "early_works_share_pct": str(quantize_dec(early_share_pct, 2)),
            "frontload_excess_pct": str(quantize_dec(frontload_excess_pct, 2)),
            "front_loading_flagged": is_frontloaded,
            "unbalanced_items_count": len(unbalanced_items),
            "unbalanced_items": unbalanced_items,
            "zero_or_penny_rate_items": len(penny_rate_items),
            "zero_or_penny_rate_item_ids": penny_rate_items,
            "missing_unpriced_items": missing_items,
            "priced_completeness": "COMPLETE" if is_complete else "INCOMPLETE_UNPRICED_ITEMS",
            "_rates_map": rates_map,
            "_apply_disc_to_ps": apply_disc_to_ps,
            "_disc_pct_dec": disc_pct,
            "_lump_disc_dec": lump_disc,
            "_sort_key": (not is_complete, corrected_net_total),
        })

    evaluations.sort(key=lambda x: x["_sort_key"])

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PQS_Tender_Evaluation"
    ws_items = wb.create_sheet("Item_Rate_Comparison")

    # Populate Sheet 2 (Item_Rate_Comparison) with live item extensions and SUM totals
    item_headers = [
        ui.get("col_master_id", "Master ID"),
        ui.get("col_qty", "Qty"),
        ui.get("col_pte_rate", f"PTE Rate ({currency})" if currency else "PTE Rate"),
        ui.get("col_pte_amt", f"PTE Amount ({currency})" if currency else "PTE Amount"),
    ]
    for ev in evaluations:
        item_headers.append(f"{ev['contractor']} Rate")
        item_headers.append(f"{ev['contractor']} Amount")
    _append_row_safe_text(ws_items, item_headers)
    for cc in range(1, len(item_headers) + 1):
        ws_items.cell(1, cc).font = FONT_HEADER
        ws_items.cell(1, cc).fill = FILL_NAVY

    item_formula_cols = {4} | {6 + 2 * b_idx for b_idx in range(len(evaluations))}

    for r_idx, pinfo in enumerate(pte_ordered, start=2):
        mid = pinfo["master_boq_id"]
        row_cells: list[Any] = [
            mid,
            pinfo["qty_dec"],
            pinfo["pte_rate_dec"],
            f"=ROUND(B{r_idx}*C{r_idx},{dp})",
        ]
        for b_idx, ev in enumerate(evaluations):
            r_col = 5 + 2 * b_idx
            r_let = get_column_letter(r_col)
            sr = ev["_rates_map"].get(mid)
            if sr is None:
                row_cells.append(None)
                row_cells.append(f"=IF(ISNUMBER({r_let}{r_idx}),ROUND(B{r_idx}*{r_let}{r_idx},{dp}),0)")
            else:
                row_cells.append(sr)
                row_cells.append(f"=ROUND(B{r_idx}*{r_let}{r_idx},{dp})")
        _append_row_safe_text(ws_items, row_cells, formula_cols=item_formula_cols)
        ws_items.cell(r_idx, 2).number_format = "#,##0.00"
        ws_items.cell(r_idx, 3).number_format = rate_fmt
        ws_items.cell(r_idx, 4).number_format = amt_fmt
        ws_items.cell(r_idx, 4).font = FONT_FORMULA
        for b_idx, ev in enumerate(evaluations):
            r_col = 5 + 2 * b_idx
            a_col = 6 + 2 * b_idx
            ws_items.cell(r_idx, r_col).number_format = rate_fmt
            ws_items.cell(r_idx, a_col).number_format = amt_fmt
            ws_items.cell(r_idx, a_col).font = FONT_FORMULA
            if ev["_rates_map"].get(mid) is None:
                ws_items.cell(r_idx, r_col).fill = FILL_ALERT

    last_item_r = len(pte_ordered) + 1
    meas_tot_r = last_item_r + 1
    ps_row_r = meas_tot_r + 1
    grand_row_r = ps_row_r + 1

    meas_row: list[Any] = [
        ui.get("total_measured_works", "TOTAL MEASURED WORKS"),
        "",
        "",
        f"=SUM(D2:D{last_item_r})",
    ]
    ps_row: list[Any] = [
        ui.get("provisional_sums", "PROVISIONAL SUMS"),
        "",
        "",
        provisional_sum,
    ]
    grand_row: list[Any] = [
        ui.get("pte_grand_benchmark", "GRAND TOTAL BENCHMARK (MEASURED + PS)"),
        "",
        "",
        f"=D{meas_tot_r}+D{ps_row_r}",
    ]

    for b_idx in range(len(evaluations)):
        a_col = 6 + 2 * b_idx
        a_let = get_column_letter(a_col)
        meas_row.extend(["", f"=SUM({a_let}2:{a_let}{last_item_r})"])
        ps_row.extend(["", provisional_sum])
        grand_row.extend(["", f"={a_let}{meas_tot_r}+{a_let}{ps_row_r}"])

    _append_row_safe_text(ws_items, meas_row, formula_cols=item_formula_cols)
    _append_row_safe_text(ws_items, ps_row)
    _append_row_safe_text(ws_items, grand_row, formula_cols=item_formula_cols)

    for sum_r in (meas_tot_r, ps_row_r, grand_row_r):
        ws_items.cell(sum_r, 4).number_format = amt_fmt
        ws_items.cell(sum_r, 4).font = FONT_FORMULA_BOLD
        for cc in range(1, len(item_headers) + 1):
            if sum_r in (meas_tot_r, grand_row_r):
                ws_items.cell(sum_r, cc).fill = FILL_SECTION
        for b_idx in range(len(evaluations)):
            a_col = 6 + 2 * b_idx
            ws_items.cell(sum_r, a_col).number_format = amt_fmt
            ws_items.cell(sum_r, a_col).font = FONT_FORMULA_BOLD

    # Populate Sheet 1 (PQS_Tender_Evaluation) linked via live Excel formulas to Item_Rate_Comparison
    headers = [
        ui.get("col_rank", "Rank"),
        ui.get("col_contractor", "Contractor"),
        ui.get("col_measured", "Corrected Measured Works"),
        ui.get("col_disc_pct", "Discount %"),
        ui.get("col_lump_disc", "Lump-Sum Discount"),
        ui.get("col_net_measured", "Net Discounted Measured"),
        ui.get("col_ps", "Provisional Sums"),
        ui.get("col_net_total", "Corrected Net Tender Total"),
        ui.get("col_var_pte", "Variance vs PTE %"),
        ui.get("col_early_share", "Early-Stage Share %"),
        ui.get("col_frontload", "Front-Loading Flag"),
        ui.get("col_unbalanced", "Unbalanced Rates Count"),
        ui.get("col_completeness", "Priced Completeness"),
    ]
    _append_row_safe_text(ws, headers)
    for cc in range(1, len(headers) + 1):
        ws.cell(1, cc).font = FONT_HEADER
        ws.cell(1, cc).fill = FILL_NAVY

    ps_lit = _fmt_dec_literal(provisional_sum)
    complete_rank = 0
    for b_idx, ev in enumerate(evaluations):
        rr = b_idx + 2
        a_let = get_column_letter(6 + 2 * b_idx)
        if ev["priced_completeness"] == "COMPLETE":
            complete_rank += 1
            rank_val: int | str = complete_rank
        else:
            rank_val = "UNRANKED"

        ps_cell_val: Any = (
            f"=ROUND({ps_lit}*(1-D{rr}/100),{dp})"
            if ev["_apply_disc_to_ps"]
            else provisional_sum
        )

        _append_row_safe_text(
            ws,
            [
                rank_val,
                ev["contractor"],
                f"=Item_Rate_Comparison!{a_let}{meas_tot_r}",
                ev["_disc_pct_dec"],
                ev["_lump_disc_dec"],
                f"=MAX(0,ROUND(ROUND(C{rr}*(1-D{rr}/100),{dp})-E{rr},{dp}))",
                ps_cell_val,
                f"=F{rr}+G{rr}",
                f"=IF(Item_Rate_Comparison!$D${grand_row_r}=0,0,(H{rr}-Item_Rate_Comparison!$D${grand_row_r})/Item_Rate_Comparison!$D${grand_row_r})",
                float(Decimal(ev["early_works_share_pct"])) / 100.0,
                "FRONT_LOADED_RISK" if ev["front_loading_flagged"] else "BALANCED",
                ev["unbalanced_items_count"],
                ev["priced_completeness"],
            ],
            formula_cols={3, 6, 7, 8, 9},
        )
        for cc in (3, 5, 6, 7, 8):
            ws.cell(rr, cc).number_format = amt_fmt
        ws.cell(rr, 4).number_format = "#,##0.00"
        ws.cell(rr, 9).number_format = "0.00%"
        ws.cell(rr, 10).number_format = "0.0%"
        for fc in (3, 6, 8, 9):
            ws.cell(rr, fc).font = FONT_FORMULA_BOLD if fc == 8 else FONT_FORMULA
        ws.cell(rr, 11).fill = FILL_ALERT if ev["front_loading_flagged"] else FILL_BEST
        ws.cell(rr, 13).fill = FILL_BEST if ev["priced_completeness"] == "COMPLETE" else FILL_ALERT

    for ev in evaluations:
        for k in ("_rates_map", "_apply_disc_to_ps", "_disc_pct_dec", "_lump_disc_dec", "_sort_key"):
            ev.pop(k, None)

    auto_fit_columns(ws, rtl=rtl)
    auto_fit_columns(ws_items, rtl=rtl)
    recalc = _atomic_verify_and_save_workbook(wb, out_xlsx)

    return {
        "status": "ok",
        "evaluation_workbook": str(out_xlsx),
        "contract_framework": contract_framework,
        "currency": currency,
        "currency_decimals": dp,
        "pte_measured_total": str(pte_measured_total),
        "provisional_sum_total": str(provisional_sum),
        "pte_grand_total": str(pte_grand_total),
        "pte_early_works_share_pct": str(quantize_dec(pte_early_share_pct, 2)),
        "lowest_corrected_bidder": next(
            (e["contractor"] for e in evaluations if e["priced_completeness"] == "COMPLETE"), None
        ),
        "incomplete_bidders_not_rankable": [
            e["contractor"] for e in evaluations if e["priced_completeness"] != "COMPLETE"
        ],
        "rankings": evaluations,
        "formula_verification": recalc,
    }


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Evaluate multi-contractor tenders against PTE, ingest .xlsx BOQs & detect unbalanced bids."
    )
    parser.add_argument("--probe-only", action="store_true", help="Pass 1 structural X-ray of a BOQ .xlsx")
    parser.add_argument("--xlsx", help="Target .xlsx workbook for --probe-only")
    parser.add_argument("--config-json", help="Evaluation parameters JSON")
    parser.add_argument("--pte-boq", help="Optional priced PTE .xlsx workbook")
    parser.add_argument(
        "--contractor-boq",
        action="append",
        default=[],
        help="Optional repeatable 'ContractorName=path/to/returned_boq.xlsx'",
    )
    parser.add_argument("--schema-json", help="Optional WorkbookSchemaContract JSON for .xlsx BOQ ingestion")
    parser.add_argument("--out", help="Output PQS Tender Evaluation .xlsx workbook")
    args = parser.parse_args()

    if args.probe_only:
        probe_target = args.xlsx or args.pte_boq
        if not probe_target:
            parser.error("--probe-only requires --xlsx <path>")
        print(json.dumps(probe_workbook_structure(Path(probe_target)), ensure_ascii=False, indent=2))
        return

    if not args.out:
        parser.error("the following arguments are required: --out")
    if not args.config_json and not args.pte_boq:
        parser.error("either --config-json or --pte-boq is required")

    res = evaluate_tenders(
        Path(args.config_json) if args.config_json else None,
        Path(args.out),
        pte_boq_cli=Path(args.pte_boq) if args.pte_boq else None,
        contractor_boqs_cli=list(args.contractor_boq or []),
        schema_json_cli=Path(args.schema_json) if args.schema_json else None,
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
