#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""Universal Elemental Cost Plan (RICS NRM1 / UniFormat / CSI / CESMM4 / DIN 276) & Functional Unit Benchmark Builder."""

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
    FILL_NAVY,
    FILL_SECTION,
    FONT_FORMULA,
    FONT_FORMULA_BOLD,
    FONT_HEADER,
    auto_fit_columns,
    recalculate_and_verify_xlsx,
)


def _fmt_dec_literal(val: Decimal) -> str:
    """Format Decimal as exact non-scientific numeric literal for Excel formulas (e.g. 10, 1000, 7.5)."""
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
                f"[FAIL] LibreOffice / Formula verification failed on staged workbook '{out_xlsx.name}': {recalc}",
                file=sys.stderr,
            )
            sys.exit(3)
        out_xlsx.parent.mkdir(parents=True, exist_ok=True)
        tmp_commit = out_xlsx.parent / f".{out_xlsx.name}.{os.getpid()}.tmp"
        shutil.copy2(staged_xlsx, tmp_commit)
        os.replace(tmp_commit, out_xlsx)
    return recalc


def _parse_bounded_pct(cfg: dict[str, Any], key: str, *, required: bool) -> tuple[Decimal, bool]:
    """Parse percentage field in [0, 100], returning (decimal_value, explicitly_present)."""
    if key not in cfg or cfg.get(key) is None:
        if required:
            print(f"[FAIL] Zero-Assumption Gate: '{key}' is required.", file=sys.stderr)
            sys.exit(3)
        return Decimal("0"), False
    raw = cfg.get(key)
    val = to_decimal(raw)
    if val is None or val < Decimal("0") or val > Decimal("100"):
        print(
            f"[FAIL] Zero-Assumption Gate: '{key}'={raw!r} must be a valid percentage between 0 and 100.",
            file=sys.stderr,
        )
        sys.exit(3)
    return val, True


def build_cost_plan(cfg_path: Path, out_xlsx: Path) -> dict[str, Any]:
    cfg = json.loads(cfg_path.read_text(encoding="utf-8-sig"))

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
    qty_fmt = "#,##0.00"

    raw_fu_qty = cfg.get("gifa_m2") if cfg.get("gifa_m2") is not None else cfg.get("functional_unit_qty")
    gifa = to_decimal(raw_fu_qty)
    elements: list[dict[str, Any]] = cfg.get("elements") if isinstance(cfg.get("elements"), list) else []

    if gifa is None or gifa <= Decimal("0") or not elements:
        print(
            "[FAIL] Zero-Assumption Gate: gifa_m2 / functional_unit_qty (>0) and non-empty elements are required.",
            file=sys.stderr,
        )
        sys.exit(3)

    prelim_pct, _ = _parse_bounded_pct(cfg, "preliminaries_pct", required=True)
    ohp_pct, _ = _parse_bounded_pct(cfg, "ohp_pct", required=True)
    fees_pct, fees_provided = _parse_bounded_pct(cfg, "project_fees_pct", required=False)
    other_pct, other_pct_provided = _parse_bounded_pct(cfg, "other_dev_costs_pct", required=False)
    risk_pct, _ = _parse_bounded_pct(cfg, "risk_contingency_pct", required=True)
    infl_pct, _ = _parse_bounded_pct(cfg, "inflation_pct", required=False)

    other_amt_provided = "other_dev_costs_amount" in cfg and cfg.get("other_dev_costs_amount") is not None
    other_amt_raw = Decimal("0")
    if other_amt_provided:
        parsed_oa = to_decimal(cfg.get("other_dev_costs_amount"))
        if parsed_oa is None or parsed_oa < Decimal("0"):
            print(
                f"[FAIL] Zero-Assumption Gate: 'other_dev_costs_amount'={cfg.get('other_dev_costs_amount')!r} "
                "must be a valid non-negative amount.",
                file=sys.stderr,
            )
            sys.exit(3)
        other_amt_raw = quantize_dec(parsed_oa, dp)
    if other_pct_provided and other_pct > Decimal("0") and other_amt_provided and other_amt_raw > Decimal("0"):
        print(
            "[FAIL] Ambiguous Group 12 configuration: specify either 'other_dev_costs_pct' or "
            "'other_dev_costs_amount', not both non-zero.",
            file=sys.stderr,
        )
        sys.exit(3)

    measurement_standard = str(cfg.get("measurement_standard") or "RICS NRM1").strip() or "RICS NRM1"
    fu_label = str(cfg.get("functional_unit_label") or "m2 GIFA").strip() or "m2 GIFA"
    default_unit = str(cfg.get("default_unit") or "").strip()
    rtl = bool(cfg.get("rtl", False))
    ui: dict[str, str] = cfg.get("ui_labels") if isinstance(cfg.get("ui_labels"), dict) else {}

    validated_elements: list[tuple[str, str, str, Decimal, Decimal]] = []
    for idx, el in enumerate(elements, start=1):
        if not isinstance(el, dict):
            print(f"[FAIL] Element #{idx} must be a JSON object.", file=sys.stderr)
            sys.exit(3)
        el_code = str(el.get("code") if el.get("code") is not None else f"E-{idx}").strip() or f"E-{idx}"
        el_name = str(el.get("name") or "").strip()
        raw_unit = el.get("unit")
        el_unit = (str(raw_unit).strip() if raw_unit is not None else "") or default_unit
        if not el_unit:
            print(
                f"[FAIL] Zero-Assumption Gate: Element '{el_code}' is missing an explicit 'unit' "
                "(and no top-level 'default_unit' was provided).",
                file=sys.stderr,
            )
            sys.exit(3)
        eq = to_decimal(el.get("quantity"))
        er = to_decimal(el.get("unit_rate"))
        if eq is None or er is None or eq < Decimal("0") or er < Decimal("0"):
            print(
                f"[FAIL] Zero-Assumption Gate: Element '{el_code}' requires non-negative numeric quantity and unit_rate.",
                file=sys.stderr,
            )
            sys.exit(3)
        validated_elements.append((el_code, el_name, el_unit, eq, er))

    wb = openpyxl.Workbook()
    ws = wb.active
    default_sheet_title = (
        "NRM1_Elemental_Cost_Plan"
        if measurement_standard.upper() == "RICS NRM1"
        else "Elemental_Cost_Plan"
    )
    ws.title = str(ui.get("sheet_title") or default_sheet_title)[:31]

    code_col_hdr = "NRM1 Code" if measurement_standard.upper() == "RICS NRM1" else f"{measurement_standard} Code"
    headers = [
        ui.get("col_code", code_col_hdr),
        ui.get("col_description", "Element Group / Description"),
        ui.get("col_unit", "Element Unit"),
        ui.get("col_qty", "Element Qty"),
        ui.get("col_rate", f"Element Rate ({currency})" if currency else "Element Rate"),
        ui.get("col_total", f"Total Cost ({currency})" if currency else "Total Cost"),
        ui.get("col_per_fu", f"Cost / {fu_label}"),
        ui.get("col_share", "% of Base Works"),
    ]
    _append_row_safe_text(ws, headers)
    for c in range(1, len(headers) + 1):
        ws.cell(1, c).font = FONT_HEADER
        ws.cell(1, c).fill = FILL_NAVY

    gifa_lit = _fmt_dec_literal(gifa)
    base_sum = Decimal("0")
    last_el_r = len(validated_elements) + 1
    sub_r = last_el_r + 1

    for idx, (el_code, el_name, el_unit, eq, er) in enumerate(validated_elements, start=2):
        er_q = quantize_dec(er, rdp) if er == quantize_dec(er, rdp) else er
        base_sum += quantize_dec(eq * er, dp)
        _append_row_safe_text(
            ws,
            [
                el_code,
                el_name,
                el_unit,
                eq,
                er_q,
                f"=ROUND(D{idx}*E{idx},{dp})",
                f"=ROUND(F{idx}/{gifa_lit},{dp})",
                f"=IF($F${sub_r}=0,0,F{idx}/$F${sub_r})",
            ],
            formula_cols={6, 7, 8},
        )
        ws.cell(idx, 4).number_format = qty_fmt
        ws.cell(idx, 5).number_format = rate_fmt
        ws.cell(idx, 6).number_format = amt_fmt
        ws.cell(idx, 7).number_format = amt_fmt
        ws.cell(idx, 8).number_format = "0.0%"
        ws.cell(idx, 6).font = FONT_FORMULA
        ws.cell(idx, 7).font = FONT_FORMULA
        ws.cell(idx, 8).font = FONT_FORMULA

    base_sum = quantize_dec(base_sum, dp)

    _append_row_safe_text(
        ws,
        [
            "",
            ui.get("subtotal_base_works", "SUBTOTAL: BUILDING & EXTERNAL WORKS"),
            fu_label,
            gifa,
            "",
            f"=SUM(F2:F{last_el_r})",
            f"=ROUND(F{sub_r}/{gifa_lit},{dp})",
            1.0,
        ],
        formula_cols={6, 7},
    )
    ws.cell(sub_r, 4).number_format = qty_fmt
    ws.cell(sub_r, 8).number_format = "0.0%"
    for cc in range(1, len(headers) + 1):
        ws.cell(sub_r, cc).fill = FILL_SECTION

    cur_r = sub_r
    running_total = base_sum

    # Group 9: Main Contractor's Preliminaries (% of Base Works)
    cur_r += 1
    pre_r = cur_r
    prelim_lit = _fmt_dec_literal(prelim_pct)
    prelim_d = quantize_dec(base_sum * prelim_pct / Decimal("100"), dp)
    running_total += prelim_d
    _append_row_safe_text(
        ws,
        [
            "9",
            f"{ui.get('group_9_prelims', 'Main Contractor Preliminaries')} ({prelim_lit}%)",
            "%",
            prelim_pct,
            "",
            f"=ROUND(F{sub_r}*{prelim_lit}/100,{dp})",
            f"=ROUND(F{pre_r}/{gifa_lit},{dp})",
            "",
        ],
        formula_cols={6, 7},
    )

    # Group 10: Main Contractor's Overheads & Profit (% of Works Cost = Base + Prelims)
    cur_r += 1
    ohp_r = cur_r
    ohp_lit = _fmt_dec_literal(ohp_pct)
    ohp_d = quantize_dec((base_sum + prelim_d) * ohp_pct / Decimal("100"), dp)
    running_total += ohp_d
    _append_row_safe_text(
        ws,
        [
            "10",
            f"{ui.get('group_10_ohp', 'Main Contractor Overheads & Profit')} ({ohp_lit}%)",
            "%",
            ohp_pct,
            "",
            f"=ROUND((F{sub_r}+F{pre_r})*{ohp_lit}/100,{dp})",
            f"=ROUND(F{ohp_r}/{gifa_lit},{dp})",
            "",
        ],
        formula_cols={6, 7},
    )

    # Optional Group 11: Project / Design Team Fees (omitted when 0 unless explicitly provided)
    fees_d = Decimal("0")
    if fees_provided or fees_pct > Decimal("0"):
        cur_r += 1
        fees_r = cur_r
        fees_lit = _fmt_dec_literal(fees_pct)
        fees_d = quantize_dec(running_total * fees_pct / Decimal("100"), dp)
        running_total += fees_d
        _append_row_safe_text(
            ws,
            [
                "11",
                f"{ui.get('group_11_fees', 'Project / Design Team Fees')} ({fees_lit}%)",
                "%",
                fees_pct,
                "",
                f"=ROUND(SUM(F{sub_r}:F{fees_r - 1})*{fees_lit}/100,{dp})",
                f"=ROUND(F{fees_r}/{gifa_lit},{dp})",
                "",
            ],
            formula_cols={6, 7},
        )

    # Optional Group 12: Other Development / Project Costs (omitted when 0)
    other_d = Decimal("0")
    if other_amt_provided and other_amt_raw > Decimal("0"):
        cur_r += 1
        other_r = cur_r
        other_d = other_amt_raw
        running_total += other_d
        _append_row_safe_text(
            ws,
            [
                "12",
                ui.get("group_12_other", "Other Development / Project Costs"),
                currency or "LS",
                Decimal("1"),
                other_d,
                f"=ROUND(D{other_r}*E{other_r},{dp})",
                f"=ROUND(F{other_r}/{gifa_lit},{dp})",
                "",
            ],
            formula_cols={6, 7},
        )
        ws.cell(other_r, 5).number_format = amt_fmt
    elif other_pct_provided and other_pct > Decimal("0"):
        cur_r += 1
        other_r = cur_r
        other_lit = _fmt_dec_literal(other_pct)
        other_d = quantize_dec(running_total * other_pct / Decimal("100"), dp)
        running_total += other_d
        _append_row_safe_text(
            ws,
            [
                "12",
                f"{ui.get('group_12_other', 'Other Development / Project Costs')} ({other_lit}%)",
                "%",
                other_pct,
                "",
                f"=ROUND(SUM(F{sub_r}:F{other_r - 1})*{other_lit}/100,{dp})",
                f"=ROUND(F{other_r}/{gifa_lit},{dp})",
                "",
            ],
            formula_cols={6, 7},
        )

    # Group 13: Risk / Contingency Allowances
    prev_before_risk_r = cur_r
    cur_r += 1
    rsk_r = cur_r
    risk_lit = _fmt_dec_literal(risk_pct)
    rsk_d = quantize_dec(running_total * risk_pct / Decimal("100"), dp)
    running_total += rsk_d
    risk_base_expr = (
        f"(F{sub_r}+F{pre_r}+F{ohp_r})"
        if prev_before_risk_r == ohp_r
        else f"SUM(F{sub_r}:F{prev_before_risk_r})"
    )
    _append_row_safe_text(
        ws,
        [
            "13",
            f"{ui.get('group_13_risk', 'Risk / Contingency Allowances')} ({risk_lit}%)",
            "%",
            risk_pct,
            "",
            f"=ROUND({risk_base_expr}*{risk_lit}/100,{dp})",
            f"=ROUND(F{rsk_r}/{gifa_lit},{dp})",
            "",
        ],
        formula_cols={6, 7},
    )

    # Optional Group 14: Inflation Allowances (omitted when 0)
    infl_d = Decimal("0")
    if infl_pct > Decimal("0"):
        cur_r += 1
        infl_r = cur_r
        infl_lit = _fmt_dec_literal(infl_pct)
        infl_d = quantize_dec(running_total * infl_pct / Decimal("100"), dp)
        running_total += infl_d
        _append_row_safe_text(
            ws,
            [
                "14",
                f"{ui.get('group_14_inflation', 'Inflation Allowances')} ({infl_lit}%)",
                "%",
                infl_pct,
                "",
                f"=ROUND(SUM(F{sub_r}:F{rsk_r})*{infl_lit}/100,{dp})",
                f"=ROUND(F{infl_r}/{gifa_lit},{dp})",
                "",
            ],
            formula_cols={6, 7},
        )

    last_allowance_r = cur_r
    tot_r = last_allowance_r + 1
    tot_d = quantize_dec(running_total, dp)
    _append_row_safe_text(
        ws,
        [
            "TOTAL",
            ui.get("total_cost_limit", "TOTAL COST LIMIT (EXCL. VAT)"),
            fu_label,
            gifa,
            "",
            f"=SUM(F{sub_r}:F{last_allowance_r})",
            f"=ROUND(F{tot_r}/{gifa_lit},{dp})",
            "",
        ],
        formula_cols={6, 7},
    )
    for cc in range(1, len(headers) + 1):
        ws.cell(tot_r, cc).fill = FILL_SECTION

    for rr in range(sub_r, tot_r + 1):
        ws.cell(rr, 4).number_format = qty_fmt
        ws.cell(rr, 6).number_format = amt_fmt
        ws.cell(rr, 7).number_format = amt_fmt
        ws.cell(rr, 6).font = FONT_FORMULA_BOLD if rr in (sub_r, tot_r) else FONT_FORMULA
        ws.cell(rr, 7).font = FONT_FORMULA_BOLD if rr in (sub_r, tot_r) else FONT_FORMULA

    auto_fit_columns(ws, rtl=rtl)
    recalc = _atomic_verify_and_save_workbook(wb, out_xlsx)

    cost_per_fu = quantize_dec(tot_d / gifa, dp)

    return {
        "status": "ok",
        "cost_plan_workbook": str(out_xlsx),
        "measurement_standard": measurement_standard,
        "currency": currency,
        "currency_decimals": dp,
        "gifa_m2": str(gifa),
        "functional_unit_qty": str(gifa),
        "functional_unit_label": fu_label,
        "base_works_total": str(base_sum),
        "preliminaries_amount": str(quantize_dec(prelim_d, dp)),
        "ohp_amount": str(quantize_dec(ohp_d, dp)),
        "project_fees_amount": str(quantize_dec(fees_d, dp)),
        "other_dev_costs_amount": str(quantize_dec(other_d, dp)),
        "risk_contingency_amount": str(quantize_dec(rsk_d, dp)),
        "inflation_amount": str(quantize_dec(infl_d, dp)),
        "total_cost_limit": str(tot_d),
        "cost_per_m2_gifa": str(cost_per_fu),
        "cost_per_functional_unit": str(cost_per_fu),
        "formula_verification": recalc,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Build Universal Elemental Cost Plan (RICS NRM1 / UniFormat / CSI / DIN 276).")
    parser.add_argument("--config-json", required=True)
    parser.add_argument("--out", required=True)
    args = parser.parse_args()
    print(json.dumps(build_cost_plan(Path(args.config_json), Path(args.out)), ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
