#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""Employer Development CapEx Budget & Monthly Funding Drawdown S-Curve Builder."""

from __future__ import annotations

import argparse
import json
import math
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


def _parse_strict_int(val: Any, field_name: str, *, min_val: int = 0) -> int:
    if val is None or isinstance(val, (bool, float)):
        print(f"[FAIL] Zero-Assumption Gate: '{field_name}'={val!r} must be an exact integer >= {min_val}.", file=sys.stderr)
        sys.exit(3)
    if isinstance(val, int):
        iv = val
    elif isinstance(val, str) and val.strip():
        s = val.strip()
        if not (s.isdigit() or (s[0] in "+-" and s[1:].isdigit())):
            print(f"[FAIL] Zero-Assumption Gate: '{field_name}'={val!r} must be an integer >= {min_val}.", file=sys.stderr)
            sys.exit(3)
        iv = int(s)
    else:
        print(f"[FAIL] Zero-Assumption Gate: '{field_name}'={val!r} must be an integer >= {min_val}.", file=sys.stderr)
        sys.exit(3)
    if iv < min_val:
        print(f"[FAIL] Zero-Assumption Gate: '{field_name}'={iv} must be >= {min_val}.", file=sys.stderr)
        sys.exit(3)
    return iv


def build_capex_model(cfg_path: Path, out_xlsx: Path) -> dict[str, Any]:
    cfg = json.loads(cfg_path.read_text(encoding="utf-8-sig"))

    currency_raw = cfg.get("currency")
    currency = str(currency_raw).strip().upper() if currency_raw is not None and str(currency_raw).strip() else None
    try:
        dp = resolve_currency_decimals(currency, cfg.get("currency_decimals"))
    except ValueError as exc:
        print(f"[FAIL] Invalid currency precision configuration: {exc}", file=sys.stderr)
        sys.exit(3)

    amt_fmt = excel_number_format(dp)
    zero_q = quantize_dec(Decimal("0"), dp)
    rtl = bool(cfg.get("rtl", False))
    ui: dict[str, str] = cfg.get("ui_labels") if isinstance(cfg.get("ui_labels"), dict) else {}

    dur_m = _parse_strict_int(cfg.get("construction_months"), "construction_months", min_val=1)
    dlp_m = _parse_strict_int(cfg.get("dlp_months", 0), "dlp_months", min_val=0)
    lag_m = _parse_strict_int(cfg.get("payment_lag_months", 0), "payment_lag_months", min_val=0)

    adv_pct = to_decimal(cfg.get("advance_payment_pct"))
    ret_pct = to_decimal(cfg.get("retention_pct"))
    cont_pct = to_decimal(cfg.get("employer_contingency_pct"))
    capex_lines: list[dict[str, Any]] = cfg.get("capex_packages") if isinstance(cfg.get("capex_packages"), list) else []

    if any(x is None for x in (adv_pct, ret_pct, cont_pct)) or not capex_lines:
        print(
            "[FAIL] Zero-Assumption Gate: construction_months, advance_payment_pct, retention_pct, "
            "employer_contingency_pct, and non-empty capex_packages are required.",
            file=sys.stderr,
        )
        sys.exit(3)
    assert adv_pct is not None and ret_pct is not None and cont_pct is not None

    for label, pct in (
        ("advance_payment_pct", adv_pct),
        ("retention_pct", ret_pct),
        ("employer_contingency_pct", cont_pct),
    ):
        if not (Decimal("0") <= pct <= Decimal("100")):
            print(f"[FAIL] Zero-Assumption Gate: {label}={pct} must be between 0 and 100.", file=sys.stderr)
            sys.exit(3)

    if adv_pct + ret_pct > Decimal("100"):
        print(
            f"[FAIL] Zero-Assumption Gate: advance_payment_pct ({adv_pct}%) + retention_pct ({ret_pct}%) cannot exceed 100%.",
            file=sys.stderr,
        )
        sys.exit(3)

    ret_cap_pct: Decimal | None = None
    if "retention_cap_pct" in cfg and cfg.get("retention_cap_pct") is not None:
        ret_cap_pct = to_decimal(cfg.get("retention_cap_pct"))
        if ret_cap_pct is None or not (Decimal("0") <= ret_cap_pct <= Decimal("100")):
            print(
                f"[FAIL] Zero-Assumption Gate: retention_cap_pct={cfg.get('retention_cap_pct')!r} must be between 0 and 100.",
                file=sys.stderr,
            )
            sys.exit(3)

    default_toc_rel = "100" if dlp_m == 0 else "50"
    toc_rel_pct = to_decimal(cfg.get("toc_retention_release_pct", default_toc_rel))
    if toc_rel_pct is None or not (Decimal("0") <= toc_rel_pct <= Decimal("100")):
        print(
            f"[FAIL] Zero-Assumption Gate: toc_retention_release_pct={cfg.get('toc_retention_release_pct')!r} must be between 0 and 100.",
            file=sys.stderr,
        )
        sys.exit(3)
    if dlp_m == 0 and toc_rel_pct != Decimal("100"):
        print(
            "[FAIL] toc_retention_release_pct must be 100 when dlp_months == 0 so retention is fully released.",
            file=sys.stderr,
        )
        sys.exit(3)

    # Monthly work weights: custom_monthly_weights or standard logistic S-curve
    if "custom_monthly_weights" in cfg and cfg.get("custom_monthly_weights") is not None:
        raw_cw = cfg.get("custom_monthly_weights")
        if not isinstance(raw_cw, list) or len(raw_cw) != dur_m:
            print(
                f"[FAIL] custom_monthly_weights must be a list of length construction_months ({dur_m}).",
                file=sys.stderr,
            )
            sys.exit(3)
        parsed_cw: list[Decimal] = []
        for idx_w, w_item in enumerate(raw_cw, start=1):
            wd = to_decimal(w_item)
            if wd is None or wd < Decimal("0"):
                print(f"[FAIL] custom_monthly_weights[{idx_w}]={w_item!r} must be >= 0.", file=sys.stderr)
                sys.exit(3)
            parsed_cw.append(wd)
        cw_sum = sum(parsed_cw, Decimal("0"))
        if cw_sum <= Decimal("0"):
            print("[FAIL] custom_monthly_weights sum must be > 0.", file=sys.stderr)
            sys.exit(3)
        weights = [quantize_dec(w / cw_sum, 6) for w in parsed_cw]
        weights[-1] += Decimal("1") - sum(weights, Decimal("0"))
    else:
        raw_s = [1.0 / (1.0 + math.exp(-6.0 * ((t / dur_m) - 0.5))) for t in range(dur_m + 1)]
        s_norm = [(raw_s[t] - raw_s[0]) / (raw_s[-1] - raw_s[0]) for t in range(dur_m + 1)]
        weights = [Decimal(str(round(s_norm[t] - s_norm[t - 1], 6))) for t in range(1, dur_m + 1)]
        weights[-1] += Decimal("1") - sum(weights, Decimal("0"))

    wb = openpyxl.Workbook()
    ws_b = wb.active
    ws_b.title = "Employer_CapEx_Summary"
    ws_d = wb.create_sheet("Monthly_Drawdown_Schedule")

    sum_headers = [
        ui.get("col_code", "Code"),
        ui.get("col_bucket", "CapEx Budget Bucket"),
        ui.get("col_category", "Category"),
        ui.get("col_amount", f"Approved Amount ({currency})" if currency else "Approved Amount"),
        ui.get("col_share", "% of Base CapEx"),
    ]
    _append_row_safe_text(ws_b, sum_headers)
    for c in range(1, len(sum_headers) + 1):
        ws_b.cell(1, c).font = FONT_HEADER
        ws_b.cell(1, c).fill = FILL_NAVY

    base_capex = zero_q
    ret_base = zero_q
    non_ret_scurve_base = zero_q
    non_ret_scheduled_by_month: dict[int, Decimal] = {}
    sub_r = len(capex_lines) + 2

    for idx, ln in enumerate(capex_lines, start=2):
        if not isinstance(ln, dict):
            print(f"[FAIL] CapEx package #{idx - 1} must be a JSON object.", file=sys.stderr)
            sys.exit(3)
        pkg_code = str(ln.get("code") if ln.get("code") is not None else f"CAP-{idx - 1:02d}").strip()
        amt_raw = to_decimal(ln.get("amount"))
        if amt_raw is None or amt_raw < Decimal("0"):
            print(
                f"[FAIL] Zero-Assumption Gate: CapEx package '{pkg_code}' requires a non-negative numeric amount (got {ln.get('amount')!r}).",
                file=sys.stderr,
            )
            sys.exit(3)

        subj_flag = ln.get("subject_to_advance_retention", True)
        if not isinstance(subj_flag, bool):
            print(
                f"[FAIL] CapEx package '{pkg_code}' field 'subject_to_advance_retention' must be boolean.",
                file=sys.stderr,
            )
            sys.exit(3)

        dm_val: int | None = None
        if "drawdown_month" in ln and ln.get("drawdown_month") is not None:
            dm_val = _parse_strict_int(ln.get("drawdown_month"), f"{pkg_code}.drawdown_month", min_val=0)
            if dm_val > dur_m:
                print(
                    f"[FAIL] CapEx package '{pkg_code}' drawdown_month={dm_val} exceeds construction_months={dur_m}.",
                    file=sys.stderr,
                )
                sys.exit(3)

        amt = quantize_dec(amt_raw, dp)
        base_capex += amt

        if subj_flag:
            ret_base += amt
        else:
            if dm_val is not None:
                non_ret_scheduled_by_month[dm_val] = non_ret_scheduled_by_month.get(dm_val, zero_q) + amt
            else:
                non_ret_scurve_base += amt

        _append_row_safe_text(
            ws_b,
            [
                pkg_code,
                str(ln.get("name") or ""),
                str(ln.get("category") or "Construction"),
                amt,
                f"=IF($D${sub_r}=0,0,D{idx}/$D${sub_r})",
            ],
            formula_cols={5},
        )
        ws_b.cell(idx, 4).number_format = amt_fmt
        ws_b.cell(idx, 5).number_format = "0.0%"
        ws_b.cell(idx, 5).font = FONT_FORMULA

    if base_capex <= Decimal("0"):
        print("[FAIL] Zero-Assumption Gate: total base_capex must be > 0.", file=sys.stderr)
        sys.exit(3)

    cont_lit = _fmt_dec_literal(cont_pct)
    _append_row_safe_text(
        ws_b,
        ["", ui.get("subtotal_base_capex", "SUBTOTAL BASE CAPEX"), "", f"=SUM(D2:D{sub_r - 1})", 1.0],
        formula_cols={4},
    )
    ws_b.cell(sub_r, 5).number_format = "0.0%"

    cont_r = sub_r + 1
    _append_row_safe_text(
        ws_b,
        [
            "",
            f"{ui.get('contingency_reserve', 'Employer Contingency Reserve')} ({cont_lit}%)",
            "Reserve",
            f"=ROUND(D{sub_r}*{cont_lit}/100,{dp})",
            "",
        ],
        formula_cols={4},
    )

    tot_r = cont_r + 1
    _append_row_safe_text(
        ws_b,
        [
            "",
            ui.get("total_approved_capex", "TOTAL APPROVED DEVELOPMENT CAPEX"),
            "",
            f"=D{sub_r}+D{cont_r}",
            "",
        ],
        formula_cols={4},
    )

    for rr in (sub_r, cont_r, tot_r):
        ws_b.cell(rr, 4).number_format = amt_fmt
        ws_b.cell(rr, 4).font = FONT_FORMULA_BOLD if rr != cont_r else FONT_FORMULA
        if rr in (sub_r, tot_r):
            for cc in range(1, len(sum_headers) + 1):
                ws_b.cell(rr, cc).fill = FILL_SECTION

    auto_fit_columns(ws_b, rtl=rtl)

    cont_amt = quantize_dec(base_capex * cont_pct / Decimal("100"), dp)
    total_capex = quantize_dec(base_capex + cont_amt, dp)

    # Monthly Employer Funding Drawdown
    adv_amt = quantize_dec(ret_base * adv_pct / Decimal("100"), dp)
    ret_cap_amt = quantize_dec(ret_base * ret_cap_pct / Decimal("100"), dp) if ret_cap_pct is not None else None

    ret_total = zero_q
    gross_ret_acc = zero_q
    rec_acc = zero_q
    non_ret_acc = zero_q
    cont_acc = zero_q

    m0_draw = quantize_dec(adv_amt + non_ret_scheduled_by_month.get(0, zero_q), dp)
    outflow_by_funding_month: dict[int, Decimal] = {}

    for m in range(1, dur_m + 1):
        w = weights[m - 1]
        if m < dur_m:
            gross_ret = quantize_dec(ret_base * w, dp)
            rec = quantize_dec(gross_ret * adv_pct / Decimal("100"), dp)
            gross_non_ret = quantize_dec(non_ret_scurve_base * w, dp)
            cont_draw = quantize_dec(cont_amt * w, dp)
        else:
            gross_ret = ret_base - gross_ret_acc
            rec = adv_amt - rec_acc
            gross_non_ret = non_ret_scurve_base - non_ret_acc
            cont_draw = cont_amt - cont_acc

        gross_ret_acc += gross_ret
        rec_acc += rec
        non_ret_acc += gross_non_ret
        cont_acc += cont_draw

        raw_ret = quantize_dec(gross_ret * ret_pct / Decimal("100"), dp)
        if ret_cap_amt is not None:
            ret = max(zero_q, min(raw_ret, ret_cap_amt - ret_total))
        else:
            ret = raw_ret
        ret_total += ret

        sched_m = non_ret_scheduled_by_month.get(m, zero_q)
        net_work_draw = quantize_dec((gross_ret - rec - ret) + gross_non_ret + sched_m + cont_draw, dp)
        pay_m = m + lag_m
        outflow_by_funding_month[pay_m] = outflow_by_funding_month.get(pay_m, zero_q) + net_work_draw

    monthly_draws: list[tuple[str, Decimal]] = [
        (ui.get("month_0_advance", "Month 0 (Advance)"), m0_draw)
    ]
    last_ipc_m = dur_m + lag_m
    for fm in range(1, last_ipc_m + 1):
        monthly_draws.append((f"{ui.get('month_prefix', 'Month')} {fm}", outflow_by_funding_month.get(fm, zero_q)))

    toc_m = last_ipc_m + 1
    if dlp_m == 0:
        monthly_draws.append((f"{ui.get('month_prefix', 'Month')} {toc_m} (Retention Release)", ret_total))
    else:
        toc_rel = quantize_dec(ret_total * toc_rel_pct / Decimal("100"), dp)
        dlp_rel = quantize_dec(ret_total - toc_rel, dp)
        dlp_end_m = toc_m + dlp_m
        monthly_draws.append((f"{ui.get('month_prefix', 'Month')} {toc_m} (TOC Retention Release)", toc_rel))
        monthly_draws.append((f"{ui.get('month_prefix', 'Month')} {dlp_end_m} (Final DLP Retention Release)", dlp_rel))

    draw_sum = quantize_dec(sum((v for _, v in monthly_draws), zero_q), dp)
    if draw_sum != total_capex:
        # Exact penny safeguard on final row
        lbl_last, val_last = monthly_draws[-1]
        monthly_draws[-1] = (lbl_last, quantize_dec(val_last + (total_capex - draw_sum), dp))

    draw_headers = [
        ui.get("col_month", "Month"),
        ui.get("col_monthly_draw", "Monthly Funding Drawdown"),
        ui.get("col_cum_draw", "Cumulative Funding Required"),
        ui.get("col_pct_capex", "% of Approved CapEx"),
    ]
    _append_row_safe_text(ws_d, draw_headers)
    for c in range(1, len(draw_headers) + 1):
        ws_d.cell(1, c).font = FONT_HEADER
        ws_d.cell(1, c).fill = FILL_NAVY

    # Keep Col B strictly period drawdown Decimal values (no bottom Total row in Col B!)
    for idx_d, (mlbl, mval) in enumerate(monthly_draws, start=2):
        _append_row_safe_text(
            ws_d,
            [
                mlbl,
                mval,
                f"=SUM($B$2:B{idx_d})",
                f"=IF(Employer_CapEx_Summary!$D${tot_r}=0,0,C{idx_d}/Employer_CapEx_Summary!$D${tot_r})",
            ],
            formula_cols={3, 4},
        )
        ws_d.cell(idx_d, 2).number_format = amt_fmt
        ws_d.cell(idx_d, 3).number_format = amt_fmt
        ws_d.cell(idx_d, 4).number_format = "0.0%"
        ws_d.cell(idx_d, 3).font = FONT_FORMULA
        ws_d.cell(idx_d, 4).font = FONT_FORMULA

    auto_fit_columns(ws_d, rtl=rtl)

    recalc = _atomic_verify_and_save_workbook(wb, out_xlsx)

    return {
        "status": "ok",
        "capex_workbook": str(out_xlsx),
        "currency": currency,
        "currency_decimals": dp,
        "base_capex": str(base_capex),
        "retention_subject_base_capex": str(ret_base),
        "non_retention_base_capex": str(quantize_dec(base_capex - ret_base, dp)),
        "contingency_reserve": str(cont_amt),
        "total_approved_capex": str(total_capex),
        "total_retention_held": str(ret_total),
        "drawdown_periods_count": len(monthly_draws),
        "formula_verification": recalc,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Build Employer CapEx & Funding Drawdown Workbook.")
    parser.add_argument("--config-json", required=True)
    parser.add_argument("--out", required=True)
    args = parser.parse_args()
    print(json.dumps(build_capex_model(Path(args.config_json), Path(args.out)), ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
