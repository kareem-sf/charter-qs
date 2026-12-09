#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""CharterQS v0.0.1 Commercial Closer — Preliminaries, S-Curve Financing, Markup Spreader & Non-Destructive Client BOQ Write-Back."""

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
    resolve_rate_decimals,
    to_decimal,
)
from qs_excel_engine import (  # noqa: E402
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
    writeback_rates_to_client_boq,
)
from qs_graph_db import TenderGraphDB  # noqa: E402


def _fmt_dec_plain(val: Decimal) -> str:
    s = format(val.normalize(), "f")
    return s if s else "0"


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


def _parse_preliminary_qty_rate(p: Any, rdp: int) -> tuple[Decimal, Decimal]:
    if not isinstance(p, dict):
        print(f"[FAIL] [INVALID_PRELIMINARY_ITEM] Preliminary item must be a JSON object: {p!r}", file=sys.stderr)
        sys.exit(3)
    raw_pq = p.get("quantity") if p.get("quantity") is not None else p.get("qty")
    raw_pr = (
        p.get("unit_rate")
        if p.get("unit_rate") is not None
        else (p.get("monthly_or_unit_rate") if p.get("monthly_or_unit_rate") is not None else p.get("rate"))
    )
    pq_missing = raw_pq is None or (isinstance(raw_pq, str) and raw_pq.strip() == "")
    pr_missing = raw_pr is None or (isinstance(raw_pr, str) and raw_pr.strip() == "")
    if pq_missing or pr_missing:
        print(
            f"[FAIL] [INVALID_PRELIMINARY_ITEM] Preliminary item missing explicit quantity/qty or unit_rate/monthly_or_unit_rate/rate: {p!r}",
            file=sys.stderr,
        )
        sys.exit(3)
    pq = to_decimal(raw_pq)
    pr = to_decimal(raw_pr)
    if pq is None or pr is None or pq < Decimal("0") or pr < Decimal("0"):
        print(
            f"[FAIL] [INVALID_PRELIMINARY_ITEM] Preliminary item has invalid or negative quantity/rate: {p!r}",
            file=sys.stderr,
        )
        sys.exit(3)
    return pq, quantize_dec(pr, rdp)


def _resolve_item_kind(it: dict[str, Any]) -> str:
    rk = str(it.get("row_kind") or "").strip().upper()
    cr = str(it.get("cost_route") or it.get("pricing_method") or "").strip().upper()
    if rk == "PROVISIONAL_SUM" or cr == "PROVISIONAL_SUM":
        return "PROVISIONAL_SUM"
    if rk == "RATE_ONLY" or cr == "RATE_ONLY":
        return "RATE_ONLY"
    return "MEASURED_ITEM"


def _resolve_ps_allowance(it: dict[str, Any], dp: int) -> tuple[Decimal, Decimal]:
    """Return `(ps_total_allowance, display_qty)` or fail closed (`exit 3` `[INVALID_PROVISIONAL_SUM]`)."""
    mid = it.get("master_boq_id", "<unknown>")
    raw_q = it.get("quantity")
    if raw_q is not None and str(raw_q).strip() != "":
        q_parsed = to_decimal(raw_q)
        if q_parsed is None or q_parsed < Decimal("0"):
            print(
                f"[FAIL] [INVALID_PROVISIONAL_SUM] Provisional Sum '{mid}' has invalid quantity: {raw_q!r}",
                file=sys.stderr,
            )
            sys.exit(3)
    else:
        q_parsed = None

    for key in ("dry_amount", "provisional_sum_amount", "total_dry_cost", "amount"):
        raw_v = it.get(key)
        if raw_v is not None and str(raw_v).strip() != "":
            d = to_decimal(raw_v)
            if d is None or d <= Decimal("0"):
                print(
                    f"[FAIL] [INVALID_PROVISIONAL_SUM] Provisional Sum '{mid}' has invalid or non-positive '{key}': {raw_v!r}",
                    file=sys.stderr,
                )
                sys.exit(3)
            q_disp = q_parsed if (q_parsed is not None and q_parsed > Decimal("0")) else Decimal("1")
            amt_q = quantize_dec(d, dp)
            if amt_q <= Decimal("0"):
                print(
                    f"[FAIL] [INVALID_PROVISIONAL_SUM] Provisional Sum '{mid}' rounds to <= 0.",
                    file=sys.stderr,
                )
                sys.exit(3)
            return amt_q, q_disp

    raw_r = (
        it.get("dry_unit_rate")
        if (it.get("dry_unit_rate") is not None and str(it.get("dry_unit_rate")).strip() != "")
        else it.get("unit_rate")
    )
    r_dec = to_decimal(raw_r)
    q_eff = q_parsed if q_parsed is not None else Decimal("1")
    if r_dec is None or r_dec <= Decimal("0") or q_eff <= Decimal("0"):
        print(
            f"[FAIL] [INVALID_PROVISIONAL_SUM] Provisional Sum '{mid}' missing positive allowance "
            "(dry_amount / provisional_sum_amount / total_dry_cost / amount / dry_unit_rate).",
            file=sys.stderr,
        )
        sys.exit(3)
    amt_q = quantize_dec(q_eff * r_dec, dp)
    if amt_q <= Decimal("0"):
        print(
            f"[FAIL] [INVALID_PROVISIONAL_SUM] Provisional Sum '{mid}' allowance evaluates to <= 0.",
            file=sys.stderr,
        )
        sys.exit(3)
    return amt_q, q_eff


def _resolve_discipline_weight(trade_weights: dict[str, Any], disc: str) -> Decimal:
    if disc not in trade_weights:
        return Decimal("1.0")
    raw_w = trade_weights[disc]
    if raw_w is None or (isinstance(raw_w, str) and raw_w.strip() == ""):
        print(f"[FAIL] Invalid null/empty discipline_markup_weights entry for '{disc}'.", file=sys.stderr)
        sys.exit(3)
    w_dec = to_decimal(raw_w)
    if w_dec is None or w_dec < Decimal("0"):
        print(
            f"[FAIL] Invalid or negative discipline_markup_weights entry for '{disc}': {raw_w!r}",
            file=sys.stderr,
        )
        sys.exit(3)
    return w_dec


def close_commercial_bid(
    config_path: Path,
    settlement_xlsx: Path,
    client_boq_orig: Path | None = None,
    schema_json_path: Path | None = None,
    client_boq_out: Path | None = None,
    db_path: Path | None = None,
) -> dict[str, Any]:
    wb_args = (client_boq_orig is not None, schema_json_path is not None, client_boq_out is not None)
    if any(wb_args) and not all(wb_args):
        missing_flags = [
            flag
            for flag, ok in (
                ("--client-boq", client_boq_orig is not None),
                ("--schema-json", schema_json_path is not None),
                ("--out-priced-boq", client_boq_out is not None),
            )
            if not ok
        ]
        print(
            f"[FAIL] Partial Client BOQ write-back arguments: missing {missing_flags}. "
            "Supply all three of --client-boq, --schema-json, and --out-priced-boq, or omit all three.",
            file=sys.stderr,
        )
        sys.exit(2)

    cfg = json.loads(config_path.read_text(encoding="utf-8-sig"))

    # Strict Zero-Assumption Gate on all commercial closure inputs!
    required_top = [
        "duration_months",
        "ohp_markup_pct",
        "risk_contingency_pct",
        "cashflow_terms",
        "preliminaries",
        "dry_cost_items",
    ]
    missing_top = [k for k in required_top if cfg.get(k) is None]
    if missing_top:
        print(f"[FAIL] Zero-Assumption Commercial Gate: missing confirmed fields {missing_top}", file=sys.stderr)
        sys.exit(3)

    try:
        dur_m = int(cfg["duration_months"])
    except (TypeError, ValueError):
        print(f"[FAIL] Invalid duration_months: {cfg.get('duration_months')!r}", file=sys.stderr)
        sys.exit(3)
    if dur_m < 1:
        print("[FAIL] duration_months must be >= 1.", file=sys.stderr)
        sys.exit(3)

    currency = str(cfg.get("currency") or "").strip().upper()
    dp = resolve_currency_decimals(currency or None, cfg.get("currency_decimals"))
    rdp = resolve_rate_decimals(dp, cfg.get("rate_decimals"))
    minor_amt = Decimal(10) ** (-dp) if dp > 0 else Decimal("1")
    rate_quantum = Decimal(10) ** (-rdp) if rdp > 0 else Decimal("1")
    zero_amt = quantize_dec(Decimal("0"), dp)
    zero_rate = quantize_dec(Decimal("0"), rdp)
    amt_fmt = excel_number_format(dp)
    rate_fmt = excel_number_format(rdp)
    ui_labels: dict[str, str] = cfg.get("ui_labels") or {}
    rtl = bool(cfg.get("rtl", False))

    ohp_pct = to_decimal(cfg["ohp_markup_pct"])
    risk_pct = to_decimal(cfg["risk_contingency_pct"])
    cf = cfg["cashflow_terms"]
    if not isinstance(cf, dict):
        print("[FAIL] 'cashflow_terms' must be a JSON object.", file=sys.stderr)
        sys.exit(3)

    adv_pct = to_decimal(cf.get("advance_payment_pct"))
    ret_pct = to_decimal(cf.get("retention_pct"))
    try:
        pay_lag_m = int(cf["payment_lag_months"]) if cf.get("payment_lag_months") is not None else -1
    except (TypeError, ValueError):
        pay_lag_m = -1
    cap_cost_annual_pct = to_decimal(cf.get("annual_cost_of_capital_pct"))

    if any(x is None for x in (ohp_pct, risk_pct, adv_pct, ret_pct, cap_cost_annual_pct)) or pay_lag_m < 0:
        print("[FAIL] Zero-Assumption Commercial Gate: incomplete cashflow_terms or markup percentages.", file=sys.stderr)
        sys.exit(3)
    assert ohp_pct is not None and risk_pct is not None and adv_pct is not None and ret_pct is not None and cap_cost_annual_pct is not None

    if (
        ohp_pct < Decimal("0")
        or risk_pct < Decimal("0")
        or not (Decimal("0") <= adv_pct < Decimal("100"))
        or not (Decimal("0") <= ret_pct < Decimal("100"))
        or cap_cost_annual_pct < Decimal("0")
    ):
        print("[FAIL] Out-of-range percentage in commercial closure configuration.", file=sys.stderr)
        sys.exit(3)

    raw_ret_cap = cf.get("retention_cap_pct") if cf.get("retention_cap_pct") is not None else cfg.get("retention_cap_pct")
    ret_cap_pct: Decimal | None = None
    if raw_ret_cap is not None and str(raw_ret_cap).strip() != "":
        ret_cap_pct = to_decimal(raw_ret_cap)
        if ret_cap_pct is None or not (Decimal("0") <= ret_cap_pct <= Decimal("100")):
            print(f"[FAIL] Invalid retention_cap_pct: {raw_ret_cap!r} (must be in [0, 100]).", file=sys.stderr)
            sys.exit(3)

    raw_dlp = cf.get("dlp_months") if cf.get("dlp_months") is not None else cfg.get("dlp_months", 0)
    try:
        dlp_m = int(raw_dlp) if raw_dlp is not None and str(raw_dlp).strip() != "" else 0
    except (TypeError, ValueError):
        print(f"[FAIL] Invalid dlp_months: {raw_dlp!r}", file=sys.stderr)
        sys.exit(3)
    if dlp_m < 0:
        print(f"[FAIL] dlp_months must be >= 0, got {dlp_m}.", file=sys.stderr)
        sys.exit(3)

    raw_toc_rel = (
        cf.get("toc_retention_release_pct")
        if cf.get("toc_retention_release_pct") is not None
        else cfg.get("toc_retention_release_pct")
    )
    if raw_toc_rel is not None and str(raw_toc_rel).strip() != "":
        toc_release_pct = to_decimal(raw_toc_rel)
        if toc_release_pct is None or not (Decimal("0") <= toc_release_pct <= Decimal("100")):
            print(
                f"[FAIL] Invalid toc_retention_release_pct: {raw_toc_rel!r} (must be in [0, 100]).",
                file=sys.stderr,
            )
            sys.exit(3)
    else:
        toc_release_pct = Decimal("50") if dlp_m > 0 else Decimal("100")

    raw_custom_weights = (
        cf.get("custom_monthly_weights")
        if cf.get("custom_monthly_weights") is not None
        else cfg.get("custom_monthly_weights")
    )
    if raw_custom_weights is not None:
        if not isinstance(raw_custom_weights, list) or len(raw_custom_weights) != dur_m:
            print(
                f"[FAIL] custom_monthly_weights must be a list of length duration_months ({dur_m}).",
                file=sys.stderr,
            )
            sys.exit(3)
        parsed_w: list[Decimal] = []
        for idx_w, w_item in enumerate(raw_custom_weights, start=1):
            wd = to_decimal(w_item)
            if wd is None or wd < Decimal("0"):
                print(f"[FAIL] Invalid weight in custom_monthly_weights at month {idx_w}: {w_item!r}", file=sys.stderr)
                sys.exit(3)
            parsed_w.append(wd)
        sum_w = sum(parsed_w, Decimal("0"))
        if sum_w <= Decimal("0"):
            print("[FAIL] sum(custom_monthly_weights) must be > 0.", file=sys.stderr)
            sys.exit(3)
        monthly_weights = [w / sum_w for w in parsed_w]
    else:
        raw_s_vals = [1.0 / (1.0 + math.exp(-6.0 * ((t / dur_m) - 0.5))) for t in range(dur_m + 1)]
        s_norm = [(raw_s_vals[t] - raw_s_vals[0]) / (raw_s_vals[-1] - raw_s_vals[0]) for t in range(dur_m + 1)]
        monthly_weights = [Decimal(str(round(s_norm[t] - s_norm[t - 1], 6))) for t in range(1, dur_m + 1)]
        monthly_weights[-1] += Decimal("1") - sum(monthly_weights, Decimal("0"))

    prelims: list[dict[str, Any]] = cfg["preliminaries"]
    dry_items: list[dict[str, Any]] = cfg["dry_cost_items"]
    trade_weights: dict[str, Any] = cfg.get("discipline_markup_weights") or {}
    if not isinstance(trade_weights, dict):
        print("[FAIL] 'discipline_markup_weights' must be a JSON object.", file=sys.stderr)
        sys.exit(3)

    measured_dry_sum = zero_amt
    prov_sum_total = zero_amt
    ps_resolved_by_id: dict[str, tuple[Decimal, Decimal]] = {}

    for it in dry_items:
        mid = str(it.get("master_boq_id") or "").strip()
        if not mid:
            print("[FAIL] Every dry_cost_items entry must specify 'master_boq_id'.", file=sys.stderr)
            sys.exit(3)
        kind = _resolve_item_kind(it)
        if kind == "PROVISIONAL_SUM":
            ps_amt, ps_qty = _resolve_ps_allowance(it, dp)
            ps_resolved_by_id[mid] = (ps_amt, ps_qty)
            prov_sum_total = quantize_dec(prov_sum_total + ps_amt, dp)
        elif kind == "MEASURED_ITEM":
            q = to_decimal(it.get("quantity"))
            raw_dr = it.get("dry_unit_rate") if it.get("dry_unit_rate") is not None else it.get("unit_rate")
            dr = to_decimal(raw_dr)
            if q is None or dr is None or dr < Decimal("0"):
                print(
                    f"[FAIL] Zero-Blank Gate: item '{mid}' missing valid quantity or dry_unit_rate.",
                    file=sys.stderr,
                )
                sys.exit(3)
            measured_dry_sum = quantize_dec(measured_dry_sum + quantize_dec(q * quantize_dec(dr, rdp), dp), dp)
        elif kind == "RATE_ONLY":
            raw_ro = it.get("dry_unit_rate") if it.get("dry_unit_rate") is not None else it.get("unit_rate")
            if raw_ro is not None and str(raw_ro).strip() != "":
                ro_d = to_decimal(raw_ro)
                if ro_d is None or ro_d < Decimal("0"):
                    print(f"[FAIL] Invalid dry_unit_rate on RATE_ONLY item '{mid}': {raw_ro!r}", file=sys.stderr)
                    sys.exit(3)

    if measured_dry_sum <= Decimal("0"):
        print("[FAIL] Total measured Dry Cost must be > 0 to spread indirects & markup.", file=sys.stderr)
        sys.exit(3)

    prelims_total = zero_amt
    parsed_prelims: list[tuple[dict[str, Any], Decimal, Decimal]] = []
    for p in prelims:
        pq, pr = _parse_preliminary_qty_rate(p, rdp)
        parsed_prelims.append((p, pq, pr))
        prelims_total = quantize_dec(prelims_total + quantize_dec(pq * pr, dp), dp)

    base_cost_before_fin = quantize_dec(measured_dry_sum + prelims_total, dp)
    risk_allowance = quantize_dec(base_cost_before_fin * (risk_pct / Decimal("100")), dp)

    # Deterministic S-Curve Cash-Flow & Net Financing Cost Model with exact minor-unit reconciliation!
    tot_cost_out = quantize_dec(base_cost_before_fin + risk_allowance, dp)
    est_gross_rev_ex_ps = quantize_dec(tot_cost_out * (Decimal("1") + ohp_pct / Decimal("100")), dp)
    adv_cash = quantize_dec(est_gross_rev_ex_ps * (adv_pct / Decimal("100")), dp)

    eff_ret_cap_pct = min(ret_pct, ret_cap_pct) if ret_cap_pct is not None else ret_pct
    max_ret_cap_amt = quantize_dec(est_gross_rev_ex_ps * (eff_ret_cap_pct / Decimal("100")), dp)

    toc_m = dur_m + 1
    dlp_release_m = (dur_m + 1 + dlp_m) if dlp_m > 0 else (dur_m + pay_lag_m + 2)
    horizon = max(
        dur_m + pay_lag_m + 2 if dlp_m == 0 else dur_m + pay_lag_m + 1,
        toc_m,
        dlp_release_m if toc_release_pct < Decimal("100") else toc_m,
    )

    monthly_outflow = [zero_amt] * (horizon + 1)
    monthly_inflow = [zero_amt] * (horizon + 1)
    monthly_gross_cert = [zero_amt] * (horizon + 1)
    monthly_adv_recov = [zero_amt] * (horizon + 1)
    monthly_ret_ded = [zero_amt] * (horizon + 1)
    monthly_ret_rel = [zero_amt] * (horizon + 1)

    # Month 0 Advance Payment inflow
    monthly_inflow[0] = quantize_dec(monthly_inflow[0] + adv_cash, dp)

    acc_outflow = zero_amt
    acc_gross_cert = zero_amt
    acc_adv_recov = zero_amt
    ret_held_total = zero_amt

    for m in range(1, dur_m + 1):
        w = monthly_weights[m - 1]
        if m < dur_m:
            c_out = quantize_dec(tot_cost_out * w, dp)
            gross_cert = quantize_dec(est_gross_rev_ex_ps * w, dp)
            adv_recov = quantize_dec(gross_cert * (adv_pct / Decimal("100")), dp)
        else:
            # Final construction month reconciliation -> exact minor-unit conservation!
            c_out = quantize_dec(tot_cost_out - acc_outflow, dp)
            gross_cert = quantize_dec(est_gross_rev_ex_ps - acc_gross_cert, dp)
            adv_recov = quantize_dec(adv_cash - acc_adv_recov, dp)

        acc_outflow = quantize_dec(acc_outflow + c_out, dp)
        acc_gross_cert = quantize_dec(acc_gross_cert + gross_cert, dp)
        acc_adv_recov = quantize_dec(acc_adv_recov + adv_recov, dp)

        if (ret_cap_pct is None or ret_cap_pct >= ret_pct) and m == dur_m:
            ret_ded = max(zero_amt, quantize_dec(max_ret_cap_amt - ret_held_total, dp))
        else:
            raw_ret = quantize_dec(gross_cert * (ret_pct / Decimal("100")), dp)
            rem_cap = max(zero_amt, quantize_dec(max_ret_cap_amt - ret_held_total, dp))
            ret_ded = min(raw_ret, rem_cap)

        ret_held_total = quantize_dec(ret_held_total + ret_ded, dp)
        net_ipc = quantize_dec(gross_cert - adv_recov - ret_ded, dp)

        monthly_outflow[m] = quantize_dec(monthly_outflow[m] + c_out, dp)
        monthly_gross_cert[m] = gross_cert
        monthly_adv_recov[m] = adv_recov
        monthly_ret_ded[m] = ret_ded

        recv_m = min(horizon, m + pay_lag_m)
        monthly_inflow[recv_m] = quantize_dec(monthly_inflow[recv_m] + net_ipc, dp)

    # Retention release at TOC (Practical Completion) and End of DLP
    toc_ret = quantize_dec(ret_held_total * (toc_release_pct / Decimal("100")), dp)
    dlp_ret = quantize_dec(ret_held_total - toc_ret, dp)
    if toc_ret != zero_amt:
        t_idx = min(horizon, toc_m)
        monthly_inflow[t_idx] = quantize_dec(monthly_inflow[t_idx] + toc_ret, dp)
        monthly_ret_rel[t_idx] = quantize_dec(monthly_ret_rel[t_idx] + toc_ret, dp)
    if dlp_ret != zero_amt:
        d_idx = min(horizon, dlp_release_m)
        monthly_inflow[d_idx] = quantize_dec(monthly_inflow[d_idx] + dlp_ret, dp)
        monthly_ret_rel[d_idx] = quantize_dec(monthly_ret_rel[d_idx] + dlp_ret, dp)

    cum_cash = zero_amt
    peak_neg_cash = zero_amt
    financing_cost = zero_amt
    cashflow_rows: list[dict[str, Any]] = []

    for m in range(0, horizon + 1):
        net_m = quantize_dec(monthly_inflow[m] - monthly_outflow[m], dp)
        cum_cash = quantize_dec(cum_cash + net_m, dp)
        if cum_cash < peak_neg_cash:
            peak_neg_cash = cum_cash
        interest_m = (
            quantize_dec(abs(cum_cash) * (cap_cost_annual_pct / Decimal("100")) / Decimal("12"), dp)
            if cum_cash < Decimal("0")
            else zero_amt
        )
        financing_cost = quantize_dec(financing_cost + interest_m, dp)
        cashflow_rows.append(
            {
                "month": m,
                "outflow": monthly_outflow[m],
                "inflow": monthly_inflow[m],
                "net_cash": net_m,
                "cumulative_cash": cum_cash,
                "monthly_financing_cost": interest_m,
                "gross_cert": monthly_gross_cert[m],
                "advance_recovery": monthly_adv_recov[m],
                "retention_deducted": monthly_ret_ded[m],
                "retention_released": monthly_ret_rel[m],
            }
        )

    total_cost_incl_fin_risk = quantize_dec(base_cost_before_fin + risk_allowance + financing_cost, dp)
    ohp_amount = quantize_dec(total_cost_incl_fin_risk * (ohp_pct / Decimal("100")), dp)
    target_measured_selling_sum = quantize_dec(total_cost_incl_fin_risk + ohp_amount, dp)

    # Compute weighted base Dry Cost (checking explicit `in trade_weights` so "0" weight is never coerced to "1.0"!)
    weighted_dry_denom = Decimal("0")
    for it in dry_items:
        if _resolve_item_kind(it) != "MEASURED_ITEM":
            continue
        q = to_decimal(it["quantity"]) or Decimal("0")
        raw_dr = it.get("dry_unit_rate") if it.get("dry_unit_rate") is not None else it.get("unit_rate")
        dr = quantize_dec(to_decimal(raw_dr) or Decimal("0"), rdp)
        disc = str(it.get("discipline") or "General")
        w_mult = _resolve_discipline_weight(trade_weights, disc)
        weighted_dry_denom += q * dr * w_mult

    if weighted_dry_denom <= Decimal("0"):
        print(
            "[FAIL] Weighted measured Dry Cost denominator is <= 0 (check discipline_markup_weights; "
            "at least one positive-cost measured discipline must carry a positive weight).",
            file=sys.stderr,
        )
        sys.exit(3)

    global_uplift_factor = target_measured_selling_sum / weighted_dry_denom

    rates_for_writeback: dict[str, Decimal] = {}
    selling_schedule: list[dict[str, Any]] = []
    rounded_measured_selling_sum = zero_amt

    for it in dry_items:
        mid = str(it["master_boq_id"])
        kind = _resolve_item_kind(it)
        disc = str(it.get("discipline") or "General")
        w_mult = _resolve_discipline_weight(trade_weights, disc)

        if kind == "PROVISIONAL_SUM":
            ps_amt, ps_qty = ps_resolved_by_id[mid]
            ps_rate_disp = quantize_dec(ps_amt / ps_qty, rdp)
            selling_schedule.append(
                {
                    **it,
                    "row_kind": "PROVISIONAL_SUM",
                    "quantity_dec": ps_qty,
                    "dry_unit_rate_dec": ps_rate_disp,
                    "dry_amount": ps_amt,
                    "uplift_multiplier": Decimal("1.0000"),
                    "selling_unit_rate": ps_rate_disp,
                    "selling_amount": ps_amt,
                }
            )
            continue

        if kind == "RATE_ONLY":
            raw_ro = it.get("dry_unit_rate") if it.get("dry_unit_rate") is not None else it.get("unit_rate")
            has_ro_rate = raw_ro is not None and str(raw_ro).strip() != ""
            dr_ro = quantize_dec(to_decimal(raw_ro) or Decimal("0"), rdp) if has_ro_rate else zero_rate
            ro_uplift = quantize_dec(w_mult * global_uplift_factor, 4)
            ro_sell_r = quantize_dec(dr_ro * w_mult * global_uplift_factor, rdp) if has_ro_rate else zero_rate
            if has_ro_rate:
                rates_for_writeback[mid] = ro_sell_r
            selling_schedule.append(
                {
                    **it,
                    "row_kind": "RATE_ONLY",
                    "quantity_dec": Decimal("0"),
                    "dry_unit_rate_dec": dr_ro,
                    "dry_amount": zero_amt,
                    "uplift_multiplier": ro_uplift,
                    "selling_unit_rate": ro_sell_r,
                    "selling_amount": zero_amt,
                }
            )
            continue

        q = to_decimal(it["quantity"]) or Decimal("0")
        raw_dr = it.get("dry_unit_rate") if it.get("dry_unit_rate") is not None else it.get("unit_rate")
        dr = quantize_dec(to_decimal(raw_dr) or Decimal("0"), rdp)
        sell_r = quantize_dec(dr * w_mult * global_uplift_factor, rdp)
        sell_ext = quantize_dec(q * sell_r, dp)
        rounded_measured_selling_sum = quantize_dec(rounded_measured_selling_sum + sell_ext, dp)
        rates_for_writeback[mid] = sell_r
        selling_schedule.append(
            {
                **it,
                "row_kind": "MEASURED_ITEM",
                "quantity_dec": q,
                "dry_unit_rate_dec": dr,
                "dry_amount": quantize_dec(q * dr, dp),
                "uplift_multiplier": quantize_dec(w_mult * global_uplift_factor, 4),
                "selling_unit_rate": sell_r,
                "selling_amount": sell_ext,
            }
        )

    # Deterministic minor-unit reconciliation pass across `rdp`-quantized rates and `dp`-quantized extensions
    def _quant_amt(val: Decimal) -> Decimal:
        return quantize_dec(val, dp)

    reconcile_candidates: list[tuple[int, str, Decimal, Decimal]] = []
    for s_idx, entry in enumerate(selling_schedule):
        if entry["row_kind"] != "MEASURED_ITEM":
            continue
        q_val: Decimal = entry["quantity_dec"]
        dr_val: Decimal = entry["dry_unit_rate_dec"]
        if q_val > Decimal("0") and dr_val > Decimal("0") and entry["selling_unit_rate"] > Decimal("0"):
            reconcile_candidates.append((s_idx, str(entry["master_boq_id"]), q_val, entry["dry_amount"]))

    reconcile_candidates.sort(key=lambda t: (-t[2], -t[3], t[1]))
    adj_counts: dict[int, int] = {c[0]: 0 for c in reconcile_candidates}

    def _apply_rate_delta(s_idx: int, mid: str, q_val: Decimal, rate_delta: Decimal) -> Decimal:
        cur_rate: Decimal = selling_schedule[s_idx]["selling_unit_rate"]
        cur_ext: Decimal = selling_schedule[s_idx]["selling_amount"]
        new_rate = quantize_dec(cur_rate + rate_delta, rdp)
        new_ext = _quant_amt(q_val * new_rate)
        selling_schedule[s_idx]["selling_unit_rate"] = new_rate
        selling_schedule[s_idx]["selling_amount"] = new_ext
        rates_for_writeback[mid] = new_rate
        adj_counts[s_idx] += 1
        return new_ext - cur_ext

    delta = quantize_dec(target_measured_selling_sum - rounded_measured_selling_sum, dp)

    # Pass 1: iterative no-overshoot +/-rate_quantum sweeps
    for _ in range(200):
        if delta == zero_amt:
            break
        made_progress = False
        for s_idx, mid, q_val, _dry_amt in reconcile_candidates:
            if delta == zero_amt:
                break
            step = rate_quantum if delta > zero_amt else -rate_quantum
            cur_rate = selling_schedule[s_idx]["selling_unit_rate"]
            new_rate = quantize_dec(cur_rate + step, rdp)
            if new_rate < zero_rate:
                continue
            cur_ext = selling_schedule[s_idx]["selling_amount"]
            new_ext = _quant_amt(q_val * new_rate)
            actual_change = new_ext - cur_ext
            if delta > zero_amt:
                if zero_amt < actual_change <= delta:
                    delta = quantize_dec(delta - _apply_rate_delta(s_idx, mid, q_val, step), dp)
                    made_progress = True
            else:
                if delta <= actual_change < zero_amt:
                    delta = quantize_dec(delta - _apply_rate_delta(s_idx, mid, q_val, step), dp)
                    made_progress = True
        if not made_progress:
            break

    # Pass 1b: minimal multi-step adjustment on small fractional-qty items (< 0.5)
    if delta != zero_amt:
        small_qty_candidates = [c for c in reconcile_candidates if c[2] < Decimal("0.5")]
        for _ in range(50):
            if delta == zero_amt or not small_qty_candidates:
                break
            best_move: tuple[int, int, str, Decimal, Decimal, int] | None = None
            sign = 1 if delta > zero_amt else -1
            for s_idx, mid, q_val, _dry_amt in small_qty_candidates:
                cur_rate = selling_schedule[s_idx]["selling_unit_rate"]
                cur_ext = selling_schedule[s_idx]["selling_amount"]
                max_k = min(200, int((minor_amt * Decimal("1.5")) / (q_val * rate_quantum)) + 2)
                for k in range(2, max_k + 1):
                    rate_delta = rate_quantum * (sign * k)
                    new_rate = quantize_dec(cur_rate + rate_delta, rdp)
                    if new_rate < zero_rate:
                        break
                    actual_change = _quant_amt(q_val * new_rate) - cur_ext
                    if (delta > zero_amt and zero_amt < actual_change <= delta) or (
                        delta < zero_amt and delta <= actual_change < zero_amt
                    ):
                        cand_key = (adj_counts[s_idx], k)
                        if best_move is None or cand_key < (best_move[0], best_move[1]):
                            best_move = (adj_counts[s_idx], k, mid, q_val, rate_delta, s_idx)
                        break
            if best_move is None:
                break
            _, _, mid, q_val, rate_delta, s_idx = best_move
            delta = quantize_dec(delta - _apply_rate_delta(s_idx, mid, q_val, rate_delta), dp)

    # Pass 2: 2-item opposite-sign pair closing
    for _ in range(20):
        if delta == zero_amt or len(reconcile_candidates) < 2:
            break
        plus_reps: dict[Decimal, list[tuple[int, str, Decimal]]] = {}
        minus_reps: dict[Decimal, list[tuple[int, str, Decimal]]] = {}
        ordered_for_pairs = sorted(reconcile_candidates, key=lambda t: (adj_counts[t[0]], -t[3], t[1]))
        for s_idx, mid, q_val, _dry_amt in ordered_for_pairs:
            cur_rate = selling_schedule[s_idx]["selling_unit_rate"]
            cur_ext = selling_schedule[s_idx]["selling_amount"]
            d_plus = _quant_amt(q_val * quantize_dec(cur_rate + rate_quantum, rdp)) - cur_ext
            if d_plus > zero_amt:
                reps = plus_reps.setdefault(d_plus, [])
                if len(reps) < 2:
                    reps.append((s_idx, mid, q_val))
            if cur_rate >= rate_quantum:
                d_minus = _quant_amt(q_val * quantize_dec(cur_rate - rate_quantum, rdp)) - cur_ext
                if d_minus < zero_amt:
                    reps = minus_reps.setdefault(d_minus, [])
                    if len(reps) < 2:
                        reps.append((s_idx, mid, q_val))

        best_pair: tuple[Decimal, Decimal, tuple[int, str, Decimal], tuple[int, str, Decimal]] | None = None
        cur_abs = abs(delta)
        for d_plus, p_list in plus_reps.items():
            for d_minus, m_list in minus_reps.items():
                net = d_plus + d_minus
                new_abs = abs(delta - net)
                if new_abs < cur_abs:
                    chosen_p = p_list[0]
                    chosen_m = next((m for m in m_list if m[0] != chosen_p[0]), None)
                    if chosen_m is None and len(p_list) > 1:
                        chosen_p = p_list[1]
                        chosen_m = m_list[0]
                    if chosen_m is None:
                        continue
                    score = (new_abs, abs(d_plus) + abs(d_minus))
                    if best_pair is None or score < (best_pair[0], best_pair[1]):
                        best_pair = (new_abs, abs(d_plus) + abs(d_minus), chosen_p, chosen_m)
        if best_pair is None:
            break
        _, _, (p_idx, p_mid, p_q), (m_idx, m_mid, m_q) = best_pair
        delta = quantize_dec(delta - _apply_rate_delta(p_idx, p_mid, p_q, rate_quantum), dp)
        delta = quantize_dec(delta - _apply_rate_delta(m_idx, m_mid, m_q, -rate_quantum), dp)

    # Pass 3: single-item strict-improvement step if any residual drift remains
    for _ in range(5):
        if delta == zero_amt:
            break
        step = rate_quantum if delta > zero_amt else -rate_quantum
        cur_abs = abs(delta)
        best_single: tuple[Decimal, int, int, str, Decimal] | None = None
        for s_idx, mid, q_val, _dry_amt in reconcile_candidates:
            cur_rate = selling_schedule[s_idx]["selling_unit_rate"]
            new_rate = quantize_dec(cur_rate + step, rdp)
            if new_rate < zero_rate:
                continue
            actual_change = _quant_amt(q_val * new_rate) - selling_schedule[s_idx]["selling_amount"]
            new_abs = abs(delta - actual_change)
            if new_abs < cur_abs:
                cand = (new_abs, adj_counts[s_idx], s_idx, mid, q_val)
                if best_single is None or (cand[0], cand[1]) < (best_single[0], best_single[1]):
                    best_single = cand
        if best_single is None:
            break
        _, _, s_idx, mid, q_val = best_single
        delta = quantize_dec(delta - _apply_rate_delta(s_idx, mid, q_val, step), dp)

    rounded_measured_selling_sum = sum(
        (entry["selling_amount"] for entry in selling_schedule if entry["row_kind"] == "MEASURED_ITEM"),
        zero_amt,
    )
    rounding_variance = quantize_dec(rounded_measured_selling_sum - target_measured_selling_sum, dp)
    final_tender_sum_incl_ps = quantize_dec(rounded_measured_selling_sum + prov_sum_total, dp)

    # Build 4-Tab Commercial Settlement & S-Curve Cashflow Workbook (100% live formulas!)
    wb = openpyxl.Workbook()
    ws_exec = wb.active
    ws_exec.title = "Executive_Settlement"
    ws_pre = wb.create_sheet("Preliminaries_BuildUp")
    ws_cf = wb.create_sheet("Cashflow_SCurve_Model")
    ws_boq = wb.create_sheet("Selling_BOQ_Schedule")

    cur_suf = f" ({currency})" if currency else ""

    # Tab 2: Preliminaries
    _append_row_safe_text(
        ws_pre,
        [
            ui_labels.get("pre_code", "Code"),
            ui_labels.get("pre_desc", "Preliminary / Indirect Item"),
            ui_labels.get("pre_unit", "Unit"),
            ui_labels.get("pre_qty", "Quantity"),
            ui_labels.get("pre_rate", f"Unit Rate{cur_suf}"),
            ui_labels.get("pre_total", f"Total Amount{cur_suf}"),
        ],
    )
    for c in range(1, 7):
        ws_pre.cell(1, c).font = FONT_HEADER
        ws_pre.cell(1, c).fill = FILL_NAVY
    for idx_p, (p, pq_d, pr_d) in enumerate(parsed_prelims, start=2):
        _append_row_safe_text(
            ws_pre,
            [
                p.get("code", f"PRE-{idx_p - 1:02d}"),
                p.get("description", ""),
                p.get("unit", "Month"),
                pq_d,
                pr_d,
                f"=ROUND(D{idx_p}*E{idx_p},{dp})",
            ],
            formula_cols={6},
        )
        ws_pre.cell(idx_p, 4).number_format = "#,##0.00"
        ws_pre.cell(idx_p, 5).font = FONT_INPUT
        ws_pre.cell(idx_p, 5).number_format = rate_fmt
        ws_pre.cell(idx_p, 6).font = FONT_FORMULA
        ws_pre.cell(idx_p, 6).number_format = amt_fmt

    pre_tot_r = max(2, len(parsed_prelims) + 2)
    if not parsed_prelims:
        _append_row_safe_text(
            ws_pre,
            ["PRE-00", "(No separate preliminaries)", "LS", Decimal("0"), zero_rate, f"=ROUND(D2*E2,{dp})"],
            formula_cols={6},
        )
        ws_pre.cell(2, 4).number_format = "#,##0.00"
        ws_pre.cell(2, 5).number_format = rate_fmt
        ws_pre.cell(2, 6).font = FONT_FORMULA
        ws_pre.cell(2, 6).number_format = amt_fmt
        pre_tot_r = 3
    _append_row_safe_text(
        ws_pre,
        [
            "",
            ui_labels.get("pre_grand_total", "TOTAL SITE PRELIMINARIES & INDIRECTS"),
            "",
            None,
            None,
            f"=SUM(F2:F{pre_tot_r - 1})",
        ],
        formula_cols={6},
    )
    ws_pre.cell(pre_tot_r, 6).font = FONT_FORMULA_BOLD
    ws_pre.cell(pre_tot_r, 6).fill = FILL_SECTION
    ws_pre.cell(pre_tot_r, 6).number_format = amt_fmt
    auto_fit_columns(ws_pre, rtl=rtl)

    # Tab 3: Cashflow S-Curve (with live monthly financing interest & cumulative formulas!)
    cap_pct_str = _fmt_dec_plain(cap_cost_annual_pct)
    _append_row_safe_text(
        ws_cf,
        [
            ui_labels.get("cf_month", "Month"),
            ui_labels.get("cf_outflow", f"Cost Outflow{cur_suf}"),
            ui_labels.get("cf_inflow", f"Certified Cash Inflow{cur_suf}"),
            ui_labels.get("cf_net", f"Monthly Net Cash{cur_suf}"),
            ui_labels.get("cf_cum", f"Cumulative Cash Position{cur_suf}"),
            ui_labels.get("cf_interest", f"Monthly Financing Cost{cur_suf}"),
            ui_labels.get("cf_gross_cert", f"Gross Certified Valuation{cur_suf}"),
            ui_labels.get("cf_adv_recov", f"Advance Recovery{cur_suf}"),
            ui_labels.get("cf_ret_ded", f"Retention Deducted{cur_suf}"),
            ui_labels.get("cf_ret_rel", f"Retention Released{cur_suf}"),
        ],
    )
    for c in range(1, 11):
        ws_cf.cell(1, c).font = FONT_HEADER
        ws_cf.cell(1, c).fill = FILL_NAVY

    for r_i, cfr in enumerate(cashflow_rows, start=2):
        cum_formula = f"=D{r_i}" if r_i == 2 else f"=ROUND(E{r_i - 1}+D{r_i},{dp})"
        fin_formula = f"=IF(E{r_i}<0,ROUND(ABS(E{r_i})*({cap_pct_str}/100)/12,{dp}),0)"
        _append_row_safe_text(
            ws_cf,
            [
                cfr["month"],
                cfr["outflow"],
                cfr["inflow"],
                f"=ROUND(C{r_i}-B{r_i},{dp})",
                cum_formula,
                fin_formula,
                cfr["gross_cert"],
                cfr["advance_recovery"],
                cfr["retention_deducted"],
                cfr["retention_released"],
            ],
            formula_cols={4, 5, 6},
        )
        for cc in (2, 3, 7, 8, 9, 10):
            ws_cf.cell(r_i, cc).font = FONT_INPUT
            ws_cf.cell(r_i, cc).number_format = amt_fmt
        for cc in (4, 5, 6):
            ws_cf.cell(r_i, cc).font = FONT_FORMULA
            ws_cf.cell(r_i, cc).number_format = amt_fmt

    cf_tot_r = len(cashflow_rows) + 2
    _append_row_safe_text(
        ws_cf,
        [
            ui_labels.get("cf_total_peak", "TOTAL / PEAK"),
            f"=SUM(B2:B{cf_tot_r - 1})",
            f"=SUM(C2:C{cf_tot_r - 1})",
            f"=ROUND(C{cf_tot_r}-B{cf_tot_r},{dp})",
            f"=MIN(E2:E{cf_tot_r - 1})",
            f"=SUM(F2:F{cf_tot_r - 1})",
            f"=SUM(G2:G{cf_tot_r - 1})",
            f"=SUM(H2:H{cf_tot_r - 1})",
            f"=SUM(I2:I{cf_tot_r - 1})",
            f"=SUM(J2:J{cf_tot_r - 1})",
        ],
        formula_cols={2, 3, 4, 5, 6, 7, 8, 9, 10},
    )
    for cc in range(2, 11):
        ws_cf.cell(cf_tot_r, cc).font = FONT_FORMULA_BOLD
        ws_cf.cell(cf_tot_r, cc).fill = FILL_SECTION
        ws_cf.cell(cf_tot_r, cc).number_format = amt_fmt
    auto_fit_columns(ws_cf, rtl=rtl)

    # Tab 4: Selling BOQ Schedule (MEASURED_ITEM + RATE_ONLY + PROVISIONAL_SUM)
    _append_row_safe_text(
        ws_boq,
        [
            ui_labels.get("boq_id", "Master_BOQ_ID"),
            ui_labels.get("boq_code", "Item Code"),
            ui_labels.get("boq_disc", "Discipline"),
            ui_labels.get("boq_desc", "Description"),
            ui_labels.get("boq_unit", "Unit"),
            ui_labels.get("boq_qty", "Quantity"),
            ui_labels.get("boq_dry_rate", f"Dry Unit Rate{cur_suf}"),
            ui_labels.get("boq_dry_amt", f"Dry Amount{cur_suf}"),
            ui_labels.get("boq_sell_rate", f"Selling Unit Rate{cur_suf}"),
            ui_labels.get("boq_sell_amt", f"Selling Amount{cur_suf}"),
            ui_labels.get("boq_kind", "Row Kind"),
            ui_labels.get("boq_markup", "Markup Factor"),
        ],
    )
    for c in range(1, 13):
        ws_boq.cell(1, c).font = FONT_HEADER
        ws_boq.cell(1, c).fill = FILL_NAVY

    measured_entries = [s for s in selling_schedule if s["row_kind"] == "MEASURED_ITEM"]
    rate_only_entries = [s for s in selling_schedule if s["row_kind"] == "RATE_ONLY"]
    ps_entries = [s for s in selling_schedule if s["row_kind"] == "PROVISIONAL_SUM"]

    b_r = 1
    for s_it in measured_entries:
        b_r += 1
        _append_row_safe_text(
            ws_boq,
            [
                s_it["master_boq_id"],
                s_it.get("item_code", ""),
                s_it.get("discipline", ""),
                s_it.get("description", ""),
                s_it.get("unit", ""),
                s_it["quantity_dec"],
                s_it["dry_unit_rate_dec"],
                f"=ROUND(F{b_r}*G{b_r},{dp})",
                s_it["selling_unit_rate"],
                f"=ROUND(F{b_r}*I{b_r},{dp})",
                "MEASURED_ITEM",
                s_it["uplift_multiplier"],
            ],
            formula_cols={8, 10},
        )
        ws_boq.cell(b_r, 6).number_format = "#,##0.00"
        ws_boq.cell(b_r, 7).number_format = rate_fmt
        ws_boq.cell(b_r, 8).font = FONT_FORMULA
        ws_boq.cell(b_r, 8).number_format = amt_fmt
        ws_boq.cell(b_r, 9).font = FONT_INPUT
        ws_boq.cell(b_r, 9).number_format = rate_fmt
        ws_boq.cell(b_r, 10).font = FONT_FORMULA
        ws_boq.cell(b_r, 10).number_format = amt_fmt
        ws_boq.cell(b_r, 12).number_format = "0.0000"
        for cc in range(1, 13):
            ws_boq.cell(b_r, cc).border = GRID_BORDER

    meas_tot_r = b_r + 1
    _append_row_safe_text(
        ws_boq,
        [
            "",
            "",
            "",
            ui_labels.get("total_measured_works", "TOTAL MEASURED WORKS"),
            "",
            None,
            None,
            f"=SUM(H2:H{b_r})",
            None,
            f"=SUM(J2:J{b_r})",
            "",
            None,
        ],
        formula_cols={8, 10},
    )
    for cc in (4, 8, 10):
        ws_boq.cell(meas_tot_r, cc).font = FONT_FORMULA_BOLD
        ws_boq.cell(meas_tot_r, cc).fill = FILL_SECTION
    ws_boq.cell(meas_tot_r, 8).number_format = amt_fmt
    ws_boq.cell(meas_tot_r, 10).number_format = amt_fmt
    b_r = meas_tot_r

    # RATE_ONLY section (marked-up selling unit rate, extension = 0)
    for s_it in rate_only_entries:
        b_r += 1
        _append_row_safe_text(
            ws_boq,
            [
                s_it["master_boq_id"],
                s_it.get("item_code", ""),
                s_it.get("discipline", ""),
                s_it.get("description", ""),
                s_it.get("unit", ""),
                Decimal("0"),
                s_it["dry_unit_rate_dec"],
                "=0",
                s_it["selling_unit_rate"],
                "=0",
                "RATE_ONLY",
                s_it["uplift_multiplier"],
            ],
            formula_cols={8, 10},
        )
        ws_boq.cell(b_r, 6).number_format = "#,##0.00"
        ws_boq.cell(b_r, 7).number_format = rate_fmt
        ws_boq.cell(b_r, 8).font = FONT_FORMULA
        ws_boq.cell(b_r, 8).number_format = amt_fmt
        ws_boq.cell(b_r, 9).font = FONT_INPUT
        ws_boq.cell(b_r, 9).number_format = rate_fmt
        ws_boq.cell(b_r, 10).font = FONT_FORMULA
        ws_boq.cell(b_r, 10).number_format = amt_fmt
        ws_boq.cell(b_r, 12).number_format = "0.0000"
        for cc in range(1, 13):
            ws_boq.cell(b_r, cc).border = GRID_BORDER

    # PROVISIONAL_SUM section (markup = 1.0, pass-through allowance)
    ps_tot_r: int | None = None
    if ps_entries:
        ps_start_r = b_r + 1
        for s_it in ps_entries:
            b_r += 1
            ps_q = s_it["quantity_dec"]
            ps_r = s_it["dry_unit_rate_dec"]
            ps_a = s_it["dry_amount"]
            dry_amt_cell: Any = f"=ROUND(F{b_r}*G{b_r},{dp})" if quantize_dec(ps_q * ps_r, dp) == ps_a else ps_a
            _append_row_safe_text(
                ws_boq,
                [
                    s_it["master_boq_id"],
                    s_it.get("item_code", ""),
                    s_it.get("discipline", ""),
                    s_it.get("description", ""),
                    s_it.get("unit", "PS"),
                    ps_q,
                    ps_r,
                    dry_amt_cell,
                    ps_r,
                    f"=H{b_r}",
                    "PROVISIONAL_SUM",
                    Decimal("1.0000"),
                ],
                formula_cols={8, 10},
            )
            ws_boq.cell(b_r, 6).number_format = "#,##0.00"
            ws_boq.cell(b_r, 7).number_format = rate_fmt
            ws_boq.cell(b_r, 8).font = FONT_FORMULA if isinstance(dry_amt_cell, str) else FONT_INPUT
            ws_boq.cell(b_r, 8).number_format = amt_fmt
            ws_boq.cell(b_r, 9).number_format = rate_fmt
            ws_boq.cell(b_r, 10).font = FONT_FORMULA
            ws_boq.cell(b_r, 10).number_format = amt_fmt
            ws_boq.cell(b_r, 12).number_format = "0.0000"
            for cc in range(1, 13):
                ws_boq.cell(b_r, cc).border = GRID_BORDER

        ps_end_r = b_r
        ps_tot_r = b_r + 1
        _append_row_safe_text(
            ws_boq,
            [
                "",
                "",
                "",
                ui_labels.get("total_provisional_sums", "TOTAL PROVISIONAL SUMS (PASS-THROUGH 1.0x)"),
                "",
                None,
                None,
                f"=SUM(H{ps_start_r}:H{ps_end_r})",
                None,
                f"=SUM(J{ps_start_r}:J{ps_end_r})",
                "",
                Decimal("1.0000"),
            ],
            formula_cols={8, 10},
        )
        for cc in (4, 8, 10):
            ws_boq.cell(ps_tot_r, cc).font = FONT_FORMULA_BOLD
            ws_boq.cell(ps_tot_r, cc).fill = FILL_SECTION
        ws_boq.cell(ps_tot_r, 8).number_format = amt_fmt
        ws_boq.cell(ps_tot_r, 10).number_format = amt_fmt
        ws_boq.cell(ps_tot_r, 12).number_format = "0.0000"
        b_r = ps_tot_r

    grand_boq_r = b_r + 1
    _append_row_safe_text(
        ws_boq,
        [
            "",
            "",
            "",
            ui_labels.get("total_tender_schedule", "TOTAL TENDER SCHEDULE (INCL. PROVISIONAL SUMS)"),
            "",
            None,
            None,
            f"=ROUND(H{meas_tot_r}+H{ps_tot_r},{dp})" if ps_tot_r else f"=H{meas_tot_r}",
            None,
            f"=ROUND(J{meas_tot_r}+J{ps_tot_r},{dp})" if ps_tot_r else f"=J{meas_tot_r}",
            "",
            None,
        ],
        formula_cols={8, 10},
    )
    for cc in (4, 8, 10):
        ws_boq.cell(grand_boq_r, cc).font = FONT_FORMULA_BOLD
        ws_boq.cell(grand_boq_r, cc).fill = FILL_SECTION
    ws_boq.cell(grand_boq_r, 8).number_format = amt_fmt
    ws_boq.cell(grand_boq_r, 10).number_format = amt_fmt
    auto_fit_columns(ws_boq, rtl=rtl)

    # Tab 1: Executive Settlement Bridge (100% live formulas!)
    risk_pct_str = _fmt_dec_plain(risk_pct)
    ohp_pct_str = _fmt_dec_plain(ohp_pct)
    _append_row_safe_text(
        ws_exec,
        [
            ui_labels.get("exec_component", "Commercial Settlement Component"),
            ui_labels.get("exec_amount", f"Amount / Metric{cur_suf}"),
            ui_labels.get("exec_notes", "Notes"),
        ],
    )
    for c in range(1, 4):
        ws_exec.cell(1, c).font = FONT_HEADER
        ws_exec.cell(1, c).fill = FILL_NAVY

    ps_exec_formula = f"=Selling_BOQ_Schedule!J{ps_tot_r}" if ps_tot_r else "=0"
    exec_rows = [
        (
            ui_labels.get("exec_1_dry", "1. Measured Direct Dry Cost (M+L+P+S)"),
            f"=Selling_BOQ_Schedule!H{meas_tot_r}",
            "From Dry Cost BOQ",
        ),
        (
            ui_labels.get("exec_2_prelims", "2. Site Preliminaries & Indirects"),
            f"=Preliminaries_BuildUp!F{pre_tot_r}",
            f"{dur_m} months duration",
        ),
        (
            ui_labels.get("exec_3_risk", "3. Risk & Escalation Contingency"),
            f"=ROUND((B2+B3)*({risk_pct_str}/100),{dp})",
            f"{risk_pct_str}% on Direct + Prelims",
        ),
        (
            ui_labels.get("exec_4_fin", "4. Net Cash-Flow Financing Cost"),
            f"=Cashflow_SCurve_Model!F{cf_tot_r}",
            f"Peak Negative Cash: {peak_neg_cash}",
        ),
        (
            ui_labels.get("exec_5_ohp", "5. Head-Office Overhead & Profit (OH&P)"),
            f"=ROUND(SUM(B2:B5)*({ohp_pct_str}/100),{dp})",
            ui_labels.get("exec_5_note", f"{ohp_pct_str}% confirmed OH&P markup"),
        ),
        (
            ui_labels.get("exec_6_target", "6. Theoretical Target Selling Sum (Excl. PS)"),
            f"=ROUND(SUM(B2:B6),{dp})",
            "Pre-rounding exact target",
        ),
        (
            ui_labels.get("exec_7_rounded", "7. Rounded Client BOQ Measured Selling Sum"),
            f"=Selling_BOQ_Schedule!J{meas_tot_r}",
            f"Sum of {dp}-decimal rounded extensions",
        ),
        (
            ui_labels.get("exec_8_variance", "8. Rate-Rounding Variance"),
            f"=ROUND(B8-B7,{dp})",
            f"{rdp}-decimal unit-rate quantization delta",
        ),
        (
            ui_labels.get("exec_9_ps", "9. Client Provisional Sums (Unmarked)"),
            ps_exec_formula,
            "Pass-through per contract (1.0x)",
        ),
        (
            ui_labels.get("exec_10_final", "10. FINAL COMMERCIAL TENDER SUM (Excl. VAT)"),
            f"=ROUND(B8+B10,{dp})",
            "Ready for submission",
        ),
    ]
    for idx_e, (lbl, val, note) in enumerate(exec_rows, start=2):
        _append_row_safe_text(ws_exec, [lbl, val, note], formula_cols={2})
        ws_exec.cell(idx_e, 2).number_format = amt_fmt
        ws_exec.cell(idx_e, 2).font = FONT_FORMULA_BOLD if idx_e in (7, 8, 11) else FONT_FORMULA
        if idx_e in (7, 8, 11):
            ws_exec.cell(idx_e, 1).fill = FILL_SECTION
            ws_exec.cell(idx_e, 2).fill = FILL_SECTION
    auto_fit_columns(ws_exec, rtl=rtl)

    settlement_recalc = _atomic_verify_and_save_workbook(wb, settlement_xlsx)

    writeback_report = None
    if client_boq_orig and schema_json_path and client_boq_out:
        raw_sc = json.loads(schema_json_path.read_text(encoding="utf-8-sig"))
        wb_sc = dict((raw_sc.get("excel_schemas") or {}).get(client_boq_orig.name) or raw_sc)
        if currency and not wb_sc.get("currency"):
            wb_sc["currency"] = currency
        if cfg.get("currency_decimals") is not None and "currency_decimals" not in wb_sc:
            wb_sc["currency_decimals"] = dp
        if cfg.get("rate_decimals") is not None and "rate_decimals" not in wb_sc:
            wb_sc["rate_decimals"] = rdp
        writeback_report = writeback_rates_to_client_boq(
            client_boq_orig, client_boq_out, wb_sc, rates_for_writeback
        )

    amounts_by_id = {
        str(s_it["master_boq_id"]): str(s_it["selling_amount"])
        for s_it in selling_schedule
        if s_it.get("selling_amount") is not None
    }
    kinds_by_id = {str(s_it["master_boq_id"]): s_it["row_kind"] for s_it in selling_schedule}

    if db_path and db_path.exists():
        db = TenderGraphDB(db_path)
        with db.conn:
            for mid, sr in rates_for_writeback.items():
                rk_db = kinds_by_id.get(mid, "MEASURED_ITEM")
                st_db = "RATE_ONLY" if rk_db == "RATE_ONLY" else "SUBMITTED_SELLING_RATE"
                db.conn.execute(
                    "UPDATE nodes SET unit_rate = ?, total_amount = ?, "
                    "tracking_stage = CASE WHEN tracking_stage = 'RATE_ONLY' THEN 'RATE_ONLY' ELSE ? END "
                    "WHERE node_id = ?",
                    (str(sr), amounts_by_id.get(mid, str(zero_amt)), st_db, mid),
                )
            for s_it in ps_entries:
                ps_mid = str(s_it["master_boq_id"])
                db.conn.execute(
                    "UPDATE nodes SET total_amount = ?, tracking_stage = 'PROVISIONAL_SUM' WHERE node_id = ?",
                    (str(s_it["selling_amount"]), ps_mid),
                )
        db.close()

    return {
        "status": "ok",
        "settlement_workbook": str(settlement_xlsx),
        "currency": currency,
        "currency_decimals": dp,
        "rate_decimals": rdp,
        "measured_dry_cost": str(measured_dry_sum),
        "preliminaries_total": str(prelims_total),
        "risk_contingency": str(risk_allowance),
        "retention_held_total": str(ret_held_total),
        "peak_negative_cashflow": str(peak_neg_cash),
        "net_financing_cost": str(financing_cost),
        "ohp_amount": str(ohp_amount),
        "target_measured_selling_sum": str(target_measured_selling_sum),
        "rounded_measured_selling_sum": str(rounded_measured_selling_sum),
        "rounding_variance": str(rounding_variance),
        "provisional_sums": str(prov_sum_total),
        "final_tender_sum_excl_vat": str(final_tender_sum_incl_ps),
        "settlement_formula_verification": settlement_recalc,
        "client_boq_writeback": writeback_report,
    }


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Build Commercial Closure Workbook & Non-Destructive Client BOQ Write-Back."
    )
    parser.add_argument("--config-json", required=True)
    parser.add_argument("--out-settlement", required=True)
    parser.add_argument("--client-boq", help="Original unpriced Client BOQ .xlsx")
    parser.add_argument("--schema-json", help="WorkbookSchemaContract or TenderIngestionContract JSON")
    parser.add_argument("--out-priced-boq", help="Output Priced Client BOQ .xlsx")
    parser.add_argument("--db", help="Optional path to tender_graph.db")
    args = parser.parse_args()

    wb_flags = (bool(args.client_boq), bool(args.schema_json), bool(args.out_priced_boq))
    if any(wb_flags) and not all(wb_flags):
        missing = [
            f
            for f, ok in (
                ("--client-boq", bool(args.client_boq)),
                ("--schema-json", bool(args.schema_json)),
                ("--out-priced-boq", bool(args.out_priced_boq)),
            )
            if not ok
        ]
        print(
            f"[FAIL] Partial Client BOQ write-back CLI flags: missing {missing}. "
            "Provide all three of --client-boq, --schema-json, and --out-priced-boq, or omit all three.",
            file=sys.stderr,
        )
        sys.exit(2)

    res = close_commercial_bid(
        Path(args.config_json),
        Path(args.out_settlement),
        Path(args.client_boq) if args.client_boq else None,
        Path(args.schema_json) if args.schema_json else None,
        Path(args.out_priced_boq) if args.out_priced_boq else None,
        Path(args.db) if args.db else None,
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
