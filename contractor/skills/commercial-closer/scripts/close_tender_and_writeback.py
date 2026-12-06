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
import sys
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment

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
    auto_fit_columns,
    recalculate_and_verify_xlsx,
    to_decimal,
    writeback_rates_to_client_boq,
)
from qs_graph_db import TenderGraphDB  # noqa: E402


def close_commercial_bid(
    config_path: Path,
    settlement_xlsx: Path,
    client_boq_orig: Path | None = None,
    schema_json_path: Path | None = None,
    client_boq_out: Path | None = None,
    db_path: Path | None = None,
) -> dict[str, Any]:
    cfg = json.loads(config_path.read_text(encoding="utf-8-sig"))

    # Strict Zero-Assumption Gate on all commercial closure inputs!
    required_top = ["duration_months", "ohp_markup_pct", "risk_contingency_pct", "cashflow_terms", "preliminaries", "dry_cost_items"]
    missing_top = [k for k in required_top if cfg.get(k) is None]
    if missing_top:
        print(f"[FAIL] Zero-Assumption Commercial Gate: missing confirmed fields {missing_top}", file=sys.stderr)
        sys.exit(3)

    dur_m = int(cfg["duration_months"])
    if dur_m < 1:
        print("[FAIL] duration_months must be >= 1.", file=sys.stderr)
        sys.exit(3)

    ohp_pct = to_decimal(cfg["ohp_markup_pct"])
    risk_pct = to_decimal(cfg["risk_contingency_pct"])
    cf = cfg["cashflow_terms"]
    adv_pct = to_decimal(cf.get("advance_payment_pct"))
    ret_pct = to_decimal(cf.get("retention_pct"))
    pay_lag_m = int(cf.get("payment_lag_months", -1))
    cap_cost_annual_pct = to_decimal(cf.get("annual_cost_of_capital_pct"))

    if any(x is None for x in (ohp_pct, risk_pct, adv_pct, ret_pct, cap_cost_annual_pct)) or pay_lag_m < 0:
        print("[FAIL] Zero-Assumption Commercial Gate: incomplete cashflow_terms or markup percentages.", file=sys.stderr)
        sys.exit(3)

    prelims: list[dict[str, Any]] = cfg["preliminaries"]
    dry_items: list[dict[str, Any]] = cfg["dry_cost_items"]
    trade_weights: dict[str, Any] = cfg.get("discipline_markup_weights") or {}

    measured_dry_sum = Decimal("0.00")
    prov_sum_total = Decimal("0.00")
    for it in dry_items:
        kind = str(it.get("row_kind") or "MEASURED_ITEM").upper()
        if kind == "PROVISIONAL_SUM":
            ps_val = to_decimal(it.get("dry_amount"))
            if ps_val is None:
                # Zero-Blank Gate: an unvalued PS (e.g. "contingency equal to 10% of the total") is never
                # silently carried at 0. The Engineer must state the amount (an explicit "0" is accepted).
                print(
                    f"[FAIL] Zero-Blank Gate: provisional sum {it.get('master_boq_id')} has no dry_amount. "
                    "Confirm its value with the Engineer (EITL) and pass it explicitly.",
                    file=sys.stderr,
                )
                sys.exit(3)
            prov_sum_total += ps_val.quantize(Decimal("0.01"))
        elif kind == "MEASURED_ITEM":
            q = to_decimal(it.get("quantity"))
            dr = to_decimal(it.get("dry_unit_rate"))
            if q is None or dr is None:
                print(f"[FAIL] Zero-Blank Gate: item {it.get('master_boq_id')} missing quantity or dry_unit_rate.", file=sys.stderr)
                sys.exit(3)
            measured_dry_sum += (q * dr).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    if measured_dry_sum <= Decimal("0"):
        print("[FAIL] Total measured Dry Cost must be > 0 to spread indirects & markup.", file=sys.stderr)
        sys.exit(3)

    prelims_total = Decimal("0.00")
    for p in prelims:
        pq = to_decimal(p.get("quantity")) or Decimal("0")
        pr = to_decimal(p.get("unit_rate")) or Decimal("0")
        prelims_total += (pq * pr).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    base_cost_before_fin = measured_dry_sum + prelims_total
    risk_allowance = (base_cost_before_fin * (risk_pct / Decimal("100"))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    # Deterministic S-Curve Cash-Flow & Net Financing Cost Model across dur_m + pay_lag_m + 1 months
    # Standard logistic S-curve progress weights w_t for t = 1..dur_m
    raw_s_vals = [1.0 / (1.0 + math.exp(-6.0 * ((t / dur_m) - 0.5))) for t in range(dur_m + 1)]
    s_norm = [(raw_s_vals[t] - raw_s_vals[0]) / (raw_s_vals[-1] - raw_s_vals[0]) for t in range(dur_m + 1)]
    monthly_weights = [Decimal(str(round(s_norm[t] - s_norm[t - 1], 6))) for t in range(1, dur_m + 1)]
    w_diff = Decimal("1") - sum(monthly_weights)
    monthly_weights[-1] += w_diff

    est_gross_rev_ex_ps = (base_cost_before_fin + risk_allowance) * (Decimal("1") + ohp_pct / Decimal("100"))
    horizon = dur_m + pay_lag_m + 2
    monthly_outflow = [Decimal("0.00")] * (horizon + 1)
    monthly_inflow = [Decimal("0.00")] * (horizon + 1)

    # Month 0 Advance Payment inflow
    adv_cash = (est_gross_rev_ex_ps * (adv_pct / Decimal("100"))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    monthly_inflow[0] += adv_cash

    tot_cost_out = base_cost_before_fin + risk_allowance
    ret_held_total = Decimal("0.00")

    for m in range(1, dur_m + 1):
        w = monthly_weights[m - 1]
        c_out = (tot_cost_out * w).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        monthly_outflow[m] += c_out

        gross_cert = (est_gross_rev_ex_ps * w).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        adv_recov = (gross_cert * (adv_pct / Decimal("100"))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        ret_ded = (gross_cert * (ret_pct / Decimal("100"))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        ret_held_total += ret_ded
        net_ipc = gross_cert - adv_recov - ret_ded
        recv_m = min(horizon, m + pay_lag_m)
        monthly_inflow[recv_m] += net_ipc

    # Release 50% retention at Practical Completion (dur_m + 1) and 50% at final horizon month
    half_ret = (ret_held_total * Decimal("0.5")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    monthly_inflow[min(horizon, dur_m + 1)] += half_ret
    monthly_inflow[horizon] += (ret_held_total - half_ret)

    cum_cash = Decimal("0.00")
    peak_neg_cash = Decimal("0.00")
    financing_cost = Decimal("0.00")
    monthly_rate = (cap_cost_annual_pct / Decimal("100")) / Decimal("12")
    cashflow_rows: list[dict[str, Any]] = []

    for m in range(0, horizon + 1):
        net_m = monthly_inflow[m] - monthly_outflow[m]
        cum_cash += net_m
        if cum_cash < peak_neg_cash:
            peak_neg_cash = cum_cash
        interest_m = (abs(cum_cash) * monthly_rate).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP) if cum_cash < Decimal("0") else Decimal("0.00")
        financing_cost += interest_m
        cashflow_rows.append({
            "month": m,
            "outflow": monthly_outflow[m],
            "inflow": monthly_inflow[m],
            "net_cash": net_m,
            "cumulative_cash": cum_cash,
            "monthly_financing_cost": interest_m,
        })

    total_cost_incl_fin_risk = base_cost_before_fin + risk_allowance + financing_cost
    ohp_amount = (total_cost_incl_fin_risk * (ohp_pct / Decimal("100"))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    target_measured_selling_sum = (total_cost_incl_fin_risk + ohp_amount).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    # Compute weighted base Dry Cost so differential discipline weights still conserve exact Target Selling Sum!
    weighted_dry_denom = Decimal("0.00")
    for it in dry_items:
        if str(it.get("row_kind") or "MEASURED_ITEM").upper() != "MEASURED_ITEM":
            continue
        q = to_decimal(it["quantity"]) or Decimal("0")
        dr = to_decimal(it["dry_unit_rate"]) or Decimal("0")
        disc = str(it.get("discipline") or "General")
        w_mult = to_decimal(trade_weights.get(disc, "1.0")) or Decimal("1.0")
        weighted_dry_denom += q * dr * w_mult

    global_uplift_factor = target_measured_selling_sum / weighted_dry_denom

    rates_for_writeback: dict[str, Decimal] = {}
    selling_schedule: list[dict[str, Any]] = []
    rounded_measured_selling_sum = Decimal("0.00")

    for it in dry_items:
        mid = str(it["master_boq_id"])
        kind = str(it.get("row_kind") or "MEASURED_ITEM").upper()
        disc = str(it.get("discipline") or "General")
        if kind == "PROVISIONAL_SUM":
            ps_amt = (to_decimal(it.get("dry_amount")) or Decimal("0.00")).quantize(Decimal("0.01"))
            selling_schedule.append({**it, "selling_unit_rate": None, "selling_amount": ps_amt})
            continue
        if kind == "RATE_ONLY":
            ro_r = (to_decimal(it.get("dry_unit_rate") or "0") * global_uplift_factor).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            rates_for_writeback[mid] = ro_r
            selling_schedule.append({**it, "selling_unit_rate": ro_r, "selling_amount": Decimal("0.00")})
            continue

        q = to_decimal(it["quantity"]) or Decimal("0")
        dr = to_decimal(it["dry_unit_rate"]) or Decimal("0")
        w_mult = to_decimal(trade_weights.get(disc, "1.0")) or Decimal("1.0")
        sell_r = (dr * w_mult * global_uplift_factor).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        sell_ext = (q * sell_r).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        rounded_measured_selling_sum += sell_ext
        rates_for_writeback[mid] = sell_r
        selling_schedule.append({
            **it,
            "dry_amount": (q * dr).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP),
            "uplift_multiplier": (w_mult * global_uplift_factor).quantize(Decimal("0.0001")),
            "selling_unit_rate": sell_r,
            "selling_amount": sell_ext,
        })

    # Deterministic penny-reconciliation pass: close 2-dp rate rounding drift against target_measured_selling_sum
    # while keeping rates >= 0.00 and rates_for_writeback / selling_schedule 100% consistent with ROUND_HALF_UP(qty * rate, 2).
    penny = Decimal("0.01")
    zero = Decimal("0.00")

    def _quant(val: Decimal) -> Decimal:
        return val.quantize(penny, rounding=ROUND_HALF_UP)

    reconcile_candidates: list[tuple[int, str, Decimal, Decimal]] = []
    for s_idx, entry in enumerate(selling_schedule):
        if str(entry.get("row_kind") or "MEASURED_ITEM").upper() != "MEASURED_ITEM":
            continue
        q_val = to_decimal(entry.get("quantity")) or Decimal("0")
        dr_val = to_decimal(entry.get("dry_unit_rate")) or Decimal("0")
        if q_val > Decimal("0") and dr_val > Decimal("0"):
            reconcile_candidates.append((s_idx, str(entry["master_boq_id"]), q_val, entry["dry_amount"]))

    # Deterministic order: largest qty first (ties broken by largest dry_amount, then master_boq_id)
    # so large-step items absorb bulk drift first and small/fractional-qty items close the final pennies to 0.00.
    reconcile_candidates.sort(key=lambda t: (-t[2], -t[3], t[1]))
    adj_counts: dict[int, int] = {c[0]: 0 for c in reconcile_candidates}

    def _apply_rate_delta(s_idx: int, mid: str, q_val: Decimal, rate_delta: Decimal) -> Decimal:
        cur_rate: Decimal = selling_schedule[s_idx]["selling_unit_rate"]
        cur_ext: Decimal = selling_schedule[s_idx]["selling_amount"]
        new_rate = cur_rate + rate_delta
        new_ext = _quant(q_val * new_rate)
        selling_schedule[s_idx]["selling_unit_rate"] = new_rate
        selling_schedule[s_idx]["selling_amount"] = new_ext
        rates_for_writeback[mid] = new_rate
        adj_counts[s_idx] += 1
        return new_ext - cur_ext

    delta = target_measured_selling_sum - rounded_measured_selling_sum

    # Pass 1: iterative no-overshoot +/-0.01 sweeps (each round touches any item at most once to keep adjustments spread thinly)
    for _ in range(200):
        if delta == zero:
            break
        made_progress = False
        for s_idx, mid, q_val, _dry_amt in reconcile_candidates:
            if delta == zero:
                break
            step = penny if delta > zero else -penny
            cur_rate = selling_schedule[s_idx]["selling_unit_rate"]
            new_rate = cur_rate + step
            if new_rate < zero:
                continue
            cur_ext = selling_schedule[s_idx]["selling_amount"]
            new_ext = _quant(q_val * new_rate)
            actual_change = new_ext - cur_ext
            if delta > zero:
                if zero < actual_change <= delta:
                    delta -= _apply_rate_delta(s_idx, mid, q_val, step)
                    made_progress = True
            else:
                if delta <= actual_change < zero:
                    delta -= _apply_rate_delta(s_idx, mid, q_val, step)
                    made_progress = True
        if not made_progress:
            break

    # Pass 1b: if small fractional-qty items (< 0.5) had 0.00 extension change on a single +/-0.01 step,
    # try minimal multi-cent step (just enough to move extension by 0.01 without overshooting delta).
    if delta != zero:
        small_qty_candidates = [c for c in reconcile_candidates if c[2] < Decimal("0.5")]
        for _ in range(50):
            if delta == zero or not small_qty_candidates:
                break
            best_move: tuple[int, int, str, Decimal, Decimal, int] | None = None
            sign = 1 if delta > zero else -1
            for s_idx, mid, q_val, _dry_amt in small_qty_candidates:
                cur_rate = selling_schedule[s_idx]["selling_unit_rate"]
                cur_ext = selling_schedule[s_idx]["selling_amount"]
                max_k = min(100, int((Decimal("0.015") / q_val)) + 2)
                for k in range(2, max_k + 1):
                    rate_delta = penny * (sign * k)
                    new_rate = cur_rate + rate_delta
                    if new_rate < zero:
                        break
                    actual_change = _quant(q_val * new_rate) - cur_ext
                    if (delta > zero and zero < actual_change <= delta) or (delta < zero and delta <= actual_change < zero):
                        cand_key = (adj_counts[s_idx], k)
                        if best_move is None or cand_key < (best_move[0], best_move[1]):
                            best_move = (adj_counts[s_idx], k, mid, q_val, rate_delta, s_idx)
                        break
            if best_move is None:
                break
            _, _, mid, q_val, rate_delta, s_idx = best_move
            delta -= _apply_rate_delta(s_idx, mid, q_val, rate_delta)

    # Pass 2: 2-item opposite-sign pair closing (e.g. +0.10 on qty=10 and -0.07 on qty=7 closes delta=+0.03 to 0.00)
    for _ in range(20):
        if delta == zero or len(reconcile_candidates) < 2:
            break
        plus_reps: dict[Decimal, list[tuple[int, str, Decimal]]] = {}
        minus_reps: dict[Decimal, list[tuple[int, str, Decimal]]] = {}
        # Prefer least-adjusted, largest dry_amount items as representatives per distinct step size
        ordered_for_pairs = sorted(reconcile_candidates, key=lambda t: (adj_counts[t[0]], -t[3], t[1]))
        for s_idx, mid, q_val, _dry_amt in ordered_for_pairs:
            cur_rate = selling_schedule[s_idx]["selling_unit_rate"]
            cur_ext = selling_schedule[s_idx]["selling_amount"]
            dp = _quant(q_val * (cur_rate + penny)) - cur_ext
            if dp > zero:
                reps = plus_reps.setdefault(dp, [])
                if len(reps) < 2:
                    reps.append((s_idx, mid, q_val))
            if cur_rate >= penny:
                dm = _quant(q_val * (cur_rate - penny)) - cur_ext
                if dm < zero:
                    reps = minus_reps.setdefault(dm, [])
                    if len(reps) < 2:
                        reps.append((s_idx, mid, q_val))

        best_pair: tuple[Decimal, Decimal, tuple[int, str, Decimal], tuple[int, str, Decimal]] | None = None
        cur_abs = abs(delta)
        for dp, p_list in plus_reps.items():
            for dm, m_list in minus_reps.items():
                net = dp + dm
                new_abs = abs(delta - net)
                if new_abs < cur_abs:
                    chosen_p = p_list[0]
                    chosen_m = next((m for m in m_list if m[0] != chosen_p[0]), None)
                    if chosen_m is None and len(p_list) > 1:
                        chosen_p = p_list[1]
                        chosen_m = m_list[0]
                    if chosen_m is None:
                        continue
                    score = (new_abs, abs(dp) + abs(dm))
                    if best_pair is None or score < (best_pair[0], best_pair[1]):
                        best_pair = (new_abs, abs(dp) + abs(dm), chosen_p, chosen_m)
        if best_pair is None:
            break
        _, _, (p_idx, p_mid, p_q), (m_idx, m_mid, m_q) = best_pair
        delta -= _apply_rate_delta(p_idx, p_mid, p_q, penny)
        delta -= _apply_rate_delta(m_idx, m_mid, m_q, -penny)

    # Pass 3: single-item strict-improvement overshoot step if any residual drift can still be strictly reduced
    for _ in range(5):
        if delta == zero:
            break
        step = penny if delta > zero else -penny
        cur_abs = abs(delta)
        best_single: tuple[Decimal, int, int, str, Decimal] | None = None
        for s_idx, mid, q_val, _dry_amt in reconcile_candidates:
            cur_rate = selling_schedule[s_idx]["selling_unit_rate"]
            new_rate = cur_rate + step
            if new_rate < zero:
                continue
            actual_change = _quant(q_val * new_rate) - selling_schedule[s_idx]["selling_amount"]
            new_abs = abs(delta - actual_change)
            if new_abs < cur_abs:
                cand = (new_abs, adj_counts[s_idx], s_idx, mid, q_val)
                if best_single is None or (cand[0], cand[1]) < (best_single[0], best_single[1]):
                    best_single = cand
        if best_single is None:
            break
        _, _, s_idx, mid, q_val = best_single
        delta -= _apply_rate_delta(s_idx, mid, q_val, step)

    rounded_measured_selling_sum = sum(
        (
            entry["selling_amount"]
            for entry in selling_schedule
            if str(entry.get("row_kind") or "MEASURED_ITEM").upper() == "MEASURED_ITEM"
        ),
        Decimal("0.00"),
    )
    rounding_variance = rounded_measured_selling_sum - target_measured_selling_sum
    final_tender_sum_incl_ps = rounded_measured_selling_sum + prov_sum_total

    # Build 4-Tab Commercial Settlement & S-Curve Cashflow Workbook
    wb = openpyxl.Workbook()
    ws_exec = wb.active
    ws_exec.title = "Executive_Settlement"
    ws_pre = wb.create_sheet("Preliminaries_BuildUp")
    ws_cf = wb.create_sheet("Cashflow_SCurve_Model")
    ws_boq = wb.create_sheet("Selling_BOQ_Schedule")

    # Tab 2: Preliminaries
    ws_pre.append(["Code", "Preliminary / Indirect Item", "Unit", "Quantity", "Unit Rate", "Total Amount"])
    for c in range(1, 7):
        ws_pre.cell(1, c).font = FONT_HEADER
        ws_pre.cell(1, c).fill = FILL_NAVY
    for idx_p, p in enumerate(prelims, start=2):
        ws_pre.append([p.get("code", f"PRE-{idx_p-1:02d}"), p.get("description", ""), p.get("unit", "Month"), float(to_decimal(p.get("quantity")) or 0), float(to_decimal(p.get("unit_rate")) or 0), f"=ROUND(D{idx_p}*E{idx_p},2)"])
        ws_pre.cell(idx_p, 6).font = FONT_FORMULA
        for cc in (4, 5, 6):
            ws_pre.cell(idx_p, cc).number_format = "#,##0.00"
    pre_tot_r = max(2, len(prelims) + 2)
    if not prelims:
        ws_pre.append(["PRE-00", "(No separate preliminaries)", "LS", 0, 0, "=ROUND(D2*E2,2)"])
        pre_tot_r = 3
    ws_pre.append(["", "TOTAL SITE PRELIMINARIES & INDIRECTS", "", None, None, f"=SUM(F2:F{pre_tot_r - 1})"])
    ws_pre.cell(pre_tot_r, 6).font = FONT_FORMULA_BOLD
    ws_pre.cell(pre_tot_r, 6).number_format = "#,##0.00"
    auto_fit_columns(ws_pre)

    # Tab 3: Cashflow S-Curve
    ws_cf.append(["Month", "Cost Outflow", "Certified Cash Inflow", "Monthly Net Cash", "Cumulative Cash Position", "Monthly Financing Cost"])
    for c in range(1, 7):
        ws_cf.cell(1, c).font = FONT_HEADER
        ws_cf.cell(1, c).fill = FILL_NAVY
    for r_i, cfr in enumerate(cashflow_rows, start=2):
        ws_cf.append([
            cfr["month"],
            float(cfr["outflow"]),
            float(cfr["inflow"]),
            f"=C{r_i}-B{r_i}",
            f"=D{r_i}" if r_i == 2 else f"=E{r_i-1}+D{r_i}",
            float(cfr["monthly_financing_cost"]),
        ])
        for cc in range(2, 7):
            ws_cf.cell(r_i, cc).number_format = "#,##0.00"
    cf_tot_r = len(cashflow_rows) + 2
    ws_cf.append(["TOTAL / PEAK", f"=SUM(B2:B{cf_tot_r-1})", f"=SUM(C2:C{cf_tot_r-1})", "", f"=MIN(E2:E{cf_tot_r-1})", f"=SUM(F2:F{cf_tot_r-1})"])
    for cc in (2, 3, 5, 6):
        ws_cf.cell(cf_tot_r, cc).font = FONT_FORMULA_BOLD
        ws_cf.cell(cf_tot_r, cc).number_format = "#,##0.00"
    auto_fit_columns(ws_cf)

    # Tab 4: Selling BOQ Schedule
    ws_boq.append(["Master_BOQ_ID", "Item Code", "Discipline", "Description", "Unit", "Quantity", "Dry Unit Rate", "Dry Amount", "Selling Unit Rate", "Selling Amount"])
    for c in range(1, 11):
        ws_boq.cell(1, c).font = FONT_HEADER
        ws_boq.cell(1, c).fill = FILL_NAVY
    b_r = 1
    for s_it in selling_schedule:
        if str(s_it.get("row_kind") or "MEASURED_ITEM").upper() != "MEASURED_ITEM":
            continue
        b_r += 1
        ws_boq.append([
            s_it["master_boq_id"], s_it.get("item_code", ""), s_it.get("discipline", ""), s_it.get("description", ""),
            s_it.get("unit", ""), float(to_decimal(s_it["quantity"]) or 0),
            float(to_decimal(s_it["dry_unit_rate"]) or 0), f"=ROUND(F{b_r}*G{b_r},2)",
            float(s_it["selling_unit_rate"]), f"=ROUND(F{b_r}*I{b_r},2)",
        ])
        for cc in (6, 7, 8, 9, 10):
            ws_boq.cell(b_r, cc).number_format = "#,##0.00"
    boq_tot_r = b_r + 1
    ws_boq.append(["", "", "", "TOTAL MEASURED WORKS", "", None, None, f"=SUM(H2:H{b_r})", None, f"=SUM(J2:J{b_r})"])
    ws_boq.cell(boq_tot_r, 8).font = FONT_FORMULA_BOLD
    ws_boq.cell(boq_tot_r, 10).font = FONT_FORMULA_BOLD
    ws_boq.cell(boq_tot_r, 8).number_format = "#,##0.00"
    ws_boq.cell(boq_tot_r, 10).number_format = "#,##0.00"
    auto_fit_columns(ws_boq)

    # Tab 1: Executive Settlement Bridge
    ws_exec.append(["Commercial Settlement Component", "Amount / Metric", "Notes"])
    for c in range(1, 4):
        ws_exec.cell(1, c).font = FONT_HEADER
        ws_exec.cell(1, c).fill = FILL_NAVY
    exec_rows = [
        ("1. Measured Direct Dry Cost (M+L+P+S)", f"=Selling_BOQ_Schedule!H{boq_tot_r}", "From Dry Cost BOQ"),
        ("2. Site Preliminaries & Indirects", f"=Preliminaries_BuildUp!F{pre_tot_r}", f"{dur_m} months duration"),
        ("3. Risk & Escalation Contingency", float(risk_allowance), f"{risk_pct}% on Direct + Prelims"),
        ("4. Net Cash-Flow Financing Cost", f"=Cashflow_SCurve_Model!F{cf_tot_r}", f"Peak Negative Cash: {peak_neg_cash}"),
        ("5. Head-Office Overhead & Profit (OH&P)", float(ohp_amount), f"{ohp_pct}% confirmed markup"),
        ("6. Theoretical Target Selling Sum (Excl. PS)", "=SUM(B2:B6)", "Pre-rounding exact target"),
        ("7. Rounded Client BOQ Measured Selling Sum", f"=Selling_BOQ_Schedule!J{boq_tot_r}", "Sum of 2-decimal rounded extensions"),
        ("8. Rate-Rounding Variance", "=B8-B7", "2-decimal unit-rate quantization delta"),
        ("9. Client Provisional Sums (Unmarked)", float(prov_sum_total), "Pass-through per contract"),
        ("10. FINAL COMMERCIAL TENDER SUM (Excl. VAT)", "=B8+B10", "Ready for submission"),
    ]
    for idx_e, (lbl, val, note) in enumerate(exec_rows, start=2):
        ws_exec.append([lbl, val, note])
        ws_exec.cell(idx_e, 2).number_format = "#,##0.00"
        if isinstance(val, str) and val.startswith("="):
            ws_exec.cell(idx_e, 2).font = FONT_FORMULA_BOLD if idx_e in (7, 8, 11) else FONT_FORMULA
    auto_fit_columns(ws_exec)

    settlement_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(settlement_xlsx))
    settlement_recalc = recalculate_and_verify_xlsx(settlement_xlsx)

    writeback_report = None
    if client_boq_orig and schema_json_path and client_boq_out:
        raw_sc = json.loads(schema_json_path.read_text(encoding="utf-8-sig"))
        wb_sc = (raw_sc.get("excel_schemas") or {}).get(client_boq_orig.name) or raw_sc
        writeback_report = writeback_rates_to_client_boq(
            client_boq_orig, client_boq_out, wb_sc, rates_for_writeback
        )

    amounts_by_id = {
        str(s_it["master_boq_id"]): str(s_it["selling_amount"])
        for s_it in selling_schedule
        if s_it.get("selling_amount") is not None
    }
    if db_path and db_path.exists():
        db = TenderGraphDB(db_path)
        with db.conn:
            for mid, sr in rates_for_writeback.items():
                db.conn.execute(
                    "UPDATE nodes SET unit_rate = ?, total_amount = ?, tracking_stage = 'SUBMITTED_SELLING_RATE' WHERE node_id = ?",
                    (str(sr), amounts_by_id.get(mid, "0.00"), mid),
                )
        db.close()

    return {
        "status": "ok",
        "settlement_workbook": str(settlement_xlsx),
        "measured_dry_cost": str(measured_dry_sum),
        "preliminaries_total": str(prelims_total),
        "risk_contingency": str(risk_allowance),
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
    parser = argparse.ArgumentParser(description="Build Commercial Closure Workbook & Non-Destructive Client BOQ Write-Back.")
    parser.add_argument("--config-json", required=True)
    parser.add_argument("--out-settlement", required=True)
    parser.add_argument("--client-boq", help="Original unpriced Client BOQ .xlsx")
    parser.add_argument("--schema-json", help="WorkbookSchemaContract or TenderIngestionContract JSON")
    parser.add_argument("--out-priced-boq", help="Output Priced Client BOQ .xlsx")
    parser.add_argument("--db", help="Optional path to tender_graph.db")
    args = parser.parse_args()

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
