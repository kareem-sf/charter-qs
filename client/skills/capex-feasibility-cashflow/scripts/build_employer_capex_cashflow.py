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
import sys
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any

import openpyxl

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_excel_engine import FILL_NAVY, FONT_FORMULA, FONT_FORMULA_BOLD, FONT_HEADER, auto_fit_columns, recalculate_and_verify_xlsx, to_decimal  # noqa: E402


def _fail(msg: str) -> None:
    print(f"[FAIL] Zero-Assumption Gate: {msg}", file=sys.stderr)
    sys.exit(3)


def build_capex_model(cfg_path: Path, out_xlsx: Path) -> dict[str, Any]:
    cfg = json.loads(cfg_path.read_text(encoding="utf-8-sig"))
    dur_m = int(cfg.get("construction_months") or 0)
    adv_pct = to_decimal(cfg.get("advance_payment_pct"))
    ret_pct = to_decimal(cfg.get("retention_pct"))
    cont_pct = to_decimal(cfg.get("employer_contingency_pct"))
    capex_lines: list[dict[str, Any]] = cfg.get("capex_packages") or []

    if dur_m < 1 or any(x is None for x in (adv_pct, ret_pct, cont_pct)) or not capex_lines:
        print("[FAIL] Zero-Assumption Gate: construction_months, advance_payment_pct, retention_pct, employer_contingency_pct, and capex_packages required.", file=sys.stderr)
        sys.exit(3)
    for label, pct in (("advance_payment_pct", adv_pct), ("retention_pct", ret_pct), ("employer_contingency_pct", cont_pct)):
        if not (Decimal("0") <= pct <= Decimal("100")):
            print(f"[FAIL] Zero-Assumption Gate: {label}={pct} must be between 0 and 100.", file=sys.stderr)
            sys.exit(3)

    wb = openpyxl.Workbook()
    ws_b = wb.active
    ws_b.title = "Employer_CapEx_Summary"
    ws_d = wb.create_sheet("Monthly_Drawdown_Schedule")

    ws_b.append(["Code", "CapEx Budget Bucket", "Category", "Approved Amount"])
    for c in range(1, 5):
        ws_b.cell(1, c).font = FONT_HEADER
        ws_b.cell(1, c).fill = FILL_NAVY

    base_capex = Decimal("0.00")
    for idx, ln in enumerate(capex_lines, start=2):
        amt_raw = to_decimal(ln.get("amount"))
        if amt_raw is None:
            print(f"[FAIL] Zero-Assumption Gate: CapEx package {ln.get('code', idx - 1)} has no numeric amount.", file=sys.stderr)
            sys.exit(3)
        # The workbook cell and the Python total must carry the same cent-rounded value.
        amt = amt_raw.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        base_capex += amt
        ws_b.append([ln.get("code", f"CAP-{idx-1:02d}"), ln.get("name", ""), ln.get("category", "Construction"), float(amt)])
        ws_b.cell(idx, 4).number_format = "#,##0.00"

    sub_r = len(capex_lines) + 2
    ws_b.append(["", "SUBTOTAL BASE CAPEX", "", f"=SUM(D2:D{sub_r-1})"])
    cont_r = sub_r + 1
    ws_b.append(["", f"Employer Contingency Reserve ({cont_pct}%)", "Reserve", f"=ROUND(D{sub_r}*{cont_pct:f}/100,2)"])
    tot_r = cont_r + 1
    ws_b.append(["", "TOTAL APPROVED DEVELOPMENT CAPEX", "", f"=D{sub_r}+D{cont_r}"])
    for rr in (sub_r, cont_r, tot_r):
        ws_b.cell(rr, 4).number_format = "#,##0.00"
        ws_b.cell(rr, 4).font = FONT_FORMULA_BOLD if rr != cont_r else FONT_FORMULA
    auto_fit_columns(ws_b)

    cont_amt = (base_capex * cont_pct / Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    total_capex = base_capex + cont_amt

    # Monthly Employer Funding Drawdown (Month 0 Advance + progress IPCs net of advance/retention + retention release)
    assumptions: list[str] = []
    profile = cfg.get("monthly_progress_pct")
    if profile is not None:
        # Explicit progress profile from the contractor's programme / cash-flow forecast (preferred, cited).
        if not isinstance(profile, list) or len(profile) != dur_m:
            _fail(f"monthly_progress_pct must list exactly construction_months={dur_m} percentages.")
        weights = []
        for i, v in enumerate(profile, start=1):
            w = to_decimal(v)
            if w is None or w < 0:
                _fail(f"monthly_progress_pct[{i}] must be a non-negative number.")
            weights.append(w / Decimal("100"))
        if sum(weights) != Decimal("1"):
            _fail(f"monthly_progress_pct must sum to exactly 100 (got {sum(weights) * 100}).")
        profile_source = str(cfg.get("progress_profile_source") or "")
        if not profile_source:
            assumptions.append("PROGRESS_PROFILE_UNCITED: monthly_progress_pct has no progress_profile_source citation.")
    else:
        steep = float(to_decimal(cfg.get("s_curve_steepness")) or Decimal("6"))
        raw_s = [1.0 / (1.0 + math.exp(-steep * ((t / dur_m) - 0.5))) for t in range(dur_m + 1)]
        s_norm = [(raw_s[t] - raw_s[0]) / (raw_s[-1] - raw_s[0]) for t in range(dur_m + 1)]
        weights = [Decimal(str(round(s_norm[t] - s_norm[t - 1], 6))) for t in range(1, dur_m + 1)]
        weights[-1] += Decimal("1") - sum(weights)
        profile_source = f"generic logistic S-curve (steepness {steep})"
        assumptions.append("PROGRESS_PROFILE_DEFAULT_LOGISTIC: no programme-based monthly_progress_pct supplied; replace with the contractor's cash-flow forecast.")
    if cfg.get("contingency_drawdown_basis") is None:
        assumptions.append("CONTINGENCY_DRAWN_PRO_RATA_TO_PROGRESS: confirm when the employer expects to spend the contingency.")

    ret_limit_pct = to_decimal(cfg.get("retention_limit_pct"))
    if ret_limit_pct is not None and not (Decimal("0") <= ret_limit_pct <= Decimal("100")):
        _fail("retention_limit_pct must be between 0 and 100.")
    release_sched = cfg.get("retention_release_schedule") or [{"month_after_completion": 1, "pct": "100"}]
    rel_total = Decimal("0")
    for r in release_sched:
        mac = r.get("month_after_completion")
        rp = to_decimal(r.get("pct"))
        if not isinstance(mac, int) or mac < 1 or rp is None or rp < 0:
            _fail("retention_release_schedule entries need integer month_after_completion >= 1 and a non-negative pct.")
        rel_total += rp
    if rel_total != Decimal("100"):
        _fail(f"retention_release_schedule percentages must sum to 100 (got {rel_total}).")
    if cfg.get("retention_release_schedule") is None:
        assumptions.append("RETENTION_RELEASED_IN_FULL_ONE_MONTH_AFTER_COMPLETION: confirm the release split (completion / end of defects period).")

    ws_d.append(["Month", "Monthly Funding Drawdown", "Cumulative Funding Required"])
    for c in range(1, 4):
        ws_d.cell(1, c).font = FONT_HEADER
        ws_d.cell(1, c).fill = FILL_NAVY

    adv_amt = (base_capex * adv_pct / Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    ret_cap = None if ret_limit_pct is None else (base_capex * ret_limit_pct / Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    ret_total = Decimal("0.00")
    gross_acc = Decimal("0.00")
    rec_acc = Decimal("0.00")
    cont_acc = Decimal("0.00")
    monthly_draws: list[tuple[str, Decimal]] = [("Month 0 (Advance)", adv_amt)]
    for m in range(1, dur_m + 1):
        w = weights[m - 1]
        if m < dur_m:
            gross = (base_capex * w).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            rec = (gross * adv_pct / Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            cont_draw = (cont_amt * w).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        else:
            gross = base_capex - gross_acc
            rec = adv_amt - rec_acc
            cont_draw = cont_amt - cont_acc
        gross_acc += gross
        rec_acc += rec
        cont_acc += cont_draw
        ret = (gross * ret_pct / Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        if ret_cap is not None:
            ret = max(Decimal("0.00"), min(ret, ret_cap - ret_total))
        ret_total += ret
        monthly_draws.append((f"Month {m}", gross - rec - ret + cont_draw))
    released = Decimal("0.00")
    sched = sorted(release_sched, key=lambda r: r["month_after_completion"])
    for k, r in enumerate(sched):
        if k == len(sched) - 1:
            part = ret_total - released
        else:
            part = (ret_total * to_decimal(r["pct"]) / Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        released += part
        monthly_draws.append((f"Month {dur_m + r['month_after_completion']} (Retention Release {r['pct']}%)", part))

    for idx_d, (mlbl, mval) in enumerate(monthly_draws, start=2):
        ws_d.append([mlbl, float(mval), "=B2" if idx_d == 2 else f"=C{idx_d-1}+B{idx_d}"])
        ws_d.cell(idx_d, 2).number_format = "#,##0.00"
        ws_d.cell(idx_d, 3).number_format = "#,##0.00"
        ws_d.cell(idx_d, 3).font = FONT_FORMULA
    auto_fit_columns(ws_d)

    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_xlsx))
    recalc = recalculate_and_verify_xlsx(out_xlsx)
    return {
        "status": "ok",
        "capex_workbook": str(out_xlsx),
        "base_capex": str(base_capex),
        "contingency_reserve": str(cont_amt),
        "total_approved_capex": str(total_capex),
        "progress_profile_source": profile_source,
        "retention_held_at_completion": str(ret_total),
        "retention_limit_amount": None if ret_cap is None else str(ret_cap),
        "monthly_drawdowns": [{"period": lbl, "amount": str(v)} for lbl, v in monthly_draws],
        "assumptions_flagged": assumptions,
        "formula_verification": recalc,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Build Employer CapEx & Funding Drawdown Workbook.")
    parser.add_argument("--config-json", required=True)
    parser.add_argument("--out", required=True)
    args = parser.parse_args()
    print(json.dumps(build_capex_model(Path(args.config_json), Path(args.out)), indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
