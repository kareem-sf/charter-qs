#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""Employer Development CapEx Budget & Monthly Funding Drawdown Builder.

Strict EITL: the progress profile is the contractor's programme / cash-flow forecast (cited), never a generic S-curve;
contingency, advance payment and its recovery rule, retention, its limit and its release schedule, money rounding and the
way contingency is drawn are all Facts cited from the documents or confirmed by the Engineer. Nothing is defaulted; a
missing Fact exits 3 with one NEEDS_ENGINEER question. Monthly figures use cumulative rounding (each month is the
difference of rounded cumulative values), so the months always add up to the totals without a balancing plug.
"""

from __future__ import annotations

import argparse
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_contract_ledger import (  # noqa: E402
    NOT_APPLIED, FactBook, Money, add_provenance_sheet, ask, begin, check_source, dec, gap, load_config, money_from_facts, parts_vs_total,
    stop_with, rule_or_not_applied,
    run_engine, source_text,
)
from qs_excel_engine import FILL_NAVY, FONT_FORMULA, FONT_FORMULA_BOLD, FONT_HEADER, auto_fit_columns, recalculate_and_verify_xlsx, to_decimal  # noqa: E402

ZERO = Decimal("0")
HUNDRED = Decimal("100")
CONTINGENCY_BASES = ["explicit_monthly_pct", "not_drawn_in_forecast", "pro_rata_to_progress"]


def _pct_list(fb: FactBook, path: str, months: int | None, en: str, ar: str) -> list[Decimal] | None:
    """A sourced list of monthly percentages that must add to exactly 100 (and match the month count when known)."""
    raw = fb.cfg.get(path)
    src = raw.get("source") if isinstance(raw, dict) else None
    if not isinstance(raw, dict) or not isinstance(raw.get("value"), list):
        fb.missing.append(gap(path, "is not given as a sourced list of monthly percentages", en, ar).missing[0])
        return None
    if not check_source(fb, path, src, en, ar):
        return None
    vals = [to_decimal(v) for v in raw["value"]]
    if any(v is None or v < 0 for v in vals) or sum(vals, ZERO) != HUNDRED or (months is not None and len(vals) != months):
        fb.missing.append(gap(path, f"must list {months} non-negative percentages adding to exactly 100 (got {raw['value']!r})", en, ar).missing[0])
        return None
    fb.used.append({"field": path, "value": str([str(v) for v in vals]), "source": src})
    return vals


def _amount_profile(fb: FactBook, path: str, months: int | None, en: str, ar: str) -> list[Decimal] | None:
    """A sourced list of monthly projected amounts, turned into exact monthly shares of their own total (percent)."""
    raw = fb.cfg.get(path)
    src = raw.get("source") if isinstance(raw, dict) else None
    if not isinstance(raw, dict) or not isinstance(raw.get("value"), list):
        fb.missing.append(gap(path, "is not given as a sourced list of monthly amounts", en, ar).missing[0])
        return None
    if not check_source(fb, path, src, en, ar):
        return None
    vals = [to_decimal(v) for v in raw["value"]]
    total = sum((v for v in vals if v is not None), ZERO)
    if any(v is None or v < 0 for v in vals) or total <= 0 or (months is not None and len(vals) != months):
        fb.missing.append(gap(path, f"must list {months} non-negative amounts with a positive total (got {raw['value']!r})", en, ar).missing[0])
        return None
    fb.used.append({"field": path, "value": f"{len(vals)} monthly amounts, total {total}", "source": src})
    return [v * HUNDRED / total for v in vals]


def read_facts(cfg: dict[str, Any]) -> tuple[FactBook, dict[str, Any]]:
    begin(cfg)
    fb = FactBook(cfg)
    f: dict[str, Any] = {"money": money_from_facts(fb)}
    f["months"] = fb.get("construction_months", ask(
        "construction_months", "How many months is the construction period in the programme / contract?", "كم شهرا مدة التنفيذ في البرنامج الزمني / العقد؟"),
        kind="int", minimum=Decimal("1"))
    f["cont_pct"] = fb.get("employer_contingency_pct", ask(
        "employer_contingency_pct", "What contingency percentage of base CapEx did the Employer approve?", "ما نسبة احتياطي الطوارئ من الميزانية الأساسية التي اعتمدها المالك؟"),
        kind="percent")
    if "monthly_progress_amounts" in cfg and "monthly_progress_pct" not in cfg:
        # A projection given in money (for example a contractor's projected-spending report): the profile is each
        # month's share of the projection total, exactly, so a printed percentage row that does not add to 100 is never used.
        f["profile"] = _amount_profile(fb, "monthly_progress_amounts", f["months"],
                                       "What monthly amounts does the contractor's projected-spending report show (one per month)?",
                                       "ما المبالغ الشهرية في تقرير الصرف المتوقع للمقاول (مبلغ لكل شهر)؟")
    else:
        f["profile"] = _pct_list(fb, "monthly_progress_pct", f["months"],
                                 "What monthly progress percentages does the contractor's programme or cash-flow forecast show (one per month, adding to 100)? "
                                 "A projection in money can be given instead as monthly_progress_amounts.",
                                 "ما نسب الإنجاز الشهرية في البرنامج الزمني أو توقعات التدفق النقدي للمقاول (نسبة لكل شهر ومجموعها 100)؟ "
                                 "ويمكن بدلا من ذلك إدخال المبالغ الشهرية المتوقعة.")
    f["cont_basis"] = fb.get("contingency_drawdown_basis", ask(
        "contingency_drawdown_basis", "When does the Employer expect to spend the contingency: pro rata to progress, on an explicit monthly profile, or not at all in this forecast?",
        "متى يتوقع المالك صرف الاحتياطي: بالتناسب مع الإنجاز، أم وفق جدول شهري محدد، أم لا يدخل في هذه التوقعات؟"), kind="enum", choices=CONTINGENCY_BASES)
    if f["cont_basis"] == "explicit_monthly_pct":
        f["cont_profile"] = _pct_list(fb, "contingency_monthly_pct", f["months"], "What percentage of the contingency is expected to be spent in each month?",
                                      "ما النسبة المتوقع صرفها من الاحتياطي في كل شهر؟")
    f["adv_pct"] = fb.get("advance_payment_pct", ask(
        "advance_payment_pct", "What advance payment percentage does the contract provide (0 if none)?", "ما نسبة الدفعة المقدمة في العقد (0 إن لم توجد)؟"), kind="percent")
    if f["adv_pct"] is not None and f["adv_pct"] > 0:
        f["rec_rate"] = fb.get("advance_recovery.rate_pct", ask(
            "advance_recovery.rate_pct", "At what rate of each monthly valuation is the advance recovered?", "بأي نسبة من كل مستخلص شهري تسترد الدفعة المقدمة؟"), kind="percent")
        f["rec_start"] = fb.get("advance_recovery.start_after_cumulative_progress_pct", ask(
            "advance_recovery.start_after_cumulative_progress_pct", "After what cumulative progress percentage does recovery start (0 if from the first valuation)?",
            "بعد أي نسبة إنجاز تراكمية يبدأ الاسترداد (0 إن بدأ من أول مستخلص)؟"), kind="percent")
    f["ret_pct"] = fb.get("retention_pct", ask(
        "retention_pct", "What retention percentage is deducted from each valuation (0 if none)?", "ما نسبة المحتجزات المخصومة من كل مستخلص (0 إن لم توجد)؟"), kind="percent")
    if f["ret_pct"] is not None and f["ret_pct"] > 0:
        f["ret_limit"] = rule_or_not_applied(fb, "retention_limit_pct", ask(
            "retention_limit_pct", "Is retention capped at a percentage of the contract sum? Give it, or confirm there is no limit.",
            "هل للمحتجزات حد أقصى كنسبة من قيمة العقد؟ اذكره أو أكد عدم وجوده."), kind="percent")
        rel = fb.cfg.get("retention_release_schedule")
        en = "When is retention released after completion (month and percentage of each release, adding to 100)?"
        ar = "متى يفرج عن المحتجزات بعد الإنجاز (الشهر ونسبة كل دفعة، ومجموعها 100)؟"
        if not isinstance(rel, dict) or not isinstance(rel.get("value"), list) or not rel["value"]:
            fb.missing.append(gap("retention_release_schedule", "is not given as a sourced list of releases", en, ar).missing[0])
        elif check_source(fb, "retention_release_schedule", rel.get("source"), en, ar):
            ok = all(isinstance(r.get("month_after_completion"), int) and r["month_after_completion"] >= 1 and to_decimal(r.get("pct")) is not None
                     and to_decimal(r.get("pct")) >= 0 for r in rel["value"])
            if not ok or sum((to_decimal(r.get("pct")) for r in rel["value"]), ZERO) != HUNDRED:
                fb.missing.append(gap("retention_release_schedule", f"entries need month_after_completion >= 1 and percentages adding to 100 ({rel['value']!r})", en, ar).missing[0])
            else:
                f["release"] = sorted(rel["value"], key=lambda r: r["month_after_completion"])
                fb.used.append({"field": "retention_release_schedule", "value": str(rel["value"]), "source": rel["source"]})
    pk = cfg.get("capex_packages") or []
    if not pk:
        fb.missing.append(gap("capex_packages", "is empty", "Which approved CapEx packages and amounts make up the budget?", "ما حزم الميزانية الرأسمالية المعتمدة ومبالغها؟").missing[0])
    for i, ln in enumerate(pk):
        check_source(fb, f"capex_packages[{ln.get('code', i)}].source", ln.get("source"), f"Where is the amount of CapEx package {ln.get('code', i)} approved?",
                     f"أين اعتمد مبلغ حزمة الميزانية {ln.get('code', i)}؟")
    return fb, f


def document_checks(cfg: dict[str, Any], fb: FactBook) -> list[dict[str, Any]]:
    """A duration or a budget the documents state as a total and again as its parts: the total against the sum of its
    cited parts (sequential programme phases, approved packages). A difference is a DOCUMENT_CONFLICT with both readings."""
    out: list[dict[str, Any]] = []
    phases = cfg.get("programme_phases")
    if isinstance(phases, list) and phases and cfg.get("construction_months") is not None:
        fnd = parts_vs_total(fb, "construction_months", "construction period stated as a total vs the sum of its sequential phases",
                             cfg["construction_months"], [(p.get("months"), p.get("source")) for p in phases], impact="DECISIVE", rounded_terms=1)
        if fnd:
            out.append(fnd)
    if cfg.get("stated_base_capex") is not None and cfg.get("capex_packages"):
        fnd = parts_vs_total(fb, "stated_base_capex", "base CapEx stated as a total vs the sum of the approved packages", cfg["stated_base_capex"],
                             [(p.get("amount"), p.get("source")) for p in cfg["capex_packages"]], impact="DECISIVE", rounded_terms=1)
        if fnd:
            out.append(fnd)
    return out


def build_capex_model(cfg: dict[str, Any], out_xlsx: Path) -> dict[str, Any]:
    fb, f = read_facts(cfg)
    findings = document_checks(cfg, fb)
    stop_with(fb, findings)
    m: Money = f["money"]
    dur_m: int = f["months"]
    cont_pct, adv_pct, ret_pct = f["cont_pct"], f["adv_pct"], f["ret_pct"]
    capex_lines: list[dict[str, Any]] = cfg.get("capex_packages") or []

    wb = openpyxl.Workbook()
    ws_b = wb.active
    ws_b.title = "Employer_CapEx_Summary"
    ws_d = wb.create_sheet("Monthly_Drawdown_Schedule")
    ws_b.append(["Code", "CapEx Budget Bucket", "Category", "Approved Amount", "Source"])
    for c in range(1, 6):
        ws_b.cell(1, c).font = FONT_HEADER
        ws_b.cell(1, c).fill = FILL_NAVY
    base_capex = ZERO
    for idx, ln in enumerate(capex_lines, start=2):
        amt = m.q(dec(ln.get("amount"), f"capex_packages[{ln.get('code', idx - 1)}].amount"))
        base_capex += amt
        ws_b.append([str(ln.get("code") or ""), str(ln.get("name") or ""), str(ln.get("category") or ""), float(amt), source_text(ln.get("source"))])
        ws_b.cell(idx, 4).number_format = m.number_format
    sub_r = len(capex_lines) + 2
    ws_b.append(["", "SUBTOTAL BASE CAPEX", "", f"=SUM(D2:D{sub_r-1})"])
    cont_r = sub_r + 1
    ws_b.append(["", f"Employer Contingency Reserve ({cont_pct}%)", "Reserve", "=" + m.excel_round(f"D{sub_r}*{cont_pct:f}/100")])
    tot_r = cont_r + 1
    ws_b.append(["", "TOTAL APPROVED DEVELOPMENT CAPEX", "", f"=D{sub_r}+D{cont_r}"])
    for rr in (sub_r, cont_r, tot_r):
        ws_b.cell(rr, 4).number_format = m.number_format
        ws_b.cell(rr, 4).font = FONT_FORMULA_BOLD if rr != cont_r else FONT_FORMULA
    auto_fit_columns(ws_b)

    cont_amt = m.q(base_capex * cont_pct / HUNDRED)
    total_capex = base_capex + cont_amt

    # Cumulative progress (percent) after each month, from the cited programme profile.
    cum_pct: list[Decimal] = []
    acc = ZERO
    for w in f["profile"]:
        acc += w
        cum_pct.append(acc)
    if f["cont_basis"] == "explicit_monthly_pct":
        cont_cum, acc = [], ZERO
        for w in f["cont_profile"]:
            acc += w
            cont_cum.append(acc)
    elif f["cont_basis"] == "pro_rata_to_progress":
        cont_cum = cum_pct
    else:
        cont_cum = [ZERO] * dur_m

    def step(total: Decimal, cum: list[Decimal], i: int) -> Decimal:
        prev = m.q(total * cum[i - 1] / HUNDRED) if i > 0 else ZERO
        return m.q(total * cum[i] / HUNDRED) - prev

    adv_amt = m.q(base_capex * adv_pct / HUNDRED)
    ret_limit = f.get("ret_limit")
    ret_cap = None if ret_limit in (None, NOT_APPLIED) else m.q(base_capex * ret_limit / HUNDRED)
    ret_total = ZERO
    rec_total = ZERO
    monthly_draws: list[tuple[str, Decimal]] = [("Month 0 (Advance)", adv_amt)]
    detail: list[dict[str, str]] = []
    for i in range(dur_m):
        gross = step(base_capex, cum_pct, i)
        cont_draw = step(cont_amt, cont_cum, i)
        rec = ZERO
        if adv_amt > 0:
            prior_cum = cum_pct[i - 1] if i > 0 else ZERO
            if prior_cum >= f["rec_start"]:
                rec = min(m.q(gross * f["rec_rate"] / HUNDRED), adv_amt - rec_total)
        rec_total += rec
        ret = m.q(gross * ret_pct / HUNDRED)
        if ret_cap is not None:
            ret = max(ZERO, min(ret, ret_cap - ret_total))
        ret_total += ret
        draw = gross - rec - ret + cont_draw
        monthly_draws.append((f"Month {i + 1}", draw))
        detail.append({"month": str(i + 1), "gross_valuation": str(gross), "advance_recovered": str(rec), "retention_held": str(ret), "contingency_drawn": str(cont_draw)})
    flags: list[dict[str, str]] = []
    if adv_amt - rec_total > 0:
        flags.append({"type": "ADVANCE_NOT_FULLY_RECOVERED_BY_COMPLETION", "detail": f"{adv_amt - rec_total} of the advance {adv_amt} is still outstanding after month {dur_m} under the cited recovery rule"})
    released = ZERO
    if ret_total > 0:
        cum_rel = ZERO
        for r in f["release"]:
            prev_q = m.q(ret_total * cum_rel / HUNDRED)
            cum_rel += to_decimal(r["pct"])
            part = m.q(ret_total * cum_rel / HUNDRED) - prev_q
            released += part
            monthly_draws.append((f"Month {dur_m + r['month_after_completion']} (Retention Release {r['pct']}%)", part))

    ws_d.append(["Month", "Monthly Funding Drawdown", "Cumulative Funding Required"])
    for c in range(1, 4):
        ws_d.cell(1, c).font = FONT_HEADER
        ws_d.cell(1, c).fill = FILL_NAVY
    for idx_d, (mlbl, mval) in enumerate(monthly_draws, start=2):
        ws_d.append([mlbl, float(mval), "=B2" if idx_d == 2 else f"=C{idx_d-1}+B{idx_d}"])
        ws_d.cell(idx_d, 2).number_format = m.number_format
        ws_d.cell(idx_d, 3).number_format = m.number_format
        ws_d.cell(idx_d, 3).font = FONT_FORMULA
    auto_fit_columns(ws_d)
    add_provenance_sheet(wb, fb.ledger())

    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_xlsx))
    recalc = recalculate_and_verify_xlsx(out_xlsx)
    total_drawn = sum((v for _, v in monthly_draws), ZERO)
    return {
        "status": "ok",
        "capex_workbook": str(out_xlsx),
        "base_capex": str(base_capex),
        "contingency_reserve": str(cont_amt),
        "total_approved_capex": str(total_capex),
        "contingency_drawdown_basis": f["cont_basis"],
        "advance_amount": str(adv_amt),
        "advance_recovered_by_completion": str(rec_total),
        "retention_held_at_completion": str(ret_total),
        "retention_released": str(released),
        "retention_limit_amount": None if ret_cap is None else str(ret_cap),
        "monthly_drawdowns": [{"period": lbl, "amount": str(v)} for lbl, v in monthly_draws],
        "monthly_detail": detail,
        "total_drawn": str(total_drawn),
        "flags": flags,
        "provenance": fb.ledger(),
        "formula_verification": recalc,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Build Employer CapEx & Funding Drawdown Workbook.")
    parser.add_argument("--config-json", required=True)
    parser.add_argument("--out", required=True)
    args = parser.parse_args()
    run_engine(build_capex_model, load_config(args.config_json), Path(args.out))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
