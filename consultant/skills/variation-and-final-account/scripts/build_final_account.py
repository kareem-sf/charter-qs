#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""PQS variation valuation and Final Account reconciliation engine.

Values each variation by the method the contract allows (contract rate, pro-rata rate, star / new rate, dayworks,
lump sum, omission), remeasures provisional quantities, adjusts provisional sums against their expenditure, and builds
the Final Account Sum, the Anticipated Final Account (with pending and disputed items), contract growth and the final
payment balance. Every figure is Decimal; the workbook carries live formulas re-calculated in LibreOffice and
reconciled to the engine at tolerance zero.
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
    FactBook, Money, add_provenance_sheet, ask, check_source, dec, gap, load_config, money_from_facts, pct, reconcile_formulas, run_engine,
    source_text,
)
from qs_excel_engine import FILL_NAVY, FILL_SECTION, FONT_FORMULA, FONT_FORMULA_BOLD, FONT_HEADER, auto_fit_columns, recalculate_and_verify_xlsx  # noqa: E402

ZERO = Decimal("0")
HUNDRED = Decimal("100")
METHODS = {"contract_rate", "pro_rata", "star_rate", "dayworks", "lump_sum", "omission"}
STATUSES = {"AGREED", "PENDING", "DISPUTED", "REJECTED"}
RECORD_LISTS = ("provisional_sums", "remeasured_items", "variations", "other_adjustments")


def _err(field: str, reason: str, en: str, ar: str) -> Exception:
    return gap(field, reason, en, ar)


def read_facts(cfg: dict[str, Any]) -> tuple[FactBook, dict[str, Any]]:
    """Read the account's Facts and validate every record's citation before any arithmetic."""
    fb = FactBook(cfg)
    f: dict[str, Any] = {"money": money_from_facts(fb)}
    f["original"] = fb.get("contract.original_contract_sum", ask(
        "contract.original_contract_sum", "What is the Original Contract Sum (Form of Agreement / Letter of Acceptance)?",
        "ما قيمة العقد الأصلية (اتفاقية العقد / خطاب القبول)؟", "line 1 of the Final Account"), minimum=Decimal("0"))
    f["basis"] = fb.get("final_amount_basis", ask(
        "final_amount_basis", "Is each remeasured line valued as final quantity x rate, or does the stated line amount govern where the measurement record holds more quantity precision than the printed sheet?",
        "هل تقيّم كل بند معاد قياسه بالكمية النهائية مضروبة في السعر، أم يعتمد المبلغ المذكور للبند حين يحمل سجل القياس دقة أعلى من الكشف المطبوع؟",
        "the basis decides the remeasurement adjustment"), kind="enum", choices=["qty_x_rate", "stated_amount_when_given"])
    pay = cfg.get("final_payment")
    if pay is not None:
        f["prev_cert"] = fb.get("final_payment.previous_certificates_total", ask(
            "final_payment.previous_certificates_total", "What total was certified on all previous certificates?", "ما إجمالي المعتمد في جميع الشهادات السابقة؟"), minimum=Decimal("0"))
        f["ret_held"] = fb.get("final_payment.retention_still_held", ask(
            "final_payment.retention_still_held", "How much retention is still held at the final account (0 if all released)?",
            "كم يبلغ المحتجز المتبقي عند الحساب الختامي (0 إن أفرج عنه بالكامل)؟"), minimum=Decimal("0"))
        for i, d in enumerate(pay.get("deductions") or []):
            check_source(fb, f"final_payment.deductions[{d.get('id', i)}].source", d.get("source"),
                         f"Where is deduction {d.get('id', i)} (for example liquidated damages) stated?", f"أين ورد الخصم {d.get('id', i)} (مثل غرامات التأخير)؟")
    for key in RECORD_LISTS:
        for i, rec in enumerate(cfg.get(key) or []):
            rid = rec.get("id", i)
            check_source(fb, f"{key}[{rid}].source", rec.get("source"), f"Where is {key} line {rid} written (file and page / row)?",
                         f"أين ورد السطر {rid} من {key} (الملف والصفحة / السطر)؟")
    if cfg.get("contractor_final_account_claim") is not None:
        f["claim"] = fb.get("contractor_final_account_claim", ask(
            "contractor_final_account_claim", "What Final Account sum does the Contractor's final statement claim?", "ما مبلغ الحساب الختامي الذي يطالب به المقاول في بيانه النهائي؟"))
    return fb, f


def _hdr(ws: Any, headers: list[str]) -> None:
    ws.append(headers)
    for c in range(1, len(headers) + 1):
        ws.cell(1, c).font = FONT_HEADER
        ws.cell(1, c).fill = FILL_NAVY


def value_variation(v: dict[str, Any], m: Money) -> tuple[Decimal, str, list[dict[str, Any]]]:
    """Return (value, excel_formula_template, notes). Template uses {r} for the variation's row number."""
    vid = v.get("id")
    method = str(v.get("valuation_method") or "")
    if method not in METHODS:
        raise _err(f"{vid}.valuation_method", f"must be one of {sorted(METHODS)} ({method!r})",
                   f"By which method does the contract's variation clause value variation {vid}: contract rate, pro rata, star rate, dayworks, lump sum or omission?",
                   f"بأي طريقة يقيّم بند التغييرات في العقد التغيير {vid}: سعر العقد، تناسبي، سعر جديد، أعمال يومية، مبلغ مقطوع أم إلغاء؟")
    notes: list[dict[str, Any]] = []
    if method in ("contract_rate", "omission", "star_rate"):
        qty = dec(v.get("qty"), f"{vid}.qty", allow_negative=False)
        rate = dec(v.get("unit_rate"), f"{vid}.unit_rate", allow_negative=False)
        if method == "star_rate":
            comps = v.get("rate_build_up") or []
            if not comps:
                raise _err(f"{vid}.rate_build_up", "is missing for a star rate", f"What cost build-up (labour, plant, materials, OH&P) supports the star rate of variation {vid}?",
                           f"ما تحليل السعر (عمالة، معدات، مواد، مصاريف وربح) الذي يدعم السعر الجديد للتغيير {vid}؟")
            built = sum((dec(c.get("amount"), f"{vid}.rate_build_up.amount") for c in comps), ZERO)
            if built != rate:
                notes.append({"type": "STAR_RATE_BUILD_UP_MISMATCH", "item": vid, "detail": f"build-up sums to {built}, rate stated {rate}"})
        val = m.q(qty * rate)
        sign = -1 if method == "omission" else 1
        return (val * sign), ("=-" if sign < 0 else "=") + m.excel_round("E{r}*F{r}"), notes
    if method == "pro_rata":
        qty = dec(v.get("qty"), f"{vid}.qty", allow_negative=False)
        base = dec(v.get("base_rate"), f"{vid}.base_rate", allow_negative=False)
        adj = dec(v.get("rate_adjustment_pct"), f"{vid}.rate_adjustment_pct")
        rate = base * (HUNDRED + adj) / HUNDRED
        v["_derived_rate"] = rate
        return m.q(qty * rate), "=" + m.excel_round("E{r}*F{r}"), notes
    if method == "dayworks":
        entries = v.get("dayworks") or []
        if not entries:
            raise _err(f"{vid}.dayworks", "has no daywork sheet entries", f"Which signed daywork sheets (prime cost and percentage addition) support variation {vid}?",
                       f"ما كشوف الأعمال اليومية الموقعة (التكلفة الأولية ونسبة الإضافة) التي تدعم التغيير {vid}؟")
        total = ZERO
        for e in entries:
            prime = dec(e.get("prime_cost"), f"{vid}.dayworks.prime_cost", allow_negative=False)
            add = pct(e.get("percentage_addition_pct"), f"{vid}.dayworks.percentage_addition_pct")
            total += m.q(prime * (HUNDRED + add) / HUNDRED)
            if not e.get("signed_sheet_ref"):
                notes.append({"type": "DAYWORK_SHEET_NOT_REFERENCED", "item": vid, "detail": f"{e.get('category', '')} prime cost {prime} has no signed daywork sheet reference"})
        v["_dayworks_total"] = total
        return total, "=G{r}", notes
    amt = dec(v.get("amount"), f"{vid}.amount")
    return m.q(amt), "=G{r}", notes


def build(cfg: dict[str, Any], out_xlsx: Path) -> dict[str, Any]:
    fb, facts = read_facts(cfg)
    fb.require_complete()
    m: Money = facts["money"]
    original = facts["original"]
    flags: list[dict[str, Any]] = []

    # 1. Provisional sums: omit the sum, add the valued expenditure.
    ps_rows = []
    for p in cfg.get("provisional_sums") or []:
        pid = p.get("id")
        amt = m.q(dec(p.get("amount"), f"{pid}.amount", allow_negative=False))
        spent = p.get("expended_amount")
        if spent is None:
            raise _err(f"{pid}.expended_amount", "is not stated (0 if unused); the sum is never assumed spent",
                       f"What was actually expended (valued) against provisional sum {pid}? Enter 0 if it was not used.",
                       f"ما المبلغ المصروف (المقيّم) فعليا من المبلغ الاحتياطي {pid}؟ أدخل 0 إن لم يستخدم.")
        spent_d = m.q(dec(spent, f"{pid}.expended_amount", allow_negative=False))
        ps_rows.append({"id": pid, "description": p.get("description", ""), "amount": amt, "expended": spent_d, "adjustment": spent_d - amt, "source": source_text(p.get("source"))})
    ps_adj = sum((r["adjustment"] for r in ps_rows), ZERO)

    # 2. Remeasured items: final quantity x contract rate against the contract amount.
    rm_rows = []
    seen: set[str] = set()
    basis = facts["basis"]
    for it in cfg.get("remeasured_items") or []:
        iid = str(it.get("id"))
        if iid in seen:
            raise _err(f"{iid}.id", "is duplicated", f"Remeasured item id {iid} appears twice. Give every line a unique id.", f"رقم البند المعاد قياسه {iid} مكرر. أعط كل سطر رقما فريدا.")
        seen.add(iid)
        rate = dec(it.get("unit_rate"), f"{iid}.unit_rate", allow_negative=False)
        cq = dec(it.get("contract_qty"), f"{iid}.contract_qty", allow_negative=False)
        fq = dec(it.get("final_qty"), f"{iid}.final_qty", allow_negative=False)
        c_amt_stated = dec(it.get("contract_amount"), f"{iid}.contract_amount", required=False)
        c_amt = m.q(cq * rate)
        if c_amt_stated is not None and m.q(c_amt_stated) != c_amt:
            flags.append({"type": "CONTRACT_EXTENSION_DIFFERS", "item": iid, "detail": f"contract qty x rate {c_amt} vs stated {m.q(c_amt_stated)}"})
            if basis == "stated_amount_when_given":
                # Same sourced basis as the final amount: the stated (priced) line amount governs; never chosen silently.
                c_amt = m.q(c_amt_stated)
        f_amt = m.q(fq * rate)
        stated_final = dec(it.get("stated_final_amount"), f"{iid}.stated_final_amount", required=False)
        if stated_final is not None and m.q(stated_final) != f_amt:
            implied = (stated_final / rate) if rate else None
            flags.append({"type": "FINAL_EXTENSION_DIFFERS", "item": iid,
                          "detail": f"final qty {fq} x rate {rate} = {f_amt} vs stated {m.q(stated_final)}; implied qty {implied:.4f}" if implied is not None else ""})
            if basis == "stated_amount_when_given":
                # The measurement record holds more quantity precision than the printed sheet; bind the stated amount.
                f_amt = m.q(stated_final)
        rm_rows.append({"id": iid, "description": it.get("description", ""), "unit": it.get("unit", ""), "rate": rate, "cq": cq, "fq": fq,
                        "c_amt": c_amt, "f_amt": f_amt, "f_formula": f_amt == m.q(fq * rate), "adjustment": f_amt - c_amt, "source": source_text(it.get("source"))})
    rm_adj = sum((r["adjustment"] for r in rm_rows), ZERO)

    # 3. Variations valued by method; only AGREED enter the Final Account Sum.
    var_rows = []
    vseen: set[str] = set()
    for v in cfg.get("variations") or []:
        vid = str(v.get("id"))
        if vid in vseen:
            raise _err(f"{vid}.id", "is duplicated", f"Variation id {vid} appears twice. Give every variation a unique id.", f"رقم التغيير {vid} مكرر. أعط كل تغيير رقما فريدا.")
        vseen.add(vid)
        status = str(v.get("status") or "").upper()
        if status not in STATUSES:
            raise _err(f"{vid}.status", f"must be one of {sorted(STATUSES)}", f"Is variation {vid} agreed, pending, disputed or rejected?", f"هل التغيير {vid} متفق عليه، أم معلق، أم متنازع عليه، أم مرفوض؟")
        val, tmpl, notes = value_variation(v, m)
        flags.extend(notes)
        claimed = dec(v.get("contractor_claimed_amount"), f"{vid}.contractor_claimed_amount", required=False)
        if claimed is not None and m.q(claimed) != val:
            flags.append({"type": "CLAIMED_VS_VALUED", "item": vid, "detail": f"contractor {m.q(claimed)} vs PQS {val} (difference {m.q(claimed) - val})"})
        if not v.get("instruction_ref"):
            flags.append({"type": "VARIATION_WITHOUT_INSTRUCTION", "item": vid, "detail": "no written instruction / change order reference"})
        var_rows.append({"id": vid, "description": v.get("description", ""), "method": v.get("valuation_method"), "status": status, "value": val,
                         "tmpl": tmpl, "claimed": claimed, "raw": v, "source": source_text(v.get("source")), "instruction_ref": v.get("instruction_ref", "")})
    agreed_var = sum((r["value"] for r in var_rows if r["status"] == "AGREED"), ZERO)
    pending_var = sum((r["value"] for r in var_rows if r["status"] == "PENDING"), ZERO)
    disputed_var = sum((r["value"] for r in var_rows if r["status"] == "DISPUTED"), ZERO)

    # 4. Other agreed adjustments (fluctuations, agreed claims) and payment deductions (not part of the account).
    adj_rows = [{"id": a.get("id"), "description": a.get("description", ""), "amount": m.q(dec(a.get("amount"), f"{a.get('id')}.amount")), "source": source_text(a.get("source"))}
                for a in cfg.get("other_adjustments") or []]
    other_adj = sum((a["amount"] for a in adj_rows), ZERO)

    final_account = original + ps_adj + rm_adj + agreed_var + other_adj
    anticipated = final_account + pending_var + disputed_var
    # Reported unrounded (exact Decimal): a display percentage is not a decision and carries no rounding rule.
    growth_pct = ((final_account - original) / original * HUNDRED).normalize() if original else None  # undefined, not 0
    if final_account < 0:
        raise _err("final_account_sum", f"is negative ({final_account})", "The Final Account Sum is negative. Which omission or provisional-sum figure is wrong?",
                   "قيمة الحساب الختامي سالبة. ما رقم الإلغاء أو المبلغ الاحتياطي الخاطئ؟")

    pay = cfg.get("final_payment") or {}
    prev_cert = facts.get("prev_cert")
    ret_held = facts.get("ret_held") if cfg.get("final_payment") is not None else ZERO
    deductions = [{"id": d.get("id"), "amount": m.q(dec(d.get("amount"), f"{d.get('id')}.amount", allow_negative=False)), "source": source_text(d.get("source"))} for d in pay.get("deductions") or []]
    ded_total = sum((d["amount"] for d in deductions), ZERO)
    balance = None if prev_cert is None else final_account - ret_held - ded_total - prev_cert

    claim = facts.get("claim")
    claim_gap = None if claim is None else m.q(claim) - final_account
    if claim_gap:
        flags.append({"type": "CONTRACTOR_FINAL_ACCOUNT_DIFFERS", "item": "FINAL_ACCOUNT", "detail": f"contractor {m.q(claim)} vs PQS {final_account} (difference {claim_gap})"})
    if balance is not None and balance < 0:
        flags.append({"type": "OVERPAYMENT_RECOVERABLE", "item": "FINAL_PAYMENT", "detail": f"balance {balance} is due from the Contractor"})

    # ---------------- Workbook with live formulas ----------------
    wb = openpyxl.Workbook()
    wrm = wb.active
    wrm.title = "Remeasurement"
    _hdr(wrm, ["Item", "Description", "Unit", "Contract Qty", "Final Qty", "Rate", "Contract Amount", "Final Amount", "Adjustment", "Source"])
    for j, r in enumerate(rm_rows, start=2):
        wrm.append([r["id"], r["description"], r["unit"], float(r["cq"]), float(r["fq"]), float(r["rate"]), float(r["c_amt"]),
                    "=" + m.excel_round(f"E{j}*F{j}") if r["f_formula"] else float(r["f_amt"]), f"=H{j}-G{j}", r["source"]])
        for c in (7, 8, 9):
            wrm.cell(j, c).number_format = m.number_format
    rm_last = max(len(rm_rows) + 1, 2)
    auto_fit_columns(wrm)

    wv = wb.create_sheet("Variations")
    _hdr(wv, ["Variation", "Description", "Method", "Status", "Qty", "Rate / Derived Rate", "Stated / Dayworks Value", "Valued Amount", "Contractor Claim", "Instruction", "Source"])
    for j, r in enumerate(var_rows, start=2):
        raw = r["raw"]
        qty = raw.get("qty")
        rate = raw.get("_derived_rate", raw.get("unit_rate"))
        stated = raw.get("_dayworks_total", raw.get("amount"))
        wv.append([r["id"], r["description"], r["method"], r["status"], None if qty is None else float(dec(qty, "qty")),
                   None if rate is None else float(Decimal(str(rate))), None if stated is None else float(m.q(Decimal(str(stated)))),
                   r["tmpl"].format(r=j), None if r["claimed"] is None else float(r["claimed"]), r["instruction_ref"], r["source"]])
        wv.cell(j, 8).number_format = m.number_format
    v_last = max(len(var_rows) + 1, 2)
    auto_fit_columns(wv)

    wp = wb.create_sheet("Provisional_Sums")
    _hdr(wp, ["Ref", "Description", "Provisional Sum", "Expended (valued)", "Adjustment", "Source"])
    for j, r in enumerate(ps_rows, start=2):
        wp.append([r["id"], r["description"], float(r["amount"]), float(r["expended"]), f"=D{j}-C{j}", r["source"]])
    p_last = max(len(ps_rows) + 1, 2)
    auto_fit_columns(wp)

    wa = wb.create_sheet("Other_Adjustments")
    _hdr(wa, ["Ref", "Description", "Amount", "Source"])
    for a in adj_rows:
        wa.append([a["id"], a["description"], float(a["amount"]), a["source"]])
    a_last = max(len(adj_rows) + 1, 2)

    ws = wb.create_sheet("Final_Account_Summary", 0)
    _hdr(ws, ["Line", "Final Account", "Amount", "Source / Rule"])
    src_of = {row["field"]: source_text(row["source"]) for row in fb.ledger()}
    lines: list[tuple[str, str, Any, str]] = [
        ("1", "Original Contract Sum", float(original), src_of.get("contract.original_contract_sum", "")),
        ("2", "Provisional Sums adjustment (expended less omitted)", f"=SUM(Provisional_Sums!E2:E{p_last})", "Provisional_Sums"),
        ("3", "Remeasurement adjustment", f"=SUM(Remeasurement!I2:I{rm_last})", "Remeasurement"),
        ("4", "Agreed variations", f"=SUMIF(Variations!D2:D{v_last},\"AGREED\",Variations!H2:H{v_last})", "Variations"),
        ("5", "Other agreed adjustments", f"=SUM(Other_Adjustments!C2:C{a_last})", "Other_Adjustments"),
        ("6", "FINAL ACCOUNT SUM (1..5)", "=SUM(C2:C6)", ""),
        ("7", "Pending variations (PQS valuation)", f"=SUMIF(Variations!D2:D{v_last},\"PENDING\",Variations!H2:H{v_last})", "not agreed"),
        ("8", "Disputed variations (PQS valuation)", f"=SUMIF(Variations!D2:D{v_last},\"DISPUTED\",Variations!H2:H{v_last})", "not agreed"),
        ("9", "ANTICIPATED FINAL ACCOUNT (6+7+8)", "=C7+C8+C9", ""),
        ("10", "Retention still held", float(ret_held), src_of.get("final_payment.retention_still_held", "")),
        ("11", "Deductions (e.g. liquidated damages)", float(ded_total), "; ".join(str(d["id"]) for d in deductions)),
        ("12", "Less previous certificates", float(prev_cert) if prev_cert is not None else None, src_of.get("final_payment.previous_certificates_total", "")),
        ("13", "FINAL PAYMENT BALANCE (6-10-11-12)", "=C7-C11-C12-C13" if prev_cert is not None else None, "negative = due from Contractor"),
    ]
    for rr, (ln, label, val, note) in enumerate(lines, start=2):
        ws.append([ln, label, val, note])
        ws.cell(rr, 3).number_format = m.number_format
        ws.cell(rr, 3).font = FONT_FORMULA_BOLD if ln in ("6", "9", "13") else FONT_FORMULA
        if ln in ("6", "9", "13"):
            for c in range(1, 5):
                ws.cell(rr, c).fill = FILL_SECTION
    auto_fit_columns(ws)

    wf = wb.create_sheet("Flags")
    _hdr(wf, ["Type", "Item", "Detail"])
    for f in flags:
        wf.append([f["type"], f["item"], f["detail"]])
    auto_fit_columns(wf)
    add_provenance_sheet(wb, fb.ledger())

    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_xlsx))
    recalc = recalculate_and_verify_xlsx(out_xlsx)
    expected = {"PS": ps_adj, "RM": rm_adj, "AGREED": agreed_var, "FA": final_account, "AFA": anticipated}
    cells = {"PS": ("Final_Account_Summary", "C3"), "RM": ("Final_Account_Summary", "C4"), "AGREED": ("Final_Account_Summary", "C5"),
             "FA": ("Final_Account_Summary", "C7"), "AFA": ("Final_Account_Summary", "C10")}
    if balance is not None:
        expected["BAL"] = balance
        cells["BAL"] = ("Final_Account_Summary", "C14")
    recon = reconcile_formulas(out_xlsx, expected, cells, m)

    return {
        "status": "ok",
        "final_account_workbook": str(out_xlsx),
        "final_amount_basis": basis,
        "original_contract_sum": str(original),
        "provisional_sums_adjustment": str(ps_adj),
        "remeasurement_adjustment": str(rm_adj),
        "agreed_variations": str(agreed_var),
        "pending_variations": str(pending_var),
        "disputed_variations": str(disputed_var),
        "other_adjustments": str(other_adj),
        "final_account_sum": str(final_account),
        "anticipated_final_account": str(anticipated),
        "contract_growth_pct": str(growth_pct),
        "variations": [{"id": r["id"], "method": r["method"], "status": r["status"], "value": str(r["value"])} for r in var_rows],
        "retention_still_held": str(ret_held),
        "deductions_total": str(ded_total),
        "final_payment_balance": None if balance is None else str(balance),
        "contractor_claim_gap": None if claim_gap is None else str(claim_gap),
        "flags": flags,
        "provenance": fb.ledger(),
        "formula_verification": recalc,
        "formula_reconciliation": recon,
    }


def main() -> None:
    ap = argparse.ArgumentParser(description="Value variations and reconcile the Final Account from a schema-bound JSON.")
    ap.add_argument("--config-json", required=True)
    ap.add_argument("--out", required=True)
    args = ap.parse_args()
    run_engine(build, load_config(args.config_json), Path(args.out))


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
