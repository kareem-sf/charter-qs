#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""PQS Interim Payment Certificate (IPC) valuation engine.

Values measured work, change-order / variation work, materials on site and other certified additions; applies the
contract's own retention rule (rate, incremental or cumulative basis, limit, releases), advance-payment recovery,
deductions and previous certificates; and emits a penny-exact certificate workbook whose live Excel formulas are
re-calculated in LibreOffice and reconciled against the Decimal engine.

Every commercial rule is an input taken from the contract (cited) or confirmed by the Engineer. Nothing is defaulted.
"""

from __future__ import annotations

import argparse
import json
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_contract_ledger import Money, ZeroAssumptionError, cite, dec, fail_closed, money_from_cfg, pct, reconcile_formulas  # noqa: E402
from qs_excel_engine import FILL_ALERT, FILL_NAVY, FILL_SECTION, FONT_FORMULA, FONT_FORMULA_BOLD, FONT_HEADER, auto_fit_columns, recalculate_and_verify_xlsx  # noqa: E402

ZERO = Decimal("0")
HUNDRED = Decimal("100")
RETENTION_LIMIT_TYPES = {"none", "fixed_amount", "pct_of_contract_sum_to_date", "pct_of_original_contract_sum"}
ADVANCE_MODES = {"rate_on_excess_over_threshold", "rate_on_each_certificate_after_threshold"}


def _measured_value(it: dict[str, Any], key_prefix: str, m: Money) -> tuple[Decimal | None, Decimal | None, str]:
    """Return (quantity, amount, basis) for the cumulative ('cumulative') or previous ('previous') measurement."""
    rate = dec(it.get("unit_rate"), f"{it.get('id')}.unit_rate", required=False)
    qty = dec(it.get(f"{key_prefix}_qty"), f"{it.get('id')}.{key_prefix}_qty", required=False)
    pct_done = pct(it.get(f"{key_prefix}_pct"), f"{it.get('id')}.{key_prefix}_pct", required=False)
    amt = dec(it.get(f"{key_prefix}_amount"), f"{it.get('id')}.{key_prefix}_amount", required=False)
    if qty is not None:
        if rate is None:
            raise ZeroAssumptionError(f"item {it.get('id')} has {key_prefix}_qty but no unit_rate.")
        return qty, m.q(qty * rate), "qty_x_rate"
    if pct_done is not None:
        cq = dec(it.get("contract_qty"), f"{it.get('id')}.contract_qty")
        if rate is None:
            raise ZeroAssumptionError(f"item {it.get('id')} has {key_prefix}_pct but no unit_rate.")
        return None, m.q(cq * rate * pct_done / HUNDRED), "pct_of_item"
    if amt is not None:
        return None, m.q(amt), "stated_amount"
    return None, None, "none"


def certify(cfg: dict[str, Any], out_xlsx: Path) -> dict[str, Any]:
    m = money_from_cfg(cfg)
    cert = cfg.get("certificate") or {}
    contract = cfg.get("contract") or {}
    original = m.q(dec(contract.get("original_contract_sum"), "contract.original_contract_sum"))
    change_orders = cfg.get("change_orders") or []
    approved_cos = [co for co in change_orders if str(co.get("status", "")).upper() == "APPROVED"]
    unapproved_cos = [co for co in change_orders if str(co.get("status", "")).upper() != "APPROVED"]
    co_net = sum((m.q(dec(co.get("amount"), f"change_order {co.get('id')}.amount")) for co in approved_cos), ZERO)
    contract_to_date = original + co_net

    items: list[dict[str, Any]] = cfg.get("measured_items") or []
    var_items: list[dict[str, Any]] = cfg.get("variation_items") or []
    if not items and not var_items:
        raise ZeroAssumptionError("measured_items (or variation_items) are required.")
    overrun_pct = pct(cfg.get("overrun_alert_pct"), "overrun_alert_pct", required=False)

    rows: list[dict[str, Any]] = []
    flags: list[dict[str, Any]] = []
    item_discrepancies: list[dict[str, Any]] = []
    for kind, src in (("MEASURED", items), ("VARIATION", var_items)):
        for it in src:
            iid = str(it.get("id") or "").strip()
            if not iid:
                raise ZeroAssumptionError(f"every {kind.lower()} item needs an id.")
            cum_q, cum_a, basis = _measured_value(it, "cumulative", m)
            if cum_a is None:
                raise ZeroAssumptionError(f"item {iid} has no cumulative_qty / cumulative_pct / cumulative_amount.")
            prev_q, prev_a, _ = _measured_value(it, "previous", m)
            if kind == "VARIATION" and it.get("change_order_id"):
                co_ids_all = {str(c.get("id")) for c in change_orders}
                co_ids_ok = {str(c.get("id")) for c in approved_cos}
                if str(it["change_order_id"]) not in co_ids_all:
                    flags.append({"type": "VARIATION_WITHOUT_CHANGE_ORDER", "item": iid, "detail": f"change_order_id {it['change_order_id']} not in change_orders"})
                elif str(it["change_order_id"]) not in co_ids_ok:
                    flags.append({"type": "VALUED_WORK_ON_UNAPPROVED_CHANGE", "item": iid, "detail": f"{it['change_order_id']} is not APPROVED; valued but must be confirmed before certifying"})
            cq = dec(it.get("contract_qty"), f"{iid}.contract_qty", required=False)
            rate = dec(it.get("unit_rate"), f"{iid}.unit_rate", required=False)
            if cum_q is not None and cq is not None and cq > 0 and overrun_pct is not None:
                ratio = cum_q / cq * HUNDRED
                if ratio > HUNDRED + overrun_pct:
                    flags.append({"type": "QUANTITY_OVERRUN", "item": iid, "detail": f"cumulative {cum_q} vs contract {cq} ({ratio.quantize(Decimal('0.01'))}% > {HUNDRED + overrun_pct}%)"})
            if prev_a is not None and cum_a < prev_a:
                flags.append({"type": "NEGATIVE_PERIOD_VALUE", "item": iid, "detail": f"cumulative {cum_a} below previous {prev_a} (remeasurement down or correction)"})
            applied = dec(it.get("applied_cumulative_amount"), f"{iid}.applied_cumulative_amount", required=False)
            if applied is not None and m.q(applied) != cum_a:
                hint = ""
                if cum_q is not None and rate:
                    implied_q = applied / rate
                    hint = f"; applied amount implies quantity {implied_q.normalize()} vs recorded {cum_q} (unrounded or mis-keyed quantity)"
                item_discrepancies.append({"item": iid, "applied": str(m.q(applied)), "certified": str(cum_a), "difference": str(cum_a - m.q(applied)), "detail": f"certified on {basis}{hint}"})
            rows.append({
                "kind": kind, "id": iid, "group": str(it.get("group") or ""), "description": str(it.get("description") or ""),
                "unit": str(it.get("unit") or ""), "contract_qty": cq, "unit_rate": rate, "basis": basis,
                "cum_qty": cum_q, "cum_amount": cum_a, "prev_qty": prev_q, "prev_amount": prev_a,
                "cum_pct": pct(it.get("cumulative_pct"), f"{iid}.cumulative_pct", required=False),
                "source": cite(it),
            })

    measured_to_date = sum((r["cum_amount"] for r in rows if r["kind"] == "MEASURED"), ZERO)
    variations_to_date = sum((r["cum_amount"] for r in rows if r["kind"] == "VARIATION"), ZERO)
    have_prev = all(r["prev_amount"] is not None for r in rows)
    work_prev = sum((r["prev_amount"] or ZERO for r in rows), ZERO) if have_prev else None

    mos_rows = []
    for mo in cfg.get("materials_on_site") or []:
        val = dec(mo.get("value"), f"materials_on_site {mo.get('id')}.value", allow_negative=False)
        elig = pct(mo.get("eligible_pct"), f"materials_on_site {mo.get('id')}.eligible_pct")
        mos_rows.append({"id": str(mo.get("id")), "description": str(mo.get("description") or ""), "value": m.q(val), "eligible_pct": elig, "certified": m.q(val * elig / HUNDRED), "source": cite(mo)})
    mos_to_date = sum((x["certified"] for x in mos_rows), ZERO)
    adds = [{"id": str(a.get("id")), "description": str(a.get("description") or ""), "amount": m.q(dec(a.get("amount"), f"other_additions {a.get('id')}.amount")), "retainable": bool(a.get("retainable", True)), "source": cite(a)} for a in (cfg.get("other_additions") or [])]
    adds_to_date = sum((a["amount"] for a in adds), ZERO)

    gross_to_date = measured_to_date + variations_to_date + mos_to_date + adds_to_date

    # ---------------- Retention (contract rule is an input) ----------------
    ret = cfg.get("retention")
    if ret is None:
        raise ZeroAssumptionError("retention rule is required (use rate_pct 0 if the contract has none).")
    ret_rate = pct(ret.get("rate_pct"), "retention.rate_pct")
    ret_basis = str(ret.get("basis") or "")
    if ret_basis not in ("incremental", "cumulative"):
        raise ZeroAssumptionError("retention.basis must be 'incremental' (each certificate's own value) or 'cumulative' (recomputed on value to date).")
    mos_ret_rate = pct(ret.get("materials_rate_pct", ret.get("rate_pct")), "retention.materials_rate_pct")
    limit = ret.get("limit") or {}
    lim_type = str(limit.get("type") or "")
    if lim_type not in RETENTION_LIMIT_TYPES:
        raise ZeroAssumptionError(f"retention.limit.type must be one of {sorted(RETENTION_LIMIT_TYPES)}.")
    if lim_type == "none":
        lim_amount = None
    elif lim_type == "fixed_amount":
        lim_amount = m.q(dec(limit.get("value"), "retention.limit.value", allow_negative=False))
    else:
        base = contract_to_date if lim_type == "pct_of_contract_sum_to_date" else original
        lim_amount = m.q(base * pct(limit.get("value"), "retention.limit.value") / HUNDRED)
    retainable_work = measured_to_date + variations_to_date + sum((a["amount"] for a in adds if a["retainable"]), ZERO)
    if ret_basis == "cumulative":
        ret_raw = m.q(retainable_work * ret_rate / HUNDRED) + m.q(mos_to_date * mos_ret_rate / HUNDRED)
        prev_ret = None
        prev_retainable = ZERO
        prev_mos = ZERO
    else:
        prev_ret = m.q(dec(ret.get("previous_retention_held"), "retention.previous_retention_held", allow_negative=False))
        prev_retainable = dec(ret.get("previous_retainable_value"), "retention.previous_retainable_value", required=False)
        if prev_retainable is None:
            if work_prev is None:
                raise ZeroAssumptionError("incremental retention needs previous quantities/amounts on every item or retention.previous_retainable_value.")
            prev_retainable = work_prev
        prev_mos = dec(ret.get("previous_materials_value"), "retention.previous_materials_value", required=False) or ZERO
        ret_raw = prev_ret + m.q((retainable_work - prev_retainable) * ret_rate / HUNDRED) + m.q((mos_to_date - prev_mos) * mos_ret_rate / HUNDRED)
    ret_capped = ret_raw if lim_amount is None else min(ret_raw, lim_amount)
    ret_capped = max(ret_capped, ZERO)
    released = ZERO
    for rel in ret.get("releases") or []:
        if "pct_of_retention" in rel:
            released += m.q(ret_capped * pct(rel.get("pct_of_retention"), "retention.releases.pct_of_retention") / HUNDRED)
        else:
            released += m.q(dec(rel.get("amount"), "retention.releases.amount", allow_negative=False))
    released = min(released, ret_capped)
    retention_held = ret_capped - released
    if lim_amount is not None and ret_raw > lim_amount:
        flags.append({"type": "RETENTION_LIMIT_REACHED", "item": "retention", "detail": f"raw {ret_raw} capped at limit {lim_amount}"})

    # ---------------- Advance payment recovery ----------------
    adv = cfg.get("advance_payment")
    adv_amount = ZERO
    adv_recovered = ZERO
    adv_detail: dict[str, Any] = {}
    if adv:
        adv_amount = m.q(dec(adv.get("amount"), "advance_payment.amount", allow_negative=False))
        rule = adv.get("recovery_rule") or {}
        mode = str(rule.get("mode") or "")
        if mode not in ADVANCE_MODES:
            raise ZeroAssumptionError(f"advance_payment.recovery_rule.mode must be one of {sorted(ADVANCE_MODES)}.")
        thr_base = m.q(dec(rule.get("threshold_base_amount"), "advance_payment.recovery_rule.threshold_base_amount", allow_negative=False))
        thr_pct = pct(rule.get("threshold_pct"), "advance_payment.recovery_rule.threshold_pct")
        rate = pct(rule.get("rate_pct"), "advance_payment.recovery_rule.rate_pct")
        threshold = m.q(thr_base * thr_pct / HUNDRED)
        prev_rec = m.q(dec(adv.get("previously_recovered", "0"), "advance_payment.previously_recovered", allow_negative=False))
        basis_val = measured_to_date + variations_to_date + adds_to_date  # advance itself, retention and MOS are excluded
        if mode == "rate_on_excess_over_threshold":
            adv_recovered = m.q(max(ZERO, basis_val - threshold) * rate / HUNDRED)
        else:
            if work_prev is None:
                raise ZeroAssumptionError("rate_on_each_certificate_after_threshold needs previous quantities/amounts on every item.")
            prev_adds = dec(adv.get("previous_additions_value", "0"), "advance_payment.previous_additions_value")
            this_period = (measured_to_date + variations_to_date - work_prev) + (adds_to_date - prev_adds)
            adv_recovered = prev_rec + (m.q(this_period * rate / HUNDRED) if basis_val > threshold else ZERO)
        full_by = pct(rule.get("full_recovery_by_pct"), "advance_payment.recovery_rule.full_recovery_by_pct", required=False)
        if full_by is not None and thr_base > 0 and basis_val >= m.q(thr_base * full_by / HUNDRED):
            adv_recovered = adv_amount
        adv_recovered = min(max(adv_recovered, ZERO), adv_amount)
        adv_detail = {"amount": str(adv_amount), "threshold": str(threshold), "recovered_to_date": str(adv_recovered), "outstanding": str(adv_amount - adv_recovered), "mode": mode, "source": cite(adv)}

    deductions = [{"id": str(d.get("id")), "description": str(d.get("description") or ""), "amount": m.q(dec(d.get("amount"), f"deductions {d.get('id')}.amount", allow_negative=False)), "source": cite(d)} for d in (cfg.get("deductions") or [])]
    deductions_to_date = sum((d["amount"] for d in deductions), ZERO)

    previous_certified = m.q(dec(cfg.get("previous_certificates_total"), "previous_certificates_total"))
    earned_less_ret = gross_to_date - retention_held
    net_to_date = earned_less_ret - adv_recovered - deductions_to_date
    due = net_to_date - previous_certified
    balance_to_finish = contract_to_date - earned_less_ret
    vat_cfg = cfg.get("vat")
    vat_rate = pct(vat_cfg.get("rate_pct"), "vat.rate_pct") if vat_cfg else None
    vat_amt = m.q(due * vat_rate / HUNDRED) if vat_rate is not None else ZERO
    if due < 0:
        flags.append({"type": "NEGATIVE_CERTIFICATE", "item": "amount_due", "detail": f"amount due {due}: Employer recovers from the Contractor (FIDIC 14.6 allows a negative or nil IPC)."})
    for co in unapproved_cos:
        flags.append({"type": "UNAPPROVED_CHANGE_EXCLUDED_FROM_CONTRACT_SUM", "item": str(co.get("id")), "detail": f"status {co.get('status')!r}"})

    # Contractor's application vs certified (discrepancy register)
    app = cfg.get("contractor_application") or {}
    lines_cert = {
        "gross_to_date": gross_to_date, "retention_held": retention_held, "earned_less_retention": earned_less_ret,
        "previous_certificates": previous_certified, "amount_due": due, "contract_sum_to_date": contract_to_date,
        "balance_to_finish_incl_retention": balance_to_finish,
    }
    discrepancies = []
    for k, v in app.items():
        if k == "source":
            continue
        claimed = dec(v, f"contractor_application.{k}", required=False)
        if k in lines_cert and claimed is not None and m.q(claimed) != lines_cert[k]:
            discrepancies.append({"line": k, "applied": str(m.q(claimed)), "certified": str(lines_cert[k]), "difference": str(lines_cert[k] - m.q(claimed))})

    # ---------------- Workbook with live formulas ----------------
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Valuation_Items"
    hdr = ["Kind", "Group", "Item", "Description", "Unit", "Contract Qty", "Unit Rate", "Previous Qty", "Previous Amount",
           "Cumulative Qty", "Cumulative Amount", "This Period Amount", "Basis", "Source"]
    ws.append(hdr)
    for c in range(1, len(hdr) + 1):
        ws.cell(1, c).font = FONT_HEADER
        ws.cell(1, c).fill = FILL_NAVY
    for i, r in enumerate(rows, start=2):
        prev_amt_cell: Any
        if r["basis"] == "qty_x_rate":
            cum_formula = "=" + m.excel_round(f"J{i}*G{i}")
        elif r["basis"] == "pct_of_item":
            cum_formula = "=" + m.excel_round(f"F{i}*G{i}*{r['cum_pct']}/100")
        else:
            cum_formula = float(r["cum_amount"])
        if r["prev_qty"] is not None:
            prev_amt_cell = "=" + m.excel_round(f"H{i}*G{i}")
        else:
            prev_amt_cell = float(r["prev_amount"]) if r["prev_amount"] is not None else None
        ws.append([
            r["kind"], r["group"], r["id"], r["description"], r["unit"],
            float(r["contract_qty"]) if r["contract_qty"] is not None else None,
            float(r["unit_rate"]) if r["unit_rate"] is not None else None,
            float(r["prev_qty"]) if r["prev_qty"] is not None else None,
            prev_amt_cell,
            float(r["cum_qty"]) if r["cum_qty"] is not None else None,
            cum_formula,
            f"=K{i}-I{i}" if r["prev_amount"] is not None else None,
            r["basis"], r["source"],
        ])
        for cc in (7, 9, 11, 12):
            ws.cell(i, cc).number_format = m.number_format
        ws.cell(i, 11).font = FONT_FORMULA
    last = len(rows) + 1
    auto_fit_columns(ws)

    wm = wb.create_sheet("Materials_On_Site")
    wm.append(["Ref", "Description", "Invoice / Assessed Value", "Eligible %", "Certified Value", "Source"])
    for c in range(1, 7):
        wm.cell(1, c).font = FONT_HEADER
        wm.cell(1, c).fill = FILL_NAVY
    for j, x in enumerate(mos_rows, start=2):
        wm.append([x["id"], x["description"], float(x["value"]), float(x["eligible_pct"]), "=" + m.excel_round(f"C{j}*D{j}/100"), x["source"]])
    mos_last = len(mos_rows) + 1

    # Retention workings as live formulas (inputs in blue cells, rule from the contract)
    wrt = wb.create_sheet("Retention_Workings")
    retainable_adds = sum((a["amount"] for a in adds if a["retainable"]), ZERO)
    rw_rows: list[tuple[str, Any]] = [
        ("Retainable work to date (D1+D2+retainable additions)", f"=IPC_Summary!C5+IPC_Summary!C6+{retainable_adds}"),
        ("Previous retainable value", float(prev_retainable) if ret_basis == "incremental" else 0),
        ("Retention rate % on work", float(ret_rate)),
        ("Previous retention held", float(prev_ret) if prev_ret is not None else 0),
        ("Materials on site to date", "=IPC_Summary!C7"),
        ("Previous materials on site value", float(prev_mos) if ret_basis == "incremental" else 0),
        ("Retention rate % on materials", float(mos_ret_rate)),
    ]
    if ret_basis == "incremental":
        rw_rows.append(("Retention before limit", "=B5+" + m.excel_round("(B2-B3)*B4/100") + "+" + m.excel_round("(B6-B7)*B8/100")))
    else:
        rw_rows.append(("Retention before limit", "=" + m.excel_round("B2*B4/100") + "+" + m.excel_round("B6*B8/100")))
    rw_rows.append(("Retention limit", float(lim_amount) if lim_amount is not None else None))
    rw_rows.append(("Retention after limit", "=MAX(0,IF(ISBLANK(B10),B9,MIN(B9,B10)))"))
    rw_rows.append(("Released this certificate", float(released)))
    rw_rows.append(("RETENTION HELD", "=B11-B12"))
    wrt.append(["Retention step", "Amount"])
    for c in (1, 2):
        wrt.cell(1, c).font = FONT_HEADER
        wrt.cell(1, c).fill = FILL_NAVY
    for label, val in rw_rows:
        wrt.append([label, val])
    auto_fit_columns(wrt)

    wsu = wb.create_sheet("IPC_Summary", 0)
    wsu.append(["Line", "Interim Payment Certificate", "Amount", "Rule / Source"])
    for c in range(1, 5):
        wsu.cell(1, c).font = FONT_HEADER
        wsu.cell(1, c).fill = FILL_NAVY
    adds_total_cell = float(adds_to_date)
    ded_total_cell = float(deductions_to_date)
    lim_txt = "no limit" if lim_amount is None else f"limit {lim_type} = {lim_amount}"
    summary: list[tuple[str, str, Any, str]] = [
        ("A", "Original Contract Sum", float(original), cite(contract)),
        ("B", "Net Change by Approved Change Orders", float(co_net), "; ".join(f"{c.get('id')}" for c in approved_cos)),
        ("C", "Contract Sum to Date (A+B)", "=C2+C3", ""),
        ("D1", "Measured Work to Date", f"=SUMIF(Valuation_Items!A2:A{max(last, 2)},\"MEASURED\",Valuation_Items!K2:K{max(last, 2)})", "Valuation_Items"),
        ("D2", "Variation / Change-Order Work to Date", f"=SUMIF(Valuation_Items!A2:A{max(last, 2)},\"VARIATION\",Valuation_Items!K2:K{max(last, 2)})", "Valuation_Items"),
        ("D3", "Materials on Site (eligible)", f"=SUM(Materials_On_Site!E2:E{max(mos_last, 2)})", "Materials_On_Site"),
        ("D4", "Other Certified Additions", adds_total_cell, "; ".join(a["id"] for a in adds)),
        ("D", "Gross Valuation to Date (D1..D4)", "=SUM(C5:C8)", ""),
        ("E", "Retention Held", "=Retention_Workings!B13", f"{ret_rate}% {ret_basis}; {lim_txt}; released {released}; {cite(ret)}"),
        ("F", "Total Earned Less Retention (D-E)", "=C9-C10", ""),
        ("G1", "Advance Payment Recovered to Date", float(adv_recovered), adv_detail.get("mode", "no advance")),
        ("G2", "Other Deductions to Date", ded_total_cell, "; ".join(d["id"] for d in deductions)),
        ("G3", "Net Cumulative Certified (F-G1-G2)", "=C11-C12-C13", ""),
        ("H", "Less Previous Certificates", float(previous_certified), cite(cfg.get("previous_certificates") or {})),
        ("I", "AMOUNT DUE THIS CERTIFICATE (G3-H)", "=C14-C15", "negative = recoverable from Contractor"),
        ("J", "VAT on Amount Due", "=" + m.excel_round(f"C16*{vat_rate}/100") if vat_rate is not None else 0, "" if vat_rate is None else f"{vat_rate}%"),
        ("K", "Amount Due incl. VAT", "=C16+C17", ""),
        ("L", "Balance to Finish incl. Retention (C-F)", "=C4-C11", ""),
    ]
    for rr, (line, label, val, note) in enumerate(summary, start=2):
        wsu.append([line, label, val, note])
        wsu.cell(rr, 3).number_format = m.number_format
        wsu.cell(rr, 3).font = FONT_FORMULA_BOLD if line in ("C", "D", "F", "I", "K") else FONT_FORMULA
        if line in ("D", "F", "I"):
            for c in range(1, 5):
                wsu.cell(rr, c).fill = FILL_SECTION
    if due < 0:
        wsu.cell(16, 3).fill = FILL_ALERT
    auto_fit_columns(wsu)

    wr = wb.create_sheet("Flags_and_Discrepancies")
    wr.append(["Type", "Item", "Detail"])
    for c in range(1, 4):
        wr.cell(1, c).font = FONT_HEADER
        wr.cell(1, c).fill = FILL_NAVY
    for f in flags:
        wr.append([f["type"], f["item"], f["detail"]])
    for d in item_discrepancies:
        wr.append(["ITEM_APPLIED_VS_CERTIFIED", d["item"], f"applied {d['applied']} certified {d['certified']} difference {d['difference']} {d['detail']}"])
    for d in discrepancies:
        wr.append(["APPLIED_VS_CERTIFIED", d["line"], f"applied {d['applied']} certified {d['certified']} difference {d['difference']}"])
    auto_fit_columns(wr)

    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_xlsx))
    recalc = recalculate_and_verify_xlsx(out_xlsx)
    expected = {
        "C": contract_to_date, "D1": measured_to_date, "D2": variations_to_date, "D3": mos_to_date, "D": gross_to_date,
        "E": retention_held, "F": earned_less_ret, "G3": net_to_date, "I": due, "K": due + vat_amt, "L": balance_to_finish,
    }
    cells = {"C": ("IPC_Summary", "C4"), "D1": ("IPC_Summary", "C5"), "D2": ("IPC_Summary", "C6"), "D3": ("IPC_Summary", "C7"),
             "D": ("IPC_Summary", "C9"), "E": ("IPC_Summary", "C10"), "F": ("IPC_Summary", "C11"), "G3": ("IPC_Summary", "C14"), "I": ("IPC_Summary", "C16"),
             "K": ("IPC_Summary", "C18"), "L": ("IPC_Summary", "C19")}
    recon = reconcile_formulas(out_xlsx, expected, cells, m)

    return {
        "status": "ok",
        "certificate_number": str(cert.get("number") or ""),
        "currency": str(cert.get("currency") or ""),
        "certificate_workbook": str(out_xlsx),
        "original_contract_sum": str(original),
        "net_change_orders": str(co_net),
        "contract_sum_to_date": str(contract_to_date),
        "measured_work_to_date": str(measured_to_date),
        "variation_work_to_date": str(variations_to_date),
        "materials_on_site_to_date": str(mos_to_date),
        "other_additions_to_date": str(adds_to_date),
        "gross_valuation_to_date": str(gross_to_date),
        "retention": {
            "rate_pct": str(ret_rate), "basis": ret_basis, "limit_type": lim_type,
            "limit_amount": None if lim_amount is None else str(lim_amount),
            "previous_held": None if prev_ret is None else str(prev_ret), "computed_before_limit": str(ret_raw),
            "released_this_certificate": str(released), "held_to_date": str(retention_held),
        },
        "earned_less_retention": str(earned_less_ret),
        "advance_payment": adv_detail,
        "deductions_to_date": str(deductions_to_date),
        "net_cumulative_certified": str(net_to_date),
        "previous_certificates_total": str(previous_certified),
        "amount_due": str(due),
        "vat_on_amount_due": str(vat_amt),
        "amount_due_incl_vat": str(due + vat_amt),
        "balance_to_finish_incl_retention": str(balance_to_finish),
        "negative_certificate": due < 0,
        "flags": flags,
        "application_discrepancies": discrepancies,
        "item_discrepancies": item_discrepancies,
        "formula_verification": recalc,
        "formula_reconciliation": recon,
    }


def main() -> None:
    ap = argparse.ArgumentParser(description="Certify an Interim Payment Certificate from a contract valuation contract JSON.")
    ap.add_argument("--config-json", required=True)
    ap.add_argument("--out", required=True)
    args = ap.parse_args()
    cfg = json.loads(Path(args.config_json).read_text(encoding="utf-8-sig"))
    try:
        res = certify(cfg, Path(args.out))
    except ZeroAssumptionError as exc:
        fail_closed(str(exc))
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
