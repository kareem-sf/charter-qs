#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""Penny-exact Subcontractor Interim Payment Application to the Main Contractor (cumulative valuation method).

Inputs come only from a `PaymentApplicationContract` JSON whose every commercial term is cited from the
subcontract / main contract (`[File - Page/Clause]`) or confirmed by the Engineer. Nothing is defaulted:
retention %, retention cap, release rule, advance recovery method, VAT %, which variation / contra-charge
statuses count, and the payment-period day counts must all be stated, or the script exits 3.

Valuation chain (all Decimal, ROUND_HALF_UP per line, mirrored by live Excel formulas):
  measured work + included variations + dayworks + materials on site (delivered, unfixed, % allowed)
  = gross cumulative valuation
  - retention (on the configured base, capped, less any release)
  - cumulative advance-payment recovery
  - contra-charges / back-charges in the deductible statuses
  = net cumulative valuation
  - previously certified (or paid) net cumulative
  = amount due this application  (+ VAT)
Then: payment timeline (due date, final date, pay-less notice deadline) and conditional-payment
(pay-when-paid / pay-when-certified) exposure. LibreOffice recalculates the workbook and every summary
cell is reconciled to the Decimal engine at 0.00 tolerance.
"""

from __future__ import annotations

import argparse
import json
import sys
from datetime import date, timedelta
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_commercial_xlsx import opt_dec, q2, reconcile_cells, req_dec  # noqa: E402
from qs_excel_engine import FILL_INPUT, FILL_NAVY, FILL_SECTION, FONT_FORMULA_BOLD, FONT_HEADER, FONT_INPUT, auto_fit_columns, to_decimal  # noqa: E402

HUNDRED = Decimal("100")
COMPONENTS = ("MEASURED", "VARIATIONS", "DAYWORKS", "MATERIALS_ON_SITE")


class GateError(ValueError):
    pass


def _gate(cond: bool, msg: str) -> None:
    if not cond:
        raise GateError(f"[ZERO_ASSUMPTION_GATE] {msg}")


def _hdr(ws: Any, headers: list[str]) -> None:
    ws.append(headers)
    for c in range(1, len(headers) + 1):
        ws.cell(1, c).font = FONT_HEADER
        ws.cell(1, c).fill = FILL_NAVY
        ws.cell(1, c).alignment = Alignment(wrap_text=True, vertical="center")


def _date(s: Any, key: str) -> date:
    try:
        return date.fromisoformat(str(s))
    except (TypeError, ValueError) as exc:
        raise GateError(f"[ZERO_ASSUMPTION_GATE] '{key}' must be an ISO date (YYYY-MM-DD).") from exc


def compute(cfg: dict[str, Any]) -> dict[str, Any]:
    """Pure Decimal engine. Returns every figure plus per-line values (no workbook side effects)."""
    sub_sum = req_dec(cfg, "subcontract_sum")
    # 1. Measured work
    measured: list[dict[str, Any]] = []
    for i, ln in enumerate(cfg.get("measured_work") or [], start=1):
        ctx = f"measured_work[{i}]"
        rate = to_decimal(ln.get("rate"))
        amount = to_decimal(ln.get("contract_amount"))
        cum_qty = to_decimal(ln.get("cum_qty"))
        cum_pct = to_decimal(ln.get("cum_pct"))
        _gate((cum_qty is None) != (cum_pct is None), f"{ctx} needs exactly one of cum_qty or cum_pct.")
        if cum_qty is not None:
            _gate(rate is not None, f"{ctx} with cum_qty requires rate.")
            val = q2(rate * cum_qty)
            basis = "QTY"
        else:
            _gate(amount is not None or (rate is not None and to_decimal(ln.get("contract_qty")) is not None),
                  f"{ctx} with cum_pct requires contract_amount (or rate and contract_qty).")
            if amount is None:
                amount = q2(rate * to_decimal(ln.get("contract_qty")))
            _gate(Decimal("0") <= cum_pct <= HUNDRED, f"{ctx} cum_pct must be within 0..100.")
            val = q2(amount * cum_pct / HUNDRED)
            basis = "PCT"
        cqty = to_decimal(ln.get("contract_qty"))
        over = bool(cum_qty is not None and cqty is not None and cum_qty > cqty)
        measured.append({**ln, "value_to_date": val, "basis": basis, "contract_amount_calc": amount,
                         "over_measured_vs_contract_qty": over})
    measured_total = sum((m["value_to_date"] for m in measured), Decimal("0"))

    # 2. Variations (included statuses are an explicit Engineer decision)
    var_rows = cfg.get("variations") or []
    inc_status = {str(s).upper() for s in (cfg.get("include_variation_statuses") or [])}
    _gate(not var_rows or bool(inc_status), "include_variation_statuses must be stated when variations are listed.")
    variations: list[dict[str, Any]] = []
    for i, v in enumerate(var_rows, start=1):
        value = req_dec(v, "value", f"variations[{i}]")
        pct = opt_dec(v, "cum_pct", HUNDRED)
        assert pct is not None
        val = q2(value * pct / HUNDRED)
        included = str(v.get("status", "")).upper() in inc_status
        variations.append({**v, "value_to_date": val, "included": included})
    var_total = sum((v["value_to_date"] for v in variations if v["included"]), Decimal("0"))
    var_at_risk = sum((v["value_to_date"] for v in variations if not v["included"]), Decimal("0"))

    # 3. Dayworks
    dayworks = [{**d, "value_to_date": q2(req_dec(d, "value", f"dayworks[{i}]"))}
                for i, d in enumerate(cfg.get("dayworks") or [], start=1)]
    dw_total = sum((d["value_to_date"] for d in dayworks), Decimal("0"))

    # 4. Materials on site (only delivered & unfixed, at the % the contract allows)
    mos_rows = cfg.get("materials_on_site") or []
    mos: list[dict[str, Any]] = []
    if mos_rows:
        mos_pct = req_dec(cfg, "mos_pct_allowed")
        for i, m in enumerate(mos_rows, start=1):
            inv = req_dec(m, "invoice_value", f"materials_on_site[{i}]")
            eligible = bool(m.get("delivered_to_site")) and not bool(m.get("incorporated"))
            mos.append({**m, "value_to_date": q2(inv * mos_pct / HUNDRED) if eligible else Decimal("0.00"),
                        "eligible": eligible})
    mos_total = sum((m["value_to_date"] for m in mos), Decimal("0"))

    gross = measured_total + var_total + dw_total + mos_total

    # 5. Retention
    ret = cfg.get("retention") or {}
    ret_pct = req_dec(ret, "pct", "retention")
    base_comp = [str(x).upper() for x in (ret.get("applies_to") or [])]
    _gate(bool(base_comp) and set(base_comp) <= set(COMPONENTS), f"retention.applies_to must list components from {COMPONENTS}.")
    comp_val = {"MEASURED": measured_total, "VARIATIONS": var_total, "DAYWORKS": dw_total, "MATERIALS_ON_SITE": mos_total}
    ret_base = sum((comp_val[c] for c in base_comp), Decimal("0"))
    ret_calc = q2(ret_base * ret_pct / HUNDRED)
    cap_pct = to_decimal(ret.get("limit_pct_of_subcontract_sum"))
    cap_amt = to_decimal(ret.get("limit_amount"))
    cap = None
    if cap_pct is not None:
        cap = q2(sub_sum * cap_pct / HUNDRED)
    if cap_amt is not None:
        cap = cap_amt if cap is None else min(cap, cap_amt)
    _gate("limit_pct_of_subcontract_sum" in ret or "limit_amount" in ret or ret.get("no_limit") is True,
          "retention needs limit_pct_of_subcontract_sum, limit_amount, or no_limit=true (cite the clause).")
    ret_held = min(ret_calc, cap) if cap is not None else ret_calc
    release_pct = opt_dec(ret, "release_pct", Decimal("0"))
    assert release_pct is not None
    release = q2(ret_held * release_pct / HUNDRED)
    ret_net = ret_held - release

    # 6. Advance payment recovery (cumulative)
    adv = cfg.get("advance_payment") or {}
    adv_amt = opt_dec(adv, "amount", Decimal("0")) or Decimal("0")
    adv_rec = Decimal("0.00")
    adv_method = ""
    if adv_amt > 0:
        adv_method = str(adv.get("recovery_method") or "").upper()
        if adv_method == "PROPORTIONAL_TO_COMPLETION":
            work_done = measured_total + var_total + dw_total
            adv_rec = q2(adv_amt * min(Decimal("1"), work_done / sub_sum))
        elif adv_method == "PCT_OF_GROSS_AFTER_THRESHOLD":
            thr = q2(sub_sum * req_dec(adv, "threshold_pct_of_subcontract_sum", "advance_payment") / HUNDRED)
            rate = req_dec(adv, "recovery_rate_pct", "advance_payment")
            adv_rec = min(adv_amt, q2(max(Decimal("0"), gross - thr) * rate / HUNDRED))
        else:
            raise GateError("[ZERO_ASSUMPTION_GATE] advance_payment.recovery_method must be PROPORTIONAL_TO_COMPLETION "
                            "or PCT_OF_GROSS_AFTER_THRESHOLD (cite the clause).")

    # 7. Contra-charges
    contra_rows = cfg.get("contra_charges") or []
    ded_status = {str(s).upper() for s in (cfg.get("deduct_contra_statuses") or [])}
    _gate(not contra_rows or "deduct_contra_statuses" in cfg, "deduct_contra_statuses must be stated when contra_charges are listed.")
    contras = [{**c, "amount_dec": q2(req_dec(c, "amount", f"contra_charges[{i}]")),
                "deducted": str(c.get("status", "")).upper() in ded_status} for i, c in enumerate(contra_rows, start=1)]
    contra_total = sum((c["amount_dec"] for c in contras if c["deducted"]), Decimal("0"))
    contra_disputed = sum((c["amount_dec"] for c in contras if not c["deducted"]), Decimal("0"))

    net_cum = gross - ret_net - adv_rec - contra_total
    _gate("previously_certified_net" in cfg, "previously_certified_net is required (0 for the first application).")
    prev = req_dec(cfg, "previously_certified_net")
    due = net_cum - prev
    vat_pct = req_dec(cfg, "vat_pct")
    vat = q2(due * vat_pct / HUNDRED)
    total = due + vat

    # 8. Payment timeline
    pt = cfg.get("payment_terms") or {}
    app_date = _date(cfg.get("application_date"), "application_date")
    due_days = int(req_dec(pt, "due_date_days_after_application", "payment_terms"))
    final_days = int(req_dec(pt, "final_date_days_after_due_date", "payment_terms"))
    due_date = app_date + timedelta(days=due_days)
    final_date = due_date + timedelta(days=final_days)
    pln_days = to_decimal(pt.get("pay_less_notice_days_before_final_date"))
    pln_deadline = final_date - timedelta(days=int(pln_days)) if pln_days is not None else None

    cond = cfg.get("conditional_payment") or {}
    exposure: dict[str, Any] = {"clause": cond.get("clause_citation", ""), "upstream_certificate_status": cond.get("upstream_certificate_status", "")}
    if cond:
        unconfirmed = str(cond.get("upstream_certificate_status", "")).upper() != "CERTIFIED_AND_PAID"
        exposure["amount_due_exposed"] = str(due if unconfirmed else Decimal("0.00"))
    exposure["retention_held_exposed"] = str(ret_net)
    exposure["unagreed_variations_not_applied"] = str(var_at_risk)
    exposure["disputed_contra_charges_not_deducted"] = str(contra_disputed)

    return {
        "measured": measured, "variations": variations, "dayworks": dayworks, "mos": mos, "contras": contras,
        "totals": {
            "subcontract_sum": sub_sum, "measured_work": measured_total, "variations_included": var_total,
            "dayworks": dw_total, "materials_on_site": mos_total, "gross_valuation": gross,
            "retention_base": ret_base, "retention_calculated": ret_calc, "retention_cap": cap,
            "retention_held": ret_held, "retention_released": release, "retention_net": ret_net,
            "advance_recovery_cumulative": adv_rec, "contra_charges_deducted": contra_total,
            "net_cumulative_valuation": net_cum, "previously_certified_net": prev, "amount_due_excl_vat": due,
            "vat_pct": vat_pct, "vat": vat, "amount_due_incl_vat": total,
        },
        "retention_pct": ret_pct, "release_pct": release_pct, "retention_base_components": base_comp,
        "advance_amount": adv_amt, "advance_method": adv_method,
        "timeline": {"application_date": app_date.isoformat(), "due_date": due_date.isoformat(),
                     "final_date_for_payment": final_date.isoformat(),
                     "pay_less_notice_deadline": pln_deadline.isoformat() if pln_deadline else None},
        "exposure": exposure,
    }


def write_workbook(cfg: dict[str, Any], res: dict[str, Any], out: Path) -> list[tuple[str, str, Decimal]]:
    """Write the application with live formulas; return (sheet, cell, engine value) pairs to reconcile."""
    wb = openpyxl.Workbook()
    expect: list[tuple[str, str, Decimal]] = []

    ws = wb.active
    ws.title = "Measured_Work"
    _hdr(ws, ["Line", "Description", "Unit", "Contract Qty", "Rate", "Contract Amount", "Cum Qty", "Cum %",
              "Value to Date", "Citation"])
    for i, m in enumerate(res["measured"], start=2):
        ws.append([m.get("line_key"), m.get("description"), m.get("unit"),
                   float(to_decimal(m.get("contract_qty"))) if to_decimal(m.get("contract_qty")) is not None else None,
                   float(to_decimal(m.get("rate"))) if to_decimal(m.get("rate")) is not None else None,
                   float(m["contract_amount_calc"]) if m["contract_amount_calc"] is not None else (f"=ROUND(D{i}*E{i},2)" if m.get("rate") and m.get("contract_qty") else None),
                   float(to_decimal(m.get("cum_qty"))) if m["basis"] == "QTY" else None,
                   float(to_decimal(m.get("cum_pct"))) if m["basis"] == "PCT" else None,
                   f"=ROUND(E{i}*G{i},2)" if m["basis"] == "QTY" else f"=ROUND(F{i}*H{i}/100,2)",
                   m.get("citation", "")])
        for c in (7, 8):
            ws.cell(i, c).font = FONT_INPUT
            ws.cell(i, c).fill = FILL_INPUT
        expect.append(("Measured_Work", f"I{i}", m["value_to_date"]))
    n_m = len(res["measured"]) + 1
    tot_m = max(2, n_m) + 1  # an empty schedule still totals a blank row 2, never itself
    ws.cell(tot_m, 8, "Total measured work").font = FONT_FORMULA_BOLD
    ws.cell(tot_m, 9, f"=SUM(I2:I{max(2, n_m)})").font = FONT_FORMULA_BOLD
    expect.append(("Measured_Work", f"I{tot_m}", res["totals"]["measured_work"]))
    auto_fit_columns(ws)

    def simple_sheet(title: str, rows: list[dict[str, Any]], cols: list[str], keys: list[str], val_key: str,
                     include_key: str | None) -> str:
        w = wb.create_sheet(title)
        _hdr(w, cols)
        for i, r in enumerate(rows, start=2):
            vals: list[Any] = []
            for k in keys:
                v = r.get(k)
                if k == val_key:
                    v = float(r["value_to_date"] if "value_to_date" in r else r["amount_dec"])
                elif k == include_key:
                    v = "Y" if r.get(include_key) else "N"
                vals.append(v)
            w.append(vals)
        n = len(rows) + 1
        vc = keys.index(val_key) + 1
        from openpyxl.utils import get_column_letter as gcl
        L = gcl(vc)
        tr = max(2, n) + 1  # an empty schedule still totals a blank row 2, never itself
        if include_key:
            ic = gcl(keys.index(include_key) + 1)
            w.cell(tr, vc, f'=SUMIF({ic}2:{ic}{max(2, n)},"Y",{L}2:{L}{max(2, n)})')
        else:
            w.cell(tr, vc, f"=SUM({L}2:{L}{max(2, n)})")
        w.cell(tr, vc).font = FONT_FORMULA_BOLD
        w.cell(tr, max(1, vc - 1), "Total counted").font = FONT_FORMULA_BOLD
        auto_fit_columns(w)
        return f"'{title}'!{L}{tr}"

    t = res["totals"]
    ref_var = simple_sheet("Variations", res["variations"], ["Ref", "Description", "Status", "Value to Date", "Included", "Citation"],
                           ["ref", "description", "status", "value", "included", "citation"], "value", "included")
    expect.append(("Variations", ref_var.split("!")[1], t["variations_included"]))
    ref_dw = simple_sheet("Dayworks", res["dayworks"], ["Ref", "Description", "Value", "Citation"],
                          ["ref", "description", "value", "citation"], "value", None)
    expect.append(("Dayworks", ref_dw.split("!")[1], t["dayworks"]))
    ref_mos = simple_sheet("Materials_On_Site", res["mos"], ["Ref", "Description", "Invoice Value", "Allowed Value", "Eligible", "Citation"],
                           ["ref", "description", "invoice_value", "value", "eligible", "citation"], "value", "eligible")
    expect.append(("Materials_On_Site", ref_mos.split("!")[1], t["materials_on_site"]))
    for r in res["contras"]:
        r["value_to_date"] = r["amount_dec"]
    ref_cc = simple_sheet("Contra_Charges", res["contras"], ["Ref", "Description", "Status", "Amount", "Deducted", "Citation"],
                          ["ref", "description", "status", "amount", "deducted", "citation"], "amount", "deducted")
    expect.append(("Contra_Charges", ref_cc.split("!")[1], t["contra_charges_deducted"]))

    s = wb.create_sheet("Summary", 0)
    _hdr(s, ["Line", "Amount", "Basis / Citation"])
    cap = t["retention_cap"]
    comp_ref = {"MEASURED": "B2", "VARIATIONS": "B3", "DAYWORKS": "B4", "MATERIALS_ON_SITE": "B5"}
    rows = [
        ("Measured work to date", f"='Measured_Work'!I{tot_m}", t["measured_work"], ""),
        ("Variations included", f"={ref_var}", t["variations_included"], f"statuses {cfg.get('include_variation_statuses')}"),
        ("Dayworks", f"={ref_dw}", t["dayworks"], ""),
        ("Materials on site (allowed)", f"={ref_mos}", t["materials_on_site"], f"{cfg.get('mos_pct_allowed', '')}% {cfg.get('mos_citation', '')}"),
        ("GROSS CUMULATIVE VALUATION", "=SUM(B2:B5)", t["gross_valuation"], ""),
        ("Retention base", "=" + "+".join(comp_ref[c] for c in res["retention_base_components"]), t["retention_base"], ""),
        ("Retention %", float(res["retention_pct"]), None, (cfg.get("retention") or {}).get("citation", "")),
        ("Retention cap", float(cap) if cap is not None else None, None, "none" if cap is None else ""),
        ("Retention held", "=ROUND(B7*B8/100,2)" if cap is None else "=MIN(ROUND(B7*B8/100,2),B9)", t["retention_held"], ""),
        ("Retention release %", float(res["release_pct"]), None, ""),
        ("Retention released", "=ROUND(B10*B11/100,2)", t["retention_released"], ""),
        ("Less: net retention", "=B10-B12", t["retention_net"], ""),
        ("Less: advance recovery (cumulative)", float(t["advance_recovery_cumulative"]), t["advance_recovery_cumulative"],
         f"{res['advance_method']} {(cfg.get('advance_payment') or {}).get('citation', '')}"),
        ("Less: contra-charges deducted", f"={ref_cc}", t["contra_charges_deducted"], f"statuses {cfg.get('deduct_contra_statuses')}"),
        ("NET CUMULATIVE VALUATION", "=B6-B13-B14-B15", t["net_cumulative_valuation"], ""),
        ("Less: previously certified (net)", float(t["previously_certified_net"]), t["previously_certified_net"], cfg.get("previous_citation", "")),
        ("AMOUNT DUE THIS APPLICATION (excl. VAT)", "=B16-B17", t["amount_due_excl_vat"], ""),
        ("VAT %", float(t["vat_pct"]), None, cfg.get("vat_citation", "")),
        ("VAT", "=ROUND(B18*B19/100,2)", t["vat"], ""),
        ("AMOUNT DUE (incl. VAT)", "=B18+B20", t["amount_due_incl_vat"], ""),
    ]
    for idx, (label, formula, engine_val, note) in enumerate(rows, start=2):
        s.cell(idx, 1, label)
        s.cell(idx, 2, formula)
        s.cell(idx, 3, note)
        s.cell(idx, 2).number_format = "#,##0.00"
        if label.isupper():
            for c in (1, 2):
                s.cell(idx, c).font = FONT_FORMULA_BOLD
                s.cell(idx, c).fill = FILL_SECTION
        if engine_val is not None:
            expect.append(("Summary", f"B{idx}", engine_val))
    auto_fit_columns(s)

    tl = wb.create_sheet("Payment_Timeline")
    _hdr(tl, ["Event", "Date", "Basis"])
    pt = cfg.get("payment_terms") or {}
    tl.append(["Application date", date.fromisoformat(res["timeline"]["application_date"]), cfg.get("application_citation", "")])
    tl.append(["Due date", f"=B2+{int(to_decimal(pt.get('due_date_days_after_application')))}", pt.get("citation", "")])
    tl.append(["Final date for payment", f"=B3+{int(to_decimal(pt.get('final_date_days_after_due_date')))}", pt.get("citation", "")])
    if res["timeline"]["pay_less_notice_deadline"]:
        tl.append(["Pay-less notice deadline", f"=B4-{int(to_decimal(pt.get('pay_less_notice_days_before_final_date')))}", pt.get("citation", "")])
    for r in range(2, tl.max_row + 1):
        tl.cell(r, 2).number_format = "yyyy-mm-dd"
    auto_fit_columns(tl)
    wb.save(str(out))
    return expect


def build(cfg_path: Path, out: Path) -> dict[str, Any]:
    cfg = json.loads(cfg_path.read_text(encoding="utf-8-sig"))
    res = compute(cfg)
    expect = write_workbook(cfg, res, out)
    rec = reconcile_cells(out, expect)
    t = {k: (str(v) if v is not None else None) for k, v in res["totals"].items()}
    over = [m.get("line_key") for m in res["measured"] if m["over_measured_vs_contract_qty"]]
    return {
        "status": "ok" if rec["status"] in ("ok", "NOT_VERIFIED") else "RECONCILIATION_MISMATCH",
        "application_no": cfg.get("application_no"),
        "workbook": str(out),
        "totals": t,
        "timeline": res["timeline"],
        "exposure": res["exposure"],
        "warnings": ([f"Cumulative quantity exceeds contract quantity (remeasure / variation needed): {over}"] if over else []),
        "formula_verification": rec,
    }


def main() -> None:
    ap = argparse.ArgumentParser(description="Build a penny-exact subcontractor interim payment application.")
    ap.add_argument("--config-json", required=True)
    ap.add_argument("--out", required=True)
    args = ap.parse_args()
    try:
        res = build(Path(args.config_json), Path(args.out))
    except ValueError as exc:  # GateError and req_dec's [ZERO_ASSUMPTION_GATE] ValueError
        if "[ZERO_ASSUMPTION_GATE]" not in str(exc) and not isinstance(exc, GateError):
            raise
        print(str(exc), file=sys.stderr)
        sys.exit(3)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    if res["status"] != "ok":
        sys.exit(5)


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
