#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""Employer / lender payment, drawdown and retention ledger reconciler.

Re-checks every certificate's arithmetic (earned less retention less previous certificates), the chain between
consecutive certificates, retention against the contract limit, payments against amounts certified and funding draws
against the certificates they fund. Every rule is an input with a citation; the workbook's live formulas are
re-calculated in LibreOffice and reconciled to the Decimal engine at tolerance zero.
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

from qs_contract_ledger import ZeroAssumptionError, cite, dec, fail_closed, money_from_cfg, pct, reconcile_formulas  # noqa: E402
from qs_excel_engine import FILL_ALERT, FILL_NAVY, FONT_FORMULA, FONT_FORMULA_BOLD, FONT_HEADER, auto_fit_columns, recalculate_and_verify_xlsx  # noqa: E402

ZERO = Decimal("0")
HUNDRED = Decimal("100")
LIMIT_TYPES = {"none", "fixed_amount", "pct_of_contract_sum_to_date", "pct_of_original_contract_sum"}


def _hdr(ws: Any, headers: list[str]) -> None:
    ws.append(headers)
    for c in range(1, len(headers) + 1):
        ws.cell(1, c).font = FONT_HEADER
        ws.cell(1, c).fill = FILL_NAVY


def reconcile(cfg: dict[str, Any], out_xlsx: Path) -> dict[str, Any]:
    m = money_from_cfg(cfg)
    contract = cfg.get("contract") or {}
    original = dec(contract.get("original_contract_sum"), "contract.original_contract_sum", allow_negative=False)
    certs_in = cfg.get("certificates") or []
    if not certs_in:
        raise ZeroAssumptionError("certificates[] is empty; give at least one certified payment application.")

    pol = cfg.get("retention_policy")
    lim_type, lim_val = "none", None
    if pol:
        lim = pol.get("limit") or {}
        lim_type = str(lim.get("type") or "")
        if lim_type not in LIMIT_TYPES:
            raise ZeroAssumptionError(f"retention_policy.limit.type must be one of {sorted(LIMIT_TYPES)} (cite the contract).")
        if lim_type != "none":
            lim_val = pct(lim.get("value"), "retention_policy.limit.value") if lim_type.startswith("pct") else dec(lim.get("value"), "retention_policy.limit.value", allow_negative=False)

    flags: list[dict[str, Any]] = []
    certs = []
    seqs: set[int] = set()
    for c in certs_in:
        no = str(c.get("number"))
        seq = c.get("sequence")
        if not isinstance(seq, int) or seq < 1:
            raise ZeroAssumptionError(f"certificate {no}: 'sequence' must be a positive integer (1 for the first application).")
        if seq in seqs:
            raise ZeroAssumptionError(f"certificate sequence {seq} is duplicated.")
        seqs.add(seq)
        row = {
            "number": no, "seq": seq, "date": str(c.get("date") or ""), "source": cite(c),
            "C": m.q(dec(c.get("contract_sum_to_date"), f"{no}.contract_sum_to_date", allow_negative=False)),
            "D": m.q(dec(c.get("gross_to_date"), f"{no}.gross_to_date", allow_negative=False)),
            "E": m.q(dec(c.get("retention_to_date"), f"{no}.retention_to_date", allow_negative=False)),
            "X": m.q(dec(c.get("other_deductions_to_date", 0), f"{no}.other_deductions_to_date", allow_negative=False)),
            "G": m.q(dec(c.get("previous_certified"), f"{no}.previous_certified", allow_negative=False)),
            "H": m.q(dec(c.get("amount_certified"), f"{no}.amount_certified")),
        }
        row["F"] = row["D"] - row["E"]
        row["H_expected"] = row["F"] - row["X"] - row["G"]
        row["balance_to_finish"] = row["C"] - row["F"]
        if row["H"] != row["H_expected"]:
            flags.append({"type": "CERTIFICATE_ARITHMETIC", "item": no, "detail": f"certified {row['H']} but D-E-deductions-G = {row['H_expected']} (difference {row['H'] - row['H_expected']})"})
        if row["D"] > row["C"]:
            flags.append({"type": "OVER_CERTIFIED", "item": no, "detail": f"gross to date {row['D']} exceeds contract sum to date {row['C']}"})
        if lim_type != "none":
            if lim_type == "fixed_amount":
                cap = m.q(lim_val)
            else:
                base = row["C"] if lim_type == "pct_of_contract_sum_to_date" else original
                cap = m.q(base * lim_val / HUNDRED)
            row["retention_cap"] = cap
            if row["E"] > cap:
                flags.append({"type": "RETENTION_EXCEEDS_LIMIT", "item": no, "detail": f"retention {row['E']} exceeds limit {cap} by {row['E'] - cap} ({cite(pol)})"})
        certs.append(row)
    certs.sort(key=lambda r: r["seq"])

    # Chain: each certificate's 'previous' must equal the prior certificate's net cumulative (F less deductions).
    prev = None
    cum_certified = ZERO
    for row in certs:
        if prev is None:
            if row["seq"] != 1:
                flags.append({"type": "CERTIFICATE_GAP", "item": row["number"], "detail": f"ledger starts at sequence {row['seq']}; earlier certificates not supplied (implied net cumulative {row['G']})"})
        elif row["seq"] != prev["seq"] + 1:
            flags.append({"type": "CERTIFICATE_GAP", "item": row["number"], "detail": f"sequences {prev['seq'] + 1}..{row['seq'] - 1} missing; implied certified in the gap {row['G'] - (prev['F'] - prev['X'])}"})
        else:
            exp_g = prev["F"] - prev["X"]
            if row["G"] != exp_g:
                flags.append({"type": "CHAIN_BREAK", "item": row["number"], "detail": f"previous certified {row['G']} but prior certificate {prev['number']} net cumulative is {exp_g} (difference {row['G'] - exp_g})"})
        row["G_chain"] = None if prev is None or row["seq"] != prev["seq"] + 1 else prev["F"] - prev["X"]
        cum_certified += row["H"]
        prev = row
    latest = certs[-1]

    # Payments against certificates.
    by_no = {r["number"]: r for r in certs}
    pay_rows = []
    paid_by_cert: dict[str, Decimal] = {}
    for p in cfg.get("payments") or []:
        cno = str(p.get("certificate_number"))
        amt = m.q(dec(p.get("amount"), f"payment {p.get('id')}.amount"))
        if cno not in by_no:
            flags.append({"type": "PAYMENT_WITHOUT_CERTIFICATE", "item": str(p.get("id")), "detail": f"payment {amt} references certificate {cno} not in the ledger"})
        paid_by_cert[cno] = paid_by_cert.get(cno, ZERO) + amt
        pay_rows.append({"id": str(p.get("id")), "cert": cno, "date": str(p.get("date") or ""), "amount": amt, "source": cite(p)})
    if cfg.get("payments") is not None:
        for row in certs:
            paid = paid_by_cert.get(row["number"])
            row["paid"] = paid
            if paid is None:
                flags.append({"type": "UNPAID_CERTIFICATE", "item": row["number"], "detail": f"no payment recorded against certified {row['H']}"})
            elif paid > row["H"]:
                flags.append({"type": "OVERPAYMENT", "item": row["number"], "detail": f"paid {paid} vs certified {row['H']} (over by {paid - row['H']})"})
            elif paid < row["H"]:
                flags.append({"type": "UNDERPAYMENT", "item": row["number"], "detail": f"paid {paid} vs certified {row['H']} (short by {row['H'] - paid})"})
    total_paid = m.q(sum((p["amount"] for p in pay_rows), ZERO))

    # Funding draws (lender / treasury) against certificates.
    draw_rows = []
    fund = cfg.get("funding") or {}
    for d in fund.get("draws") or []:
        did = str(d.get("id"))
        amt = m.q(dec(d.get("amount"), f"draw {did}.amount", allow_negative=False))
        nos = [str(x) for x in d.get("certificate_numbers") or []]
        missing = [n for n in nos if n not in by_no]
        if missing:
            raise ZeroAssumptionError(f"draw {did} funds certificates {missing} that are not in the ledger.")
        supported = sum((by_no[n]["H"] for n in nos), ZERO)
        if amt != supported:
            flags.append({"type": "DRAW_NOT_SUPPORTED", "item": did, "detail": f"draw {amt} vs certified {supported} for {nos} (difference {amt - supported})"})
        draw_rows.append({"id": did, "amount": amt, "certs": nos, "supported": supported, "source": cite(d)})
    total_drawn = m.q(sum((d["amount"] for d in draw_rows), ZERO))
    budget = dec(fund.get("approved_budget"), "funding.approved_budget", allow_negative=False, required=False)
    if budget is not None and latest["C"] > budget:
        flags.append({"type": "CONTRACT_SUM_EXCEEDS_BUDGET", "item": latest["number"], "detail": f"contract sum to date {latest['C']} exceeds approved budget {budget}"})

    # ---------------- Workbook ----------------
    wb = openpyxl.Workbook()
    wl = wb.active
    wl.title = "Certificate_Ledger"
    _hdr(wl, ["Seq", "Certificate", "Date", "C Contract Sum to Date", "D Gross to Date", "E Retention", "F Earned less Retention",
              "Other Deductions", "G Previous Certified", "H Certified (stated)", "H Recomputed", "H Difference", "Chain G Expected",
              "Retention Limit", "Paid", "Balance to Finish incl. Retention", "Source"])
    for j, r in enumerate(certs, start=2):
        wl.append([r["seq"], r["number"], r["date"], float(r["C"]), float(r["D"]), float(r["E"]), f"=E{j}-F{j}", float(r["X"]), float(r["G"]),
                   float(r["H"]), f"=G{j}-H{j}-I{j}", f"=J{j}-K{j}", None if r["G_chain"] is None else f"=G{j - 1}-H{j - 1}",
                   None if r.get("retention_cap") is None else float(r["retention_cap"]), None if r.get("paid") is None else float(r["paid"]),
                   f"=D{j}-G{j}", r["source"]])
        for c in range(4, 17):
            wl.cell(j, c).number_format = m.number_format
        if r["H"] != r["H_expected"]:
            wl.cell(j, 12).fill = FILL_ALERT
    last = len(certs) + 1
    auto_fit_columns(wl)

    wp = wb.create_sheet("Payments")
    _hdr(wp, ["Payment", "Certificate", "Date", "Amount", "Source"])
    for p in pay_rows:
        wp.append([p["id"], p["cert"], p["date"], float(p["amount"]), p["source"]])
    p_last = max(len(pay_rows) + 1, 2)
    auto_fit_columns(wp)

    wd = wb.create_sheet("Funding_Draws")
    _hdr(wd, ["Draw", "Certificates", "Amount", "Certified Support", "Difference", "Source"])
    for j, d in enumerate(draw_rows, start=2):
        wd.append([d["id"], ", ".join(d["certs"]), float(d["amount"]), float(d["supported"]), f"=C{j}-D{j}", d["source"]])
    d_last = max(len(draw_rows) + 1, 2)
    auto_fit_columns(wd)

    ws = wb.create_sheet("Ledger_Summary", 0)
    _hdr(ws, ["Measure", "Amount", "Note"])
    rows = [
        ("Original contract sum", float(original), cite(contract)),
        ("Latest contract sum to date", f"=Certificate_Ledger!D{last}", latest["number"]),
        ("Latest gross valuation to date", f"=Certificate_Ledger!E{last}", ""),
        ("Retention held (latest)", f"=Certificate_Ledger!F{last}", ""),
        ("Net cumulative certified (latest F less deductions)", f"=Certificate_Ledger!G{last}-Certificate_Ledger!H{last}", ""),
        ("Sum of certified amounts in this ledger", f"=SUM(Certificate_Ledger!J2:J{last})", "equals line 5 only when the ledger starts at sequence 1"),
        ("Total paid", f"=SUM(Payments!D2:D{p_last})", ""),
        ("Certified but unpaid (line 6 less line 7)", "=B7-B8", "negative = paid ahead of certification"),
        ("Total funding drawn", f"=SUM(Funding_Draws!C2:C{d_last})", ""),
        ("Balance to finish incl. retention (latest)", f"=Certificate_Ledger!P{last}", ""),
    ]
    for rr, (lbl, val, note) in enumerate(rows, start=2):
        ws.append([lbl, val, note])
        ws.cell(rr, 2).number_format = m.number_format
        ws.cell(rr, 2).font = FONT_FORMULA_BOLD if rr in (6, 9) else FONT_FORMULA
    auto_fit_columns(ws)

    wf = wb.create_sheet("Flags")
    _hdr(wf, ["Type", "Item", "Detail"])
    for f in flags:
        wf.append([f["type"], f["item"], f["detail"]])
    auto_fit_columns(wf)

    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_xlsx))
    recalc = recalculate_and_verify_xlsx(out_xlsx)
    net_cum = latest["F"] - latest["X"]
    expected = {"RET": latest["E"], "NET": net_cum, "CERT": cum_certified, "PAID": total_paid, "UNPAID": cum_certified - total_paid,
                "DRAWN": total_drawn, "BTF": latest["balance_to_finish"]}
    cells = {"RET": ("Ledger_Summary", "B5"), "NET": ("Ledger_Summary", "B6"), "CERT": ("Ledger_Summary", "B7"), "PAID": ("Ledger_Summary", "B8"),
             "UNPAID": ("Ledger_Summary", "B9"), "DRAWN": ("Ledger_Summary", "B10"), "BTF": ("Ledger_Summary", "B11")}
    for j, r in enumerate(certs, start=2):
        expected[f"H_recomputed_{r['number']}"] = r["H_expected"]
        cells[f"H_recomputed_{r['number']}"] = ("Certificate_Ledger", f"K{j}")
    recon = reconcile_formulas(out_xlsx, expected, cells, m)

    return {
        "status": "ok",
        "ledger_workbook": str(out_xlsx),
        "certificates_checked": len(certs),
        "latest_certificate": latest["number"],
        "retention_held": str(latest["E"]),
        "retention_limit_type": lim_type,
        "net_cumulative_certified": str(net_cum),
        "sum_certified_in_ledger": str(cum_certified),
        "total_paid": str(total_paid),
        "certified_unpaid": str(cum_certified - total_paid),
        "total_drawn": str(total_drawn),
        "balance_to_finish_incl_retention": str(latest["balance_to_finish"]),
        "certificates": [{"number": r["number"], "sequence": r["seq"], "recomputed_amount": str(r["H_expected"]), "stated_amount": str(r["H"]),
                          "retention_limit": None if r.get("retention_cap") is None else str(r["retention_cap"])} for r in certs],
        "flags": flags,
        "formula_verification": recalc,
        "formula_reconciliation": recon,
    }


def main() -> None:
    ap = argparse.ArgumentParser(description="Reconcile an employer payment, drawdown and retention ledger.")
    ap.add_argument("--config-json", required=True)
    ap.add_argument("--out", required=True)
    args = ap.parse_args()
    cfg = json.loads(Path(args.config_json).read_text(encoding="utf-8-sig"))
    try:
        res = reconcile(cfg, Path(args.out))
    except ZeroAssumptionError as exc:
        fail_closed(str(exc))
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
