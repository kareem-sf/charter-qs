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
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_contract_ledger import (  # noqa: E402
    FactBook, add_provenance_sheet, ask, begin, check_source, dec, gap, load_config, money_from_facts, reconcile_formulas, run_engine,
    source_text, stated, stop_with,
)
from qs_rule_facts import unit_of  # noqa: E402
from qs_excel_engine import FILL_ALERT, FILL_NAVY, FONT_FORMULA, FONT_FORMULA_BOLD, FONT_HEADER, auto_fit_columns, recalculate_and_verify_xlsx  # noqa: E402

ZERO = Decimal("0")
HUNDRED = Decimal("100")
LIMIT_TYPES = ["fixed_amount", "none", "pct_of_contract_sum_to_date", "pct_of_original_contract_sum"]


def _hdr(ws: Any, headers: list[str]) -> None:
    ws.append(headers)
    for c in range(1, len(headers) + 1):
        ws.cell(1, c).font = FONT_HEADER
        ws.cell(1, c).fill = FILL_NAVY


def read_facts(cfg: dict[str, Any]) -> tuple[FactBook, dict[str, Any]]:
    """Read the ledger's Facts and validate every certificate, payment and draw citation before any check."""
    begin(cfg)
    fb = FactBook(cfg)
    f: dict[str, Any] = {"money": money_from_facts(fb)}
    f["original"] = fb.get("contract.original_contract_sum", ask(
        "contract.original_contract_sum", "What is the original contract sum?", "ما قيمة العقد الأصلية؟", "base of the retention limit"), minimum=Decimal("0"))
    f["lim_type"] = fb.get("retention_policy.limit.type", ask(
        "retention_policy.limit.type", "What limit of retention does the contract clause set: a percentage of the contract sum to date, of the original contract sum, a fixed amount, or none?",
        "ما الحد الأقصى للمحتجزات في بند العقد: نسبة من قيمة العقد حتى تاريخه، أم من القيمة الأصلية، أم مبلغ ثابت، أم لا يوجد حد؟",
        "the limit decides over-retention flags"), kind="enum", choices=LIMIT_TYPES)
    if f["lim_type"] in ("pct_of_contract_sum_to_date", "pct_of_original_contract_sum"):
        f["lim_val"] = fb.get("retention_policy.limit.value", ask("retention_policy.limit.value", "What percentage is the limit of retention?",
                                                                  "ما نسبة الحد الأقصى للمحتجزات؟"), kind="percent")
    elif f["lim_type"] == "fixed_amount":
        f["lim_val"] = fb.get("retention_policy.limit.value", ask("retention_policy.limit.value", "What fixed amount is the limit of retention?",
                                                                  "ما المبلغ الثابت للحد الأقصى للمحتجزات؟"), minimum=ZERO)
    f["budget"] = None
    if (cfg.get("funding") or {}).get("approved_budget") is not None:
        f["budget"] = fb.get("funding.approved_budget", ask("funding.approved_budget", "What funding budget was approved for this contract?",
                                                            "ما ميزانية التمويل المعتمدة لهذا العقد؟"), minimum=ZERO)
    certs = cfg.get("certificates") or []
    if not certs:
        fb.missing.append(gap("certificates", "is empty", "Which certified payment applications form this ledger (file and page of each)?",
                              "ما شهادات الدفع المعتمدة التي يتكون منها هذا السجل (الملف والصفحة لكل منها)؟").missing[0])
    for i, c in enumerate(certs):
        no = c.get("number", i)
        check_source(fb, f"certificates[{no}].source", c.get("source"), f"Where is certificate {no} (file and page)?", f"أين الشهادة {no} (الملف والصفحة)؟")
        if "other_deductions_to_date" not in c:
            fb.missing.append(gap(f"certificates[{no}].other_deductions_to_date", "is not stated (0 only when the certificate shows none)",
                                  f"Does certificate {no} deduct anything besides retention and previous certificates (advance recovery, damages)? Give the amount to date, or 0.",
                                  f"هل تخصم الشهادة {no} أي مبالغ غير المحتجزات والشهادات السابقة (استرداد مقدم، غرامات)؟ اذكر المبلغ حتى تاريخه أو 0.").missing[0])
    for key, label_en, label_ar in (("payments", "payment", "الدفعة"),):
        for i, pmt in enumerate(cfg.get(key) or []):
            check_source(fb, f"{key}[{pmt.get('id', i)}].source", pmt.get("source"), f"Which bank, trustee or treasury record shows {label_en} {pmt.get('id', i)}?",
                         f"ما سجل البنك أو الأمين أو الخزينة الذي يثبت {label_ar} {pmt.get('id', i)}؟")
    for i, d in enumerate((cfg.get("funding") or {}).get("draws") or []):
        check_source(fb, f"funding.draws[{d.get('id', i)}].source", d.get("source"), f"Which lender or treasury record shows draw {d.get('id', i)}?",
                     f"ما سجل الممول أو الخزينة الذي يثبت السحب {d.get('id', i)}؟")
    return fb, f


CERT_FIELDS = (
    # key, letter, impact of a conflict between two statements of it, question words
    ("contract_sum_to_date", "C", "MATERIAL", "contract sum to date"),
    ("gross_to_date", "D", "DECISIVE", "total completed / gross valuation to date"),
    ("retention_to_date", "E", "DECISIVE", "retention to date"),
    ("other_deductions_to_date", "X", "DECISIVE", "other deductions to date"),
    ("previous_certified", "G", "DECISIVE", "previous certificates / payments"),
    ("amount_certified", "H", "DECISIVE", "amount certified (current payment due)"),
)


def analyse(cfg: dict[str, Any], fb: FactBook, facts: dict[str, Any]) -> tuple[list[dict[str, Any]], list[dict[str, Any]], dict[str, Any]]:
    """Every check that needs no rounding rule, on the exact printed figures: certificate arithmetic, the chain between
    certificates, retention against the cited limit, payments and draws. A value the documents state twice with different
    figures (a certificate's summary and its own schedule, or two certificates) is a DOCUMENT_CONFLICT question; the
    flags already established are returned with it (findings_so_far), never hidden behind a rounding question."""
    certs_in = cfg.get("certificates") or []
    lim_type, lim_val, original = facts.get("lim_type"), facts.get("lim_val"), facts.get("original")
    src_of = {row["field"]: source_text(row["source"]) for row in fb.ledger()}
    dec_fact = (cfg.get("rounding") or {}).get("minor_unit_decimals") if isinstance(cfg.get("rounding"), dict) else None
    decimals = int(dec_fact["value"]) if isinstance(dec_fact, dict) and str(dec_fact.get("value", "")).isdigit() else None
    flags: list[dict[str, Any]] = []
    certs: list[dict[str, Any]] = []
    seqs: set[int] = set()
    for c in certs_in:
        no = str(c.get("number"))
        seq = c.get("sequence")
        if not isinstance(seq, int) or seq < 1:
            fb.missing.append(gap(f"certificates[{no}].sequence", "must be a positive integer (1 for the first application)",
                                  f"What is the application / certificate number in sequence for certificate {no}?", f"ما الرقم التسلسلي لطلب الدفع / الشهادة {no}؟").missing[0])
            continue
        if seq in seqs:
            fb.missing.append(gap(f"certificates[{no}].sequence", f"duplicates sequence {seq}", f"Two certificates carry sequence {seq}. Which one is application {seq}?",
                                  f"شهادتان تحملان الرقم التسلسلي {seq}. أيهما الطلب رقم {seq}؟", impact="DECISIVE").missing[0])
            continue
        seqs.add(seq)
        row: dict[str, Any] = {"number": no, "seq": seq, "date": str(c.get("date") or ""), "source": source_text(c.get("source"))}
        for key, letter, impact, words in CERT_FIELDS:
            row[letter] = stated(fb, c.get(key), f"certificates[{no}].{key}",
                                 f"What is the {words} of certificate {no}, and where is it written?",
                                 f"ما قيمة ({words}) في الشهادة {no} وأين وردت؟", impact=impact,
                                 required=key != "other_deductions_to_date" or key in c, minimum=None)
        if row["X"] is None and "other_deductions_to_date" not in c:
            row["X"] = None
        D, E, X, G, H, C = row["D"], row["E"], row["X"], row["G"], row["H"], row["C"]
        row["F"] = None if D is None or E is None else D - E
        row["H_expected"] = None if row["F"] is None or X is None or G is None else row["F"] - X - G
        row["balance_to_finish"] = None if C is None or row["F"] is None else C - row["F"]
        if H is not None and row["H_expected"] is not None and H != row["H_expected"]:
            flags.append({"type": "CERTIFICATE_ARITHMETIC", "item": no, "detail": f"certified {H} but D-E-deductions-G = {row['H_expected']} (difference {H - row['H_expected']})",
                          "difference": str(H - row["H_expected"])})
        for key, letter in (("stated_earned_less_retention", "F"), ("stated_balance_to_finish", "balance_to_finish")):
            if c.get(key) is not None and row.get(letter) is not None:
                sv = stated(fb, c.get(key), f"certificates[{no}].{key}", f"What does certificate {no} print for {key}?", f"ما الرقم المطبوع {key} في الشهادة {no}؟")
                if sv is not None and sv != row[letter]:
                    flags.append({"type": "CERTIFICATE_ARITHMETIC", "item": no, "detail": f"{key} printed {sv} but computed {row[letter]} (difference {sv - row[letter]})",
                                  "difference": str(sv - row[letter])})
        if D is not None and C is not None and D > C:
            flags.append({"type": "OVER_CERTIFIED", "item": no, "detail": f"gross to date {D} exceeds contract sum to date {C}", "excess": str(D - C)})
        if lim_type not in (None, "none") and E is not None:
            cap = None
            if lim_type == "fixed_amount" and lim_val is not None:
                cap = lim_val
            elif lim_val is not None and (lim_type == "pct_of_original_contract_sum" and original is not None or lim_type == "pct_of_contract_sum_to_date" and C is not None):
                base = C if lim_type == "pct_of_contract_sum_to_date" else original
                cap = base * lim_val / HUNDRED  # exact: no rounding rule is needed to see an excess larger than a printed unit
            row["retention_cap"] = cap
            if cap is not None and E > cap:
                excess = E - cap
                unit = unit_of(c.get("retention_to_date") if not isinstance(c.get("retention_to_date"), dict) else "0.01", decimals=decimals)
                flags.append({"type": "RETENTION_EXCEEDS_LIMIT" if excess >= unit else "RETENTION_AT_LIMIT_ROUNDING_LEVEL", "item": no,
                              "detail": f"retention {E} exceeds limit {cap.normalize()} by {excess.normalize()} ({src_of.get('retention_policy.limit.type', '')})",
                              "excess": str(excess.normalize()), "impact": "MATERIAL" if excess >= unit else "PRESENTATION"})
        certs.append(row)
    certs.sort(key=lambda r: r["seq"])

    # Chain: each certificate's 'previous' must equal the prior certificate's net cumulative (F less deductions).
    prev = None
    for row in certs:
        net_prev = None if prev is None or prev["F"] is None or prev["X"] is None else prev["F"] - prev["X"]
        if prev is None:
            if row["seq"] != 1:
                flags.append({"type": "CERTIFICATE_GAP", "item": row["number"], "detail": f"ledger starts at sequence {row['seq']}; earlier certificates not supplied (implied net cumulative {row['G']})"})
        elif row["seq"] != prev["seq"] + 1:
            gap_amt = None if row["G"] is None or net_prev is None else row["G"] - net_prev
            flags.append({"type": "CERTIFICATE_GAP", "item": row["number"], "detail": f"sequences {prev['seq'] + 1}..{row['seq'] - 1} missing; implied certified in the gap {gap_amt}"})
        elif row["G"] is not None and net_prev is not None and row["G"] != net_prev:
            flags.append({"type": "CHAIN_BREAK", "item": row["number"], "detail": f"previous certified {row['G']} but prior certificate {prev['number']} net cumulative is {net_prev} (difference {row['G'] - net_prev})",
                          "difference": str(row["G"] - net_prev)})
        row["G_chain"] = None if prev is None or row["seq"] != prev["seq"] + 1 else net_prev
        prev = row

    by_no = {r["number"]: r for r in certs}
    pay_rows = []
    paid_by_cert: dict[str, Decimal] = {}
    for p in cfg.get("payments") or []:
        cno = str(p.get("certificate_number"))
        amt = stated(fb, p.get("amount"), f"payments[{p.get('id')}].amount", f"What amount does payment record {p.get('id')} show?",
                     f"ما مبلغ سجل الدفع {p.get('id')}؟", impact="DECISIVE")
        if amt is None:
            continue
        if cno not in by_no:
            flags.append({"type": "PAYMENT_WITHOUT_CERTIFICATE", "item": str(p.get("id")), "detail": f"payment {amt} references certificate {cno} not in the ledger"})
        paid_by_cert[cno] = paid_by_cert.get(cno, ZERO) + amt
        pay_rows.append({"id": str(p.get("id")), "cert": cno, "date": str(p.get("date") or ""), "amount": amt, "source": source_text(p.get("source"))})
    if cfg.get("payments") is not None:
        for row in certs:
            paid = paid_by_cert.get(row["number"])
            row["paid"] = paid
            if row["H"] is None:
                continue
            if paid is None:
                flags.append({"type": "UNPAID_CERTIFICATE", "item": row["number"], "detail": f"no payment recorded against certified {row['H']}"})
            elif paid > row["H"]:
                flags.append({"type": "OVERPAYMENT", "item": row["number"], "detail": f"paid {paid} vs certified {row['H']} (over by {paid - row['H']})", "excess": str(paid - row["H"])})
            elif paid < row["H"]:
                flags.append({"type": "UNDERPAYMENT", "item": row["number"], "detail": f"paid {paid} vs certified {row['H']} (short by {row['H'] - paid})"})
    draw_rows = []
    for d in (cfg.get("funding") or {}).get("draws") or []:
        did = str(d.get("id"))
        amt = stated(fb, d.get("amount"), f"funding.draws[{did}].amount", f"What amount does draw {did} show?", f"ما مبلغ السحب {did}؟", impact="DECISIVE")
        nos = [str(x) for x in d.get("certificate_numbers") or []]
        missing = [n for n in nos if n not in by_no]
        if missing:
            fb.missing.append(gap(f"funding.draws[{did}].certificate_numbers", f"names certificates {missing} that are not in the ledger",
                                  f"Draw {did} funds certificates {missing}, which are not in the ledger. Where are they?", f"السحب {did} يمول الشهادات {missing} غير الموجودة في السجل. أين هي؟").missing[0])
            continue
        if amt is None or any(by_no[n]["H"] is None for n in nos):
            continue
        supported = sum((by_no[n]["H"] for n in nos), ZERO)
        if amt != supported:
            flags.append({"type": "DRAW_NOT_SUPPORTED", "item": did, "detail": f"draw {amt} vs certified {supported} for {nos} (difference {amt - supported})", "difference": str(amt - supported)})
        draw_rows.append({"id": did, "amount": amt, "certs": nos, "supported": supported, "source": source_text(d.get("source"))})
    budget = facts.get("budget")
    if budget is not None and certs and certs[-1]["C"] is not None and certs[-1]["C"] > budget:
        flags.append({"type": "CONTRACT_SUM_EXCEEDS_BUDGET", "item": certs[-1]["number"], "detail": f"contract sum to date {certs[-1]['C']} exceeds approved budget {budget}"})
    return certs, flags, {"pay_rows": pay_rows, "draw_rows": draw_rows}


def reconcile(cfg: dict[str, Any], out_xlsx: Path) -> dict[str, Any]:
    fb, facts = read_facts(cfg)
    certs, flags, extra = analyse(cfg, fb, facts)
    # The rounding rule is PRESENTATION: it is asked, if missing, only together with every flag found above, and the
    # ledger computed so far is returned as a provisional result (a figure still pending is blank, never filled).
    def _s(v: Any) -> str | None:
        return None if v is None else str(v)
    stop_with(fb, flags, provisional={
        "status": "PROVISIONAL", "note": "exact printed figures, no rounding applied; blank = pending an answer",
        "certificates": [{"number": r["number"], "sequence": r["seq"], **{k: _s(r.get(k)) for k in ("C", "D", "E", "F", "X", "G", "H", "H_expected")},
                          "retention_cap": _s(r.get("retention_cap"))} for r in certs],
        "total_paid": _s(sum((p["amount"] for p in extra["pay_rows"]), ZERO)) if extra["pay_rows"] else None,
        "total_drawn": _s(sum((d["amount"] for d in extra["draw_rows"]), ZERO)) if extra["draw_rows"] else None})
    m = facts["money"]
    original = facts["original"]
    lim_type = facts["lim_type"]
    src_of = {row["field"]: source_text(row["source"]) for row in fb.ledger()}
    if not certs:
        raise gap("certificates", "is empty", "Which certified payment applications form this ledger (file and page of each)?",
                  "ما شهادات الدفع المعتمدة التي يتكون منها هذا السجل (الملف والصفحة لكل منها)؟")
    for row in certs:
        for k in ("C", "D", "E", "X", "G", "H"):
            row[k] = m.q(row[k])
        row["F"] = row["D"] - row["E"]
        row["H_expected"] = row["F"] - row["X"] - row["G"]
        row["balance_to_finish"] = row["C"] - row["F"]
        if row.get("retention_cap") is not None:
            row["retention_cap"] = m.q(row["retention_cap"])
    cum_certified = sum((r["H"] for r in certs), ZERO)
    latest = certs[-1]
    pay_rows = [{**p, "amount": m.q(p["amount"])} for p in extra["pay_rows"]]
    total_paid = m.q(sum((p["amount"] for p in pay_rows), ZERO))
    draw_rows = [{**d, "amount": m.q(d["amount"])} for d in extra["draw_rows"]]
    total_drawn = m.q(sum((d["amount"] for d in draw_rows), ZERO))
    budget = facts["budget"]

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
        ("Original contract sum", float(original), src_of.get("contract.original_contract_sum", "")),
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
    add_provenance_sheet(wb, fb.ledger())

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
        "payments_checked": cfg.get("payments") is not None,
        "budget_checked": budget is not None,
        "provenance": fb.ledger(),
        "formula_verification": recalc,
        "formula_reconciliation": recon,
    }


def main() -> None:
    ap = argparse.ArgumentParser(description="Reconcile an employer payment, drawdown and retention ledger.")
    ap.add_argument("--config-json", required=True)
    ap.add_argument("--out", required=True)
    args = ap.parse_args()
    run_engine(reconcile, load_config(args.config_json), Path(args.out))


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
