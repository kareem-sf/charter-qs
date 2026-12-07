#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""CharterQS Lender's Technical Advisor drawdown verification.

Reconciles one drawdown (utilisation) request, line by line, against what supports it:

- HARD_COST lines against the net amount due on the certified payment certificates (IPCs) they cite: every certificate
  is re-computed from its own printed lines (gross to date - retention - advance recovery - other deductions - previous
  = net due), chained to the previous certificate, and checked against earlier draws (a certificate funded twice);
- RETENTION_RELEASE lines against a certified release, ADVANCE_PAYMENT lines against a certified advance,
  SOFT_COST / OTHER lines against cited invoices, CONTINGENCY lines against the approved contingency still undrawn;
- the request total against the undrawn facility commitment, and the facility's funds-sufficiency ("in balance") test
  against the cited cost to complete, exactly as the facility agreement defines it.

No percentage, cap, tolerance or test is built in. Every amount is a Fact cited to the request, a certificate, an
invoice, the lender's ledger or the facility agreement, or confirmed by the Engineer. The engine reports what each line
is supported by; whether to recommend funding is the Technical Advisor's decision (`recommendation`: NOT_CHOSEN).

Exit codes: 3 = NEEDS_ENGINEER / structural gate, 4 = no contract supplied, 5 = LibreOffice reconciliation mismatch.
"""

from __future__ import annotations

import argparse
import json
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent))
from qs_commercial_xlsx import reconcile_cells  # noqa: E402
from qs_eitl import FactBook, NeedsEngineer  # noqa: E402
from qs_excel_engine import auto_fit_columns  # noqa: E402
from qs_party_facts import (Ctx, GateError, cited, dec, emit, fact_source, gate, mark_input,  # noqa: E402
                            printed_check, src_text, style_header, write_flags, write_provenance)

ROLE = "lender"
CATEGORIES = ("HARD_COST", "RETENTION_RELEASE", "ADVANCE_PAYMENT", "SOFT_COST", "CONTINGENCY", "OTHER")
CERT_FIELDS = (("gross_to_date", "gross value of work certified to date", "إجمالي قيمة الأعمال المعتمدة حتى تاريخه"),
               ("retention_to_date", "retention held to date", "المحتجزات حتى تاريخه"),
               ("previous_certified", "amount certified on previous certificates", "المبالغ المعتمدة في الشهادات السابقة"),
               ("net_due", "net amount due on this certificate", "صافي المبلغ المستحق في هذه الشهادة"))


def _cert(fb: FactBook, c: dict[str, Any]) -> dict[str, Any]:
    cid = str(c.get("id") or "")
    gate(bool(cid), "every certificate needs an 'id'.")
    out: dict[str, Any] = {"id": cid, "source": c.get("source")}
    out["sequence"] = cited(fb, c, "sequence", f"certificates[{cid}].sequence",
                            f"What is the sequence number of certificate {cid}?", f"ما الرقم التسلسلي للشهادة {cid}؟",
                            kind="int", impact="MATERIAL")
    for k, en, ar in CERT_FIELDS:
        out[k] = cited(fb, c, k, f"certificates[{cid}].{k}", f"What {en} does certificate {cid} print?",
                       f"ما {ar} في الشهادة {cid}؟", impact="DECISIVE")
    # deductions the certificate states (advance recovery, other) are listed explicitly; none is assumed absent
    out["deductions"] = []
    for d in c.get("other_deductions_to_date") or []:
        name = str(d.get("name") or "")
        gate(bool(name), f"certificate {cid}: every deduction needs a 'name'.")
        v = cited(fb, d, "amount", f"certificates[{cid}].deductions.{name}", f"What '{name}' to date does {cid} print?",
                  f"ما قيمة '{name}' حتى تاريخه في الشهادة {cid}؟", impact="DECISIVE")
        out["deductions"].append({"name": name, "amount": v})
    out["deductions_complete"] = cited(fb, c, "deductions_complete", f"certificates[{cid}].deductions_complete",
                                       f"Are all deductions printed on certificate {cid} listed (true), or does it print "
                                       "others (advance recovery, liquidated damages, contra charges)?",
                                       f"هل أُدرجت جميع الخصومات المطبوعة في الشهادة {cid}؟", kind="bool",
                                       impact="DECISIVE")
    if "retention_released" in c:
        out["retention_released"] = cited(fb, c, "retention_released", f"certificates[{cid}].retention_released",
                                          f"How much retention does certificate {cid} certify for release?",
                                          f"ما قيمة المحتجزات المعتمد الإفراج عنها في الشهادة {cid}؟", impact="DECISIVE")
    if "advance_certified" in c:
        out["advance_certified"] = cited(fb, c, "advance_certified", f"certificates[{cid}].advance_certified",
                                         f"How much advance payment does certificate {cid} certify?",
                                         f"ما قيمة الدفعة المقدمة المعتمدة في الشهادة {cid}؟", impact="DECISIVE")
    return out


def _register(fb: FactBook, fac: dict[str, Any], key: str, what: str) -> list[dict[str, Any]] | None:
    """The lender's draw register for one kind of document: a cited list of entries funded by earlier draws."""
    v = cited(fb, fac, key, f"facility.{key}",
              f"Which {what} were already funded by earlier draws, and for how much (lender's draw register)? Answer [] "
              "if none.", f"ما {what} التي مُوّلت في سحوبات سابقة وبأي مبلغ وفق سجل السحوبات؟", kind="text",
              impact="DECISIVE")
    if v is None:
        return None
    if isinstance(v, str):
        try:
            v = json.loads(v) if v.strip().startswith("[") else [x.strip() for x in v.split(",") if x.strip()]
        except json.JSONDecodeError:
            raise GateError(f"[ZERO_ASSUMPTION_GATE] facility.{key} must be a list.") from None
    gate(isinstance(v, list), f"facility.{key} must be a list.")
    out = []
    for e in v:
        e = {"id": e} if not isinstance(e, dict) else e
        gate(bool(e.get("id")), f"facility.{key}: every entry needs an 'id'.")
        out.append({"id": str(e["id"]), "amount": dec(e.get("amount")), "draw": e.get("draw"),
                    "vendor": e.get("vendor"), "number": e.get("number")})
    return out


def _key(vendor: Any, number: Any) -> tuple[str, str] | None:
    if not vendor or not number:
        return None
    return (" ".join(str(vendor).lower().split()), str(number).strip().lower())


def compute(cfg: dict[str, Any], ctx: Ctx | None = None) -> dict[str, Any]:
    """Every certificate, line, register and facility check the cited facts allow; pending items stay blank."""
    ctx = ctx or Ctx()
    fb = FactBook(cfg)
    flags = ctx.flags
    cur = cited(fb, cfg, "currency", "currency", "In which currency is the facility drawn?", "بأي عملة يُسحب التمويل؟",
                kind="text", impact="MATERIAL")
    dp = cited(fb, cfg, "currency_decimals", "currency_decimals", "How many decimals does that currency use?",
               "كم منزلة عشرية لهذه العملة؟", kind="int", minimum=Decimal(0), maximum=Decimal(4), impact="PRESENTATION")
    fac = cfg.get("facility") or {}
    commitment = cited(fb, fac, "commitment", "facility.commitment",
                       "What is the total facility commitment in the facility agreement?",
                       "ما إجمالي مبلغ التمويل الملتزم به في اتفاقية التمويل؟", impact="DECISIVE")
    drawn = cited(fb, fac, "drawn_to_date", "facility.drawn_to_date",
                  "How much has been drawn before this request (lender's ledger / agent's statement)?",
                  "كم سُحب قبل هذا الطلب وفق سجل الممول؟", impact="DECISIVE")
    funded = _register(fb, fac, "certificates_funded_previously", "certificates")
    req = cfg.get("request") or {}
    req_no = cited(fb, req, "number", "request.number", "What is the drawdown request number?", "ما رقم طلب السحب؟",
                   kind="text", impact="PRESENTATION")
    certs = [_cert(fb, c) for c in cfg.get("certificates") or []]
    ids = [c["id"] for c in certs]
    gate(len(set(ids)) == len(ids), "certificate ids must be unique.")
    invoices: dict[str, Any] = {}
    inv_meta: dict[str, Any] = {}
    for inv in cfg.get("invoices") or []:
        iid = str(inv.get("id") or "")
        gate(bool(iid) and iid not in invoices, "every invoice needs a unique 'id'.")
        invoices[iid] = cited(fb, inv, "amount", f"invoices[{iid}].amount", f"What amount does invoice {iid} state?",
                              f"ما مبلغ الفاتورة {iid}؟", impact="DECISIVE")
        inv_meta[iid] = {"vendor": inv.get("vendor"), "number": inv.get("number"), "source": fact_source(inv, "amount"),
                         "same_as": inv.get("same_as") or {}}
    inv_funded = _register(fb, fac, "invoices_funded_previously", "invoices") if invoices else []
    lines = []
    for i, ln in enumerate(req.get("lines") or [], start=1):
        lid = str(ln.get("id") or i)
        cat = cited(fb, ln, "category", f"request.lines[{lid}].category",
                    f"Which category is request line {lid}: {', '.join(CATEGORIES)}?",
                    f"ما تصنيف البند {lid} في طلب السحب؟", kind="enum", choices=CATEGORIES, impact="DECISIVE")
        amt = cited(fb, ln, "amount", f"request.lines[{lid}].amount", f"What amount does request line {lid} ask for?",
                    f"ما المبلغ المطلوب في البند {lid}؟", impact="DECISIVE")
        sup = [str(x) for x in (ln.get("supported_by") or [])]
        lines.append({"id": lid, "category": cat, "amount": amt, "supported_by": sup,
                      "description": str(ln.get("description") or ""), "source": fact_source(ln, "amount")})
    gate(bool(lines), "the drawdown request has no lines.")
    cont = cfg.get("contingency")
    c_appr = c_drawn = None
    if any(ln["category"] == "CONTINGENCY" for ln in lines) or cont:
        cont = cont or {}
        c_appr = cited(fb, cont, "approved", "contingency.approved", "What contingency does the approved budget hold?",
                       "ما قيمة الاحتياطي في الموازنة المعتمدة؟", impact="DECISIVE")
        c_drawn = cited(fb, cont, "drawn_to_date", "contingency.drawn_to_date",
                        "How much contingency has been drawn or allocated before this request?",
                        "كم استُخدم من الاحتياطي قبل هذا الطلب؟", impact="DECISIVE")
    ib = cfg.get("in_balance") or {}
    ib_applies = cited(fb, ib, "applies", "in_balance.applies",
                       "Does the facility agreement require a funds-sufficiency (in-balance) test before each draw?",
                       "هل تشترط اتفاقية التمويل اختبار كفاية الأموال قبل كل سحب؟", kind="bool", impact="DECISIVE")
    ctc = eq = other = None
    if ib_applies:
        cited(fb, ib, "definition", "in_balance.definition",
              "How does the facility agreement define the in-balance test (clause)?", "كيف تعرّف الاتفاقية اختبار كفاية الأموال؟",
              kind="text", impact="DECISIVE")
        ctc = cited(fb, ib, "cost_to_complete", "in_balance.cost_to_complete",
                    "What is the certified cost to complete after this draw (Technical Advisor's cost report)?",
                    "ما تكلفة الإكمال المعتمدة بعد هذا السحب؟", impact="DECISIVE")
        eq = cited(fb, ib, "undrawn_equity", "in_balance.undrawn_equity", "How much committed equity is still to be "
                   "contributed?", "كم تبقى من حقوق الملكية الملتزم بها؟", impact="DECISIVE")
        other = cited(fb, ib, "other_committed_sources", "in_balance.other_committed_sources",
                      "What other committed sources of funds count under the test?", "ما مصادر التمويل الأخرى الملتزم بها؟",
                      impact="DECISIVE")

    # ---- certificates: recompute every one whose printed lines are known ----
    by_id = {c["id"]: c for c in certs}
    for c in certs:
        c["ready"] = all(c.get(k) is not None for k, *_ in CERT_FIELDS) and all(d["amount"] is not None
                                                                                for d in c["deductions"])
        c["support_net"] = None
        if c["deductions_complete"] is False:
            flags.append({"flag": "CERTIFICATE_DEDUCTIONS_NOT_LISTED", "subject": c["id"],
                          "detail": "the certificate prints deductions that were not entered: recompute is incomplete"})
        if not c["ready"]:
            continue
        ded = sum((d["amount"] for d in c["deductions"]), Decimal(0))
        c["recomputed_net"] = c["gross_to_date"] - c["retention_to_date"] - ded - c["previous_certified"]
        c["earned_less_deductions"] = c["gross_to_date"] - c["retention_to_date"] - ded
        c["support_net"] = c["net_due"]
        if c["recomputed_net"] != c["net_due"]:
            flags.append({"flag": "CERTIFICATE_ARITHMETIC", "subject": c["id"],
                          "detail": f"gross {c['gross_to_date']} - retention {c['retention_to_date']} - deductions {ded} - "
                                    f"previous {c['previous_certified']} = {c['recomputed_net']}, certificate prints "
                                    f"{c['net_due']}", "source": c["source"]})
            raw = next(x for x in cfg.get("certificates") or [] if str(x.get("id")) == c["id"])
            n_before = len(fb.missing)
            printed_check(fb, cfg, f"certificate.{c['id']}.net_due", f"Certificate {c['id']} net amount due",
                          c["recomputed_net"], {"value": str(c["net_due"]), "source": fact_source(raw, "net_due")},
                          ctx.findings, inputs_note="gross to date - retention - listed deductions - previous certified, "
                                                    "as printed")
            c["support_net"] = c["recomputed_net"] if len(fb.missing) == n_before else None
    seq = sorted([c for c in certs if c["sequence"] is not None], key=lambda c: c["sequence"])
    for x, y in zip(seq, seq[1:]):
        if y["sequence"] == x["sequence"] + 1:
            if x["ready"] and y["ready"] and y["previous_certified"] != x["earned_less_deductions"]:
                flags.append({"flag": "CHAIN_BREAK", "subject": f"{x['id']} -> {y['id']}",
                              "detail": f"{y['id']} previous certified {y['previous_certified']} != {x['id']} earned less "
                                        f"retention and deductions {x['earned_less_deductions']}", "source": y["source"]})
        else:
            flags.append({"flag": "CERTIFICATE_GAP", "subject": f"{x['id']} -> {y['id']}",
                          "detail": f"sequence {x['sequence']} to {y['sequence']}: intermediate certificates not supplied, "
                                    "chain not checked"})

    # ---- invoices: earlier funding from the register, and the same invoice under another id ----
    inv_avail: dict[str, Decimal | None] = {}
    reg_by_id = {e["id"]: e for e in inv_funded or []}
    for iid, amt in invoices.items():
        meta = inv_meta[iid]
        inv_avail[iid] = None
        if amt is None or inv_funded is None:
            continue
        funded_amt = Decimal(0)
        e = reg_by_id.get(iid)
        if e is not None:
            gate(e["amount"] is not None, f"facility.invoices_funded_previously: entry {iid} needs the amount funded.")
            funded_amt += e["amount"]
        # the same vendor + invoice number under another id (in the register or in this request) is asked, never merged
        k = _key(meta["vendor"], meta["number"])
        twins = [("register", x) for x in inv_funded if x["id"] != iid and _key(x["vendor"], x["number"]) == k and k] + \
                [("request", {"id": j, "amount": invoices[j]}) for j in invoices
                 if j < iid and _key(inv_meta[j]["vendor"], inv_meta[j]["number"]) == k and k]
        pending = False
        for where, t in twins:
            same = cited(fb, meta["same_as"], t["id"], f"invoices[{iid}].same_as.{t['id']}",
                         f"Invoice {iid} ({meta['vendor']} no. {meta['number']}) has the same vendor and invoice number "
                         f"as {t['id']} ({'funded in an earlier draw' if where == 'register' else 'also in this request'}). "
                         "Is it the same invoice?", f"الفاتورة {iid} لها نفس المورد ورقم الفاتورة مثل {t['id']}. هل هي "
                         "الفاتورة نفسها؟", kind="bool", impact="DECISIVE",
                         candidates=[{"value": True, "source": meta["source"]}])
            flags.append({"flag": "POSSIBLE_DUPLICATE_INVOICE", "subject": iid,
                          "detail": f"same vendor and number as {t['id']} ({where})", "source": meta["source"]})
            if same is None:
                pending = True
            elif same:
                if where == "register":
                    gate(t["amount"] is not None, f"register entry {t['id']} needs the amount funded.")
                    funded_amt += t["amount"]
                else:
                    funded_amt += amt  # the earlier id in this request already carries it
        if pending:
            continue
        inv_avail[iid] = amt - funded_amt
        if funded_amt >= amt and funded_amt > 0:
            flags.append({"flag": "INVOICE_ALREADY_FUNDED", "subject": iid,
                          "detail": f"invoice {amt} already funded {funded_amt} in earlier draws: nothing left to fund",
                          "source": meta["source"]})
        elif funded_amt > 0:
            flags.append({"flag": "INVOICE_PARTLY_FUNDED", "subject": iid,
                          "detail": f"invoice {amt}, funded earlier {funded_amt}: {amt - funded_amt} left",
                          "source": meta["source"]})

    # ---- request lines ----
    funded_ids = {e["id"] for e in funded or []}
    used: dict[str, str] = {}
    for ln in lines:
        ln["supported"] = ln["supported_amount"] = ln["unsupported"] = None
        if ln["category"] is None or ln["amount"] is None:
            continue
        sup_amt: Decimal | None = Decimal(0)
        for ref in ln["supported_by"]:
            key = f"{ref}:{ln['category']}"
            twice = key in used
            if twice:
                flags.append({"flag": "INVOICE_CITED_TWICE" if ln["category"] in ("SOFT_COST", "OTHER")
                              else "CERTIFICATE_CITED_TWICE", "subject": ref,
                              "detail": f"lines {used[key]} and {ln['id']} both draw {ln['category']} on {ref}: counted once"})
            used.setdefault(key, ln["id"])
            if ln["category"] in ("SOFT_COST", "OTHER"):
                gate(ref in invoices, f"request line {ln['id']} cites invoice '{ref}' that was not supplied.")
                if inv_avail.get(ref) is None:
                    sup_amt = None
                elif sup_amt is not None and not twice:
                    sup_amt += max(inv_avail[ref], Decimal(0))
                continue
            gate(ref in by_id, f"request line {ln['id']} cites certificate '{ref}' that was not supplied.")
            c = by_id[ref]
            funded_amt = None
            if funded is not None and ref in funded_ids:
                e = next(x for x in funded if x["id"] == ref)
                funded_amt = e["amount"]  # None = the register records it as funded, with no partial amount
                flags.append({"flag": "CERTIFICATE_ALREADY_FUNDED", "subject": ref,
                              "detail": f"line {ln['id']} cites {ref}, which the draw register shows as funded already"
                                        + (f" ({funded_amt})" if funded_amt is not None else "")
                                        + ": excluded from the support"})
            if twice:
                continue
            if ln["category"] == "HARD_COST":
                val = c["support_net"]
            elif ln["category"] == "RETENTION_RELEASE":
                gate("retention_released" in c, f"line {ln['id']}: {ref} certifies no retention release.")
                val = c["retention_released"]
            elif ln["category"] == "ADVANCE_PAYMENT":
                gate("advance_certified" in c, f"line {ln['id']}: {ref} certifies no advance payment.")
                val = c["advance_certified"]
            else:
                val = Decimal(0)
            if val is not None and funded is not None and ref in funded_ids:
                # the flag decides: what an earlier draw funded no longer supports this one
                val = max(val - funded_amt, Decimal(0)) if funded_amt is not None else Decimal(0)
                ln.setdefault("excluded", []).append(ref)
            sup_amt = None if (val is None or sup_amt is None) else sup_amt + val
        if ln["category"] == "CONTINGENCY":
            sup_amt = (c_appr - c_drawn) if c_appr is not None and c_drawn is not None else None
        if sup_amt is None:
            continue
        ln["supported"] = sup_amt
        ln["supported_amount"] = min(ln["amount"], sup_amt) if sup_amt > 0 else Decimal(0)
        ln["unsupported"] = ln["amount"] - ln["supported_amount"]
        if not ln["supported_by"] and ln["category"] != "CONTINGENCY":
            flags.append({"flag": "LINE_WITHOUT_SUPPORT", "subject": ln["id"], "detail": f"{ln['category']} line cites "
                          "no certificate or invoice", "source": ln["source"]})
        elif ln["amount"] > sup_amt:
            flags.append({"flag": "CONTINGENCY_EXCEEDED" if ln["category"] == "CONTINGENCY" else "LINE_EXCEEDS_SUPPORT",
                          "subject": ln["id"], "detail": f"requested {ln['amount']}, supported {sup_amt}",
                          "source": ln["source"]})
        elif ln["amount"] < sup_amt and ln["category"] != "CONTINGENCY":
            flags.append({"flag": "LINE_BELOW_SUPPORT", "subject": ln["id"],
                          "detail": f"requested {ln['amount']}, certificates / invoices support {sup_amt}: confirm why"})
    known = all(ln["amount"] is not None for ln in lines)
    total = sum((ln["amount"] for ln in lines), Decimal(0)) if known else None
    supported_total = sum((ln["supported_amount"] for ln in lines), Decimal(0)) \
        if all(ln["supported_amount"] is not None for ln in lines) else None
    undrawn_after = commitment - drawn - total if None not in (commitment, drawn, total) else None
    if undrawn_after is not None and undrawn_after < 0:
        flags.append({"flag": "FACILITY_EXCEEDED", "subject": "request total",
                      "detail": f"drawn {drawn} + request {total} exceeds commitment {commitment} by {-undrawn_after}"})
    ib_res = None
    if ib_applies and None not in (undrawn_after, eq, other, ctc):
        available = undrawn_after + eq + other
        ib_res = {"available_after_draw": available, "cost_to_complete": ctc, "surplus": available - ctc}
        if available < ctc:
            flags.append({"flag": "NOT_IN_BALANCE", "subject": "funds sufficiency",
                          "detail": f"available {available} < cost to complete {ctc} (shortfall {ctc - available})"})
    for k, v in (("requested_total", total), ("supported_total", supported_total), ("undrawn_after_request", undrawn_after)):
        if v is not None:
            ctx.partial[k] = v
    res = {"fb": fb, "flags": flags, "currency": cur, "dp": dp, "request_no": req_no, "certs": seq, "lines": lines,
           "total": total, "supported_total": supported_total, "commitment": commitment, "drawn": drawn,
           "undrawn_after": undrawn_after, "in_balance": ib_res, "invoices": invoices, "inv_avail": inv_avail}
    ctx.result = res
    fb.require_complete()
    return res


def write_workbook(out: Path, r: dict[str, Any]) -> list[tuple[str, str, Decimal]]:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Certificates"
    hdr = ["Certificate", "Sequence", "Gross to date", "Retention to date", "Other deductions to date",
           "Earned less retention & deductions", "Previous certified", "Net due (recomputed)", "Net due (printed)",
           "Difference", "Citation"]
    ws.append(hdr)
    style_header(ws, len(hdr), ROLE)
    exp: list[tuple[str, str, Decimal]] = []
    row_of: dict[str, int] = {}
    for c in r["certs"]:
        n = ws.max_row + 1
        ded = sum((d["amount"] for d in c["deductions"]), Decimal(0))
        ws.append([c["id"], c["sequence"], float(c["gross_to_date"]), float(c["retention_to_date"]), float(ded),
                   f"=C{n}-D{n}-E{n}", float(c["previous_certified"]), f"=F{n}-G{n}", float(c["net_due"]), f"=H{n}-I{n}",
                   src_text(c["source"]) if c["source"] else ""])
        for col in (3, 4, 5, 7, 9):
            mark_input(ws.cell(n, col))
        row_of[c["id"]] = n
        exp += [("Certificates", f"F{n}", c["earned_less_deductions"]), ("Certificates", f"H{n}", c["recomputed_net"]),
                ("Certificates", f"J{n}", c["recomputed_net"] - c["net_due"])]
    auto_fit_columns(ws)
    rq = wb.create_sheet("Drawdown_Request")
    hdr = ["Line", "Category", "Description", "Requested", "Supported by", "Support amount", "Supported (lower of)",
           "Unsupported"]
    rq.append(hdr)
    style_header(rq, len(hdr), ROLE)
    for ln in r["lines"]:
        n = rq.max_row + 1
        if ln["category"] == "HARD_COST" and ln["supported_by"] and not ln.get("excluded"):
            cby = {c["id"]: c for c in r["certs"]}
            sup_f = "=" + "+".join(f"Certificates!{'I' if cby[x]['support_net'] == cby[x]['net_due'] else 'H'}{row_of[x]}"
                                   for x in ln["supported_by"])
        else:
            sup_f = float(ln["supported"])
        rq.append([ln["id"], ln["category"], ln["description"], float(ln["amount"]), ", ".join(ln["supported_by"]),
                   sup_f, f"=IF(F{n}>0,MIN(D{n},F{n}),0)", f"=D{n}-G{n}"])
        mark_input(rq.cell(n, 4))
        exp += [("Drawdown_Request", f"F{n}", ln["supported"]), ("Drawdown_Request", f"G{n}", ln["supported_amount"]),
                ("Drawdown_Request", f"H{n}", ln["unsupported"])]
    last = rq.max_row
    rq.append(["", "TOTAL", "", f"=SUM(D2:D{last})", "", "", f"=SUM(G2:G{last})", f"=SUM(H2:H{last})"])
    t = rq.max_row
    exp += [("Drawdown_Request", f"D{t}", r["total"]), ("Drawdown_Request", f"G{t}", r["supported_total"])]
    rq.append([])
    rq.append(["", "Facility commitment", "", float(r["commitment"])])
    c_row = rq.max_row
    rq.append(["", "Drawn before this request", "", float(r["drawn"])])
    rq.append(["", "Undrawn after this request", "", f"=D{c_row}-D{c_row + 1}-D{t}"])
    exp.append(("Drawdown_Request", f"D{rq.max_row}", r["undrawn_after"]))
    if r["in_balance"] is not None:
        u = rq.max_row
        ib = r["in_balance"]
        rq.append(["", "Undrawn equity + other committed sources", "",
                   float(ib["available_after_draw"] - r["undrawn_after"])])
        rq.append(["", "Available after draw", "", f"=D{u}+D{u + 1}"])
        rq.append(["", "Cost to complete (cited)", "", float(ib["cost_to_complete"])])
        rq.append(["", "In-balance surplus / (shortfall)", "", f"=D{u + 2}-D{u + 3}"])
        exp.append(("Drawdown_Request", f"D{rq.max_row}", ib["surplus"]))
    auto_fit_columns(rq)
    write_flags(wb, r["flags"], ROLE)
    write_provenance(wb, r["fb"].ledger(), ROLE)
    wb.save(str(out))
    return exp


def _provisional(r: dict[str, Any] | None) -> dict[str, Any] | None:
    if r is None:
        return None
    s = lambda v: str(v) if v is not None else "PENDING"  # noqa: E731
    return {"status": "PROVISIONAL", "requested_total": s(r["total"]), "supported_total": s(r["supported_total"]),
            "lines": [{"id": ln["id"], "category": ln["category"], "requested": s(ln["amount"]),
                       "support": s(ln["supported"]), "supported": s(ln["supported_amount"])} for ln in r["lines"]],
            "invoices_left_to_fund": {k: s(v) for k, v in r["inv_avail"].items()},
            "undrawn_after_request": s(r["undrawn_after"])}


def main() -> None:
    ap = argparse.ArgumentParser(description="Lender's Technical Advisor drawdown verification, fact-gated.")
    ap.add_argument("--config-json")
    ap.add_argument("--out", default="Drawdown_Verification.xlsx")
    args = ap.parse_args()
    if not args.config_json:
        print("[AGENT_SCHEMA_REQUIRED] Write a DrawdownContract (see SKILL.md) and pass --config-json.", file=sys.stderr)
        sys.exit(4)
    cfg = json.loads(Path(args.config_json).read_text(encoding="utf-8-sig"))
    ctx = Ctx()
    try:
        r = compute(cfg, ctx)
    except NeedsEngineer as err:
        emit(err, cfg, ctx, provisional=_provisional(ctx.result))
        return
    except GateError as exc:
        print(str(exc), file=sys.stderr)
        sys.exit(3)
    out = Path(args.out)
    exp = write_workbook(out, r)
    rec = reconcile_cells(out, exp, int(r["dp"]))
    status = "ok" if rec["status"] in ("ok", "NOT_VERIFIED") else "RECONCILIATION_MISMATCH"
    print(json.dumps({
        "status": status, "workbook": str(out), "request": r["request_no"], "currency": r["currency"],
        "requested_total": str(r["total"]), "supported_total": str(r["supported_total"]),
        "lines": [{"id": ln["id"], "category": ln["category"], "requested": str(ln["amount"]),
                   "support": str(ln["supported"]), "supported": str(ln["supported_amount"]),
                   "unsupported": str(ln["unsupported"])} for ln in r["lines"]],
        "certificates": [{"id": c["id"], "net_due_printed": str(c["net_due"]), "net_due_recomputed": str(c["recomputed_net"])}
                         for c in r["certs"]],
        "undrawn_after_request": str(r["undrawn_after"]),
        "in_balance": {k: str(v) for k, v in r["in_balance"].items()} if r["in_balance"] else None,
        "recommendation": "NOT_CHOSEN: the Technical Advisor decides what to certify for funding from the flags.",
        "flags": r["flags"], "formula_verification": rec, "provenance": r["fb"].ledger()},
        ensure_ascii=False, indent=2, default=str))
    if status != "ok":
        sys.exit(5)


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
