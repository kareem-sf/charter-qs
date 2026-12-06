#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""CharterQS cost-to-complete and contingency adequacy review for a Lender's Technical Advisor / Project Monitor.

Per cost line: approved budget, committed, incurred (certified / expended) to date, cost to complete and forecast final
cost, each a Fact cited to the borrower's cost report, the monitor's report or the Engineer. The engine:
- recomputes remaining budget (budget - incurred), forecast (incurred + cost to complete), variance (budget - forecast)
  and uncommitted budget, and asks when a line's printed forecast is not incurred + cost to complete;
- re-adds every column and compares it with the printed subtotal (a subtotal that is not the sum of its lines is a
  DOCUMENT_CONFLICT, never silently accepted);
- takes "contingency remaining" only as a cited Fact: when reports state different figures (they often define it
  differently) the engine shows each cited value and asks which definition governs;
- compares remaining contingency with the risk register's exposures on ONE stated basis, and with a minimum
  contingency only if the facility / funding agreement or the Engineer states one; no percentage is built in;
- compares committed funding with the forecast final cost (funding gap).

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
from qs_eitl import FactBook, NeedsEngineer, emit_needs_engineer  # noqa: E402
from qs_excel_engine import auto_fit_columns  # noqa: E402
from qs_party_facts import (GateError, cited, fact_source, gate, mark_input, printed_check, src_text,  # noqa: E402
                            style_header, write_flags, write_provenance)

ROLE = "lender"
COLS = (("budget", "approved current budget", "الموازنة المعتمدة الحالية"),
        ("incurred", "cost incurred / certified to date", "التكلفة المتكبدة أو المعتمدة حتى تاريخه"))


def compute(cfg: dict[str, Any]) -> dict[str, Any]:
    fb = FactBook(cfg)
    flags: list[dict[str, Any]] = []
    findings: list[dict[str, Any]] = []
    cur = cited(fb, cfg, "currency", "currency", "In which currency is the cost report stated?",
                "بأي عملة تقرير التكاليف؟", kind="text", impact="MATERIAL")
    dp = cited(fb, cfg, "currency_decimals", "currency_decimals", "How many decimals does the report's currency use?",
               "كم منزلة عشرية للعملة؟", kind="int", minimum=Decimal(0), maximum=Decimal(4), impact="PRESENTATION")
    lines = []
    raw_lines = cfg.get("lines") or []
    gate(bool(raw_lines), "no cost lines.")
    for ln in raw_lines:
        code = str(ln.get("code") or "")
        gate(bool(code), "every cost line needs a 'code'.")
        L: dict[str, Any] = {"code": code, "name": str(ln.get("name") or code), "source": ln.get("source"), "raw": ln}
        for k, en, ar in COLS:
            L[k] = cited(fb, ln, k, f"lines[{code}].{k}", f"What {en} does the report give for {code}?",
                         f"ما {ar} للبند {code}؟", impact="DECISIVE")
        L["committed"] = cited(fb, ln, "committed", f"lines[{code}].committed",
                               f"What committed cost does the report give for {code}?", f"ما التكلفة الملتزم بها للبند {code}؟",
                               impact="MATERIAL") if "committed" in ln else None
        has_ctc, has_fc = "cost_to_complete" in ln, "forecast_final" in ln
        if not has_ctc and not has_fc:
            cited(fb, ln, "cost_to_complete", f"lines[{code}].cost_to_complete",
                  f"What cost to complete (or forecast final cost) does the report give for {code}?",
                  f"ما تكلفة الإكمال (أو التكلفة النهائية المتوقعة) للبند {code}؟", impact="DECISIVE")
        L["ctc"] = cited(fb, ln, "cost_to_complete", f"lines[{code}].cost_to_complete",
                         f"What cost to complete does the report give for {code}?", f"ما تكلفة الإكمال للبند {code}؟",
                         impact="DECISIVE") if has_ctc else None
        L["fc_stated"] = cited(fb, ln, "forecast_final", f"lines[{code}].forecast_final",
                               f"What forecast final cost (estimate at completion) does the report give for {code}?",
                               f"ما التكلفة النهائية المتوقعة للبند {code}؟", impact="DECISIVE") if has_fc else None
        lines.append(L)
    cont = cfg.get("contingency") or {}
    remaining = cited(fb, cont, "remaining", "contingency.remaining",
                      "What contingency remains under the definition the facility / funding agreement uses?",
                      "ما الاحتياطي المتبقي وفق التعريف المعتمد في اتفاقية التمويل؟", impact="DECISIVE")
    cited(fb, cont, "definition", "contingency.definition",
          "Which definition of remaining contingency applies (e.g. budget contingency less approved changes)?",
          "ما تعريف الاحتياطي المتبقي المعتمد؟", kind="text", impact="DECISIVE")
    comps = []
    for c in cont.get("budget_components") or []:
        name = str(c.get("name") or "")
        gate(bool(name), "every contingency component needs a 'name'.")
        v = cited(fb, c, "amount", f"contingency.budget_components.{name}", f"What does the report give for '{name}'?",
                  f"ما قيمة '{name}' في التقرير؟", impact="MATERIAL")
        comps.append({"name": name, "amount": v})
    adequacy = cfg.get("adequacy") or {}
    basis = None
    risks = []
    if cfg.get("risk_register"):
        basis = cited(fb, adequacy, "exposure_basis", "adequacy.exposure_basis",
                      "On which single basis are risk exposures compared with contingency (e.g. maximum exposure, most "
                      "likely, the register's own expected value)? It must be one basis for every risk.",
                      "على أي أساس واحد تُقارن تعرضات المخاطر بالاحتياطي؟", kind="text", impact="DECISIVE")
        for rk in cfg["risk_register"]:
            rid = str(rk.get("id") or "")
            gate(bool(rid), "every risk needs an 'id'.")
            rb = cited(fb, rk, "basis", f"risk_register[{rid}].basis", f"On what basis is risk {rid}'s exposure stated?",
                       f"على أي أساس قُدّر تعرض الخطر {rid}؟", kind="text", impact="DECISIVE")
            ex = cited(fb, rk, "exposure", f"risk_register[{rid}].exposure", f"What exposure does the register give "
                       f"for risk {rid}?", f"ما قيمة تعرض الخطر {rid} في السجل؟", impact="DECISIVE")
            if basis is not None and rb is not None and str(rb).strip().lower() != str(basis).strip().lower():
                ex = cited(fb, rk, "exposure_on_test_basis", f"risk_register[{rid}].exposure_on_test_basis",
                           f"Risk {rid} is stated as '{rb}' but the test compares '{basis}'. What is its exposure on "
                           f"'{basis}' (from the register), or confirm the stated figure applies?",
                           f"الخطر {rid} مقدَّر على أساس '{rb}' بينما الاختبار على أساس '{basis}'. ما قيمته على الأساس المعتمد؟",
                           impact="DECISIVE")
            risks.append({"id": rid, "description": str(rk.get("description") or ""), "basis": rb, "exposure": ex,
                          "source": fact_source(rk, "exposure")})
    minimum = cited(fb, adequacy, "minimum_contingency", "adequacy.minimum_contingency",
                    "What minimum contingency does the facility / funding agreement require now?",
                    "ما الحد الأدنى للاحتياطي المطلوب الآن وفق اتفاقية التمويل؟",
                    impact="DECISIVE") if "minimum_contingency" in adequacy else None
    fund = cfg.get("funding") or {}
    funding = None
    if "committed_funding" in fund:
        funding = cited(fb, fund, "committed_funding", "funding.committed_funding",
                        "What committed funding does the funding plan show?", "ما التمويل الملتزم به في خطة التمويل؟",
                        impact="DECISIVE")
        if "multiplier" in fund:
            mult = cited(fb, fund, "multiplier", "funding.multiplier",
                         "In what unit is the funding table stated (e.g. 1000 for '$1,000')?",
                         "بأي وحدة جدول التمويل (مثلا 1000 لعمود بالألف)؟", impact="DECISIVE")
            funding = funding * mult if funding is not None and mult is not None else None
    fb.require_complete()

    # ---- per-line arithmetic and internal consistency ----
    for L in lines:
        ln = L["raw"]
        if L["ctc"] is not None:
            L["forecast"] = L["incurred"] + L["ctc"]
            if L["fc_stated"] is not None:
                printed_check(fb, cfg, f"line.{L['code']}.forecast_final", f"{L['code']} forecast final cost",
                              L["forecast"], {"value": str(L["fc_stated"]), "source": fact_source(ln, "forecast_final")},
                              findings, inputs_note=f"incurred {L['incurred']} + cost to complete {L['ctc']}")
        else:
            L["forecast"] = L["fc_stated"]
            L["ctc"] = L["fc_stated"] - L["incurred"]
        L["remaining"] = L["budget"] - L["incurred"]
        L["variance"] = L["budget"] - L["forecast"]
        L["uncommitted"] = (L["budget"] - L["committed"]) if L["committed"] is not None else None
        for k, val in (("remaining_budget", L["remaining"]), ("variance", L["variance"])):
            pv = (ln.get("printed") or {}).get(k)
            if pv is not None:
                printed_check(fb, cfg, f"line.{L['code']}.{k}", f"{L['code']} {k.replace('_', ' ')}", val, pv, findings,
                              inputs_note="budget - incurred" if k == "remaining_budget" else "budget - forecast")
        if L["variance"] < 0:
            flags.append({"flag": "LINE_FORECAST_OVER_BUDGET", "subject": L["code"],
                          "detail": f"forecast {L['forecast']} exceeds budget {L['budget']} by {-L['variance']}",
                          "source": L["source"]})
        if L["committed"] is not None and L["committed"] > L["forecast"]:
            flags.append({"flag": "COMMITTED_EXCEEDS_FORECAST", "subject": L["code"],
                          "detail": f"committed {L['committed']} > forecast {L['forecast']}: the forecast understates"})
        if L["ctc"] < 0:
            flags.append({"flag": "NEGATIVE_COST_TO_COMPLETE", "subject": L["code"],
                          "detail": f"incurred {L['incurred']} exceeds forecast {L['forecast']}"})
    tot = {k: sum((L[k] for L in lines), Decimal(0)) for k in ("budget", "incurred", "ctc", "forecast", "remaining",
                                                                "variance")}
    pt = cfg.get("printed_totals") or {}
    names = {"budget": "budget", "incurred": "incurred", "ctc": "cost_to_complete", "forecast": "forecast_final",
             "remaining": "remaining_budget", "variance": "variance"}
    for k, pk in names.items():
        if pk in pt:
            printed_check(fb, cfg, f"total.{pk}", f"Printed subtotal of {pk.replace('_', ' ')}", tot[k], pt[pk], findings,
                          inputs_note=f"sum of the {len(lines)} cited lines")
    comp_total = sum((c["amount"] for c in comps), Decimal(0)) if comps else None
    if comps and "printed_total" in cont:
        printed_check(fb, cfg, "contingency.budget_components_total", "Printed contingency total", comp_total,
                      cont["printed_total"], findings, inputs_note=" + ".join(f"{c['name']} {c['amount']}" for c in comps))
    fb.require_complete()

    exposure = sum((r["exposure"] for r in risks), Decimal(0)) if risks else None
    if "printed_total_exposure" in adequacy and exposure is not None:
        printed_check(fb, cfg, "adequacy.total_exposure", "Printed total risk exposure", exposure,
                      adequacy["printed_total_exposure"], findings, inputs_note="sum of cited risk exposures")
        fb.require_complete()
    headroom = (remaining - exposure) if exposure is not None else None
    if remaining < 0:
        flags.append({"flag": "CONTINGENCY_EXHAUSTED", "subject": "contingency", "detail": f"remaining {remaining}"})
    if headroom is not None and headroom < 0:
        flags.append({"flag": "CONTINGENCY_BELOW_RISK_EXPOSURE", "subject": "contingency",
                      "detail": f"remaining {remaining} - exposure {exposure} ({basis}) = {headroom}"})
    if minimum is not None and remaining < minimum:
        flags.append({"flag": "CONTINGENCY_BELOW_REQUIRED_MINIMUM", "subject": "contingency",
                      "detail": f"remaining {remaining} < required minimum {minimum} (short {minimum - remaining})",
                      "source": fact_source(adequacy, "minimum_contingency")})
    gap = (funding - tot["forecast"]) if funding is not None else None
    if gap is not None and gap < 0:
        flags.append({"flag": "FUNDING_GAP", "subject": "funding",
                      "detail": f"committed funding {funding} < forecast final cost {tot['forecast']} by {-gap}"})
    return {"fb": fb, "flags": flags, "findings": findings, "currency": cur, "dp": dp, "lines": lines, "tot": tot,
            "remaining": remaining, "risks": risks, "exposure": exposure, "headroom": headroom, "minimum": minimum,
            "funding": funding, "gap": gap, "basis": basis, "comps": comps, "comp_total": comp_total}


def write_workbook(out: Path, r: dict[str, Any]) -> list[tuple[str, str, Decimal]]:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Cost_To_Complete"
    hdr = ["Code", "Line", "Budget", "Committed", "Incurred to date", "Cost to complete", "Forecast final",
           "Remaining budget", "Variance (budget - forecast)", "Uncommitted budget", "Citation"]
    ws.append(hdr)
    style_header(ws, len(hdr), ROLE)
    exp: list[tuple[str, str, Decimal]] = []
    for L in r["lines"]:
        n = ws.max_row + 1
        ws.append([L["code"], L["name"], float(L["budget"]), float(L["committed"]) if L["committed"] is not None else None,
                   float(L["incurred"]), float(L["ctc"]), f"=E{n}+F{n}", f"=C{n}-E{n}", f"=C{n}-G{n}",
                   f"=C{n}-D{n}" if L["committed"] is not None else None, src_text(L["source"]) if L["source"] else ""])
        for c in (3, 4, 5, 6):
            mark_input(ws.cell(n, c))
        exp += [("Cost_To_Complete", f"G{n}", L["forecast"]), ("Cost_To_Complete", f"H{n}", L["remaining"]),
                ("Cost_To_Complete", f"I{n}", L["variance"])]
    last = ws.max_row
    ws.append(["", "TOTAL"] + [f"=SUM({c}2:{c}{last})" for c in "CDEFGHIJ"])
    t = ws.max_row
    for c, k in zip("CEFGHI", ("budget", "incurred", "ctc", "forecast", "remaining", "variance")):
        exp.append(("Cost_To_Complete", f"{c}{t}", r["tot"][k]))
    auto_fit_columns(ws)
    cs = wb.create_sheet("Contingency_Adequacy")
    cs.append(["Item", "Amount", "Basis / citation"])
    style_header(cs, 3, ROLE)
    cs.append(["Contingency remaining (cited definition)", float(r["remaining"]), ""])
    mark_input(cs.cell(2, 2))
    first = cs.max_row + 1
    for rk in r["risks"]:
        cs.append([f"Risk {rk['id']}: {rk['description']}", float(rk["exposure"]), f"{rk['basis']} {src_text(rk['source'])}"])
        mark_input(cs.cell(cs.max_row, 2))
    if r["risks"]:
        cs.append(["Total exposure", f"=SUM(B{first}:B{cs.max_row})", r["basis"]])
        e = cs.max_row
        exp.append(("Contingency_Adequacy", f"B{e}", r["exposure"]))
        cs.append(["Headroom (remaining - exposure)", f"=B2-B{e}", ""])
        exp.append(("Contingency_Adequacy", f"B{cs.max_row}", r["headroom"]))
    if r["minimum"] is not None:
        cs.append(["Required minimum contingency", float(r["minimum"]), ""])
        cs.append(["Surplus / (shortfall) against minimum", f"=B2-B{cs.max_row}", ""])
        exp.append(("Contingency_Adequacy", f"B{cs.max_row}", r["remaining"] - r["minimum"]))
    if r["funding"] is not None:
        cs.append(["Committed funding", float(r["funding"]), ""])
        cs.append(["Funding surplus / (gap) vs forecast final", f"=B{cs.max_row}-Cost_To_Complete!G{t}", ""])
        exp.append(("Contingency_Adequacy", f"B{cs.max_row}", r["gap"]))
    auto_fit_columns(cs)
    write_flags(wb, r["flags"], ROLE)
    write_provenance(wb, r["fb"].ledger(), ROLE)
    wb.save(str(out))
    return exp


def main() -> None:
    ap = argparse.ArgumentParser(description="Cost to complete and contingency adequacy review, fact-gated.")
    ap.add_argument("--config-json")
    ap.add_argument("--out", default="Cost_To_Complete.xlsx")
    args = ap.parse_args()
    if not args.config_json:
        print("[AGENT_SCHEMA_REQUIRED] Write a CostToCompleteContract (see SKILL.md) and pass --config-json.",
              file=sys.stderr)
        sys.exit(4)
    cfg = json.loads(Path(args.config_json).read_text(encoding="utf-8-sig"))
    try:
        r = compute(cfg)
    except NeedsEngineer as err:
        emit_needs_engineer(err, language=cfg.get("language"))
        return
    except GateError as exc:
        print(str(exc), file=sys.stderr)
        sys.exit(3)
    out = Path(args.out)
    exp = write_workbook(out, r)
    rec = reconcile_cells(out, exp, int(r["dp"]))
    status = "ok" if rec["status"] in ("ok", "NOT_VERIFIED") else "RECONCILIATION_MISMATCH"
    print(json.dumps({
        "status": status, "workbook": str(out), "currency": r["currency"],
        "lines": [{"code": L["code"], "budget": str(L["budget"]), "incurred": str(L["incurred"]),
                   "cost_to_complete": str(L["ctc"]), "forecast_final": str(L["forecast"]),
                   "variance": str(L["variance"])} for L in r["lines"]],
        "totals": {k: str(v) for k, v in r["tot"].items()},
        "contingency_remaining": str(r["remaining"]), "risk_exposure": str(r["exposure"]) if r["exposure"] is not None
        else None, "headroom": str(r["headroom"]) if r["headroom"] is not None else None,
        "funding_gap": str(r["gap"]) if r["gap"] is not None else None,
        "adequacy_opinion": "NOT_CHOSEN: the Technical Advisor forms the adequacy opinion from the figures and flags.",
        "printed_checks": r["findings"], "flags": r["flags"], "formula_verification": rec,
        "provenance": r["fb"].ledger()}, ensure_ascii=False, indent=2, default=str))
    if status != "ok":
        sys.exit(5)


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
