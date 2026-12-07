#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""RICS NRM1 Elemental Cost Plan & GIFA Benchmark Workbook Builder.

- Elements are priced as quantity x rate or carried as a stated element total (`amount`), each with its own citation.
- Every element maps to an NRM1 group element (0 to 8): an explicit `nrm1_group`, or the code prefix only when the
  Engineer / cost plan confirms the codes are NRM1 codes (`element_code_scheme: nrm1`). An unmapped element stops the run.
- Add-ons are an ordered `markups` cascade, each with an explicit base (building works plus any earlier markups) and its
  own citation, so the plan reproduces the consultant's own sequence. There is no built-in prelims / OH&P / risk order.
- Money rounding (`rounding.*`) and add-on rounding (`markup_rounding_decimals`) are Facts; nothing is defaulted.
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
    FactBook, Money, add_provenance_sheet, ask, begin, check_source, gap, load_config, money_from_facts, parts_vs_total, run_engine,
    source_text, stop_with,
)
from qs_rule_facts import AREA_TO_M2, unit_statements  # noqa: E402
from qs_excel_engine import FILL_NAVY, FONT_FORMULA, FONT_FORMULA_BOLD, FONT_HEADER, auto_fit_columns, recalculate_and_verify_xlsx, to_decimal  # noqa: E402

NRM1_GROUPS = {
    "0": "Facilitating works", "1": "Substructure", "2": "Superstructure", "3": "Internal finishes",
    "4": "Fittings, furnishings and equipment", "5": "Services", "6": "Prefabricated buildings and building units",
    "7": "Work to existing buildings", "8": "External works",
}
ZERO = Decimal("0")


def read_facts(cfg: dict[str, Any]) -> tuple[FactBook, dict[str, Any]]:
    begin(cfg)
    fb = FactBook(cfg)
    f: dict[str, Any] = {"money": money_from_facts(fb)}
    # The GIFA may be stated twice, in m2 and in ft2 (each statement with its `unit`): converted by the definitional
    # constant (1 ft = 0.3048 m), they must describe one area at their printed precision, else it is a DOCUMENT_CONFLICT.
    f["gifa"] = unit_statements(fb, "gifa_m2", ask(
        "gifa_m2", "What is the Gross Internal Floor Area in m2 (record any ft2 conversion: 1 ft2 = 0.09290304 m2)?",
        "ما المساحة الداخلية الإجمالية بالمتر المربع (سجل أي تحويل من القدم المربع: 1 قدم2 = 0.09290304 م2)؟", "cost per m2 GIFA", impact="DECISIVE"),
        AREA_TO_M2, "m2", minimum=Decimal("0.000001"))
    f["mk_dec"] = fb.get("markup_rounding_decimals", ask(
        "markup_rounding_decimals", "To how many decimals does the cost plan round each add-on (0 for whole currency units)?",
        "إلى كم خانة عشرية تقرب خطة التكاليف كل إضافة (0 للوحدات الصحيحة)؟", "add-on rounding"), kind="int", minimum=ZERO, maximum=Decimal("4"))
    elements = cfg.get("elements") or []
    if not elements:
        fb.missing.append(gap("elements", "is empty", "Which elements and amounts does the cost plan list?", "ما العناصر ومبالغها في خطة التكاليف؟").missing[0])
    if any(el.get("nrm1_group") in (None, "") for el in elements):
        f["scheme"] = fb.get("element_code_scheme", ask(
            "element_code_scheme", "Some elements have no NRM1 group. Are the cost plan's element codes NRM1 codes (so the prefix is the group), or a house scheme?",
            "بعض العناصر بدون مجموعة NRM1. هل أكواد العناصر في الخطة أكواد NRM1 (فيكون البادئ هو المجموعة) أم ترقيم خاص بالمكتب؟", "NRM1 group mapping"),
            kind="enum", choices=["house", "nrm1"])
    for i, el in enumerate(elements):
        check_source(fb, f"elements[{el.get('code', i)}].source", el.get("source"), f"Where is element {el.get('code', i)} written in the cost plan?",
                     f"أين ورد العنصر {el.get('code', i)} في خطة التكاليف؟")
    markups = cfg.get("markups")
    if markups is None:
        fb.missing.append(gap("markups", "is not stated (an empty list only when the plan has no add-ons)",
                              "Which add-ons (preliminaries, OH&P, risk, fees, inflation) does the cost plan apply, in what order, at what percentage and on what base?",
                              "ما الإضافات (التجهيزات العامة، المصاريف والربح، المخاطر، الأتعاب، التضخم) في الخطة، وبأي ترتيب ونسبة وعلى أي أساس؟").missing[0])
    for i, mk in enumerate(markups or []):
        check_source(fb, f"markups[{mk.get('code', i)}].source", mk.get("source"), f"Where does the cost plan state add-on {mk.get('code', i)} and its base?",
                     f"أين تذكر خطة التكاليف الإضافة {mk.get('code', i)} وأساس حسابها؟")
    return fb, f


def build_cost_plan(cfg: dict[str, Any], out_xlsx: Path) -> dict[str, Any]:
    fb, f = read_facts(cfg)
    findings: list[dict[str, Any]] = []
    # A printed subtotal of the elements is the same fact stated twice: it must equal the sum of the elements it lists.
    if cfg.get("stated_elements_total") is not None:
        parts = [(el.get("amount"), el.get("source")) for el in cfg.get("elements") or []]
        if all(p is not None for p, _ in parts):
            st = cfg["stated_elements_total"]
            fnd = parts_vs_total(fb, "stated_elements_total", "elements subtotal printed on the cost plan vs the sum of its elements",
                                 st if isinstance(st, dict) else {"value": st, "source": None}, parts, impact="MATERIAL")
            if fnd:
                findings.append(fnd)
    # A floor-by-floor area schedule is the GIFA stated again as its parts.
    floors = cfg.get("gifa_floor_areas_m2")
    if isinstance(floors, list) and floors and f.get("gifa") is not None:
        raw = cfg.get("gifa_m2")
        m2 = [st for st in (raw.get("statements") or []) if str(st.get("unit") or "m2").lower() in ("m2", "m²", "sqm")] if isinstance(raw, dict) and "statements" in raw else ([raw] if isinstance(raw, dict) else [])
        if m2:
            fnd = parts_vs_total(fb, "gifa_m2", "GIFA stated as a total vs the sum of its floor areas", {"value": m2[0].get("value"), "source": m2[0].get("source")},
                                 [(fl.get("value"), fl.get("source")) for fl in floors], impact="DECISIVE")
            if fnd:
                findings.append(fnd)
    stop_with(fb, findings)
    m: Money = f["money"]
    gifa: Decimal = f["gifa"]
    elements: list[dict[str, Any]] = cfg.get("elements") or []
    markups_cfg: list[dict[str, Any]] = cfg.get("markups") or []
    mk_money = Money(int(f["mk_dec"]), m.rounding)
    scheme = f.get("scheme")

    def group_of(el: dict[str, Any]) -> str | None:
        explicit = el.get("nrm1_group")
        if explicit not in (None, ""):
            g = str(explicit).strip()
        elif scheme == "nrm1":
            g = str(el.get("code", "")).strip().split(".")[0]
        else:
            return None
        return g if g in NRM1_GROUPS else None

    unmapped = [str(el.get("code")) for el in elements if group_of(el) is None]
    if unmapped:
        raise gap("elements.nrm1_group", f"is missing for {unmapped}", f"Which NRM1 group (0 to 8) does each of these elements belong to: {unmapped}?",
                  f"إلى أي مجموعة NRM1 (من 0 إلى 8) ينتمي كل من هذه العناصر: {unmapped}؟",
                  options=[{"value": k, "label": v, "source": {"type": "document", "file": "RICS NRM1 (3rd edition)", "locator": "Group elements 0-8"}} for k, v in NRM1_GROUPS.items()])

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NRM1_Elemental_Cost_Plan"
    headers = ["NRM1 Code", "Element Group / Description", "Element Unit", "Element Qty", "Element Rate", "Total Cost", "Cost / m2 GIFA", "% of Base Works", "NRM1 Group", "Source"]
    ws.append(headers)
    for c in range(1, len(headers) + 1):
        ws.cell(1, c).font = FONT_HEADER
        ws.cell(1, c).fill = FILL_NAVY

    base_sum = ZERO
    last_el_r = len(elements) + 1
    group_totals: dict[str, Decimal] = {}
    for idx, el in enumerate(elements, start=2):
        code = str(el.get("code") or "")
        grp = group_of(el)
        amount = to_decimal(el.get("amount"))
        eq = to_decimal(el.get("quantity"))
        er = to_decimal(el.get("unit_rate"))
        if amount is None and (eq is None or er is None):
            raise gap(f"elements[{code}].amount", "has neither quantity x unit_rate nor a stated amount",
                      f"What quantity and rate (or stated total) does the cost plan give for element {code}?", f"ما الكمية والسعر (أو الإجمالي) للعنصر {code} في خطة التكاليف؟")
        if amount is None:
            line_total = m.q(eq * er)
            total_cell: Any = "=" + m.excel_round(f"D{idx}*E{idx}")
        else:
            line_total = m.q(amount)
            total_cell = float(line_total)
        base_sum += line_total
        group_totals[grp] = group_totals.get(grp, ZERO) + line_total
        ws.append([
            code, el.get("name", ""), el.get("unit") or "",
            float(eq) if eq is not None else None, float(er) if er is not None else None,
            total_cell, f"=F{idx}/{gifa:f}", f"=IF($F${last_el_r + 1}=0,0,F{idx}/$F${last_el_r + 1})",
            grp, source_text(el.get("source")),
        ])
        for cc in (4, 5, 6, 7):
            ws.cell(idx, cc).number_format = m.number_format
        ws.cell(idx, 8).number_format = "0.0%"
        ws.cell(idx, 6).font = FONT_FORMULA

    sub_r = last_el_r + 1
    ws.append(["", "SUBTOTAL: BUILDING & EXTERNAL WORKS", "m2 GIFA", float(gifa), "", f"=SUM(F2:F{last_el_r})", f"=F{sub_r}/{gifa:f}", 1.0])
    ws.cell(sub_r, 6).font = FONT_FORMULA_BOLD
    ws.cell(sub_r, 8).number_format = "0.0%"

    # Ordered markup cascade with explicit, cited bases
    row_of: dict[str, int] = {"WORKS": sub_r}
    val_of: dict[str, Decimal] = {"WORKS": base_sum}
    markup_out = []
    rr = sub_r
    for mk in markups_cfg:
        mcode = str(mk.get("code") or "")
        p = to_decimal(mk.get("pct"))
        base = [str(b) for b in (mk.get("base") or [])]
        if not mcode or mcode in row_of or p is None or not base:
            raise gap(f"markups[{mcode or '?'}]", "needs a unique code, a pct and a non-empty base list",
                      f"What percentage and base (WORKS and / or earlier add-on codes) does the cost plan give for add-on {mcode or '?'}?",
                      f"ما النسبة والأساس (الأعمال و/أو أكواد الإضافات السابقة) للإضافة {mcode or '?'} في خطة التكاليف؟")
        missing = [b for b in base if b not in row_of]
        if missing:
            raise gap(f"markups[{mcode}].base", f"refers to lines not yet defined {missing}",
                      f"Add-on {mcode} is based on {missing}, which come later or do not exist. In what order does the cost plan apply its add-ons?",
                      f"الإضافة {mcode} محسوبة على {missing} وهي لاحقة أو غير موجودة. بأي ترتيب تطبق الخطة إضافاتها؟")
        rr += 1
        base_val = sum((val_of[b] for b in base), ZERO)
        val = mk_money.q(base_val * p / Decimal("100"))
        row_of[mcode] = rr
        val_of[mcode] = val
        base_expr = "+".join(f"F{row_of[b]}" for b in base)
        ws.append([mcode, f"{mk.get('name', '')} ({p}%)", "%", float(p), "", "=" + mk_money.excel_round(f"({base_expr})*{p:f}/100"), f"=F{rr}/{gifa:f}", "", "", source_text(mk.get("source"))])
        markup_out.append({"code": mcode, "name": mk.get("name", ""), "pct": str(p), "base": base, "amount": str(val)})
    tot_r = rr + 1
    ws.append(["TOTAL", "TOTAL COST LIMIT (EXCL. VAT)", "m2 GIFA", float(gifa), "", f"=SUM(F{sub_r}:F{rr})", f"=F{tot_r}/{gifa:f}", ""])
    for r_ in range(sub_r, tot_r + 1):
        ws.cell(r_, 6).number_format = m.number_format
        ws.cell(r_, 7).number_format = m.number_format
        ws.cell(r_, 6).font = FONT_FORMULA_BOLD if r_ in (sub_r, tot_r) else FONT_FORMULA
    auto_fit_columns(ws)

    wg = wb.create_sheet("NRM1_Group_Summary")
    wg.append(["NRM1 Group", "Group Element", "Total Cost", "Cost / m2 GIFA", "% of Building Works"])
    for c in range(1, 6):
        wg.cell(1, c).font = FONT_HEADER
        wg.cell(1, c).fill = FILL_NAVY
    for gi, (g, gname) in enumerate(NRM1_GROUPS.items(), start=2):
        wg.append([g, gname, f"=SUMIF(NRM1_Elemental_Cost_Plan!I2:I{last_el_r},\"{g}\",NRM1_Elemental_Cost_Plan!F2:F{last_el_r})",
                   f"=C{gi}/{gifa:f}", f"=IF(NRM1_Elemental_Cost_Plan!F{sub_r}=0,0,C{gi}/NRM1_Elemental_Cost_Plan!F{sub_r})"])
        wg.cell(gi, 3).number_format = m.number_format
        wg.cell(gi, 4).number_format = m.number_format
        wg.cell(gi, 5).number_format = "0.0%"
    auto_fit_columns(wg)
    add_provenance_sheet(wb, fb.ledger())

    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_xlsx))
    recalc = recalculate_and_verify_xlsx(out_xlsx)

    tot_d = base_sum + sum((Decimal(mo["amount"]) for mo in markup_out), ZERO)
    return {
        "status": "ok",
        "cost_plan_workbook": str(out_xlsx),
        "gifa_m2": str(gifa),
        "base_works_total": str(base_sum),
        "nrm1_group_totals": {g: str(v) for g, v in sorted(group_totals.items(), key=lambda kv: int(kv[0]))},
        "markups": markup_out,
        "total_cost_limit": str(tot_d),
        # Unrounded benchmark: a cost per m2 is reported exactly; the Engineer decides any display rounding.
        "cost_per_m2_gifa": str((tot_d / gifa).normalize()),
        "provenance": fb.ledger(),
        "formula_verification": recalc,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Build RICS NRM1 Elemental Cost Plan.")
    parser.add_argument("--config-json", required=True)
    parser.add_argument("--out", required=True)
    args = parser.parse_args()
    run_engine(build_cost_plan, load_config(args.config_json), Path(args.out))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
