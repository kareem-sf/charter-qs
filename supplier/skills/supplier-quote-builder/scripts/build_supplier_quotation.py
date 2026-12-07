#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""CharterQS supplier / manufacturer quotation builder: price the buyer's RFQ schedule from the supplier's price list.

Strict EITL (`qs_eitl`): every quantity, unit, price, dosage, discount, charge, tax rate and base, rounding step, validity
date, lead time, delivery term and its responsibilities, payment term, price-escalation basis and FX rate is a Fact cited
to the RFQ, the price list / quotation, a datasheet, a standard, or confirmed by the Engineer.

Unit conversion is done only by definitional constants (exact by definition, cited to NIST SP 811 Appendix B and NIST
Handbook 44 Appendix C) between two units of the same dimension. A unit symbol that names more than one unit (ton, oz,
gal ...) is never resolved by guess: the engine asks which unit the document means. A conversion between dimensions
(concrete m3 -> admixture litres, bar metres -> kg) needs a cited product-data factor (datasheet, standard table or the
quotation's own dosage); an agent factor that contradicts the definitional constant is a DOCUMENT_CONFLICT.

The engine also flags: validity shorter than the buyer requires, lead time that misses a required-on-site date, a
delivery term other than the one the RFQ requires, a price that is not firm, and every printed figure that disagrees
with what the cited inputs give (asked as a DOCUMENT_CONFLICT, never silently accepted).

Exit codes: 3 = NEEDS_ENGINEER / structural gate, 4 = no contract supplied, 5 = LibreOffice reconciliation mismatch.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from datetime import timedelta
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent))
from qs_commercial_xlsx import ROUNDING_MODES, Rounding, excel_serial, reconcile_cells  # noqa: E402
from qs_eitl import FactBook, NeedsEngineer, Question  # noqa: E402
from qs_excel_engine import auto_fit_columns  # noqa: E402
from qs_party_facts import (CalendarGap, Ctx, GateError, ask_calendar_gap, cited, dec, emit, fact_source,  # noqa: E402
                            gate, mark_input, parse_date, printed_check, printed_parts_check, read_calendar, src_text,
                            style_header, wd_add, write_flags, write_holidays, write_provenance, xl_wd_add)

ROLE = "supplier"
DEF_SOURCE = {"type": "document", "file": "NIST SP 811 (2008) Appendix B.8-B.9; NIST Handbook 44 Appendix C",
              "locator": "exact definitional conversion factors (international yard and pound, 1959)"}
# unit -> (dimension, size in the dimension's SI unit). Exact by definition; nothing measured or typical.
UNITS: dict[str, tuple[str, Decimal]] = {
    "m": ("length", Decimal(1)), "mm": ("length", Decimal("0.001")), "cm": ("length", Decimal("0.01")),
    "km": ("length", Decimal(1000)), "in": ("length", Decimal("0.0254")), "ft": ("length", Decimal("0.3048")),
    "yd": ("length", Decimal("0.9144")), "mi": ("length", Decimal("1609.344")),
    "m2": ("area", Decimal(1)), "mm2": ("area", Decimal("0.000001")), "cm2": ("area", Decimal("0.0001")),
    "ha": ("area", Decimal(10000)), "ft2": ("area", Decimal("0.09290304")), "yd2": ("area", Decimal("0.83612736")),
    "in2": ("area", Decimal("0.00064516")),
    "m3": ("volume", Decimal(1)), "l": ("volume", Decimal("0.001")), "ml": ("volume", Decimal("0.000001")),
    "ft3": ("volume", Decimal("0.028316846592")), "yd3": ("volume", Decimal("0.764554857984")),
    "in3": ("volume", Decimal("0.000016387064")), "us_gal": ("volume", Decimal("0.003785411784")),
    "us_fl_oz": ("volume", Decimal("0.0000295735295625")),
    "kg": ("mass", Decimal(1)), "g": ("mass", Decimal("0.001")), "t": ("mass", Decimal(1000)),
    "lb": ("mass", Decimal("0.45359237")), "oz_av": ("mass", Decimal("0.028349523125")),
    "short_ton": ("mass", Decimal("907.18474")), "long_ton": ("mass", Decimal("1016.0469088")),
    "each": ("count", Decimal(1)),
}
ALIASES = {
    "metre": "m", "meter": "m", "metres": "m", "meters": "m", "lin m": "m", "linear metre": "m", "linear meter": "m",
    "millimetre": "mm", "millimeter": "mm", "inch": "in", "inches": "in", "foot": "ft", "feet": "ft", "lf": "ft",
    "l.f.": "ft", "lin ft": "ft", "linear foot": "ft", "linear feet": "ft", "yard": "yd", "yards": "yd",
    "sqm": "m2", "sq m": "m2", "m²": "m2", "square metre": "m2", "square meter": "m2", "sf": "ft2", "sq ft": "ft2",
    "s.f.": "ft2", "square foot": "ft2", "square feet": "ft2", "sy": "yd2", "sq yd": "yd2", "s.y.": "yd2",
    "square yard": "yd2", "square yards": "yd2",
    "cum": "m3", "cu m": "m3", "m³": "m3", "cubic metre": "m3", "cubic meter": "m3", "cy": "yd3", "cu yd": "yd3",
    "c.y.": "yd3", "cubic yard": "yd3", "cubic yards": "yd3", "cf": "ft3", "cu ft": "ft3", "cubic foot": "ft3",
    "cubic feet": "ft3", "litre": "l", "liter": "l", "litres": "l", "liters": "l", "ltr": "l",
    "kilogram": "kg", "kilograms": "kg", "kgs": "kg", "gram": "g", "grams": "g", "tonne": "t", "tonnes": "t",
    "metric ton": "t", "metric tonne": "t", "lbs": "lb", "pound": "lb", "pounds": "lb",
    "ea": "each", "no": "each", "nr": "each", "nos": "each", "pc": "each", "pcs": "each", "piece": "each",
    "pieces": "each", "unit": "each", "units": "each",
}
# symbols that name more than one unit: never resolved without the document or the Engineer saying which
AMBIGUOUS = {
    "ton": ["t", "short_ton", "long_ton"], "tons": ["t", "short_ton", "long_ton"], "tn": ["t", "short_ton", "long_ton"],
    "mt": ["t", "short_ton", "long_ton"], "oz": ["oz_av", "us_fl_oz"], "ounce": ["oz_av", "us_fl_oz"],
    "ounces": ["oz_av", "us_fl_oz"], "gal": ["us_gal", "imperial gallon"], "gallon": ["us_gal", "imperial gallon"],
    "gallons": ["us_gal", "imperial gallon"],
}


def _norm_unit(u: str) -> str:
    s = re.sub(r"\s+", " ", str(u).strip().lower())
    s = re.sub(r"^(per|/)\s*", "", s).strip(" .")
    return s


def resolve_unit(u: str) -> tuple[str | None, list[str]]:
    """(canonical unit, []) or (None, candidate units) when the symbol is ambiguous or unknown."""
    s = _norm_unit(u)
    if s in UNITS:
        return s, []
    if s in ALIASES:
        return ALIASES[s], []
    if s in AMBIGUOUS:
        return None, AMBIGUOUS[s]
    return None, []


def _rounding(fb: FactBook, obj: dict[str, Any], key: str, field: str, what: str, what_ar: str,
              impact: str = "PRESENTATION") -> Rounding | str | None:
    v = cited(fb, obj, key, field,
              f"How is {what} rounded (decimals and mode), or NONE? (Rounding seen in printed figures is not a rule "
              "until the quotation states it or the Engineer confirms it.)",
              f"كيف يُقرَّب {what_ar} (عدد المنازل والطريقة) أم لا يُقرَّب؟", kind="text", impact=impact,
              why=f"rounding {what} changes the quoted amount")
    if v is None or v == "NONE":
        return v
    gate(isinstance(v, dict) and set(v) == {"decimals", "mode"},
         f"{field} must be \"NONE\" or {{\"decimals\": n, \"mode\": one of {sorted(ROUNDING_MODES)}}}.")
    try:
        return Rounding(int(v["decimals"]), str(v["mode"]))
    except ValueError as exc:
        raise GateError(str(exc)) from None


def _q(r: Any, x: Decimal) -> Decimal:
    return x if r in (None, "NONE") else r.q(x)


def _xl(r: Any, e: str) -> str:
    return e if r in (None, "NONE") else r.xl(e)


def _quantity(fb: FactBook, ln: dict[str, Any], ref: str) -> tuple[Decimal | None, list[Decimal]]:
    """A cited quantity, or the product of cited factors (e.g. 40 CY per month x 12 months)."""
    spec = ln.get("rfq_quantity")
    if isinstance(spec, dict) and "product_of" in spec:
        parts = []
        for i, f in enumerate(spec.get("product_of") or []):
            label = str(f.get("label") or f"factor {i + 1}")
            v = cited(fb, f, "fact", f"lines[{ref}].rfq_quantity.{label}",
                      f"What is '{label}' for the quantity of {ref}, and where is it stated?",
                      f"ما قيمة '{label}' لكمية البند {ref}، وأين وردت؟", impact="DECISIVE")
            if v is not None:
                parts.append(v)
        if len(parts) != len(spec.get("product_of") or []) or not parts:
            return None, parts
        q = Decimal(1)
        for p in parts:
            q *= p
        return q, parts
    v = cited(fb, ln, "rfq_quantity", f"lines[{ref}].rfq_quantity",
              f"What quantity does the RFQ / schedule ask for item {ref}?",
              f"ما الكمية المطلوبة في طلب التسعير للبند {ref}؟", impact="DECISIVE", minimum=Decimal(0))
    return v, [v] if v is not None else []


def _conversion(fb: FactBook, ln: dict[str, Any], ref: str, rfq_u: str, price_u: str,
                findings: list[dict[str, Any]]) -> tuple[Decimal | None, str, Any]:
    """Factor that turns 1 RFQ unit into price-list units, its basis and its source."""
    conv = ln.get("conversion") or {}
    basis = None
    if conv:
        basis = cited(fb, conv, "basis", f"lines[{ref}].conversion.basis",
                      f"Is the {rfq_u} -> {price_u} factor for {ref} a definitional constant or product data "
                      "(datasheet, standard table, the quotation's dosage)?",
                      f"هل معامل التحويل من {rfq_u} إلى {price_u} للبند {ref} ثابت تعريفي أم بيانات منتج؟",
                      kind="enum", choices=["DEFINITIONAL", "PRODUCT_DATA"], impact="DECISIVE")
        if basis == "PRODUCT_DATA":
            f = cited(fb, conv, "factor", f"lines[{ref}].conversion.factor",
                      f"How many {price_u} per {rfq_u} for {ref}, and which datasheet / standard / quotation line states it?",
                      f"كم {price_u} لكل {rfq_u} للبند {ref}، وأي مستند ينص على ذلك؟", impact="DECISIVE",
                      minimum=Decimal(0))
            return f, "PRODUCT_DATA", fact_source(conv, "factor")
    if _norm_unit(rfq_u) == _norm_unit(price_u):
        return Decimal(1), "SAME_UNIT", None
    a, ca = resolve_unit(rfq_u)
    b, cb = resolve_unit(price_u)
    for u, canon, cands in ((rfq_u, a, ca), (price_u, b, cb)):
        if canon is None:
            key = "rfq_unit_meaning" if u is rfq_u else "price_unit_meaning"
            meaning = cited(fb, ln, key, f"lines[{ref}].{key}",
                            f"'{u}' in item {ref} can mean {', '.join(cands) if cands else 'a unit CharterQS has no '}"
                            f"{'' if cands else 'definitional constant for'}. Which unit does the document mean?",
                            f"الوحدة '{u}' في البند {ref} تحتمل أكثر من معنى. ما الوحدة المقصودة في المستند؟",
                            kind="enum", choices=[c for c in cands if c in UNITS] or sorted(UNITS), impact="DECISIVE")
            if meaning is None:
                return None, "UNRESOLVED", None
            if u is rfq_u:
                a = meaning
            else:
                b = meaning
    da, sa = UNITS[a]  # type: ignore[index]
    db, sb = UNITS[b]  # type: ignore[index]
    if da != db:
        cited(fb, conv, "factor", f"lines[{ref}].conversion.factor",
              f"{ref}: the RFQ unit ({rfq_u}, {da}) and the price unit ({price_u}, {db}) measure different things. "
              f"How many {price_u} per {rfq_u}, and which datasheet / standard / quotation line states it?",
              f"البند {ref}: وحدة الطلب ({rfq_u}) ووحدة السعر ({price_u}) تقيسان كميتين مختلفتين. كم {price_u} لكل "
              f"{rfq_u}، وأي مستند ينص على ذلك؟", impact="DECISIVE")
        return None, "NEEDS_PRODUCT_DATA", None
    factor = sa / sb
    if basis == "DEFINITIONAL":
        given = cited(fb, conv, "factor", f"lines[{ref}].conversion.factor", f"Factor {rfq_u} -> {price_u} for {ref}?",
                      f"معامل التحويل للبند {ref}؟", impact="DECISIVE")
        if given is not None and given != factor:
            q = Question(f"lines[{ref}].conversion.factor", "a stated factor contradicts the exact definitional constant",
                         f"{ref}: the factor given ({given} {price_u} per {rfq_u}) differs from the exact definitional "
                         f"constant ({factor}). Which governs?",
                         f"البند {ref}: معامل التحويل المعطى ({given}) يخالف الثابت التعريفي الدقيق ({factor}). أيهما المعتمد؟",
                         [{"value": str(given), "source": fact_source(conv, "factor")},
                          {"value": str(factor), "source": DEF_SOURCE}], "DECISIVE")
            fb.missing.append({"field": q.field, "reason": "stated factor contradicts the definitional constant",
                               "question": q.as_dict()})
            return None, "CONFLICT", None
    fb.used.append({"field": f"lines[{ref}].conversion ({a} -> {b})", "value": str(factor), "source": DEF_SOURCE})
    findings.append({"line": ref, "conversion": f"1 {a} = {factor} {b}", "basis": "DEFINITIONAL"})
    return factor, "DEFINITIONAL", DEF_SOURCE


# ICC Incoterms: the allocation each rule makes by its own articles. Offered to the Engineer as a cited OPTION in one
# confirmation table, never applied on its own: the parties (and the quotation's wording) may vary it.
_C_UNLOAD = "BUYER_UNLESS_IN_SELLERS_CONTRACT_OF_CARRIAGE"
_INCOTERMS: dict[str, dict[str, tuple[str, str, str, str, str, str]]] = {
    # term: (main_carriage, insurance, export_clearance, import_clearance, unloading_at_destination, risk_transfer_point)
    "EXW": ("BUYER", "NO_OBLIGATION", "BUYER", "BUYER", "BUYER", "placed at the buyer's disposal at the named place, not loaded"),
    "FCA": ("BUYER", "NO_OBLIGATION", "SELLER", "BUYER", "BUYER", "delivered to the buyer's carrier at the named place"),
    "CPT": ("SELLER", "NO_OBLIGATION", "SELLER", "BUYER", _C_UNLOAD, "handed over to the first carrier"),
    "CIP": ("SELLER", "SELLER", "SELLER", "BUYER", _C_UNLOAD, "handed over to the first carrier"),
    "DAP": ("SELLER", "NO_OBLIGATION", "SELLER", "BUYER", _C_UNLOAD, "placed at the buyer's disposal at the named place of destination, ready for unloading"),
    "DPU": ("SELLER", "NO_OBLIGATION", "SELLER", "BUYER", "SELLER", "unloaded at the named place of destination"),
    "DAT": ("SELLER", "NO_OBLIGATION", "SELLER", "BUYER", "SELLER", "unloaded at the named terminal"),
    "DDP": ("SELLER", "NO_OBLIGATION", "SELLER", "SELLER", _C_UNLOAD, "placed at the buyer's disposal at the named place of destination, cleared for import, ready for unloading"),
    "FAS": ("BUYER", "NO_OBLIGATION", "SELLER", "BUYER", "BUYER", "placed alongside the ship at the named port of shipment"),
    "FOB": ("BUYER", "NO_OBLIGATION", "SELLER", "BUYER", "BUYER", "on board the vessel at the named port of shipment"),
    "CFR": ("SELLER", "NO_OBLIGATION", "SELLER", "BUYER", _C_UNLOAD, "on board the vessel at the port of shipment"),
    "CIF": ("SELLER", "SELLER", "SELLER", "BUYER", _C_UNLOAD, "on board the vessel at the port of shipment"),
}
_EDITION = {"INCOTERMS_2020": ("ICC Incoterms 2020", "A2/A3 delivery and risk, A4 carriage, A5 insurance, A7/B7 export "
                               "and import clearance, A9/B9 allocation of costs", {"DAT"}),
            "INCOTERMS_2010": ("ICC Incoterms 2010", "A4/A5 delivery and risk, A3 carriage and insurance, A2/B2 licences "
                               "and clearance, A6/B6 allocation of costs", {"DPU"})}
RESP_KEYS = ("main_carriage", "insurance", "export_clearance", "import_clearance", "unloading_at_destination",
             "risk_transfer_point")
RESP_VALUES = {"SELLER", "BUYER", "NOT_APPLICABLE", "NO_OBLIGATION", _C_UNLOAD}


def _incoterms_proposal(rule_set: Any, term: Any) -> dict[str, Any] | None:
    if rule_set not in _EDITION or not term:
        return None
    code = str(term).strip().split()[0].upper().rstrip(".,")
    title, articles, excluded = _EDITION[rule_set]
    if code not in _INCOTERMS or code in excluded:
        return None
    return {"value": dict(zip(RESP_KEYS, _INCOTERMS[code])),
            "source": {"type": "document", "file": title, "locator": f"{code}: {articles}"}}


def _responsibilities(fb: FactBook, dt: dict[str, Any], rule_set: Any, term: Any, place: Any,
                      flags: list[dict[str, Any]]) -> dict[str, Any] | None:
    """All delivery responsibilities as ONE cited matrix: one confirmation question (a table), not six."""
    prop = _incoterms_proposal(rule_set, term)
    rows = "\n".join(f"| {k} | {prop['value'][k] if prop else '?'} |" for k in RESP_KEYS)
    resp = cited(fb, dt, "responsibilities", "terms.delivery_term.responsibilities",
                 f"Confirm who bears each delivery responsibility under '{term}' ({rule_set}) at '{place}'. Answer the "
                 "whole table at once (SELLER / BUYER / NO_OBLIGATION / NOT_APPLICABLE / "
                 f"{_C_UNLOAD}; risk point in words), citing the quotation's own wording where it varies the rule:\n"
                 f"| responsibility | {'rule allocation ' + prop['source']['locator'] if prop else 'value'} |\n|---|---|\n"
                 + rows,
                 f"أكّد من يتحمل كل مسؤولية تسليم وفق '{term}' ({rule_set}) في '{place}' في جدول واحد، مع الإشارة إلى "
                 "نص العرض حيث يغيّر القاعدة.", kind="text", impact="MATERIAL",
                 why="carriage, insurance, clearance, unloading and the risk point decide what the price includes",
                 candidates=[prop] if prop else None)
    if resp is None:
        return None
    gate(isinstance(resp, dict) and set(RESP_KEYS) <= set(resp),
         f"terms.delivery_term.responsibilities must give all of {RESP_KEYS}.")
    bad = [k for k in RESP_KEYS[:-1] if resp[k] not in RESP_VALUES]
    gate(not bad, f"responsibilities {bad} must each be one of {sorted(RESP_VALUES)}.")
    if prop:
        diff = [k for k in RESP_KEYS[:-1] if resp[k] != prop["value"][k]]
        if diff:
            flags.append({"flag": "DELIVERY_TERM_ALLOCATION_VARIES_RULE", "subject": str(term),
                          "detail": "; ".join(f"{k}: {resp[k]} (rule: {prop['value'][k]})" for k in diff),
                          "source": fact_source(dt, "responsibilities")})
    for k, st in (dt.get("quotation_wording") or {}).items():
        gate(k in RESP_KEYS, f"terms.delivery_term.quotation_wording key '{k}' is not one of {RESP_KEYS}.")
        said = cited(fb, dt.get("quotation_wording") or {}, k, f"terms.delivery_term.quotation_wording.{k}",
                     f"What does the quotation itself say about {k.replace('_', ' ')}?",
                     f"ماذا يقول العرض نفسه عن {k}؟", kind="text", impact="MATERIAL")
        if said is not None and k != "risk_transfer_point" and said != resp[k]:
            flags.append({"flag": "QUOTATION_WORDING_CONTRADICTS_DELIVERY_ALLOCATION", "subject": k,
                          "detail": f"the quotation says {said}; the confirmed allocation is {resp[k]}",
                          "source": fact_source(dt.get("quotation_wording") or {}, k)})
    return resp


def _lead(fb: FactBook, ln: dict[str, Any], ref: str) -> dict[str, Any] | None:
    lt = ln.get("lead_time")
    if lt is None:
        return None
    n = cited(fb, lt, "value", f"lines[{ref}].lead_time.value", f"What lead time does the supplier state for {ref}?",
              f"ما مدة التوريد التي يذكرها المورد للبند {ref}؟", kind="int", impact="MATERIAL", minimum=Decimal(0))
    unit = cited(fb, lt, "unit", f"lines[{ref}].lead_time.unit",
                 f"Is the {ref} lead time in calendar days, weeks or working days?",
                 f"هل مدة توريد البند {ref} بالأيام التقويمية أم بالأسابيع أم بأيام العمل؟", kind="enum",
                 choices=["CALENDAR_DAYS", "WEEKS", "WORKING_DAYS"], impact="MATERIAL")
    cited(fb, lt, "from", f"lines[{ref}].lead_time.from", f"From which event does the {ref} lead time run "
          "(order, approved submittal, advance payment)?", f"من أي حدث تُحتسب مدة توريد البند {ref}؟",
          kind="text", impact="MATERIAL")
    if n is None or unit is None:
        return None
    return {"n": n, "unit": unit, "spec": lt}


def compute(cfg: dict[str, Any], ctx: Ctx | None = None) -> dict[str, Any]:
    """Read every fact, compute every line, total, tax and flag the cited facts allow; a pending fact leaves its
    figures blank (PENDING) and is asked - nothing is filled in."""
    ctx = ctx or Ctx()
    fb = FactBook(cfg)
    flags, findings = ctx.flags, ctx.findings
    quo = cfg.get("quotation") or {}
    rfq = cfg.get("rfq") or {}
    cur = cited(fb, quo, "currency", "quotation.currency", "In which currency is the quotation priced?",
                "بأي عملة سُعّر عرض المورد؟", kind="text", impact="DECISIVE")
    dp = cited(fb, quo, "currency_decimals", "quotation.currency_decimals",
               "How many decimal places does the quotation currency use?", "كم منزلة عشرية لعملة العرض؟",
               kind="int", minimum=Decimal(0), maximum=Decimal(4), impact="PRESENTATION")
    qdate = cited(fb, quo, "quote_date", "quotation.quote_date", "What date is the quotation dated?",
                  "ما تاريخ عرض السعر؟", kind="text", impact="MATERIAL")
    rfq_cur = cited(fb, rfq, "currency", "rfq.currency", "In which currency must the buyer's RFQ be priced?",
                    "بأي عملة يطلب المشتري التسعير؟", kind="text", impact="DECISIVE")
    req_valid = cited(fb, rfq, "required_price_validity_until", "rfq.required_price_validity_until",
                      "Until what date must the prices stay valid for the buyer?",
                      "حتى أي تاريخ يجب أن تبقى الأسعار سارية للمشتري؟", kind="text",
                      impact="DECISIVE") if "required_price_validity_until" in rfq else None
    order_date = cited(fb, rfq, "order_date", "rfq.order_date", "On what date will the order be placed?",
                       "في أي تاريخ سيصدر أمر الشراء؟", kind="text", impact="MATERIAL") if "order_date" in rfq else None
    q_expiry = None
    every_line_dated = bool(cfg.get("lines")) and all("expiry_date" in (ln or {}) for ln in cfg.get("lines") or [])
    if "validity_days" not in quo and ("expiry_date" in quo or not every_line_dated):
        q_expiry = cited(fb, quo, "expiry_date", "quotation.expiry_date",
                         "Until what date is the quotation valid (expiry date, or validity days from the quote date)?",
                         "حتى أي تاريخ يسري عرض السعر؟", kind="text", impact="DECISIVE")
    elif "validity_days" in quo:
        vd = cited(fb, quo, "validity_days", "quotation.validity_days", "For how many days is the quotation valid?",
                   "كم يومًا يسري عرض السعر؟", kind="int", impact="DECISIVE", minimum=Decimal(0))
        if vd is not None and qdate is not None:
            q_expiry = (parse_date(qdate, "quote_date") + timedelta(days=vd)).isoformat()

    terms = cfg.get("terms") or {}
    dt = terms.get("delivery_term") or {}
    rule_set = cited(fb, dt, "rule_set", "terms.delivery_term.rule_set",
                     "Which rule set defines the quoted delivery term: INCOTERMS_2020, INCOTERMS_2010, UCC (US Uniform "
                     "Commercial Code F.O.B.), DELIVERED_TO_SITE (supplier's own delivery wording) or OTHER? 'FOB' alone "
                     "means different things under Incoterms and the UCC.",
                     "ما مرجعية شرط التسليم المذكور: إنكوترمز 2020 أم 2010 أم القانون التجاري الأمريكي أم التسليم للموقع؟",
                     kind="enum", choices=["INCOTERMS_2020", "INCOTERMS_2010", "UCC", "DELIVERED_TO_SITE", "OTHER"],
                     impact="DECISIVE")
    term = cited(fb, dt, "term", "terms.delivery_term.term", "What delivery term does the quotation state?",
                 "ما شرط التسليم الوارد في العرض؟", kind="text", impact="DECISIVE")
    place = cited(fb, dt, "named_place", "terms.delivery_term.named_place",
                  "What named place / point does the delivery term name?", "ما المكان المسمى في شرط التسليم؟",
                  kind="text", impact="DECISIVE")
    resp = _responsibilities(fb, dt, rule_set, term, place, flags) if rule_set and term else None
    pay = cited(fb, terms, "payment_terms", "terms.payment_terms", "What payment terms does the quotation state?",
                "ما شروط الدفع الواردة في العرض؟", kind="text", impact="MATERIAL")
    price_basis = cited(fb, terms, "price_basis", "terms.price_basis",
                        "Is the quoted price FIRM, SUBJECT_TO_ESCALATION_CLAUSE (an index formula) or "
                        "SUBJECT_TO_CHANGE_WITHOUT_NOTICE?", "هل السعر ثابت أم خاضع لمعادلة تعديل أم قابل للتغيير دون إشعار؟",
                        kind="enum", choices=["FIRM", "SUBJECT_TO_ESCALATION_CLAUSE", "SUBJECT_TO_CHANGE_WITHOUT_NOTICE"],
                        impact="DECISIVE")
    req_term = cited(fb, rfq, "required_delivery_term", "rfq.required_delivery_term",
                     "Which delivery term does the RFQ require?", "ما شرط التسليم المطلوب في طلب التسعير؟",
                     kind="text", impact="DECISIVE") if "required_delivery_term" in rfq else None

    raw_lines = cfg.get("lines") or []
    gate(bool(raw_lines), "the quotation has no lines.")
    refs = [str(ln.get("ref") or "") for ln in raw_lines]
    gate(all(refs) and len(set(refs)) == len(refs), "every line needs a unique 'ref'.")
    lines_out: list[dict[str, Any]] = []
    for ln in raw_lines:
        ref = str(ln["ref"])
        qty, qparts = _quantity(fb, ln, ref)
        rfq_u = cited(fb, ln, "rfq_unit", f"lines[{ref}].rfq_unit", f"In which unit does the RFQ measure {ref}?",
                      f"ما وحدة القياس في طلب التسعير للبند {ref}؟", kind="text", impact="DECISIVE")
        price_u = cited(fb, ln, "price_unit", f"lines[{ref}].price_unit",
                        f"Per which unit is the supplier's price for {ref} stated?", f"ما وحدة سعر المورد للبند {ref}؟",
                        kind="text", impact="DECISIVE")
        price = cited(fb, ln, "unit_price", f"lines[{ref}].unit_price",
                      f"What unit price does the price list / quotation give for {ref}?",
                      f"ما سعر الوحدة في قائمة الأسعار أو العرض للبند {ref}؟", impact="DECISIVE", minimum=Decimal(0))
        disc = cited(fb, ln, "discount_pct", f"lines[{ref}].discount_pct",
                     f"What discount (percent) does the quotation give on {ref}?",
                     f"ما نسبة الخصم في العرض على البند {ref}؟", kind="percent",
                     impact="MATERIAL") if "discount_pct" in ln else Decimal(0)
        pack = cited(fb, ln, "pack_size", f"lines[{ref}].pack_size", f"In what pack size is {ref} sold?",
                     f"ما حجم العبوة التي يباع بها البند {ref}؟", impact="MATERIAL",
                     minimum=Decimal(0)) if "pack_size" in ln else None
        rnd = _rounding(fb, ln, "rounding", f"lines[{ref}].rounding", f"the {ref} line amount", f"مبلغ البند {ref}")
        factor, basis, fsrc = (None, "UNRESOLVED", None)
        if rfq_u is not None and price_u is not None:
            factor, basis, fsrc = _conversion(fb, ln, ref, str(rfq_u), str(price_u), findings)
        taxable = cited(fb, ln, "taxable", f"lines[{ref}].taxable", f"Is {ref} taxable?", f"هل البند {ref} خاضع للضريبة؟",
                        kind="bool", impact="MATERIAL") if "taxable" in ln else True
        lines_out.append({"ref": ref, "description": str(ln.get("description") or ""), "qty": qty, "qparts": qparts,
                          "rfq_unit": rfq_u, "price_unit": price_u, "price": price, "disc": disc, "pack": pack,
                          "rnd": rnd, "factor": factor, "basis": basis, "fsrc": fsrc, "lead": _lead(fb, ln, ref),
                          "ros": cited(fb, ln, "required_on_site", f"lines[{ref}].required_on_site",
                                       f"On what date must {ref} be on site (programme / RFQ)?",
                                       f"في أي تاريخ يجب أن يصل البند {ref} للموقع؟", kind="text",
                                       impact="MATERIAL") if "required_on_site" in ln else None,
                          "expiry": cited(fb, ln, "expiry_date", f"lines[{ref}].expiry_date",
                                          f"Until what date is the {ref} price valid?", f"حتى أي تاريخ يسري سعر البند {ref}؟",
                                          kind="text", impact="DECISIVE") if "expiry_date" in ln else q_expiry,
                          "taxable": taxable, "source": ln.get("source"), "pack_pending": "pack_size" in ln and pack is None,
                          "printed_qty": ln.get("printed_price_quantity"), "printed_tax": ln.get("printed_tax") or {}})

    charges = []
    for ch in cfg.get("charges") or []:
        name = str(ch.get("name") or "")
        gate(bool(name), "every charge needs a 'name'.")
        amt = cited(fb, ch, "amount", f"charges[{name}].amount", f"What amount does the quotation state for '{name}'?",
                    f"ما المبلغ الوارد في العرض للبند '{name}'؟", impact="MATERIAL")
        charges.append({"name": name, "amount": amt, "source": fact_source(ch, "amount")})
    taxes = []
    for tx in cfg.get("taxes") or []:
        name = str(tx.get("name") or "")
        gate(bool(name), "every tax needs a 'name'.")
        rate = cited(fb, tx, "rate_pct", f"taxes[{name}].rate_pct", f"What '{name}' rate applies, and where is it stated?",
                     f"ما نسبة '{name}' المطبقة، وأين وردت؟", kind="percent", impact="MATERIAL")
        base = cited(fb, tx, "base", f"taxes[{name}].base",
                     f"How is '{name}' charged: on the lines total (LINES), on lines plus charges (LINES_AND_CHARGES), "
                     "line by line, each line's tax computed and rounded on its own (EACH_LINE / "
                     "EACH_LINE_AND_CHARGE), or per unit, rounded per unit and multiplied by the quantity (EACH_UNIT)? "
                     "Cite where the document states it (a base reverse-engineered from a printed tax figure is not a "
                     "Fact).",
                     f"كيف تُحتسب '{name}': على إجمالي البنود، أم البنود والرسوم، أم لكل بند على حدة؟", kind="enum",
                     choices=["LINES", "LINES_AND_CHARGES", "EACH_LINE", "EACH_LINE_AND_CHARGE", "EACH_UNIT"],
                     impact="MATERIAL")
        trnd = _rounding(fb, tx, "rounding", f"taxes[{name}].rounding", f"the '{name}' amount", f"مبلغ '{name}'")
        taxes.append({"name": name, "rate": rate, "base": base, "rnd": trnd, "printed": tx.get("printed_amount")})

    fx = None
    if cur is not None and rfq_cur is not None and str(cur).strip().upper() != str(rfq_cur).strip().upper():
        fxc = cfg.get("fx") or {}
        rate = cited(fb, fxc, "rfq_per_quote", "fx.rfq_per_quote",
                     f"What exchange rate ({rfq_cur} per 1 {cur}) applies, from which published source and date?",
                     f"ما سعر الصرف ({rfq_cur} لكل 1 {cur}) المعتمد، ومن أي مصدر منشور وبأي تاريخ؟", impact="DECISIVE",
                     minimum=Decimal(0))
        cited(fb, fxc, "rate_date", "fx.rate_date", "On which date is that exchange rate taken?",
              "في أي تاريخ يؤخذ سعر الصرف؟", kind="text", impact="MATERIAL")
        frnd = _rounding(fb, fxc, "rounding", "fx.rounding", f"the {rfq_cur} total", f"الإجمالي بعملة {rfq_cur}")
        fx = {"rate": rate, "rnd": frnd}

    # ---- commercial flags: need only the facts they name ----
    for L in lines_out:
        if req_valid and L["expiry"] and parse_date(L["expiry"], f"{L['ref']} expiry") < parse_date(req_valid, "required validity"):
            flags.append({"flag": "VALIDITY_SHORTER_THAN_REQUIRED", "subject": L["ref"],
                          "detail": f"price valid until {L['expiry']}, buyer needs it until {req_valid}"})
    if price_basis is not None and price_basis != "FIRM":
        flags.append({"flag": "PRICE_NOT_FIRM", "subject": "terms.price_basis", "detail": str(price_basis),
                      "source": fact_source(terms, "price_basis")})
    if req_term is not None and term is not None and str(req_term).strip().upper() != f"{term} {place}".strip().upper() \
            and str(req_term).strip().upper() != str(term).strip().upper():
        flags.append({"flag": "DELIVERY_TERM_DIFFERS_FROM_RFQ", "subject": "terms.delivery_term",
                      "detail": f"RFQ requires '{req_term}', quotation offers '{term}' ({rule_set}) at '{place}'"})
    cals: dict[str, dict[str, Any]] = {}
    for L in lines_out:
        lead = L["lead"]
        L["arrival"] = L["lead_cal"] = None
        if lead is None or not order_date or not L["ros"]:
            continue
        od = parse_date(order_date, "order_date")
        if lead["unit"] == "WORKING_DAYS":
            cname = cited(fb, lead["spec"], "calendar", f"lines[{L['ref']}].lead_time.calendar",
                          f"{L['ref']}: the supplier states {lead['n']} working days. On which working calendar (the "
                          "supplier's, cited) are they counted?", f"البند {L['ref']}: وفق أي تقويم عمل تُعد أيام التوريد؟",
                          kind="text", impact="MATERIAL")
            if cname is None:
                continue
            cal = cals.get(str(cname)) or read_calendar(fb, cfg.get("calendars"), str(cname), f"lines[{L['ref']}]")
            if cal is None:
                continue
            cals[str(cname)] = cal
            try:
                arrive = wd_add(od, lead["n"], cal)
            except CalendarGap as gap:
                ask_calendar_gap(fb, gap)
                continue
            L["lead_cal"] = cal
        else:
            arrive = od + timedelta(days=lead["n"] * (7 if lead["unit"] == "WEEKS" else 1))
        L["arrival"] = arrive.isoformat()
        if arrive > parse_date(L["ros"], f"{L['ref']} required_on_site"):
            flags.append({"flag": "LEAD_TIME_MISSES_REQUIRED_DATE", "subject": L["ref"],
                          "detail": f"order {order_date} + {lead['n']} {lead['unit'].lower()} = {arrive}, required on "
                                    f"site {L['ros']}"})

    # ---- arithmetic: every line whose facts are known; PENDING (blank) otherwise ----
    for L in lines_out:
        L["price_qty"] = L["order_qty"] = L["amount"] = None
        if L["qty"] is None or L["factor"] is None:
            continue
        L["price_qty"] = L["order_qty"] = L["qty"] * L["factor"]
        if L["printed_qty"] is not None:
            printed_check(fb, cfg, f"line.{L['ref']}.price_quantity", f"{L['ref']} quantity in price units",
                          L["price_qty"], L["printed_qty"], findings,
                          inputs_note=f"{L['qty']} {L['rfq_unit']} x {L['factor']}")
        if L["pack_pending"]:
            continue
        if L["pack"]:
            packs = (L["price_qty"] / L["pack"]).to_integral_value(rounding="ROUND_CEILING")
            L["order_qty"] = packs * L["pack"]
            if L["order_qty"] != L["price_qty"]:
                flags.append({"flag": "ROUNDED_UP_TO_PACK", "subject": L["ref"],
                              "detail": f"{L['price_qty']} {L['price_unit']} ordered as {L['order_qty']} (pack {L['pack']})"})
        if L["price"] is None or L["disc"] is None:
            continue
        raw_amt = L["order_qty"] * L["price"] * (1 - L["disc"] / 100)
        if L["rnd"] is None:
            ctx.partial[f"{L['ref']} amount (before the pending rounding answer)"] = raw_amt
            continue
        L["amount"] = _q(L["rnd"], raw_amt)
    printed = cfg.get("printed") or {}
    for L in lines_out:
        pl = (printed.get("lines") or {}).get(L["ref"])
        if pl is not None and L["amount"] is not None:
            printed_check(fb, cfg, f"line.{L['ref']}.amount", f"{L['ref']} amount", L["amount"], pl, findings,
                          inputs_note=f"{L['order_qty']} x {L['price']}", exact=L["rnd"] != "NONE")
    lines_done = all(L["amount"] is not None for L in lines_out)
    lines_total = sum((L["amount"] for L in lines_out), Decimal(0)) if lines_done else None
    charges_total = sum((c["amount"] for c in charges), Decimal(0)) if all(c["amount"] is not None for c in charges) else None
    if lines_total is not None and "lines_total" in printed:
        printed_check(fb, cfg, "lines_total", "Printed lines total", lines_total, printed["lines_total"], findings,
                      inputs_note=f"sum of {len(lines_out)} line amounts")
        pls = [(printed.get("lines") or {}).get(L["ref"]) for L in lines_out]
        if all(isinstance(p, dict) for p in pls):
            printed_parts_check(fb, cfg, "lines_total", "Printed lines total vs its printed lines", pls,
                                printed["lines_total"], findings)
    for t in taxes:
        t["amount"] = t["base_amount"] = None
        if t["rate"] is None or t["base"] is None or t["rnd"] is None:
            continue
        if t["base"] == "EACH_UNIT":
            items = [(L, L["printed_tax"].get(t["name"])) for L in lines_out if L["taxable"]]
            if any(L["amount"] is None for L, _ in items):
                continue
            t["per_item"], t["per_unit"] = {}, {}
            for L, ptax in items:
                unit_net = L["price"] * (1 - L["disc"] / 100)
                t["per_unit"][L["ref"]] = _q(t["rnd"], unit_net * t["rate"] / 100)
                v = t["per_unit"][L["ref"]] * L["order_qty"]
                t["per_item"][L["ref"]] = v
                if ptax is not None:
                    printed_check(fb, cfg, f"tax.{t['name']}.{L['ref']}", f"{t['name']} on {L['ref']}", v, ptax,
                                  findings, inputs_note=f"round({unit_net} x {t['rate']}%) x {L['order_qty']}",
                                  exact=t["rnd"] != "NONE")
            t["base_amount"] = sum((L["amount"] for L, _ in items), Decimal(0))
            t["amount"] = sum(t["per_item"].values(), Decimal(0))
        elif t["base"] in ("EACH_LINE", "EACH_LINE_AND_CHARGE"):
            items = [(L["ref"], L["amount"], L["printed_tax"].get(t["name"])) for L in lines_out if L["taxable"]]
            if t["base"] == "EACH_LINE_AND_CHARGE":
                items += [(f"charge {c['name']}", c["amount"], None) for c in charges]
            if any(a is None for _, a, _ in items):
                continue
            t["per_item"] = {}
            for ref, amt, ptax in items:
                v = _q(t["rnd"], amt * t["rate"] / 100)
                t["per_item"][ref] = v
                if ptax is not None:
                    printed_check(fb, cfg, f"tax.{t['name']}.{ref}", f"{t['name']} on {ref}", v, ptax, findings,
                                  inputs_note=f"{amt} x {t['rate']}%", exact=t["rnd"] != "NONE")
            t["base_amount"] = sum((a for _, a, _ in items), Decimal(0))
            t["amount"] = sum(t["per_item"].values(), Decimal(0))
        else:
            if lines_total is None or (t["base"] == "LINES_AND_CHARGES" and charges_total is None):
                continue
            t["base_amount"] = lines_total + (charges_total if t["base"] == "LINES_AND_CHARGES" else 0)
            t["amount"] = _q(t["rnd"], t["base_amount"] * t["rate"] / 100)
        if t["printed"] is not None:
            printed_check(fb, cfg, f"tax.{t['name']}", f"{t['name']} amount", t["amount"], t["printed"], findings,
                          inputs_note=f"{t['base']} {t['base_amount']} x {t['rate']}%")
    taxes_total = sum((t["amount"] for t in taxes), Decimal(0)) if all(t["amount"] is not None for t in taxes) else None
    grand = lines_total + charges_total + taxes_total if None not in (lines_total, charges_total, taxes_total) else None
    pt = printed.get("total")
    if isinstance(pt, dict) and ("value" in pt or "statements" in pt):
        inc = pt.get("includes") or ["LINES", "CHARGES", "TAXES"]
        gate(set(inc) <= {"LINES", "CHARGES", "TAXES"}, "printed.total.includes must list LINES / CHARGES / TAXES.")
        parts = {"LINES": lines_total, "CHARGES": charges_total, "TAXES": taxes_total}
        if all(parts[k] is not None for k in inc):
            computed = sum((parts[k] for k in inc), Decimal(0))
            pv = dec(pt.get("value"))
            note = " + ".join(f"{k} {parts[k]}" for k in inc)
            if pv is not None and pv != computed and None not in parts.values():
                combos = [c for c in (["LINES"], ["LINES", "CHARGES"], ["LINES", "TAXES"], ["LINES", "CHARGES", "TAXES"])
                          if sum((parts[k] for k in c), Decimal(0)) == pv]
                if combos:
                    flags.append({"flag": "PRINTED_TOTAL_LABEL_CONTRADICTS_FIGURE", "subject": "printed total",
                                  "detail": f"label says it includes {inc}, but {pv} equals {' + '.join(combos[0])}",
                                  "source": pt.get("source")})
                    note += f"; the printed figure equals {' + '.join(combos[0])} instead, which contradicts its label"
            printed_check(fb, cfg, "total", f"Printed total (label: {' + '.join(inc)})", computed, pt, findings,
                          inputs_note=note)
    rfq_total = None
    if fx is not None and grand is not None and fx["rate"] is not None and fx["rnd"] is not None:
        rfq_total = _q(fx["rnd"], grand * fx["rate"])
    for k, v in (("lines_total", lines_total), ("charges_total", charges_total), ("taxes_total", taxes_total)):
        if v is not None:
            ctx.partial[k] = v
    res = {"fb": fb, "flags": flags, "findings": findings, "currency": cur, "dp": dp, "rfq_currency": rfq_cur,
           "lines": lines_out, "charges": charges, "taxes": taxes, "lines_total": lines_total,
           "charges_total": charges_total, "taxes_total": taxes_total, "grand": grand, "fx": fx,
           "rfq_total": rfq_total, "calendars": cals,
           "terms": {"rule_set": rule_set, "term": term, "named_place": place, "responsibilities": resp,
                     "payment_terms": pay, "price_basis": price_basis, "quotation_expiry": q_expiry,
                     "quote_date": qdate}}
    ctx.result = res
    fb.require_complete()
    return res


PENDING = "PENDING"


def _f(v: Any) -> Any:
    return float(v) if isinstance(v, Decimal) else v


def write_workbook(out: Path, r: dict[str, Any], pending: list[dict[str, Any]] | None = None
                   ) -> list[tuple[str, str, Decimal]]:
    """Live-formula quotation. With `pending` (a PROVISIONAL run) every figure that waits for an answer is left
    blank and marked PENDING - never filled - and a 'Pending' sheet lists the questions."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Quotation"
    line_taxes = [t for t in r["taxes"] if t["base"] in ("EACH_LINE", "EACH_LINE_AND_CHARGE", "EACH_UNIT")]
    hdr = ["Ref", "Description", "RFQ qty", "RFQ unit", "Factor (price units per RFQ unit)", "Price unit",
           "Qty in price units", "Pack size", "Qty ordered", "Unit price", "Discount %", f"Amount ({r['currency']})",
           "Conversion basis", "Valid until", "Citation"] + [f"Tax {t['name']} ({t['rate']}%)" for t in line_taxes]
    ws.append(hdr)
    style_header(ws, len(hdr), ROLE)
    exp: list[tuple[str, str, Decimal]] = []
    tax_col = {t["name"]: 16 + i for i, t in enumerate(line_taxes)}
    for L in r["lines"]:
        n = ws.max_row + 1
        qty_cell: Any = _f(L["qty"]) if len(L["qparts"]) <= 1 else "=" + "*".join(str(p) for p in L["qparts"])
        done = L["amount"] is not None
        ws.append([L["ref"], L["description"], qty_cell if L["qty"] is not None else PENDING, L["rfq_unit"],
                   _f(L["factor"]) if L["factor"] is not None else PENDING, L["price_unit"],
                   f"=C{n}*E{n}" if L["price_qty"] is not None else PENDING, _f(L["pack"]) if L["pack"] else None,
                   (f"=ROUNDUP(G{n}/H{n},0)*H{n}" if L["pack"] else f"=G{n}") if L["order_qty"] is not None else PENDING,
                   _f(L["price"]) if L["price"] is not None else PENDING, _f(L["disc"]),
                   "=" + _xl(L["rnd"], f"I{n}*J{n}*(1-K{n}/100)") if done else PENDING, L["basis"], L["expiry"] or "",
                   src_text(L["source"]) if L["source"] else ""])
        for c in (3, 5, 8, 10, 11):
            mark_input(ws.cell(n, c))
        if L["qty"] is not None and L["price_qty"] is not None:
            exp += [("Quotation", f"C{n}", L["qty"]), ("Quotation", f"G{n}", L["price_qty"]),
                    ("Quotation", f"I{n}", L["order_qty"])]
        if done:
            exp.append(("Quotation", f"L{n}", L["amount"]))
        for t in line_taxes:
            c = tax_col[t["name"]]
            if t.get("per_item") and L["ref"] in t["per_item"] and t["base"] == "EACH_UNIT":
                ws.cell(n, c).value = "=" + _xl(t["rnd"], f"J{n}*(1-K{n}/100)*{t['rate']}/100") + f"*I{n}"
                exp.append(("Quotation", f"{ws.cell(n, c).column_letter}{n}", t["per_item"][L["ref"]]))
            elif t.get("per_item") and L["ref"] in t["per_item"]:
                ws.cell(n, c).value = "=" + _xl(t["rnd"], f"L{n}*{t['rate']}/100")
                exp.append(("Quotation", f"{ws.cell(n, c).column_letter}{n}", t["per_item"][L["ref"]]))
            elif L["taxable"]:
                ws.cell(n, c).value = PENDING
    last = ws.max_row
    ws.append([])
    lines_done = r["lines_total"] is not None
    ws.append(["", "Lines total"] + [None] * 9 + [f"=SUM(L2:L{last})" if lines_done else PENDING])
    lt = ws.max_row
    if lines_done:
        exp.append(("Quotation", f"L{lt}", r["lines_total"]))
    ch_rows = []
    for c in r["charges"]:
        ws.append(["", f"Charge: {c['name']}"] + [None] * 9 + [_f(c["amount"]) if c["amount"] is not None else PENDING,
                                                             "", "", src_text(c["source"]) if c["source"] else ""])
        mark_input(ws.cell(ws.max_row, 12))
        ch_rows.append(ws.max_row)
    ch_sum = "+".join(f"L{x}" for x in ch_rows) or "0"
    tax_rows = []
    for t in r["taxes"]:
        n = ws.max_row + 1
        if t["amount"] is None:
            f: Any = PENDING
        elif t["base"] in ("EACH_LINE", "EACH_LINE_AND_CHARGE", "EACH_UNIT"):
            col = ws.cell(1, tax_col[t["name"]]).column_letter
            f = f"=SUM({col}2:{col}{last})"
            if t["base"] == "EACH_LINE_AND_CHARGE":
                f += "".join(f"+{_xl(t['rnd'], f'L{x}*J{n}/100')}" for x in ch_rows)
        else:
            base = f"L{lt}" + (f"+{ch_sum}" if t["base"] == "LINES_AND_CHARGES" and ch_rows else "")
            f = "=" + _xl(t["rnd"], f"({base})*J{n}/100")
        ws.append(["", f"Tax: {t['name']} ({t['base']})"] + [None] * 7 + [_f(t["rate"]), None, f])
        mark_input(ws.cell(n, 10))
        tax_rows.append(n)
        if t["amount"] is not None:
            exp.append(("Quotation", f"L{n}", t["amount"]))
    ws.append(["", "Quotation total"] + [None] * 9 +
              ["=" + "+".join([f"L{lt}"] + [f"L{x}" for x in ch_rows + tax_rows]) if r["grand"] is not None else PENDING])
    gt = ws.max_row
    if r["grand"] is not None:
        exp.append(("Quotation", f"L{gt}", r["grand"]))
    if r["fx"] is not None:
        ws.append(["", f"Exchange rate ({r['rfq_currency']} per {r['currency']})"] + [None] * 7 +
                  [_f(r["fx"]["rate"]) if r["fx"]["rate"] is not None else PENDING])
        mark_input(ws.cell(ws.max_row, 10))
        ws.append(["", f"Quotation total in {r['rfq_currency']}"] + [None] * 9 +
                  ["=" + _xl(r["fx"]["rnd"], f"L{gt}*J{ws.max_row}") if r["rfq_total"] is not None else PENDING])
        if r["rfq_total"] is not None:
            exp.append(("Quotation", f"L{ws.max_row}", r["rfq_total"]))
    auto_fit_columns(ws)
    hol_refs = write_holidays(wb, r.get("calendars") or {}, ROLE)
    tm = wb.create_sheet("Terms")
    tm.append(["Term", "Value", "Formula / citation"])
    style_header(tm, 3, ROLE)
    t = r["terms"]
    for k in ("rule_set", "term", "named_place", "payment_terms", "price_basis", "quote_date", "quotation_expiry"):
        tm.append([k, str(t[k]) if t[k] is not None else PENDING])
    for k in RESP_KEYS:
        tm.append([f"responsibility: {k}", str((t["responsibilities"] or {}).get(k, PENDING))])
    for L in r["lines"]:
        lead = L["lead"]
        if lead is None:
            continue
        tm.append([f"lead time {L['ref']}", f"{lead['n']} {lead['unit']}"])
        if L.get("arrival"):
            tm.append([f"order date ({L['ref']})", parse_date(r["order_date"], "order_date")])
            od = tm.max_row
            tm.cell(od, 2).number_format = "yyyy-mm-dd"
            if L.get("lead_cal"):
                cal = L["lead_cal"]
                expr = xl_wd_add(f"B{od}", str(lead["n"]), cal, hol_refs.get(cal["name"]))
                note = f"working days on calendar '{cal['name']}' ({cal['count_from']})"
            else:
                expr = f"B{od}+{lead['n'] * (7 if lead['unit'] == 'WEEKS' else 1)}"
                note = lead["unit"].lower()
            tm.append([f"arrival ({L['ref']})", "=" + expr, note])
            tm.cell(tm.max_row, 2).number_format = "yyyy-mm-dd"
            exp.append(("Terms", f"B{tm.max_row}", excel_serial(parse_date(L["arrival"], "arrival"))))
    auto_fit_columns(tm)
    write_flags(wb, r["flags"], ROLE)
    write_provenance(wb, r["fb"].ledger(), ROLE)
    if pending:
        pw = wb.create_sheet("Pending", 0)
        pw.append(["PROVISIONAL - figures marked PENDING wait for these answers", "Impact", "Question"])
        style_header(pw, 3, ROLE)
        for m in pending:
            pw.append([m["field"], m["question"].get("impact"), m["question"].get("question_en")])
        auto_fit_columns(pw)
    wb.save(str(out))
    return exp


def _summary(r: dict[str, Any]) -> dict[str, Any]:
    s = lambda v: str(v) if v is not None else PENDING  # noqa: E731
    return {"currency": r["currency"],
            "lines": [{"ref": L["ref"], "rfq_quantity": s(L["qty"]), "factor": s(L["factor"]),
                       "conversion_basis": L["basis"], "quantity_in_price_units": s(L["price_qty"]),
                       "quantity_ordered": s(L["order_qty"]), "unit_price": s(L["price"]), "amount": s(L["amount"]),
                       "valid_until": L["expiry"], "lead_time": f"{L['lead']['n']} {L['lead']['unit']}" if L["lead"] else None,
                       "arrival": L.get("arrival")} for L in r["lines"]],
            "lines_total": s(r["lines_total"]), "charges_total": s(r["charges_total"]),
            "taxes": [{"name": t["name"], "base": t["base"], "base_amount": s(t.get("base_amount")),
                       "amount": s(t.get("amount")), "per_line": {k: str(v) for k, v in (t.get("per_item") or {}).items()}}
                      for t in r["taxes"]],
            "quotation_total": s(r["grand"]), "rfq_currency_total": s(r["rfq_total"]) if r["fx"] else None,
            "terms": r["terms"]}


def main() -> None:
    ap = argparse.ArgumentParser(description="Price a buyer's RFQ from a supplier price list / quotation, fact-gated.")
    ap.add_argument("--config-json")
    ap.add_argument("--out", default="Supplier_Quotation.xlsx")
    args = ap.parse_args()
    if not args.config_json:
        print("[AGENT_SCHEMA_REQUIRED] Write a SupplierQuotationContract (references/quotation-contract.md) and pass "
              "--config-json.", file=sys.stderr)
        sys.exit(4)
    cfg = json.loads(Path(args.config_json).read_text(encoding="utf-8-sig"))
    out = Path(args.out)
    ctx = Ctx()
    try:
        r = compute(cfg, ctx)
    except NeedsEngineer as err:
        prov = None
        if ctx.result is not None:
            ctx.result["order_date"] = (cfg.get("rfq") or {}).get("order_date", {}).get("value") \
                if isinstance((cfg.get("rfq") or {}).get("order_date"), dict) else None
            prov_out = out.with_name(out.stem + "_PROVISIONAL" + out.suffix)
            write_workbook(prov_out, ctx.result, pending=err.missing)
            prov = {"status": "PROVISIONAL", "workbook": str(prov_out), **_summary(ctx.result)}
        emit(err, cfg, ctx, provisional=prov)
        return
    except GateError as exc:
        print(str(exc), file=sys.stderr)
        sys.exit(3)
    r["order_date"] = (cfg.get("rfq") or {}).get("order_date", {}).get("value") \
        if isinstance((cfg.get("rfq") or {}).get("order_date"), dict) else None
    exp = write_workbook(out, r)
    rec = reconcile_cells(out, exp, max(int(r["dp"]), 6))
    status = "ok" if rec["status"] in ("ok", "NOT_VERIFIED") else "RECONCILIATION_MISMATCH"
    res = {"status": status, "workbook": str(out), **_summary(r), "flags": r["flags"], "printed_checks": r["findings"],
           "formula_verification": rec, "provenance": r["fb"].ledger()}
    print(json.dumps(res, ensure_ascii=False, indent=2, default=str))
    if status != "ok":
        sys.exit(5)


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
