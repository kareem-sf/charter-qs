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
from datetime import date, timedelta
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent))
from qs_commercial_xlsx import ROUNDING_MODES, Rounding, reconcile_cells  # noqa: E402
from qs_eitl import FactBook, NeedsEngineer, Question, emit_needs_engineer  # noqa: E402
from qs_excel_engine import auto_fit_columns  # noqa: E402
from qs_party_facts import (GateError, cited, dec, fact_source, gate, mark_input, parse_date, printed_check,  # noqa: E402
                            src_text, style_header, write_flags, write_provenance)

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
RESPONSIBILITIES = ("main_carriage", "insurance", "export_clearance", "import_clearance", "unloading_at_destination")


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


def _lead_days(fb: FactBook, ln: dict[str, Any], ref: str) -> int | None:
    lt = ln.get("lead_time")
    if lt is None:
        return None
    n = cited(fb, lt, "value", f"lines[{ref}].lead_time.value", f"What lead time does the supplier state for {ref}?",
              f"ما مدة التوريد التي يذكرها المورد للبند {ref}؟", impact="MATERIAL", minimum=Decimal(0))
    unit = cited(fb, lt, "unit", f"lines[{ref}].lead_time.unit",
                 f"Is the {ref} lead time in calendar days, weeks or working days?",
                 f"هل مدة توريد البند {ref} بالأيام التقويمية أم بالأسابيع أم بأيام العمل؟", kind="enum",
                 choices=["CALENDAR_DAYS", "WEEKS", "WORKING_DAYS"], impact="MATERIAL")
    cited(fb, lt, "from", f"lines[{ref}].lead_time.from", f"From which event does the {ref} lead time run "
          "(order, approved submittal, advance payment)?", f"من أي حدث تُحتسب مدة توريد البند {ref}؟",
          kind="text", impact="MATERIAL")
    if n is None or unit is None:
        return None
    if unit == "WORKING_DAYS":
        cal = cited(fb, lt, "calendar_days_equivalent", f"lines[{ref}].lead_time.calendar_days_equivalent",
                    f"The supplier states {n} working days for {ref}. On the supplier's working calendar, how many "
                    "calendar days is that (confirmed by the supplier)?",
                    f"يذكر المورد {n} يوم عمل للبند {ref}. كم يومًا تقويميًا يعادل ذلك وفق تقويم عمل المورد؟",
                    kind="int", impact="MATERIAL", minimum=Decimal(0))
        return cal
    return int(n * 7) if unit == "WEEKS" else int(n)


def compute(cfg: dict[str, Any]) -> dict[str, Any]:
    fb = FactBook(cfg)
    flags: list[dict[str, Any]] = []
    findings: list[dict[str, Any]] = []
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
    req_valid = None
    if "required_price_validity_until" in rfq:
        req_valid = cited(fb, rfq, "required_price_validity_until", "rfq.required_price_validity_until",
                          "Until what date must the prices stay valid for the buyer?",
                          "حتى أي تاريخ يجب أن تبقى الأسعار سارية للمشتري؟", kind="text", impact="DECISIVE")
    order_date = None
    if "order_date" in rfq:
        order_date = cited(fb, rfq, "order_date", "rfq.order_date", "On what date will the order be placed?",
                           "في أي تاريخ سيصدر أمر الشراء؟", kind="text", impact="MATERIAL")
    # quotation-level validity (a line may state its own expiry date)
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
    resp = {}
    for k in RESPONSIBILITIES:
        resp[k] = cited(fb, dt.get("responsibilities") or {}, k, f"terms.delivery_term.responsibilities.{k}",
                        f"Under the stated delivery term, who bears {k.replace('_', ' ')}: SELLER, BUYER or NOT_APPLICABLE? "
                        "Cite the quotation or the rule text (e.g. ICC Incoterms 2020 A/B article).",
                        f"وفق شرط التسليم، من يتحمل {k.replace('_', ' ')}: البائع أم المشتري أم لا ينطبق؟",
                        kind="enum", choices=["SELLER", "BUYER", "NOT_APPLICABLE"], impact="MATERIAL")
    risk_point = cited(fb, dt.get("responsibilities") or {}, "risk_transfer_point",
                       "terms.delivery_term.responsibilities.risk_transfer_point",
                       "At which point does risk pass from the supplier to the buyer?",
                       "في أي نقطة تنتقل المخاطر من المورد إلى المشتري؟", kind="text", impact="MATERIAL")
    pay = cited(fb, terms, "payment_terms", "terms.payment_terms", "What payment terms does the quotation state?",
                "ما شروط الدفع الواردة في العرض؟", kind="text", impact="MATERIAL")
    price_basis = cited(fb, terms, "price_basis", "terms.price_basis",
                        "Is the quoted price FIRM, SUBJECT_TO_ESCALATION_CLAUSE (an index formula) or "
                        "SUBJECT_TO_CHANGE_WITHOUT_NOTICE?", "هل السعر ثابت أم خاضع لمعادلة تعديل أم قابل للتغيير دون إشعار؟",
                        kind="enum", choices=["FIRM", "SUBJECT_TO_ESCALATION_CLAUSE", "SUBJECT_TO_CHANGE_WITHOUT_NOTICE"],
                        impact="DECISIVE")
    req_term = None
    if "required_delivery_term" in rfq:
        req_term = cited(fb, rfq, "required_delivery_term", "rfq.required_delivery_term",
                         "Which delivery term does the RFQ require?", "ما شرط التسليم المطلوب في طلب التسعير؟",
                         kind="text", impact="DECISIVE")

    lines_out: list[dict[str, Any]] = []
    raw_lines = cfg.get("lines") or []
    gate(bool(raw_lines), "the quotation has no lines.")
    refs = [str(ln.get("ref") or "") for ln in raw_lines]
    gate(all(refs) and len(set(refs)) == len(refs), "every line needs a unique 'ref'.")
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
        lead = _lead_days(fb, ln, ref)
        ros = cited(fb, ln, "required_on_site", f"lines[{ref}].required_on_site",
                    f"On what date must {ref} be on site (programme / RFQ)?", f"في أي تاريخ يجب أن يصل البند {ref} للموقع؟",
                    kind="text", impact="MATERIAL") if "required_on_site" in ln else None
        expiry = cited(fb, ln, "expiry_date", f"lines[{ref}].expiry_date", f"Until what date is the {ref} price valid?",
                       f"حتى أي تاريخ يسري سعر البند {ref}؟", kind="text", impact="DECISIVE") if "expiry_date" in ln \
            else q_expiry
        lines_out.append({"ref": ref, "description": str(ln.get("description") or ""), "qty": qty, "qparts": qparts,
                          "rfq_unit": rfq_u, "price_unit": price_u, "price": price, "disc": disc, "pack": pack,
                          "rnd": rnd, "factor": factor, "basis": basis, "fsrc": fsrc, "lead": lead, "ros": ros,
                          "expiry": expiry, "source": ln.get("source"), "printed_qty": ln.get("printed_price_quantity")})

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
                     f"Is '{name}' charged on the material lines only (LINES) or on lines plus charges "
                     "(LINES_AND_CHARGES)? (A base reverse-engineered from a printed tax figure is not a Fact.)",
                     f"هل تُحتسب '{name}' على بنود المواد فقط أم على البنود والرسوم الإضافية؟", kind="enum",
                     choices=["LINES", "LINES_AND_CHARGES"], impact="MATERIAL")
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
    fb.require_complete()

    # ---- arithmetic (Decimal) ----
    for L in lines_out:
        L["price_qty"] = L["qty"] * L["factor"]
        L["order_qty"] = L["price_qty"]
        if L["pack"]:
            packs = (L["price_qty"] / L["pack"]).to_integral_value(rounding="ROUND_CEILING")
            L["order_qty"] = packs * L["pack"]
            if L["order_qty"] != L["price_qty"]:
                flags.append({"flag": "ROUNDED_UP_TO_PACK", "subject": L["ref"],
                              "detail": f"{L['price_qty']} {L['price_unit']} ordered as {L['order_qty']} (pack {L['pack']})"})
        L["amount"] = _q(L["rnd"], L["order_qty"] * L["price"] * (1 - L["disc"] / 100))
        if L["printed_qty"] is not None:
            printed_check(fb, cfg, f"line.{L['ref']}.price_quantity", f"{L['ref']} quantity in price units",
                          L["price_qty"], L["printed_qty"], findings,
                          inputs_note=f"{L['qty']} {L['rfq_unit']} x {L['factor']}")
    lines_total = sum((L["amount"] for L in lines_out), Decimal(0))
    charges_total = sum((c["amount"] for c in charges), Decimal(0))
    for t in taxes:
        base_amt = lines_total + (charges_total if t["base"] == "LINES_AND_CHARGES" else 0)
        t["amount"] = _q(t["rnd"], base_amt * t["rate"] / 100)
        t["base_amount"] = base_amt
        if t["printed"] is not None:
            printed_check(fb, cfg, f"tax.{t['name']}", f"{t['name']} amount", t["amount"], t["printed"], findings,
                          inputs_note=f"{base_amt} x {t['rate']}%")
    taxes_total = sum((t["amount"] for t in taxes), Decimal(0))
    grand = lines_total + charges_total + taxes_total
    printed = cfg.get("printed") or {}
    for L in lines_out:
        pl = (printed.get("lines") or {}).get(L["ref"])
        if pl is not None:
            printed_check(fb, cfg, f"line.{L['ref']}.amount", f"{L['ref']} amount", L["amount"], pl, findings,
                          inputs_note=f"{L['order_qty']} x {L['price']}")
    pt = printed.get("total")
    if isinstance(pt, dict) and "value" in pt:
        inc = pt.get("includes") or ["LINES", "CHARGES", "TAXES"]
        gate(set(inc) <= {"LINES", "CHARGES", "TAXES"}, "printed.total.includes must list LINES / CHARGES / TAXES.")
        parts = {"LINES": lines_total, "CHARGES": charges_total, "TAXES": taxes_total}
        computed = sum((parts[k] for k in inc), Decimal(0))
        pv = dec(pt["value"])
        combos: list[list[str]] = []
        if pv is not None and pv != computed:
            combos = [c for c in (["LINES"], ["LINES", "CHARGES"], ["LINES", "TAXES"], ["LINES", "CHARGES", "TAXES"])
                      if sum((parts[k] for k in c), Decimal(0)) == pv]
            if combos:
                flags.append({"flag": "PRINTED_TOTAL_LABEL_CONTRADICTS_FIGURE", "subject": "printed total",
                              "detail": f"label says it includes {inc}, but {pv} equals {' + '.join(combos[0])}",
                              "source": pt.get("source")})
        note = " + ".join(f"{k} {parts[k]}" for k in inc)
        if pv is not None and pv != computed and combos:
            note += f"; the printed figure equals {' + '.join(combos[0])} instead, which contradicts its label"
        printed_check(fb, cfg, "total", f"Printed total (label: {' + '.join(inc)})", computed, pt, findings,
                      inputs_note=note)
    fb.require_complete()

    # ---- commercial flags ----
    for L in lines_out:
        if req_valid and L["expiry"] and parse_date(L["expiry"], f"{L['ref']} expiry") < parse_date(req_valid, "required validity"):
            flags.append({"flag": "VALIDITY_SHORTER_THAN_REQUIRED", "subject": L["ref"],
                          "detail": f"price valid until {L['expiry']}, buyer needs it until {req_valid}"})
        if L["lead"] is not None and order_date and L["ros"]:
            arrive = parse_date(order_date, "order_date") + timedelta(days=L["lead"])
            L["arrival"] = arrive.isoformat()
            if arrive > parse_date(L["ros"], f"{L['ref']} required_on_site"):
                flags.append({"flag": "LEAD_TIME_MISSES_REQUIRED_DATE", "subject": L["ref"],
                              "detail": f"order {order_date} + {L['lead']} days = {arrive}, required on site {L['ros']}"})
    if price_basis != "FIRM":
        flags.append({"flag": "PRICE_NOT_FIRM", "subject": "terms.price_basis", "detail": str(price_basis),
                      "source": fact_source(terms, "price_basis")})
    if req_term is not None and str(req_term).strip().upper() != f"{term} {place}".strip().upper() \
            and str(req_term).strip().upper() != str(term).strip().upper():
        flags.append({"flag": "DELIVERY_TERM_DIFFERS_FROM_RFQ", "subject": "terms.delivery_term",
                      "detail": f"RFQ requires '{req_term}', quotation offers '{term}' ({rule_set}) at '{place}'"})
    rfq_total = None
    if fx is not None:
        rfq_total = _q(fx["rnd"], grand * fx["rate"])
    return {"fb": fb, "flags": flags, "findings": findings, "currency": cur, "dp": dp, "rfq_currency": rfq_cur,
            "lines": lines_out, "charges": charges, "taxes": taxes, "lines_total": lines_total,
            "charges_total": charges_total, "taxes_total": taxes_total, "grand": grand, "fx": fx,
            "rfq_total": rfq_total,
            "terms": {"rule_set": rule_set, "term": term, "named_place": place, "responsibilities": resp,
                      "risk_transfer_point": risk_point, "payment_terms": pay, "price_basis": price_basis,
                      "quotation_expiry": q_expiry, "quote_date": qdate}}


def write_workbook(out: Path, r: dict[str, Any]) -> list[tuple[str, str, Decimal]]:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Quotation"
    hdr = ["Ref", "Description", "RFQ qty", "RFQ unit", "Factor (price units per RFQ unit)", "Price unit",
           "Qty in price units", "Pack size", "Qty ordered", "Unit price", "Discount %", f"Amount ({r['currency']})",
           "Conversion basis", "Valid until", "Citation"]
    ws.append(hdr)
    style_header(ws, len(hdr), ROLE)
    exp: list[tuple[str, str, Decimal]] = []
    for L in r["lines"]:
        n = ws.max_row + 1
        qty_cell: Any = float(L["qty"]) if len(L["qparts"]) <= 1 else "=" + "*".join(str(p) for p in L["qparts"])
        ws.append([L["ref"], L["description"], qty_cell, L["rfq_unit"], float(L["factor"]), L["price_unit"],
                   f"=C{n}*E{n}", float(L["pack"]) if L["pack"] else None,
                   f"=ROUNDUP(G{n}/H{n},0)*H{n}" if L["pack"] else f"=G{n}", float(L["price"]), float(L["disc"]),
                   "=" + _xl(L["rnd"], f"I{n}*J{n}*(1-K{n}/100)"), L["basis"], L["expiry"] or "",
                   src_text(L["source"]) if L["source"] else ""])
        for c in (3, 5, 8, 10, 11):
            mark_input(ws.cell(n, c))
        exp += [("Quotation", f"C{n}", L["qty"]), ("Quotation", f"G{n}", L["price_qty"]),
                ("Quotation", f"I{n}", L["order_qty"]), ("Quotation", f"L{n}", L["amount"])]
    last = ws.max_row
    ws.append([])
    ws.append(["", "Lines total", None, None, None, None, None, None, None, None, None, f"=SUM(L2:L{last})"])
    lt = ws.max_row
    exp.append(("Quotation", f"L{lt}", r["lines_total"]))
    ch_rows = []
    for c in r["charges"]:
        ws.append(["", f"Charge: {c['name']}", None, None, None, None, None, None, None, None, None, float(c["amount"]),
                   "", "", src_text(c["source"]) if c["source"] else ""])
        mark_input(ws.cell(ws.max_row, 12))
        ch_rows.append(ws.max_row)
    ch_sum = "+".join(f"L{x}" for x in ch_rows) or "0"
    tax_rows = []
    for t in r["taxes"]:
        base = f"L{lt}" + (f"+{ch_sum}" if t["base"] == "LINES_AND_CHARGES" and ch_rows else "")
        ws.append(["", f"Tax: {t['name']} ({t['base']})", None, None, None, None, None, None, None, float(t["rate"]),
                   None, "=" + _xl(t["rnd"], f"({base})*J{ws.max_row + 1}/100")])
        mark_input(ws.cell(ws.max_row, 10))
        tax_rows.append(ws.max_row)
        exp.append(("Quotation", f"L{ws.max_row}", t["amount"]))
    ws.append(["", "Quotation total", None, None, None, None, None, None, None, None, None,
               "=" + "+".join([f"L{lt}"] + [f"L{x}" for x in ch_rows + tax_rows])])
    gt = ws.max_row
    exp.append(("Quotation", f"L{gt}", r["grand"]))
    if r["fx"] is not None:
        ws.append(["", f"Exchange rate ({r['rfq_currency']} per {r['currency']})", None, None, None, None, None, None,
                   None, float(r["fx"]["rate"])])
        mark_input(ws.cell(ws.max_row, 10))
        ws.append(["", f"Quotation total in {r['rfq_currency']}", None, None, None, None, None, None, None, None, None,
                   "=" + _xl(r["fx"]["rnd"], f"L{gt}*J{ws.max_row}")])
        exp.append(("Quotation", f"L{ws.max_row}", r["rfq_total"]))
    auto_fit_columns(ws)
    tm = wb.create_sheet("Terms")
    tm.append(["Term", "Value"])
    style_header(tm, 2, ROLE)
    t = r["terms"]
    for k in ("rule_set", "term", "named_place", "risk_transfer_point", "payment_terms", "price_basis", "quote_date",
              "quotation_expiry"):
        tm.append([k, str(t[k]) if t[k] is not None else ""])
    for k, v in t["responsibilities"].items():
        tm.append([f"responsibility: {k}", v])
    for L in r["lines"]:
        if L["lead"] is not None:
            tm.append([f"lead time {L['ref']} (calendar days)", L["lead"]])
    auto_fit_columns(tm)
    write_flags(wb, r["flags"], ROLE)
    write_provenance(wb, r["fb"].ledger(), ROLE)
    wb.save(str(out))
    return exp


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
    rec = reconcile_cells(out, exp, max(int(r["dp"]), 6))
    status = "ok" if rec["status"] in ("ok", "NOT_VERIFIED") else "RECONCILIATION_MISMATCH"
    res = {"status": status, "workbook": str(out), "currency": r["currency"],
           "lines": [{"ref": L["ref"], "rfq_quantity": str(L["qty"]), "factor": str(L["factor"]),
                      "conversion_basis": L["basis"], "quantity_in_price_units": str(L["price_qty"]),
                      "quantity_ordered": str(L["order_qty"]), "unit_price": str(L["price"]), "amount": str(L["amount"]),
                      "valid_until": L["expiry"], "lead_time_calendar_days": L["lead"], "arrival": L.get("arrival")}
                     for L in r["lines"]],
           "lines_total": str(r["lines_total"]), "charges_total": str(r["charges_total"]),
           "taxes": [{"name": t["name"], "base": t["base"], "base_amount": str(t["base_amount"]), "amount": str(t["amount"])}
                     for t in r["taxes"]],
           "quotation_total": str(r["grand"]), "rfq_currency_total": str(r["rfq_total"]) if r["rfq_total"] is not None else None,
           "terms": r["terms"], "flags": r["flags"], "printed_checks": r["findings"],
           "formula_verification": rec, "provenance": r["fb"].ledger()}
    print(json.dumps(res, ensure_ascii=False, indent=2, default=str))
    if status != "ok":
        sys.exit(5)


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
