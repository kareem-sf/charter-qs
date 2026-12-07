#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""Penny-exact Subcontractor Interim Payment Application to the Main Contractor (cumulative valuation method).

Every value is a Fact (`qs_eitl`): `{"value", "source"}` cited from the subcontract / main contract or confirmed by
the Engineer (a schedule line may carry one `source` for its record). Nothing is defaulted: rounding (decimals and
mode), retention % / base / limit basis / release %, the advance (0 must be stated), VAT %, variation % complete,
which variation / contra-charge statuses count, materials delivered / incorporated, the payment-period day counts,
the pay-less notice period (or NOT_APPLICABLE) and whether payment is conditional. A missing Fact stops the run
with exit 3 and one NEEDS_ENGINEER question; the output carries the provenance ledger and a Provenance sheet.

Valuation chain (all Decimal, rounded per line by the rounding Facts, mirrored by live Excel formulas):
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
cell is reconciled to the Decimal engine at half a unit of the stated decimals.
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

from qs_commercial_xlsx import ROUNDING_MODES, Rounding, reconcile_cells  # noqa: E402
from qs_eitl import FactBook, NeedsEngineer, Question, emit_needs_engineer  # noqa: E402
from qs_rule_facts import (  # noqa: E402
    CARRY, ROUND, emit_provisional, get_rule, line_arithmetic, read_stage, screen_engineer_sources, statement_values, stop_with,
)
from qs_excel_engine import FILL_INPUT, FILL_NAVY, FILL_SECTION, FONT_FORMULA_BOLD, FONT_HEADER, FONT_INPUT, auto_fit_columns  # noqa: E402

HUNDRED = Decimal("100")
COMPONENTS = ("MEASURED", "VARIATIONS", "DAYWORKS", "MATERIALS_ON_SITE")
LIMIT_BASES = ("PCT_OF_SUBCONTRACT_SUM", "AMOUNT", "LESSER_OF_PCT_AND_AMOUNT", "NO_LIMIT")
ADVANCE_METHODS = ("PROPORTIONAL_TO_COMPLETION", "PCT_OF_GROSS_AFTER_THRESHOLD")
UPSTREAM_STATUSES = ("NOT_SUBMITTED", "SUBMITTED", "CERTIFIED", "CERTIFIED_AND_PAID")


class GateError(ValueError):
    """A record that cannot be read as written: printed as a NEEDS_ENGINEER envelope (exit 3) with one question."""

    def __init__(self, msg: str, field: str = "configuration", en: str = "", ar: str = "") -> None:
        super().__init__(msg)
        self.field, self.en, self.ar = field, en or msg.replace("[ZERO_ASSUMPTION_GATE] ", ""), ar or msg.replace("[ZERO_ASSUMPTION_GATE] ", "")

    def as_needs_engineer(self) -> NeedsEngineer:
        return NeedsEngineer([{"field": self.field, "reason": f"'{self.field}' {self}",
                               "question": Question(self.field, str(self), self.en, self.ar).as_dict()}])


def _gate(cond: bool, msg: str, field: str = "configuration", en: str = "", ar: str = "") -> None:
    if not cond:
        raise GateError(f"[ZERO_ASSUMPTION_GATE] {msg}", field, en, ar)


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
        raise GateError(f"[ZERO_ASSUMPTION_GATE] '{key}' must be an ISO date (YYYY-MM-DD).", key,
                        f"What is the {key.replace('_', ' ')} (as a date, YYYY-MM-DD)?", f"ما تاريخ {key} (بصيغة YYYY-MM-DD)؟") from exc


def _src_ok(src: Any) -> bool:
    if not isinstance(src, dict):
        return False
    need = ("file", "locator") if src.get("type") == "document" else ("question", "answer") if src.get("type") == "engineer" else None
    return bool(need) and all(str(src.get(k) or "").strip() for k in need)


def _src_text(src: Any) -> str:
    if not isinstance(src, dict):
        return ""
    if src.get("type") == "document":
        return f"[{src.get('file')} - {src.get('locator')}]"
    return f"[Engineer: {src.get('question')} -> {src.get('answer')}]"


class Facts:
    """FactBook access for nested contract items. A schedule line may carry one `source` (its record: the
    subcontract bill row, the measurement sheet, the delivery note) that covers its plain values; any value may
    instead be its own {"value", "source"} Fact. A value with neither is missing, never defaulted."""

    def __init__(self, cfg: dict[str, Any]) -> None:
        self.fb = FactBook(cfg)

    def top(self, path: str, en: str, ar: str, why: str = "the payment depends on it", **kw: Any) -> Any:
        return self.fb.get(path, Question(path, why, en, ar), **kw)

    def item(self, obj: Any, key: str, field: str, en: str, ar: str, line_src: Any = None,
             why: str = "the payment depends on it", **kw: Any) -> Any:
        raw = obj.get(key) if isinstance(obj, dict) else None
        if raw is not None and not (isinstance(raw, dict) and ("value" in raw or "statements" in raw)) and _src_ok(line_src):
            raw = {"value": raw, "source": line_src}
        sub = FactBook({key: raw} if raw is not None else {})
        v = sub.get(key, Question(field, why, en, ar), **kw)
        self.fb.used.extend(sub.used)
        self.fb.missing.extend(sub.missing)
        return v

    def has(self, obj: Any, key: str) -> bool:
        return isinstance(obj, dict) and obj.get(key) is not None


def precheck(cfg: dict[str, Any], fb: FactBook) -> list[dict[str, Any]]:
    """Each measured line's own printed arithmetic (rate x quantity = amount; previous + this period = to date), at the
    line's printed precision: a transposed figure is a DOCUMENT_CONFLICT, never a rounding question."""
    findings: list[dict[str, Any]] = []
    if cfg.get("_prechecked"):
        return findings
    cfg["_prechecked"] = True
    for i, ln in enumerate(cfg.get("measured_work") or [], start=1):
        key = str(ln.get("line_key") or i)
        rec = {"rate": ln.get("rate"), "arithmetic_rulings": ln.get("arithmetic_rulings")}
        for st, qk, ak in (("contract", "contract_qty", "contract_amount"), ("previous", "prev_qty", "prev_amount"),
                           ("current", "this_qty", "this_amount"), ("cumulative", "cum_qty", "cum_amount")):
            for k, dst in ((qk, f"{st}_qty"), (ak, f"{st}_amount")):
                v = ln.get(k)
                vals = statement_values(v)
                rec[dst] = v if not isinstance(v, dict) else (str(vals[0][0]) if len(vals) == 1 else None)
        if isinstance(ln.get("rate"), dict):
            vals = statement_values(ln.get("rate"))
            rec["rate"] = str(vals[0][0]) if len(vals) == 1 else None
        findings += line_arithmetic(fb, f"measured_work[{key}]", rec, ln.get("source"), impact="DECISIVE")
    return findings


def compute(cfg: dict[str, Any]) -> tuple[dict[str, Any], FactBook]:
    """Pure Decimal engine over Facts. Every missing Fact is collected; the first one is asked (exit 3)."""
    if "_engineer_source_refusals" not in cfg:
        cfg["_engineer_source_refusals"] = screen_engineer_sources(cfg)
    F = Facts(cfg)
    # Money rounding is PRESENTATION: it never blocks or precedes a question that changes what is due.
    dec = F.top("rounding.decimals", "To how many decimal places are amounts stated in the subcontract currency?",
                "إلى كم منزلة عشرية تُذكر المبالغ بعملة العقد من الباطن؟", kind="int",
                minimum=Decimal(0), maximum=Decimal(4), impact="PRESENTATION")
    mode = get_rule(F.fb, "rounding.mode", Question("rounding.mode", "the payment depends on it",
                    "How does the subcontract (or the Main Contractor's stated practice) round money amounts? Cite the words.",
                    "كيف تُقرَّب المبالغ وفق العقد من الباطن؟ اذكر النص."), kind="enum", choices=sorted(ROUNDING_MODES), impact="PRESENTATION")
    # Rounding stages are rule-type Facts (never deduced from a printed figure): each line amount, each percentage amount.
    st_line = read_stage(F.fb, "rounding", "line_amounts") if (cfg.get("measured_work") or cfg.get("variations")) else ROUND
    st_pct = read_stage(F.fb, "rounding", "percentage_amounts")
    sub_sum = F.top("subcontract_sum", "What is the subcontract sum?", "ما قيمة العقد من الباطن؟", kind="decimal",
                    minimum=Decimal("0.01"))
    rnd = Rounding(dec, mode) if dec is not None and mode is not None else None
    q = rnd.q if rnd is not None else (lambda x: x)

    def ql(x: Decimal) -> Decimal:  # a line amount, per the cited line stage
        return q(x) if st_line == ROUND else x

    def qp(x: Decimal) -> Decimal:  # a percentage amount, per the cited percentage stage
        return q(x) if st_pct == ROUND else x

    # 1. Measured work
    measured: list[dict[str, Any]] = []
    for i, ln in enumerate(cfg.get("measured_work") or [], start=1):
        key = str(ln.get("line_key") or i)
        src = ln.get("source")
        tag = f"measured_work[{key}]"
        by_qty = F.has(ln, "cum_qty")
        if not by_qty and not F.has(ln, "cum_pct"):
            # A line whose measurement is not yet known is representable: it is asked for exactly this line.
            F.fb.missing.append({"field": f"{tag}.cum_qty", "reason": f"'{tag}.cum_qty' is not yet measured"
                                 + (f" ({ln.get('measurement_status')})" if ln.get("measurement_status") else ""),
                                 "question": Question(f"{tag}.cum_qty", "the line cannot be valued until it is measured",
                                                      f"Line {key} ({str(ln.get('description') or '')[:60]}) has no measurement yet. What cumulative "
                                                      "quantity (or % complete) is agreed for it to date (0 if no work is done), and where is it recorded?",
                                                      f"البند {key} لم يُقس بعد. ما الكمية التراكمية (أو نسبة الإنجاز) المتفق عليها حتى تاريخه (0 إن لم يُنفذ عمل) وأين سُجلت؟",
                                                      impact="MATERIAL").as_dict()})
            continue
        if by_qty and F.has(ln, "cum_pct"):
            F.fb.missing.append({"field": f"{tag}.measurement_basis", "reason": f"'{tag}' states both a cumulative quantity and a % complete",
                                 "question": Question(f"{tag}.measurement_basis", "two measurements of one line can value it differently",
                                                      f"Line {key} states both a cumulative quantity ({ln.get('cum_qty')}) and a % complete "
                                                      f"({ln.get('cum_pct')}). Which measurement values it this application?",
                                                      f"البند {key} له كمية تراكمية ونسبة إنجاز معا. أيهما يُقيَّم به في هذا الطلب؟",
                                                      [{"value": "cum_qty", "source": ln.get("source")}, {"value": "cum_pct", "source": ln.get("source")}],
                                                      "MATERIAL").as_dict()})
            continue
        cqty = F.item(ln, "contract_qty", f"{tag}.contract_qty", f"What is the contract quantity of line {key}?",
                      f"ما الكمية التعاقدية للبند {key}؟", src, kind="decimal") if F.has(ln, "contract_qty") else None
        if by_qty:
            rate = F.item(ln, "rate", f"{tag}.rate", f"What is the subcontract rate for line {key}?",
                          f"ما سعر البند {key} في العقد من الباطن؟", src, kind="decimal")
            cum_qty = F.item(ln, "cum_qty", f"{tag}.cum_qty", f"What cumulative quantity is measured for line {key}?",
                             f"ما الكمية التراكمية المقاسة للبند {key}؟", src, kind="decimal", minimum=Decimal(0))
            if rate is None or cum_qty is None:
                continue
            val, basis, amount, pct = ql(rate * cum_qty), "QTY", None, None
        else:
            cum_pct = F.item(ln, "cum_pct", f"{tag}.cum_pct", f"What cumulative % complete is assessed for line {key}?",
                             f"ما نسبة الإنجاز التراكمية للبند {key}؟", src, kind="percent")
            rate = F.item(ln, "rate", f"{tag}.rate", f"What is the subcontract rate for line {key}?",
                          f"ما سعر البند {key}؟", src, kind="decimal") if F.has(ln, "rate") else None
            if F.has(ln, "contract_amount"):
                amount = F.item(ln, "contract_amount", f"{tag}.contract_amount", f"What is the contract amount of line {key}?",
                                f"ما المبلغ التعاقدي للبند {key}؟", src, kind="decimal")
            else:
                _gate(rate is not None and cqty is not None, f"{tag} with cum_pct requires contract_amount (or rate and contract_qty).",
                      f"{tag}.contract_amount", f"Line {key} is valued by % complete. What is its contract amount (or its rate and contract quantity)?",
                      f"البند {key} مقيّم بنسبة الإنجاز. ما مبلغه التعاقدي (أو سعره وكميته التعاقدية)؟")
                amount = ql(rate * cqty)
            if cum_pct is None or amount is None:
                continue
            val, basis, pct, cum_qty = ql(amount * cum_pct / HUNDRED), "PCT", cum_pct, None
        over = bool(by_qty and cqty is not None and cum_qty > cqty)
        measured.append({"line_key": key, "description": ln.get("description"), "unit": ln.get("unit"),
                         "contract_qty": cqty, "rate": rate, "cum_qty": cum_qty, "cum_pct": pct,
                         "value_to_date": val, "basis": basis, "contract_amount_calc": amount,
                         "over_measured_vs_contract_qty": over, "citation": _src_text(src)})
    measured_total = sum((m["value_to_date"] for m in measured), Decimal("0"))

    # 2. Variations (which statuses count is the Engineer's / subcontract's decision)
    var_rows = cfg.get("variations") or []
    inc_status: set[str] = set()
    if var_rows:
        st = F.top("include_variation_statuses", "Which variation statuses may be included in this application?",
                   "ما حالات التغييرات التي يجوز إدراجها في هذا الطلب؟", kind="text")
        inc_status = {str(s).upper() for s in st} if isinstance(st, list) else set()
    variations: list[dict[str, Any]] = []
    for i, v in enumerate(var_rows, start=1):
        ref = str(v.get("ref") or i)
        src = v.get("source")
        value = F.item(v, "value", f"variations[{ref}].value", f"What is the value of variation {ref}?",
                       f"ما قيمة التغيير {ref}؟", src, kind="decimal")
        pct = F.item(v, "cum_pct", f"variations[{ref}].cum_pct", f"What % of variation {ref} is complete to date?",
                     f"ما نسبة إنجاز التغيير {ref} حتى تاريخه؟", src, kind="percent")
        status = F.item(v, "status", f"variations[{ref}].status", f"What is the status of variation {ref}?",
                        f"ما حالة التغيير {ref}؟", src, kind="text")
        if value is None or pct is None or status is None:
            continue
        variations.append({"ref": ref, "description": v.get("description"), "status": status, "value": value,
                           "value_to_date": ql(value * pct / HUNDRED), "included": str(status).upper() in inc_status,
                           "citation": _src_text(src)})
    var_total = sum((v["value_to_date"] for v in variations if v["included"]), Decimal("0"))
    var_at_risk = sum((v["value_to_date"] for v in variations if not v["included"]), Decimal("0"))

    # 3. Dayworks
    dayworks = []
    for i, d in enumerate(cfg.get("dayworks") or [], start=1):
        ref = str(d.get("ref") or i)
        val = F.item(d, "value", f"dayworks[{ref}].value", f"What is the value of daywork sheet {ref}?",
                     f"ما قيمة ورقة الأعمال اليومية {ref}؟", d.get("source"), kind="decimal")
        if val is not None:
            dayworks.append({"ref": ref, "description": d.get("description"), "value": val, "value_to_date": q(val),
                             "citation": _src_text(d.get("source"))})
    dw_total = sum((d["value_to_date"] for d in dayworks), Decimal("0"))

    # 4. Materials on site (only delivered & unfixed, at the % the contract allows)
    mos_rows = cfg.get("materials_on_site") or []
    mos: list[dict[str, Any]] = []
    mos_pct = None
    if mos_rows:
        mos_pct = F.top("mos_pct_allowed", "What % of the invoice value of unfixed materials on site does the subcontract allow?",
                        "ما النسبة المسموح بها من قيمة فواتير المواد غير المركبة في الموقع؟", kind="percent")
        for i, m in enumerate(mos_rows, start=1):
            ref = str(m.get("ref") or i)
            src = m.get("source")
            inv = F.item(m, "invoice_value", f"materials_on_site[{ref}].invoice_value", f"What is the invoice value of {ref}?",
                         f"ما قيمة فاتورة {ref}؟", src, kind="decimal")
            dl = F.item(m, "delivered_to_site", f"materials_on_site[{ref}].delivered_to_site",
                        f"Is material {ref} delivered to site (delivery note)?", f"هل وصلت المادة {ref} إلى الموقع؟", src, kind="bool")
            inc = F.item(m, "incorporated", f"materials_on_site[{ref}].incorporated",
                         f"Is material {ref} already incorporated in the works?", f"هل رُكّبت المادة {ref} في الأعمال؟", src, kind="bool")
            if inv is None or dl is None or inc is None or mos_pct is None:
                continue
            eligible = dl and not inc
            mos.append({"ref": ref, "description": m.get("description"), "invoice_value": inv,
                        "value_to_date": qp(inv * mos_pct / HUNDRED) if eligible else q(Decimal(0)), "eligible": eligible,
                        "citation": _src_text(src)})
    mos_total = sum((m["value_to_date"] for m in mos), Decimal("0"))
    gross = q(measured_total + var_total + dw_total + mos_total)  # the gross valuation is an applied amount

    # 5. Retention
    ret_pct = F.top("retention.pct", "What retention percentage does the subcontract state?",
                    "ما نسبة الاحتجاز المنصوص عليها في العقد من الباطن؟", kind="percent")
    base_comp = F.top("retention.applies_to", f"Which valuation components does retention apply to ({', '.join(COMPONENTS)})?",
                      "على أي مكونات التقييم يُطبَّق الاحتجاز؟", kind="text")
    if base_comp is not None:
        _gate(isinstance(base_comp, list) and bool(base_comp) and {str(x).upper() for x in base_comp} <= set(COMPONENTS),
              f"retention.applies_to must list components from {COMPONENTS}.", "retention.applies_to",
              f"Which valuation components does retention apply to under the subcontract? Choose from {', '.join(COMPONENTS)}.",
              "على أي مكونات التقييم يُطبَّق الاحتجاز وفق العقد من الباطن؟")
        base_comp = [str(x).upper() for x in base_comp]
    limit_basis = F.top("retention.limit_basis", "How is retention limited under the subcontract?",
                        "كيف يُحدَّد سقف الاحتجاز في العقد من الباطن؟", kind="enum", choices=LIMIT_BASES)
    limit_pct = limit_amt = None
    if limit_basis in ("PCT_OF_SUBCONTRACT_SUM", "LESSER_OF_PCT_AND_AMOUNT"):
        limit_pct = F.top("retention.limit_pct_of_subcontract_sum", "What is the retention limit as a % of the subcontract sum?",
                          "ما سقف الاحتجاز كنسبة من قيمة العقد من الباطن؟", kind="percent")
    if limit_basis in ("AMOUNT", "LESSER_OF_PCT_AND_AMOUNT"):
        limit_amt = F.top("retention.limit_amount", "What is the retention limit amount?", "ما مبلغ سقف الاحتجاز؟",
                          kind="decimal", minimum=Decimal(0))
    release_pct = F.top("retention.release_pct", "What % of the retention held is released at this application "
                        "(0 if no release event has occurred)?", "ما نسبة الاحتجاز المُفرَج عنها في هذا الطلب؟", kind="percent")

    # 6. Advance payment
    adv_amt = F.top("advance_payment.amount", "What advance payment was made under the subcontract (0 if none)?",
                    "ما الدفعة المقدمة بموجب العقد من الباطن (0 إن لم توجد)؟", kind="decimal", minimum=Decimal(0))
    adv_method = ""
    thr_pct = adv_rate = None
    if adv_amt is not None and adv_amt > 0:
        adv_method = F.top("advance_payment.recovery_method", "How is the advance recovered under the subcontract?",
                           "كيف تُسترد الدفعة المقدمة؟", kind="enum", choices=ADVANCE_METHODS) or ""
        if adv_method == "PCT_OF_GROSS_AFTER_THRESHOLD":
            thr_pct = F.top("advance_payment.threshold_pct_of_subcontract_sum",
                            "Above what % of the subcontract sum does advance recovery start?",
                            "بعد أي نسبة من قيمة العقد يبدأ استرداد الدفعة المقدمة؟", kind="percent")
            adv_rate = F.top("advance_payment.recovery_rate_pct", "At what % of each valuation is the advance recovered?",
                             "بأي نسبة من كل تقييم تُسترد الدفعة المقدمة؟", kind="percent")

    # 7. Contra-charges
    contra_rows = cfg.get("contra_charges") or []
    ded_status: set[str] = set()
    if contra_rows:
        ds = F.top("deduct_contra_statuses", "Which contra-charge statuses are deducted in this application?",
                   "ما حالات الخصومات المقابلة التي تُخصم في هذا الطلب؟", kind="text")
        ded_status = {str(s).upper() for s in ds} if isinstance(ds, list) else set()
    contras = []
    for i, c in enumerate(contra_rows, start=1):
        ref = str(c.get("ref") or i)
        amt = F.item(c, "amount", f"contra_charges[{ref}].amount", f"What is the amount of contra-charge {ref}?",
                     f"ما مبلغ الخصم المقابل {ref}؟", c.get("source"), kind="decimal")
        st = F.item(c, "status", f"contra_charges[{ref}].status", f"What is the status of contra-charge {ref}?",
                    f"ما حالة الخصم المقابل {ref}؟", c.get("source"), kind="text")
        if amt is None or st is None:
            continue
        contras.append({"ref": ref, "description": c.get("description"), "status": st, "amount": amt,
                        "amount_dec": q(amt), "deducted": str(st).upper() in ded_status, "citation": _src_text(c.get("source"))})

    prev = F.top("previously_certified_net", "What net cumulative amount was previously certified (0 for the first application)?",
                 "ما صافي المبلغ التراكمي المعتمد سابقًا (0 للطلب الأول)؟", kind="decimal")
    vat_pct = F.top("vat_pct", "What VAT rate applies to this application (0 if the supply is exempt or zero-rated)?",
                    "ما نسبة ضريبة القيمة المضافة على هذا الطلب؟", kind="percent")
    # 8. Payment timeline
    app_date_raw = F.top("application_date", "What is the application date?", "ما تاريخ الطلب؟", kind="text")
    due_days = F.top("payment_terms.due_date_days_after_application", "How many days after the application is payment due?",
                     "بعد كم يومًا من الطلب يستحق الدفع؟", kind="int", minimum=Decimal(0))
    final_days = F.top("payment_terms.final_date_days_after_due_date", "How many days after the due date is the final date for payment?",
                       "بعد كم يومًا من تاريخ الاستحقاق يكون آخر موعد للدفع؟", kind="int", minimum=Decimal(0))
    pln = F.top("payment_terms.pay_less_notice_days_before_final_date",
                "How many days before the final date must a pay-less notice be given (NOT_APPLICABLE if the regime has none)?",
                "قبل كم يومًا من آخر موعد للدفع يجب إرسال إشعار الدفع الأقل (أو غير منطبق)؟", kind="text")
    cond_applies = F.top("conditional_payment.applies", "Does the subcontract make payment conditional on the Main Contractor "
                         "being certified or paid (pay-when-paid / pay-when-certified)?",
                         "هل يربط العقد من الباطن الدفع باعتماد أو قبض المقاول الرئيسي؟", kind="bool")
    up_status = None
    if cond_applies:
        up_status = F.top("conditional_payment.upstream_certificate_status", "What is the status of the Main Contractor's "
                          "upstream certificate for this period?", "ما حالة شهادة المقاول الرئيسي لهذه الفترة؟",
                          kind="enum", choices=UPSTREAM_STATUSES)
    if F.fb.missing:
        findings = precheck(cfg, F.fb) + list(cfg.get("_engineer_source_refusals") or [])
        findings += [{"flag": "OVER_MEASURED_VS_CONTRACT_QTY", "line": m["line_key"], "cum_qty": str(m["cum_qty"]),
                      "contract_qty": str(m["contract_qty"])} for m in measured if m["over_measured_vs_contract_qty"]]
        stop_with(F.fb, findings, provisional={
            "status": "PROVISIONAL", "note": "unrounded where the rounding rule is pending; blank = pending an answer; not an application",
            "measured_lines": [{"line_key": m["line_key"], "value_to_date": str(m["value_to_date"])} for m in measured],
            "measured_total_valued_lines": str(measured_total), "variations_included": str(var_total), "dayworks": str(dw_total),
            "materials_on_site": str(mos_total)})
    precheck(cfg, F.fb)
    F.fb.require_complete()

    # ---- arithmetic (every input above is a Fact) ----
    comp_val = {"MEASURED": measured_total, "VARIATIONS": var_total, "DAYWORKS": dw_total, "MATERIALS_ON_SITE": mos_total}
    ret_base = sum((comp_val[c] for c in base_comp), Decimal("0"))
    ret_calc = qp(ret_base * ret_pct / HUNDRED)
    caps = []
    if limit_pct is not None:
        caps.append(q(sub_sum * limit_pct / HUNDRED))
    if limit_amt is not None:
        caps.append(limit_amt)
    cap = min(caps) if caps else None  # LESSER_OF_PCT_AND_AMOUNT is the subcontract's own wording, cited
    ret_held = min(ret_calc, cap) if cap is not None else ret_calc
    ret_held = q(ret_held)
    release = q(qp(ret_held * release_pct / HUNDRED))
    ret_net = ret_held - release
    adv_rec = q(Decimal(0))
    if adv_amt > 0:
        if adv_method == "PROPORTIONAL_TO_COMPLETION":
            work_done = measured_total + var_total + dw_total
            adv_rec = q(qp(adv_amt * min(Decimal("1"), work_done / sub_sum)))
        else:
            thr = q(sub_sum * thr_pct / HUNDRED)
            adv_rec = min(adv_amt, q(qp(max(Decimal("0"), gross - thr) * adv_rate / HUNDRED)))
    contra_total = sum((c["amount_dec"] for c in contras if c["deducted"]), Decimal("0"))
    contra_disputed = sum((c["amount_dec"] for c in contras if not c["deducted"]), Decimal("0"))
    net_cum = gross - ret_net - adv_rec - contra_total
    due = net_cum - prev
    vat = q(due * vat_pct / HUNDRED)
    total = due + vat
    app_date = _date(app_date_raw, "application_date")
    due_date = app_date + timedelta(days=due_days)
    final_date = due_date + timedelta(days=final_days)
    if pln != "NOT_APPLICABLE":
        _gate(str(pln).isdigit(), "payment_terms.pay_less_notice_days_before_final_date must be whole days or NOT_APPLICABLE.",
              "payment_terms.pay_less_notice_days_before_final_date",
              "How many whole days before the final date for payment must a pay-less notice be given (or NOT_APPLICABLE)?",
              "قبل كم يوما كاملا من آخر موعد للدفع يجب إرسال إشعار الدفع الأقل (أو غير منطبق)؟")
    pln_deadline = final_date - timedelta(days=int(pln)) if pln != "NOT_APPLICABLE" else None
    exposure: dict[str, Any] = {"conditional_payment_applies": cond_applies, "upstream_certificate_status": up_status}
    if cond_applies:
        exposure["amount_due_exposed"] = str(due if up_status != "CERTIFIED_AND_PAID" else q(Decimal(0)))
    exposure["retention_held_exposed"] = str(ret_net)
    exposure["unagreed_variations_not_applied"] = str(var_at_risk)
    exposure["disputed_contra_charges_not_deducted"] = str(contra_disputed)
    return {
        "rounding": rnd, "stages": {"line_amounts": st_line, "percentage_amounts": st_pct}, "measured": measured, "variations": variations, "dayworks": dayworks, "mos": mos,
        "contras": contras, "mos_pct": mos_pct, "limit_basis": limit_basis,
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
        "payment_days": (due_days, final_days, None if pln == "NOT_APPLICABLE" else int(pln)),
        "timeline": {"application_date": app_date.isoformat(), "due_date": due_date.isoformat(),
                     "final_date_for_payment": final_date.isoformat(),
                     "pay_less_notice_deadline": pln_deadline.isoformat() if pln_deadline else None},
        "exposure": exposure,
    }, F.fb


def _f(v: Any) -> float | None:
    return float(v) if v is not None else None


def write_workbook(cfg: dict[str, Any], res: dict[str, Any], out: Path,
                   ledger: list[dict[str, Any]]) -> list[tuple[str, str, Decimal]]:
    """Write the application with live formulas; return (sheet, cell, engine value) pairs to reconcile."""
    rnd: Rounding = res["rounding"]
    stages = res["stages"]

    def xl_line(expr: str) -> str:
        return rnd.xl(expr) if stages["line_amounts"] == ROUND else f"({expr})"

    def xl_pct(expr: str) -> str:
        return rnd.xl(expr) if stages["percentage_amounts"] == ROUND else f"({expr})"
    wb = openpyxl.Workbook()
    expect: list[tuple[str, str, Decimal]] = []

    ws = wb.active
    ws.title = "Measured_Work"
    _hdr(ws, ["Line", "Description", "Unit", "Contract Qty", "Rate", "Contract Amount", "Cum Qty", "Cum %",
              "Value to Date", "Citation"])
    for i, m in enumerate(res["measured"], start=2):
        ws.append([m.get("line_key"), m.get("description"), m.get("unit"), _f(m["contract_qty"]), _f(m["rate"]),
                   _f(m["contract_amount_calc"]),
                   _f(m["cum_qty"]) if m["basis"] == "QTY" else None,
                   _f(m["cum_pct"]) if m["basis"] == "PCT" else None,
                   "=" + (xl_line(f"E{i}*G{i}") if m["basis"] == "QTY" else xl_line(f"F{i}*H{i}/100")),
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
        ("Variations included", f"={ref_var}", t["variations_included"], "see Provenance"),
        ("Dayworks", f"={ref_dw}", t["dayworks"], ""),
        ("Materials on site (allowed)", f"={ref_mos}", t["materials_on_site"],
         f"{res['mos_pct']}% of invoice" if res["mos_pct"] is not None else ""),
        ("GROSS CUMULATIVE VALUATION", "=SUM(B2:B5)", t["gross_valuation"], ""),
        ("Retention base", "=" + "+".join(comp_ref[c] for c in res["retention_base_components"]), t["retention_base"], ""),
        ("Retention %", float(res["retention_pct"]), None, "see Provenance"),
        ("Retention cap", float(cap) if cap is not None else None, None, res["limit_basis"]),
        ("Retention held", "=" + rnd.xl(xl_pct("B7*B8/100")) if cap is None else "=" + rnd.xl("MIN(" + xl_pct("B7*B8/100") + ",B9)"),
         t["retention_held"], ""),
        ("Retention release %", float(res["release_pct"]), None, "see Provenance"),
        ("Retention released", "=" + rnd.xl(xl_pct("B10*B11/100")), t["retention_released"], ""),
        ("Less: net retention", "=B10-B12", t["retention_net"], ""),
        ("Less: advance recovery (cumulative)", float(t["advance_recovery_cumulative"]), t["advance_recovery_cumulative"],
         res["advance_method"] or "no advance"),
        ("Less: contra-charges deducted", f"={ref_cc}", t["contra_charges_deducted"], "see Provenance"),
        ("NET CUMULATIVE VALUATION", "=B6-B13-B14-B15", t["net_cumulative_valuation"], ""),
        ("Less: previously certified (net)", float(t["previously_certified_net"]), t["previously_certified_net"], "see Provenance"),
        ("AMOUNT DUE THIS APPLICATION (excl. VAT)", "=B16-B17", t["amount_due_excl_vat"], ""),
        ("VAT %", float(t["vat_pct"]), None, "see Provenance"),
        ("VAT", "=" + rnd.xl("B18*B19/100"), t["vat"], ""),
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
    due_days, final_days, pln_days = res["payment_days"]
    tl.append(["Application date", date.fromisoformat(res["timeline"]["application_date"]), "see Provenance"])
    tl.append(["Due date", f"=B2+{due_days}", "see Provenance"])
    tl.append(["Final date for payment", f"=B3+{final_days}", "see Provenance"])
    if pln_days is not None:
        tl.append(["Pay-less notice deadline", f"=B4-{pln_days}", "see Provenance"])
    for r in range(2, tl.max_row + 1):
        tl.cell(r, 2).number_format = "yyyy-mm-dd"
    auto_fit_columns(tl)
    pv = wb.create_sheet("Provenance")
    _hdr(pv, ["Fact", "Value", "Source"])
    for e in ledger:
        pv.append([e["field"], e["value"], _src_text(e["source"])])
    auto_fit_columns(pv)
    wb.save(str(out))
    return expect


def build(cfg_path: Path, out: Path) -> dict[str, Any]:
    cfg = json.loads(cfg_path.read_text(encoding="utf-8-sig"))
    res, fb = compute(cfg)
    expect = write_workbook(cfg, res, out, fb.ledger())
    rec = reconcile_cells(out, expect, res["rounding"].decimals)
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
        "rounding": {**res["rounding"].as_dict(), "stages": res["stages"]},
        "provenance": fb.ledger(),
    }


def main() -> None:
    ap = argparse.ArgumentParser(description="Build a penny-exact subcontractor interim payment application.")
    ap.add_argument("--config-json", required=True)
    ap.add_argument("--out", required=True)
    args = ap.parse_args()
    try:
        res = build(Path(args.config_json), Path(args.out))
    except NeedsEngineer as err:
        emit_provisional(err, language=json.loads(Path(args.config_json).read_text(encoding="utf-8-sig")).get("language"),
                         findings=getattr(err, "findings", None), provisional=getattr(err, "provisional", None))
        return
    except ValueError as exc:  # GateError and req_dec's [ZERO_ASSUMPTION_GATE] ValueError: a human decision, so an envelope
        if "[ZERO_ASSUMPTION_GATE]" not in str(exc) and not isinstance(exc, GateError):
            raise
        err = exc if isinstance(exc, GateError) else GateError(str(exc))
        emit_needs_engineer(err.as_needs_engineer(),
                            language=json.loads(Path(args.config_json).read_text(encoding="utf-8-sig")).get("language"))
    print(json.dumps(res, ensure_ascii=False, indent=2))
    if res["status"] != "ok":
        sys.exit(5)


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
