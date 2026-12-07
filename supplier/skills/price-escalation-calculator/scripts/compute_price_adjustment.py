#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""CharterQS index-linked price adjustment (contract price escalation) calculator.

Reproduces a published adjustment formula of the form used by FIDIC 13.8, the MDB harmonised conditions and most public
authority escalation clauses:

    Pn = a + b * Ln/Lo + c * Mn/Mo + ...            adjustment = V * (Pn - 1)

No coefficient, index, date rule, rounding step or threshold is built in. Every one is a Fact (`qs_eitl`): cited to the
contract's table of adjustment data, the published index series, the payment certificate, or confirmed by the Engineer.
The engine:
- refuses coefficients that do not add up to 1 (or 100) and asks which figure in the table is wrong;
- builds composite indices only from cited component weights (e.g. a fuel index stated as 1 x petrol + 5 x diesel);
- applies the contract's late-completion rule (e.g. FIDIC 13.8: the lower of each index at the expiry of the Time for
  Completion and the current index) only when the contract states it and the period is after that date;
- applies a dead band / threshold only as the contract states it (no adjustment within it, or only the excess);
- marks provisional indices, which the contract requires to be recalculated when the final index is published;
- writes every term as a live formula, recalculates the workbook in LibreOffice and reconciles it with the Decimal
  engine; compares every computed figure with the figure printed in the certificate, and asks when they differ.

Exit codes: 3 = NEEDS_ENGINEER (missing / uncited / conflicting fact, or a structural gate), 4 = no contract supplied,
5 = LibreOffice reconciliation mismatch.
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
from qs_commercial_xlsx import ROUNDING_MODES, Rounding, reconcile_cells  # noqa: E402
from qs_eitl import FactBook, NeedsEngineer  # noqa: E402
from qs_excel_engine import auto_fit_columns  # noqa: E402
from qs_party_facts import (Ctx, GateError, Question, cited, emit, fact_source, gate, is_provisional,  # noqa: E402
                            mark_input, printed_check, printed_parts_check, src_text, style_header, write_flags,
                            write_provenance)

ROLE = "supplier"


def _rounding(fb: FactBook, obj: dict[str, Any], key: str, what: str, what_ar: str,
              impact: str) -> Rounding | str | None:
    v = cited(fb, obj, key, f"rounding.{key}",
              f"Does the contract (or the certificate's stated method) round {what}, and to how many decimals in which "
              "mode? Answer NONE if it is not rounded. (Rounding seen in printed figures is not a rule until confirmed.)",
              f"هل يقرّب العقد (أو الطريقة المعتمدة في الشهادة) {what_ar}، وإلى كم منزلة عشرية وبأي طريقة؟ "
              "أجب NONE إذا لم يُقرَّب. (التقريب الظاهر في الأرقام المطبوعة ليس قاعدة حتى يؤكَّد.)",
              kind="text", impact=impact, why=f"rounding {what} changes the adjustment")
    if v is None:
        return None
    if v == "NONE":
        return "NONE"
    gate(isinstance(v, dict) and set(v) == {"decimals", "mode"},
         f"rounding.{key} must be \"NONE\" or {{\"decimals\": n, \"mode\": one of {sorted(ROUNDING_MODES)}}}.")
    try:
        return Rounding(int(v["decimals"]), str(v["mode"]))
    except ValueError as exc:
        raise GateError(str(exc)) from None


def _q(r: Rounding | str | None, x: Decimal) -> Decimal:
    return x if r in (None, "NONE") else r.q(x)  # type: ignore[union-attr]


def _xl(r: Rounding | str | None, expr: str) -> str:
    return expr if r in (None, "NONE") else r.xl(expr)  # type: ignore[union-attr]


def _index(fb: FactBook, el: dict[str, Any], key: str, name: str, when: str, pay_cur: Any,
           idx_cur: Any) -> dict[str, Any] | None:
    """An index is a cited Fact, or a composite of cited component weights x cited component indices. When the
    contract names an index currency other than the currency of payment, the index is converted at the cited exchange
    rate of its own date (FIDIC 13.8 / ADB Appendix 2 E pattern); rate, direction and date are each Facts."""
    spec = el.get(key)
    if isinstance(spec, dict) and "components" in spec:
        comps = spec.get("components") or []
        gate(bool(comps), f"element '{name}': {key}.components is empty.")
        total, parts, ok = Decimal(0), [], True
        for i, c in enumerate(comps):
            label = str(c.get("label") or f"component {i + 1}")
            w = cited(fb, c, "weight", f"elements[{name}].{key}.{label}.weight",
                      f"What weight does the contract give '{label}' in the composite {name} index?",
                      f"ما الوزن الذي يعطيه العقد للمكوّن '{label}' في المؤشر المركّب {name}؟", impact="MATERIAL")
            x = cited(fb, c, "index", f"elements[{name}].{key}.{label}.index",
                      f"What is the published '{label}' index or price {when}, and where is it published?",
                      f"ما قيمة المؤشر أو السعر المنشور '{label}' {when}، وأين نُشر؟", impact="MATERIAL",
                      minimum=Decimal("0"))
            if w is None or x is None:
                ok = False
                continue
            total += w * x
            parts.append({"label": label, "weight": w, "index": x, "source": fact_source(c, "index"),
                          "provisional": is_provisional(c, "index")})
        if not ok:
            return None
        gate(total > 0, f"element '{name}': composite {key} is not positive.")
        out = {"value": total, "components": parts, "provisional": any(p["provisional"] for p in parts),
               "source": None}
    else:
        v = cited(fb, el, key, f"elements[{name}].{key}",
                  f"What is the {name} index {when}, and in which published series / table is it stated?",
                  f"ما قيمة مؤشر {name} {when}، وفي أي سلسلة أو جدول منشور وردت؟", impact="MATERIAL",
                  minimum=Decimal("0"))
        if v is None:
            return None
        gate(v > 0, f"element '{name}': {key} must be positive (division by the base index).")
        out = {"value": v, "components": None, "provisional": is_provisional(el, key), "source": fact_source(el, key)}
    out["raw"], out["fx"] = out["value"], None
    if idx_cur is None or pay_cur is None or str(idx_cur).strip().upper() == str(pay_cur).strip().upper():
        return out
    fx = (el.get("fx") or {}).get(key) or {}
    rate = cited(fb, fx, "rate", f"elements[{name}].fx.{key}.rate",
                 f"The {name} index is in {idx_cur} but payment is in {pay_cur}. What exchange rate applies {when} "
                 "(the date the contract fixes for this index), and which published source states it?",
                 f"مؤشر {name} بعملة {idx_cur} والدفع بعملة {pay_cur}. ما سعر الصرف المطبق {when} ومن أي مصدر منشور؟",
                 impact="DECISIVE", minimum=Decimal("0"))
    direction = cited(fb, fx, "direction", f"elements[{name}].fx.{key}.direction",
                      f"Is that rate quoted as {pay_cur} per 1 {idx_cur} (PAYMENT_PER_INDEX_UNIT) or {idx_cur} per 1 "
                      f"{pay_cur} (INDEX_PER_PAYMENT_UNIT)?", f"هل سعر الصرف {pay_cur} لكل 1 {idx_cur} أم العكس؟",
                      kind="enum", choices=["PAYMENT_PER_INDEX_UNIT", "INDEX_PER_PAYMENT_UNIT"], impact="DECISIVE")
    cited(fb, fx, "rate_date", f"elements[{name}].fx.{key}.rate_date", f"On which date is that {name} rate taken?",
          f"في أي تاريخ يؤخذ سعر صرف مؤشر {name}؟", kind="text", impact="MATERIAL")
    if rate is None or direction is None:
        return None
    gate(rate > 0, f"element '{name}': exchange rate for {key} must be positive.")
    out["fx"] = {"rate": rate, "direction": direction, "source": fact_source(fx, "rate")}
    out["value"] = out["raw"] * rate if direction == "PAYMENT_PER_INDEX_UNIT" else out["raw"] / rate
    return out


def compute(cfg: dict[str, Any], ctx: Ctx | None = None) -> dict[str, Any]:
    """Read every fact, compute every figure and flag the cited facts allow, then stop if anything is missing."""
    ctx = ctx or Ctx()
    fb = FactBook(cfg)
    flags, findings = ctx.flags, ctx.findings
    currency = cited(fb, cfg, "currency", "currency", "In which currency is this adjustment paid?",
                     "بأي عملة تُدفع هذه التسوية؟", kind="text", impact="MATERIAL")
    cur_dp = cited(fb, cfg, "currency_decimals", "currency_decimals",
                   "How many decimal places does the payment currency use?", "كم منزلة عشرية تستخدم عملة الدفع؟",
                   kind="int", minimum=Decimal(0), maximum=Decimal(4), impact="PRESENTATION")
    formula_src = cited(fb, cfg, "formula_source", "formula_source",
                        "Which clause / schedule of the contract states the adjustment formula?",
                        "أي بند أو جدول في العقد ينص على معادلة تعديل الأسعار؟", kind="text", impact="DECISIVE")
    basis = cited(fb, cfg, "coefficient_basis", "coefficient_basis",
                  "Are the coefficients in the table of adjustment data written as fractions (adding to 1) or as "
                  "percentages (adding to 100)?",
                  "هل المعاملات في جدول بيانات التعديل كسور مجموعها 1 أم نسب مئوية مجموعها 100؟",
                  kind="enum", choices=["FRACTION", "PERCENT"], impact="DECISIVE")
    scale = Decimal(100) if basis == "PERCENT" else Decimal(1)
    a = cited(fb, cfg, "fixed_coefficient", "fixed_coefficient",
              "What is the fixed (non-adjustable) coefficient 'a' in the table of adjustment data?",
              "ما قيمة المعامل الثابت (غير القابل للتعديل) 'a' في جدول بيانات التعديل؟", impact="DECISIVE",
              minimum=Decimal(0))
    for k, en, ar in (("base_date_rule", "On which date are the base indices (Lo, Mo ...) taken under the contract?",
                       "في أي تاريخ تؤخذ مؤشرات الأساس وفق العقد؟"),
                      ("current_date_rule", "On which date are the current indices (Ln, Mn ...) taken for this period?",
                       "في أي تاريخ تؤخذ المؤشرات الحالية لهذه الفترة وفق العقد؟")):
        cited(fb, cfg.get("index_dates") or {}, k, f"index_dates.{k}", en, ar, kind="text", impact="MATERIAL")
    rnd_cfg = cfg.get("rounding") or {}
    r_term = _rounding(fb, rnd_cfg, "element_term", "each element term (coefficient x current / base)",
                       "كل حد من حدود العناصر (المعامل × المؤشر الحالي / مؤشر الأساس)", "MATERIAL")
    r_factor = _rounding(fb, rnd_cfg, "factor", "the adjustment factor Pn", "معامل التعديل Pn", "MATERIAL")
    r_money = _rounding(fb, rnd_cfg, "adjustment", "the adjustment amount", "مبلغ التعديل", "PRESENTATION")

    late = cfg.get("late_completion") or {}
    after_tfc = cited(fb, late, "after_time_for_completion", "late_completion.after_time_for_completion",
                      "Is this payment period after the expiry of the Time for Completion (as extended)?",
                      "هل فترة الدفع هذه بعد انقضاء مدة الإنجاز (بعد أي تمديد)؟", kind="bool", impact="DECISIVE")
    late_rule = None
    if after_tfc:
        late_rule = cited(fb, late, "rule", "late_completion.rule",
                          "What does the contract say about indices after the Time for Completion? LOWER_OF_EACH_INDEX "
                          "(each index at expiry or the current index, whichever favours the Employer) or NOT_IN_CONTRACT.",
                          "ماذا ينص العقد بشأن المؤشرات بعد انقضاء مدة الإنجاز؟", kind="enum",
                          choices=["LOWER_OF_EACH_INDEX", "NOT_IN_CONTRACT"], impact="DECISIVE")

    elements = cfg.get("elements") or []
    gate(bool(elements), "the table of adjustment data has no adjustable elements.")
    names = [str(e.get("name") or "") for e in elements]
    gate(all(names) and len(set(names)) == len(names), "every element needs a unique 'name'.")
    any_fx = False
    rows: list[dict[str, Any]] = []
    for el in elements:
        name = str(el["name"])
        coef = cited(fb, el, "coefficient", f"elements[{name}].coefficient",
                     f"What coefficient does the table of adjustment data give the {name} element?",
                     f"ما المعامل الوارد في جدول بيانات التعديل لعنصر {name}؟", impact="DECISIVE", minimum=Decimal(0))
        cited(fb, el, "index_source", f"elements[{name}].index_source",
              f"Which published index series does the contract name for {name}?",
              f"ما سلسلة المؤشر المنشورة التي يحددها العقد لعنصر {name}؟", kind="text", impact="MATERIAL")
        idx_cur = None
        if "index_currency" in el:
            idx_cur = cited(fb, el, "index_currency", f"elements[{name}].index_currency",
                            f"In which currency is the {name} index published (the table's 'currency of index')?",
                            f"بأي عملة يُنشر مؤشر {name}؟", kind="text", impact="DECISIVE")
            any_fx = any_fx or (idx_cur is not None and currency is not None
                                and str(idx_cur).strip().upper() != str(currency).strip().upper())
        base = _index(fb, el, "base_index", name, "at the base date", currency, idx_cur)
        cur = _index(fb, el, "current_index", name, "at the adjustment date for this period", currency, idx_cur)
        tfc = None
        if after_tfc and late_rule == "LOWER_OF_EACH_INDEX":
            tfc = _index(fb, el, "index_at_time_for_completion", name, "on the date the contract fixes for the expiry "
                         "of the Time for Completion", currency, idx_cur)
        rows.append({"name": name, "coef": coef, "base": base, "cur": cur, "tfc": tfc, "el": el})
    conv_rule = None
    if any_fx:
        conv_rule = cited(fb, cfg, "index_conversion_rule", "index_conversion_rule",
                          "Which clause states how an index in another currency is converted into the currency of "
                          "payment (e.g. FIDIC 13.8: each index at the selling rate of its own date)?",
                          "أي بند ينص على تحويل المؤشر من عملته إلى عملة الدفع؟", kind="text", impact="DECISIVE")

    period = cfg.get("period") or {}
    cum = prev = None
    vw = period.get("value_of_work")
    if isinstance(vw, dict) and "product_of" in vw:
        # e.g. tons placed x binder content x base price: each factor a cited Fact, multiplied exactly
        value = Decimal(1)
        for i, f in enumerate(vw.get("product_of") or []):
            label = str(f.get("label") or f"factor {i + 1}")
            v = cited(fb, f, "fact", f"period.value_of_work.{label}",
                      f"What is '{label}' in the value adjusted this period, and where is it stated?",
                      f"ما قيمة '{label}' في القيمة المعدّلة لهذه الفترة، وأين وردت؟", impact="DECISIVE")
            value = value * v if (v is not None and value is not None) else None
        gate(bool(vw.get("product_of")), "period.value_of_work.product_of is empty.")
    elif "value_of_work" in period:
        value = cited(fb, period, "value_of_work", "period.value_of_work",
                      "What value of work (at contract prices, before adjustment) does this certificate adjust?",
                      "ما قيمة الأعمال (بأسعار العقد قبل التعديل) التي تعدّلها هذه الشهادة؟", impact="DECISIVE")
    else:
        cum = cited(fb, period, "cumulative_value", "period.cumulative_value",
                    "What is the cumulative value of work to date on this certificate (before adjustment)?",
                    "ما القيمة التراكمية للأعمال حتى تاريخه في هذه الشهادة (قبل التعديل)؟", impact="DECISIVE")
        prev = cited(fb, period, "previous_value", "period.previous_value",
                     "What value of work was already adjusted in previous certificates?",
                     "ما قيمة الأعمال التي سبق تعديلها في الشهادات السابقة؟", impact="DECISIVE")
        value = (cum - prev) if cum is not None and prev is not None else None

    band = cfg.get("dead_band") or {}
    band_applies = cited(fb, band, "applies", "dead_band.applies",
                         "Does the contract pay adjustment only beyond a threshold (dead band)? true or false.",
                         "هل يدفع العقد فروق الأسعار فقط إذا تجاوزت حدًا معينًا؟", kind="bool", impact="DECISIVE")
    band_pct = band_mode = None
    if band_applies:
        band_pct = cited(fb, band, "threshold_pct", "dead_band.threshold_pct",
                         "What threshold (percent change of Pn from 1) does the contract state?",
                         "ما الحد (نسبة التغير) الذي ينص عليه العقد؟", kind="percent", impact="DECISIVE")
        band_mode = cited(fb, band, "mode", "dead_band.mode",
                          "Beyond the threshold, is the full change paid (FULL_IF_EXCEEDED) or only the excess (EXCESS_ONLY)?",
                          "عند تجاوز الحد، هل يُدفع كامل التغير أم الزيادة عن الحد فقط؟", kind="enum",
                          choices=["FULL_IF_EXCEEDED", "EXCESS_ONLY"], impact="DECISIVE")
    band_excess = band_incl = None
    if band_applies and band_mode == "EXCESS_ONLY" and "excess_over_pct" in band:
        # some clauses trigger at one figure and pay the excess over another (e.g. trigger 10.1 %, excess over 10.0 %)
        band_excess = cited(fb, band, "excess_over_pct", "dead_band.excess_over_pct",
                            "Over which percentage is the excess paid, when it differs from the trigger threshold?",
                            "فوق أي نسبة تُدفع الزيادة إذا اختلفت عن حد التفعيل؟", kind="percent", impact="DECISIVE")

    # ---- everything the cited facts already establish, before any pending question stops the run ----
    printed = cfg.get("printed") or {}
    pterms = printed.get("terms") or {}
    if pterms and "factor" in printed:
        # the fixed part is the printed fixed term if the table prints one, else the cited fixed coefficient itself
        fixed = printed.get("fixed_term") or cfg.get("fixed_coefficient")
        parts = [fixed] + [pterms[r["name"]] for r in rows if r["name"] in pterms]
        if isinstance(fixed, dict) and len(parts) == len(rows) + 1:
            printed_parts_check(fb, cfg, "factor", "Printed adjustment factor vs its printed terms", parts,
                                printed["factor"], findings)
    if value is not None and value < 0:
        flags.append({"flag": "NEGATIVE_PERIOD_VALUE", "subject": "period", "detail": f"value of work {value} is negative"})
    if a is not None and basis is not None and all(r["coef"] is not None for r in rows):
        total_coef = a + sum((r["coef"] for r in rows), Decimal(0))
        if total_coef != scale:
            flags.append({"flag": "COEFFICIENTS_DO_NOT_ADD_UP", "subject": "table of adjustment data",
                          "detail": f"a + coefficients = {total_coef}, not {scale}"})
            q = Question("coefficients_sum", "the table of adjustment data must add up to its basis",
                         f"The coefficients add up to {total_coef}, not {scale}. Which figure in the table of adjustment "
                         "data is wrong, and what is the correct cited value?",
                         f"مجموع المعاملات {total_coef} وليس {scale}. أي رقم في جدول بيانات التعديل خاطئ وما قيمته الصحيحة الموثقة؟",
                         # the table and the stated basis contradict each other: both cited, so asked as a conflict
                         [{"value": str(total_coef), "source": {"type": "document", "file": "table of adjustment data",
                                                                "locator": "a + every cited coefficient"}},
                          {"value": str(scale), "source": fact_source(cfg, "coefficient_basis")}],
                         impact="DECISIVE")
            fb.missing.append({"field": "coefficients_sum", "reason": f"coefficients sum to {total_coef}, not {scale}",
                               "question": q.as_dict()})
    terms_ok = True
    term_sum = Decimal(0)
    for r in rows:
        for which in ("base", "cur", "tfc"):
            if r[which] is not None and r[which]["provisional"]:
                flags.append({"flag": "PROVISIONAL_INDEX", "subject": r["name"],
                              "detail": f"the {which} index is provisional: recalculate when the final index is published",
                              "source": r[which]["source"]})
        if r["coef"] is None or r["base"] is None or r["cur"] is None or after_tfc is None or \
                (after_tfc and (late_rule is None or (late_rule == "LOWER_OF_EACH_INDEX" and r["tfc"] is None))):
            terms_ok = False
            continue
        cur_v, used = r["cur"]["value"], "current"
        if r["tfc"] is not None and r["tfc"]["value"] < cur_v:
            cur_v, used = r["tfc"]["value"], "time_for_completion"
            flags.append({"flag": "LATE_COMPLETION_INDEX_APPLIED", "subject": r["name"],
                          "detail": f"index at the expiry of the Time for Completion {cur_v} is lower than the current "
                                    f"index {r['cur']['value']} and is used (cited late-completion rule)"})
        r["cur_used"], r["cur_used_from"] = cur_v, used
        r["term_raw"] = r["coef"] * cur_v / r["base"]["value"]
        if r_term is None:
            terms_ok = False
            ctx.partial[f"term {r['name']} (before the pending rounding answer)"] = r["term_raw"]
            continue
        r["term"] = _q(r_term, r["term_raw"])
        term_sum += r["term"]
        if r["name"] in pterms:
            printed_check(fb, cfg, f"term.{r['name']}", f"{r['name']} term", r["term"], pterms[r["name"]], findings,
                          inputs_note=f"{r['coef']} x {cur_v} / {r['base']['value']}", exact=r_term != "NONE")
    res: dict[str, Any] = {"fb": fb, "currency": currency, "cur_dp": cur_dp, "formula_source": formula_src,
                           "basis": basis, "scale": scale, "a": a, "rows": rows, "value": value, "cum": cum,
                           "prev": prev, "r_term": r_term, "r_factor": r_factor, "r_money": r_money,
                           "band": (band_applies, band_pct, band_mode, band_excess), "flags": flags, "findings": findings,
                           "conversion_rule": conv_rule}
    if terms_ok and a is not None and r_factor is not None and basis is not None:
        factor_scaled = _q(r_factor, a + term_sum)
        pn = factor_scaled / scale
        delta_pct = (pn - 1) * 100
        eff = pn
        if band_applies and band_pct is not None and abs(delta_pct) == band_pct:
            # only a change exactly AT the threshold needs the inclusive / exclusive reading: asked then, never assumed
            band_incl = cited(fb, band, "trigger_inclusive", "dead_band.trigger_inclusive",
                              f"The change is exactly {band_pct}%. Does reaching the threshold trigger the adjustment "
                              "(true: 'at least') or must it be exceeded (false: 'more than')?",
                              "التغير يساوي الحد تمامًا. هل يكفي بلوغ الحد لتفعيل التعديل أم يجب تجاوزه؟", kind="bool",
                              impact="DECISIVE")
        if band_applies is not None and (not band_applies or (band_pct is not None and band_mode is not None)) and \
                not (band_applies and abs(delta_pct) == band_pct and band_incl is None):
            if band_applies:
                inside = abs(delta_pct) < band_pct or (abs(delta_pct) == band_pct and not band_incl)
                if inside:
                    eff = Decimal(1)
                    flags.append({"flag": "WITHIN_DEAD_BAND", "subject": "Pn",
                                  "detail": f"change {delta_pct}% is within the {band_pct}% threshold: no adjustment"})
                elif band_mode == "EXCESS_ONLY":
                    sign = Decimal(1) if delta_pct > 0 else Decimal(-1)
                    over = band_excess if band_excess is not None else band_pct
                    eff = 1 + sign * (abs(delta_pct) - over) / 100
            res.update({"factor": factor_scaled, "pn": pn, "eff": eff, "band_incl": band_incl})
            if "factor" in printed:
                printed_check(fb, cfg, "factor", "Adjustment factor", factor_scaled, printed["factor"], findings,
                              inputs_note=f"a {a} + sum of element terms {term_sum}", exact=r_factor != "NONE")
            if value is not None:
                adjusted = value * eff
                if r_money is None:
                    ctx.partial["adjustment (before the pending rounding answer)"] = adjusted - value
                else:
                    res["adjustment"] = _q(r_money, adjusted - value)
                    if "adjustment" in printed:
                        printed_check(fb, cfg, "adjustment", "Adjustment amount", res["adjustment"],
                                      printed["adjustment"], findings, inputs_note=f"{value} x ({eff} - 1)")
                if "adjusted_value" in printed:
                    printed_check(fb, cfg, "adjusted_value", "Adjusted value of work", adjusted,
                                  printed["adjusted_value"], findings, inputs_note=f"{value} x {eff}")
        else:
            ctx.partial["Pn (before the pending dead-band answers)"] = pn
    if value is not None and "value_of_work" in printed:
        printed_check(fb, cfg, "value_of_work", "Value of work this period", value, printed["value_of_work"], findings,
                      inputs_note="cumulative value - previous value")
    fb.require_complete()
    return res


def write_workbook(out: Path, res: dict[str, Any]) -> list[tuple[str, str, Decimal]]:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Adjustment"
    ws.append(["Element", "Coefficient", "Base index", "Current index used", "Term (coef x current / base)",
               "Current index from", "Citation (current index)", "Base FX rate", "Current FX rate", "FX direction"])
    style_header(ws, 10, ROLE)
    expected: list[tuple[str, str, Decimal]] = []
    ws.append(["Fixed (non-adjustable) a", float(res["a"]), None, None, "=B2", "", ""])
    mark_input(ws.cell(2, 2))
    expected.append(("Adjustment", "E2", res["a"]))
    for r in res["rows"]:
        used = r["cur"] if r["cur_used_from"] == "current" else r["tfc"]
        ws.append([r["name"], float(r["coef"]), float(r["base"]["raw"]), float(used["raw"]), None,
                   r["cur_used_from"], src_text(used["source"]) if used["source"] else "composite (see Provenance)"])
        n = ws.max_row
        for c in (2, 3, 4):
            mark_input(ws.cell(n, c))
        base_x, cur_x = f"C{n}", f"D{n}"
        if r["base"]["fx"] is not None and used["fx"] is not None:
            ws.cell(n, 8).value = float(r["base"]["fx"]["rate"])
            ws.cell(n, 9).value = float(used["fx"]["rate"])
            ws.cell(n, 10).value = used["fx"]["direction"]
            mark_input(ws.cell(n, 8))
            mark_input(ws.cell(n, 9))
            op = "*" if used["fx"]["direction"] == "PAYMENT_PER_INDEX_UNIT" else "/"
            base_x, cur_x = f"(C{n}{op}H{n})", f"(D{n}{op}I{n})"
        ws.cell(n, 5).value = "=" + _xl(res["r_term"], f"B{n}*{cur_x}/{base_x}")
        expected.append(("Adjustment", f"E{n}", r["term"]))
    last = ws.max_row
    ws.append(["Coefficients total", f"=SUM(B2:B{last})", None, None, None, "", ""])
    tot_row = ws.max_row
    expected.append(("Adjustment", f"B{tot_row}", res["scale"]))
    ws.append(["Adjustment factor (as tabulated)", None, None, None, "=" + _xl(res["r_factor"], f"SUM(E2:E{last})"), "", ""])
    f_row = ws.max_row
    expected.append(("Adjustment", f"E{f_row}", res["factor"]))
    ws.append(["Pn (fraction)", None, None, None, f"=E{f_row}/{res['scale']}", "", ""])
    pn_row = ws.max_row
    expected.append(("Adjustment", f"E{pn_row}", res["pn"]))
    band_applies, band_pct, band_mode, band_excess = res["band"]
    if band_applies:
        ws.append(["Threshold (%)", float(band_pct), None, None, None, band_mode, ""])
        mark_input(ws.cell(ws.max_row, 2))
        t = ws.max_row
        ws.append(["Excess paid over (%)", float(band_excess if band_excess is not None else band_pct), None, None,
                   None, "", ""])
        mark_input(ws.cell(ws.max_row, 2))
        x = ws.max_row
        within = f"ABS((E{pn_row}-1)*100){'<=' if res.get('band_incl') is False else '<'}B{t}"
        if band_mode == "EXCESS_ONLY":
            eff_f = f"=IF({within},1,1+SIGN(E{pn_row}-1)*(ABS((E{pn_row}-1)*100)-B{x})/100)"
        else:
            eff_f = f"=IF({within},1,E{pn_row})"
        ws.append(["Effective factor after threshold", None, None, None, eff_f, "", ""])
    else:
        ws.append(["Effective factor", None, None, None, f"=E{pn_row}", "", ""])
    eff_row = ws.max_row
    expected.append(("Adjustment", f"E{eff_row}", res["eff"]))
    if res["cum"] is not None:
        ws.append(["Cumulative value of work", float(res["cum"]), None, None, None, "", ""])
        mark_input(ws.cell(ws.max_row, 2))
        c_row = ws.max_row
        ws.append(["Less value adjusted previously", float(res["prev"]), None, None, None, "", ""])
        mark_input(ws.cell(ws.max_row, 2))
        ws.append(["Value of work this period (V)", None, None, None, f"=B{c_row}-B{c_row + 1}", "", ""])
    else:
        ws.append(["Value of work this period (V)", float(res["value"]), None, None, f"=B{ws.max_row + 1}", "", ""])
        mark_input(ws.cell(ws.max_row, 2))
    v_row = ws.max_row
    expected.append(("Adjustment", f"E{v_row}", res["value"]))
    ws.append(["Adjusted value (V x factor)", None, None, None, f"=E{v_row}*E{eff_row}", "", ""])
    expected.append(("Adjustment", f"E{ws.max_row}", res["value"] * res["eff"]))
    ws.append([f"Adjustment amount ({res['currency']})", None, None, None,
               "=" + _xl(res["r_money"], f"E{ws.max_row}-E{v_row}"), "", ""])
    expected.append(("Adjustment", f"E{ws.max_row}", res["adjustment"]))
    auto_fit_columns(ws)
    write_flags(wb, res["flags"], ROLE)
    write_provenance(wb, res["fb"].ledger(), ROLE)
    wb.save(str(out))
    return expected


def main() -> None:
    ap = argparse.ArgumentParser(description="Index-linked contract price adjustment (FIDIC 13.8-style), fact-gated.")
    ap.add_argument("--config-json")
    ap.add_argument("--out", default="Price_Adjustment.xlsx")
    args = ap.parse_args()
    if not args.config_json:
        print("[AGENT_SCHEMA_REQUIRED] Write a PriceAdjustmentContract (see references/formula-patterns.md) and pass "
              "--config-json.", file=sys.stderr)
        sys.exit(4)
    cfg = json.loads(Path(args.config_json).read_text(encoding="utf-8-sig"))
    ctx = Ctx()
    try:
        res = compute(cfg, ctx)
    except NeedsEngineer as err:
        emit(err, cfg, ctx)
        return
    except GateError as exc:
        print(str(exc), file=sys.stderr)
        sys.exit(3)
    out = Path(args.out)
    expected = write_workbook(out, res)
    # reconcile at the finest precision any computed figure is stated in (the term / factor rounding), never coarser
    dps = [r.decimals for r in (res["r_term"], res["r_factor"], res["r_money"]) if isinstance(r, Rounding)]
    rec = reconcile_cells(out, expected, max(dps + [int(res["cur_dp"]), 6]))
    status = "ok" if rec["status"] in ("ok", "NOT_VERIFIED") else "RECONCILIATION_MISMATCH"
    out_json = {
        "status": status, "currency": res["currency"], "formula_source": res["formula_source"],
        "coefficient_basis": res["basis"], "workbook": str(out),
        "terms": {r["name"]: {"coefficient": str(r["coef"]), "base": str(r["base"]["value"]),
                              "current_used": str(r["cur_used"]), "current_from": r["cur_used_from"],
                              "base_fx": str(r["base"]["fx"]["rate"]) if r["base"]["fx"] else None,
                              "term": str(r["term"])} for r in res["rows"]},
        "index_conversion_rule": res["conversion_rule"],
        "factor_as_tabulated": str(res["factor"]), "pn": str(res["pn"]), "effective_factor": str(res["eff"]),
        "value_of_work": str(res["value"]), "adjustment": str(res["adjustment"]),
        "printed_checks": res["findings"], "flags": res["flags"],
        "formula_verification": rec, "provenance": res["fb"].ledger(),
    }
    print(json.dumps(out_json, ensure_ascii=False, indent=2, default=str))
    if status != "ok":
        sys.exit(5)


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
