#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""PQS Multi-Contractor Tender Evaluation: arithmetic correction, dependent and fixed items, non-PS discounts,
unbalanced-rate and front-loading detection, ranking, and a live-formula evaluation workbook.

Strict EITL: every rule that changes money or a decision is a Fact read through qs_eitl.FactBook, cited from the
Instructions to Bidders / tender documents or confirmed by the Engineer:
- money rounding (`rounding.minor_unit_decimals`, `rounding.mode`) and the rounding stages `rounding.line_amounts`,
  `rounding.subtotals`, `rounding.percentage_amounts` ("round" | "carry_unrounded"); `extension_rounding` ("line" =
  every stage rounds, "total_only" = none does) is accepted as a cited shorthand for the stages not given one by one.
  A stage is a rule: it is cited to the words that state it or confirmed, never deduced from how a total was printed;
- `arithmetic_correction_rule` ("unit_rate_governs" | "amount_governs" | "error_is_major_deviation") is asked
  (DECISIVE) only when a bidder's rate x quantity actually differs from its stated amount;
- `words_figures_rule` ("words_govern" | "figures_govern") is asked (DECISIVE) only when an amount or rate written in
  words (`total_in_words`, `submitted_rates_in_words`, `submitted_amounts_in_words`) reads differently from its figures;
  the words are read exactly by qs_number_words (English / Arabic) and an unreadable phrase is asked, never guessed;
- `provisional_sum_total` (0 is a Fact too) and `unbalanced_reference` ("pte" | "median_of_bidders");
- every detection threshold (`unbalanced_rate_ratio_limit`, `unbalanced_low_ratio_limit`, `frontload_share_delta_limit_pct`,
  `abnormally_low_pct_of_pte`) is a sourced value or a sourced "not_applied" decision - there is no conventional default;
- `early_stage_item_ids` (which lines are early-stage cash-flow items) is a sourced list when front-loading is tested.
Every PTE line and every bidder record carries its own citation. A missing Fact exits 3 with NEEDS_ENGINEER.
"""

from __future__ import annotations

import argparse
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import get_column_letter

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_contract_ledger import (  # noqa: E402
    NOT_APPLIED, FactBook, Money, NeedsEngineer, add_provenance_sheet, ask, begin, check_source, gap, get_rule, load_config,
    money_from_facts, recalc_cell_values, rule_or_not_applied, run_engine, source_text, stop_with,
)
from qs_rule_facts import places, unit_of  # noqa: E402
from qs_number_words import amount_in_words  # noqa: E402
from qs_rule_facts import CARRY, ROUND, read_stage  # noqa: E402
from qs_excel_engine import FILL_ALERT, FILL_BEST, FILL_NAVY, FONT_FORMULA, FONT_FORMULA_BOLD, FONT_HEADER, auto_fit_columns, recalculate_and_verify_xlsx, to_decimal  # noqa: E402

ZERO = Decimal("0")
HUNDRED = Decimal("100")
BASES = ("fixed_amount", "measured", "pct_of_measured_subtotal")
CORRECTION_RULES = ["amount_governs", "error_is_major_deviation", "unit_rate_governs"]
WORDS_RULES = ["figures_govern", "words_govern"]
SHORTHAND = {"line": ROUND, "total_only": CARRY}


def _median(vals: list[Decimal]) -> Decimal | None:
    """Exact Decimal median (mean of the two middle values for an even count)."""
    if not vals:
        return None
    s = sorted(vals)
    n = len(s)
    return s[n // 2] if n % 2 else (s[n // 2 - 1] + s[n // 2]) / 2


def _ids_fact(fb: FactBook, path: str, en: str, ar: str) -> set[str] | None:
    raw = fb.cfg.get(path)
    if not isinstance(raw, dict) or not isinstance(raw.get("value"), list):
        fb.missing.append(gap(path, "is not given as a sourced list of item ids", en, ar).missing[0])
        return None
    if not check_source(fb, path, raw.get("source"), en, ar):
        return None
    fb.used.append({"field": path, "value": str(raw["value"]), "source": raw["source"]})
    return {str(x) for x in raw["value"]}


CORRECTION_Q = ("A bidder's rate x quantity differs from its stated amount ({ex}). What do the Instructions to Bidders say: the unit rate "
                "governs, the amount governs, or an arithmetic error is a major deviation (the tender as read out is final and the bid is "
                "non-responsive)?",
                "يختلف حاصل ضرب السعر في الكمية عن المبلغ المكتوب ({ex}). ماذا تنص تعليمات المناقصين: السعر هو المعتمد، أم المبلغ، أم يعد الخطأ "
                "الحسابي انحرافا جوهريا يستبعد العطاء؟")
WORDS_Q = ("An amount in words differs from the same amount in figures ({ex}). What do the bidding documents say governs: the words or "
           "the figures?", "يختلف المبلغ بالحروف عن المبلغ بالأرقام ({ex}). ماذا تنص وثائق المناقصة: الحروف هي المعتمدة أم الأرقام؟")


def scan_bid_discrepancies(cfg: dict[str, Any]) -> dict[str, list[dict[str, Any]]]:
    """Before any other question: every place where a bid states one figure two ways, judged at the bid's own printed
    precision (no rounding rule is needed to see a difference of a whole printed unit or more):
    rate x bill quantity against the bidder's amount, and words against figures (rates, amounts, the tender sum)."""
    out: dict[str, list[dict[str, Any]]] = {"arithmetic": [], "words": []}
    raw_dec = (cfg.get("rounding") or {}).get("minor_unit_decimals") if isinstance(cfg.get("rounding"), dict) else None
    cited_dec = int(raw_dec["value"]) if isinstance(raw_dec, dict) and str(raw_dec.get("value", "")).isdigit() else None
    qty = {str(it.get("master_boq_id")): it.get("quantity") for it in cfg.get("pte_items") or [] if it.get("pricing_basis") == "measured"}

    def words_value_of(entry: Any, fig_raw: Any) -> Decimal | None:
        # One reader: the agent's own recorded reading of the cited words wins (compared exactly); the engine's reader
        # is used only when no reading is recorded, with the cited minor unit (or the figure's own printed decimals).
        if isinstance(entry, dict) and entry.get("reading") is not None:
            rd = entry["reading"]
            return to_decimal(rd.get("value") if isinstance(rd, dict) else rd)
        text = str(entry.get("text") if isinstance(entry, dict) else entry or "")
        minor = tuple(str(w) for w in ((entry.get("minor_unit_words") if isinstance(entry, dict) else None) or []))
        return amount_in_words(text, cited_dec if cited_dec is not None else places(fig_raw), minor)

    for c in cfg.get("contractors") or []:
        name = str(c.get("name"))
        rates, amts = c.get("submitted_rates") or {}, c.get("submitted_amounts") or {}
        for mid, q in qty.items():
            r, a = to_decimal(rates.get(mid)), to_decimal(amts.get(mid))
            qd = to_decimal(q)
            if r is None or a is None or qd is None:
                continue
            if abs(a - qd * r) >= unit_of(amts.get(mid), decimals=cited_dec):
                out["arithmetic"].append({"flag": "BID_ARITHMETIC_DISCREPANCY", "contractor": name, "item": mid, "quantity": str(qd), "rate": str(r),
                                          "stated_amount": str(a), "rate_x_quantity": str(qd * r), "difference": str(a - qd * r), "impact": "DECISIVE"})
        for kind, words_map, figs in (("RATE", c.get("submitted_rates_in_words") or {}, rates), ("AMOUNT", c.get("submitted_amounts_in_words") or {}, amts)):
            for mid, entry in words_map.items():
                text = str(entry.get("text") if isinstance(entry, dict) else entry or "")
                fig = to_decimal(figs.get(mid))
                wv = words_value_of(entry, figs.get(mid))
                if wv is not None and fig is not None and wv != fig:
                    out["words"].append({"flag": f"WORDS_FIGURES_{kind}_DISCREPANCY", "contractor": name, "item": mid, "words": text,
                                         "words_value": str(wv), "figures": str(fig), "impact": "DECISIVE"})
        if c.get("total_in_words") is not None and c.get("opening_readout_total") is not None:
            entry = c["total_in_words"]
            text = str(entry.get("text") if isinstance(entry, dict) else entry or "")
            fig = to_decimal(c.get("opening_readout_total"))
            wv = words_value_of(entry, c.get("opening_readout_total"))
            if wv is not None and fig is not None and wv != fig:
                out["words"].append({"flag": "WORDS_FIGURES_TOTAL_DISCREPANCY", "contractor": name, "item": "TENDER_SUM", "words": text,
                                     "words_value": str(wv), "figures": str(fig), "impact": "DECISIVE"})
    return out


def provisional_ranking(cfg: dict[str, Any]) -> dict[str, Any]:
    """How the governing rules would move the order of the bids, on the measured items only, before they are answered:
    the sum of stated amounts (amounts govern) and the sum of rate x quantity (rates govern). Not a ranking."""
    qty = {str(it.get("master_boq_id")): to_decimal(it.get("quantity")) for it in cfg.get("pte_items") or [] if it.get("pricing_basis") == "measured"}
    rows = []
    for c in cfg.get("contractors") or []:
        rates, amts = c.get("submitted_rates") or {}, c.get("submitted_amounts") or {}
        by_amt = sum((to_decimal(amts.get(k)) or (qty[k] * (to_decimal(rates.get(k)) or ZERO)) for k in qty if qty[k] is not None), ZERO)
        by_rate = sum((qty[k] * to_decimal(rates.get(k)) if to_decimal(rates.get(k)) is not None else (to_decimal(amts.get(k)) or ZERO)
                       for k in qty if qty[k] is not None), ZERO)
        rows.append({"contractor": str(c.get("name")), "measured_if_amounts_govern": str(by_amt), "measured_if_rates_govern": str(by_rate),
                     "opening_readout_total": c.get("opening_readout_total")})
    order_a = [r["contractor"] for r in sorted(rows, key=lambda r: Decimal(r["measured_if_amounts_govern"]))]
    order_r = [r["contractor"] for r in sorted(rows, key=lambda r: Decimal(r["measured_if_rates_govern"]))]
    return {"status": "PROVISIONAL", "note": "measured items only, unrounded, before discounts, fixed items and provisional sums; not a ranking",
            "bids": rows, "order_if_amounts_govern": order_a, "order_if_rates_govern": order_r,
            "governing_rule_changes_the_order": order_a != order_r}


def read_facts(cfg: dict[str, Any]) -> tuple[FactBook, dict[str, Any]]:
    begin(cfg)
    fb = FactBook(cfg)
    # The governing rules decide the ranking (DECISIVE), so they are found and asked before any threshold question.
    scan = scan_bid_discrepancies(cfg)
    early: dict[str, Any] = {}
    if scan["arithmetic"]:
        a = scan["arithmetic"][0]
        ex = f"{a['contractor']} item {a['item']}: {a['quantity']} x {a['rate']} = {a['rate_x_quantity']}, stated {a['stated_amount']}"
        early["arithmetic_correction_rule"] = get_rule(fb, "arithmetic_correction_rule", ask(
            "arithmetic_correction_rule", CORRECTION_Q[0].format(ex=ex), CORRECTION_Q[1].format(ex=ex),
            f"decides each corrected total and whether the bid stays responsive ({len(scan['arithmetic'])} discrepancies)", impact="DECISIVE"),
            kind="enum", choices=CORRECTION_RULES, impact="DECISIVE")
    if scan["words"]:
        w = scan["words"][0]
        ex = f"{w['contractor']} {w['item']}: words '{w['words']}' = {w['words_value']}, figures {w['figures']}"
        early["words_figures_rule"] = get_rule(fb, "words_figures_rule", ask(
            "words_figures_rule", WORDS_Q[0].format(ex=ex), WORDS_Q[1].format(ex=ex),
            f"decides the tender sum and can change the ranking ({len(scan['words'])} discrepancies)", impact="DECISIVE"),
            kind="enum", choices=WORDS_RULES, impact="DECISIVE")
    f: dict[str, Any] = {"money": money_from_facts(fb), "early_rules": early, "scan": scan}
    short = None
    if cfg.get("extension_rounding") is not None:
        short = get_rule(fb, "extension_rounding", ask(
            "extension_rounding", "Does the tender state that each line extension is rounded to the currency minor unit (line), or only the totals "
            "(total_only)? Cite the words; a rounding rule is never deduced from the printed totals.",
            "هل تنص المناقصة على تقريب كل حاصل ضرب بند (line) أم الإجماليات فقط (total_only)؟ اذكر النص؛ لا تستنتج القاعدة من الأرقام المطبوعة.",
            "rounding convention of the bid tab", impact="PRESENTATION"), kind="enum", choices=["line", "total_only"], impact="PRESENTATION")
    pte_items_cfg = cfg.get("pte_items") or []
    discounted = any(to_decimal(c.get("discount_pct")) not in (None, ZERO) for c in (cfg.get("contractors") or []))
    needed = ["line_amounts"]
    if discounted or any(it.get("pricing_basis") == "pct_of_measured_subtotal" for it in pte_items_cfg):
        needed += ["subtotals", "percentage_amounts"]
    rounding_cfg = cfg.get("rounding") if isinstance(cfg.get("rounding"), dict) else {}
    stages: dict[str, str | None] = {}
    for st in needed:
        if rounding_cfg.get(st) is not None or short is None:
            stages[st] = read_stage(fb, "rounding", st)
            if short is not None and stages[st] is not None and stages[st] != SHORTHAND[short]:
                fb.missing.append(gap(f"rounding.{st}", f"is {stages[st]!r} but extension_rounding {short!r} says {SHORTHAND[short]!r}",
                                      f"The rounding stage '{st}' ({stages[st]}) contradicts extension_rounding ({short}). Which does the tender state?",
                                      f"مرحلة التقريب '{st}' تخالف extension_rounding. أيهما تنص عليه المناقصة؟", impact="PRESENTATION").missing[0])
        else:
            stages[st] = SHORTHAND[short]
    f["stages"] = stages
    f["rounding"] = short
    f["ps"] = fb.get("provisional_sum_total", ask(
        "provisional_sum_total", "What total of Provisional Sums / owner allowances outside the measured items does every bidder carry (0 if none)?",
        "ما إجمالي المبالغ الاحتياطية / مخصصات المالك خارج البنود المقاسة التي يحملها كل عطاء (0 إن لم توجد)؟", "added to every corrected total"), minimum=ZERO)
    contractors = cfg.get("contractors") or []
    f["reference"] = get_rule(fb, "unbalanced_reference", ask(
        "unbalanced_reference", "Against what are unbalanced rates judged: the Pre-Tender Estimate rates, or the median of the other bidders' rates?",
        "بماذا تقارن الأسعار غير المتوازنة: بأسعار التقدير الاسترشادي، أم بوسيط أسعار المتقدمين الآخرين؟", "unbalanced-rate benchmark"),
        kind="enum", choices=["median_of_bidders", "pte"])
    f["hi"] = rule_or_not_applied(fb, "unbalanced_rate_ratio_limit", ask(
        "unbalanced_rate_ratio_limit", "Above what ratio to the reference rate is a bid rate treated as unbalanced (high) for this evaluation, or is the check not applied?",
        "فوق أي نسبة من السعر المرجعي يعتبر سعر العطاء غير متوازن (مرتفع) في هذا التقييم، أم لا يطبق الفحص؟", "decides unbalanced flags"), minimum=ZERO)
    f["lo"] = rule_or_not_applied(fb, "unbalanced_low_ratio_limit", ask(
        "unbalanced_low_ratio_limit", "Below what ratio to the reference rate is a bid rate treated as abnormally low, or is the check not applied?",
        "تحت أي نسبة من السعر المرجعي يعتبر سعر العطاء منخفضا بشكل غير طبيعي، أم لا يطبق الفحص؟", "decides low-rate flags"), minimum=ZERO)
    f["fl"] = rule_or_not_applied(fb, "frontload_share_delta_limit_pct", ask(
        "frontload_share_delta_limit_pct", "By how many percentage points may a bidder's early-stage share exceed the reference share before it is flagged as front-loaded, or is the check not applied?",
        "بكم نقطة مئوية يمكن أن تزيد حصة الأعمال المبكرة في العطاء عن الحصة المرجعية قبل اعتباره تحميلا أماميا، أم لا يطبق الفحص؟", "decides front-loading flags"),
        minimum=ZERO)
    if f["fl"] not in (None, NOT_APPLIED):
        f["early"] = _ids_fact(fb, "early_stage_item_ids", "Which bill items are early-stage cash-flow items (for example mobilisation, earthworks, substructure)?",
                               "ما بنود المقايسة التي تعد أعمالا مبكرة في التدفق النقدي (مثل التجهيز والحفر والأساسات)؟")
    else:
        f["early"] = set()
    f["al"] = rule_or_not_applied(fb, "abnormally_low_pct_of_pte", ask(
        "abnormally_low_pct_of_pte", "Below what percentage of the Pre-Tender Estimate is a whole tender abnormally low, or is the check not applied?",
        "تحت أي نسبة من التقدير الاسترشادي يعتبر العطاء كله منخفضا بشكل غير طبيعي، أم لا يطبق الفحص؟", "decides the abnormally-low flag"), kind="percent")
    for i, it in enumerate(cfg.get("pte_items") or []):
        iid = it.get("master_boq_id", i)
        check_source(fb, f"pte_items[{iid}].source", it.get("source"), f"Where is bill item {iid} written (file and page / row)?", f"أين ورد البند {iid} (الملف والصفحة / السطر)؟")
        if it.get("pricing_basis") not in BASES:
            fb.missing.append(gap(f"pte_items[{iid}].pricing_basis", f"must be one of {list(BASES)} ({it.get('pricing_basis')!r})",
                                  f"Is bill item {iid} measured (qty x rate), a percentage of the measured subtotal, or a fixed amount every bidder must carry?",
                                  f"هل البند {iid} مقاس (كمية في سعر)، أم نسبة من إجمالي البنود المقاسة، أم مبلغ ثابت يحمله كل متقدم؟").missing[0])
    for i, c in enumerate(contractors):
        name = c.get("name", i)
        check_source(fb, f"contractors[{name}].source", c.get("source"), f"Where is the priced bid of {name} (file and page)?", f"أين العطاء المسعر للمتقدم {name} (الملف والصفحة)؟")
        if "discount_pct" not in c:
            fb.missing.append(gap(f"contractors[{name}].discount_pct", "is not stated (0 only when the form of bid offers none)",
                                  f"Does the form of bid of {name} offer a discount? Give the percentage, or 0.", f"هل يتضمن نموذج عطاء {name} خصما؟ اذكر النسبة أو 0.", impact="DECISIVE").missing[0])
        elif to_decimal(c.get("discount_pct")) not in (None, ZERO) and not isinstance(c.get("discount_applies_to_provisional_sum"), bool):
            fb.missing.append(gap(f"contractors[{name}].discount_applies_to_provisional_sum", "is not stated",
                                  f"Does the discount of {name} apply to Provisional Sums and fixed allowances too?", f"هل يسري خصم {name} على المبالغ الاحتياطية والمخصصات الثابتة أيضا؟", impact="DECISIVE").missing[0])
    return fb, f


def evaluate_tenders(cfg: dict[str, Any], out_xlsx: Path) -> dict[str, Any]:
    pte_items: list[dict[str, Any]] = cfg.get("pte_items") or []
    contractors: list[dict[str, Any]] = cfg.get("contractors") or []
    if not pte_items or not contractors:
        raise gap("pte_items", "or contractors is empty", "Which bill items and which bidders' priced bills are to be evaluated?", "ما بنود المقايسة وما العطاءات المسعرة المطلوب تقييمها؟")
    fb, f = read_facts(cfg)
    if fb.missing:
        stop_with(fb, f["scan"]["arithmetic"] + f["scan"]["words"], provisional=provisional_ranking(cfg))
    m: Money = f["money"]
    m.stages.update({k: v for k, v in f["stages"].items() if v is not None})
    reference = f["reference"]
    lazy: dict[str, Any] = {k: v for k, v in f["early_rules"].items() if v is not None}

    def need_rule(path: str, en: str, ar: str, choices: list[str], why: str) -> str | None:
        """A DECISIVE governing rule read only when the bids actually contain the discrepancy it governs."""
        if path not in lazy:
            lazy[path] = get_rule(fb, path, ask(path, en, ar, why, impact="DECISIVE"), kind="enum", choices=choices, impact="DECISIVE")
        return lazy[path]

    def correction_rule(example: str) -> str | None:
        return need_rule(
            "arithmetic_correction_rule",
            f"A bidder's rate x quantity differs from its stated amount ({example}). What do the Instructions to Bidders say: the unit rate governs, "
            "the amount governs, or an arithmetic error is a major deviation (the tender as read out is final and the bid is non-responsive)?",
            f"يختلف حاصل ضرب السعر في الكمية عن المبلغ المكتوب ({example}). ماذا تنص تعليمات المناقصين: السعر هو المعتمد، أم المبلغ، أم يعد الخطأ الحسابي انحرافا جوهريا يستبعد العطاء؟",
            CORRECTION_RULES, "decides each corrected total and whether the bid stays responsive")

    def words_rule(example: str) -> str | None:
        return need_rule(
            "words_figures_rule",
            f"An amount in words differs from the same amount in figures ({example}). What do the bidding documents say governs: the words or the figures?",
            f"يختلف المبلغ بالحروف عن المبلغ بالأرقام ({example}). ماذا تنص وثائق المناقصة: الحروف هي المعتمدة أم الأرقام؟",
            WORDS_RULES, "decides the tender sum and can change the ranking")

    def read_words(entry: Any, field: str, bid_src: Any) -> tuple[Decimal | None, str, Any]:
        """(value read from the words, the words as written, their source). An unreadable phrase is asked."""
        if isinstance(entry, dict):
            text, src = str(entry.get("text") or ""), entry.get("source") or bid_src
            minor = tuple(str(w) for w in (entry.get("minor_unit_words") or []))
            if entry.get("reading") is not None:  # the Engineer's reading of a phrase the reader could not parse
                sub = FactBook({"r": entry.get("reading")})
                v = sub.get("r", ask(f"{field}.reading", f"What amount do the words '{text}' state?", f"ما المبلغ الذي تذكره العبارة '{text}'؟",
                                     impact="DECISIVE"), kind="decimal")
                fb.missing.extend(sub.missing)
                fb.used.extend({**u, "field": f"{field}.reading"} for u in sub.used)
                return v, text, src
        else:
            text, src, minor = str(entry or ""), bid_src, ()
        v = amount_in_words(text, m.decimals, minor)
        if v is None:
            fb.missing.append(gap(f"{field}.reading", f"cannot be read exactly as a number ({text!r})",
                                  f"What amount do the words '{text}' state ({source_text(src)})? Record it as the Engineer's reading.",
                                  f"ما المبلغ الذي تذكره العبارة '{text}' ({source_text(src)})؟", impact="DECISIVE").missing[0])
        return v, text, src

    rule = None
    provisional_sum = m.q(f["ps"])
    hi_limit = None if f["hi"] == NOT_APPLIED else f["hi"]
    lo_limit = None if f["lo"] == NOT_APPLIED else f["lo"]
    fl_limit = None if f["fl"] == NOT_APPLIED else f["fl"]
    al_pct = None if f["al"] == NOT_APPLIED else f["al"]
    early_ids: set[str] = f["early"]

    def ext(q: Decimal, r: Decimal) -> Decimal:
        return m.at("line_amounts", q * r)

    def subtotal(x: Decimal) -> Decimal:
        return m.at("subtotals", x) if "subtotals" in m.stages else x

    def pct_amt(x: Decimal) -> Decimal:
        return m.at("percentage_amounts", x) if "percentage_amounts" in m.stages else x

    seen_ids: dict[str, int] = {}
    for it in pte_items:
        seen_ids[str(it.get("master_boq_id"))] = seen_ids.get(str(it.get("master_boq_id")), 0) + 1
    dup_ids = sorted(k for k, v in seen_ids.items() if v > 1)
    if dup_ids:
        # A repeated item code would silently merge two different bid lines (real bid tabs do repeat codes).
        raise gap("pte_items.master_boq_id", f"is duplicated {dup_ids}", f"Bill item codes {dup_ids} repeat. Give every bid line a unique id (for example code plus line number).",
                  f"أكواد البنود {dup_ids} مكررة. أعط كل سطر رقما فريدا (مثلا الكود مع رقم السطر).")
    unknown_early = sorted(early_ids - set(seen_ids))
    if unknown_early:
        raise gap("early_stage_item_ids", f"names items not in the bill {unknown_early}", f"Early-stage ids {unknown_early} are not bill items. Which items are early-stage?",
                  f"البنود المبكرة {unknown_early} ليست في المقايسة. ما البنود المبكرة؟")

    measured: list[dict[str, Any]] = []
    pct_items: list[dict[str, Any]] = []
    fixed_items: list[dict[str, Any]] = []
    for it in pte_items:
        mid = str(it["master_boq_id"])
        basis = it["pricing_basis"]
        rec = {**it, "id": mid, "is_early": mid in early_ids, "max_amount": to_decimal(it.get("max_amount"))}
        if basis == "measured":
            q = to_decimal(it.get("quantity"))
            if q is None:
                raise gap(f"pte_items[{mid}].quantity", "is not numeric", f"What quantity does the bill give for measured item {mid}?", f"ما الكمية الواردة في المقايسة للبند المقاس {mid}؟")
            pr = to_decimal(it.get("pte_unit_rate"))
            rec.update({"qty_dec": q, "pte_rate_dec": pr, "pte_amt_dec": ext(q, pr) if pr is not None else None})
            measured.append(rec)
        elif basis == "pct_of_measured_subtotal":
            p = to_decimal(it.get("pct"))
            if p is None:
                raise gap(f"pte_items[{mid}].pct", "is not numeric", f"What percentage of the measured subtotal is item {mid}?", f"ما نسبة البند {mid} من إجمالي البنود المقاسة؟")
            rec["pct_dec"] = p
            pct_items.append(rec)
        else:
            fa = to_decimal(it.get("fixed_amount"))
            if fa is None:
                raise gap(f"pte_items[{mid}].fixed_amount", "is not numeric", f"What fixed amount must every bidder carry for item {mid}?", f"ما المبلغ الثابت الذي يجب أن يحمله كل متقدم للبند {mid}؟")
            rec["fixed_dec"] = fa
            fixed_items.append(rec)

    pte_available = bool(measured) and all(mi["pte_rate_dec"] is not None for mi in measured)
    if reference == "pte" and not pte_available:
        raise gap("unbalanced_reference", "is 'pte' but some measured items have no pte_unit_rate",
                  "Some measured items have no PTE rate. Should unbalanced rates be judged against the median of the other bidders instead, or which PTE rates are missing?",
                  "بعض البنود المقاسة بدون سعر تقديري. هل نقارن الأسعار بوسيط المتقدمين الآخرين بدلا من ذلك، أم ما الأسعار التقديرية الناقصة؟")
    pte_measured_total = sum((mi["pte_amt_dec"] for mi in measured if mi["pte_amt_dec"] is not None), ZERO)
    pte_early_total = sum((mi["pte_amt_dec"] for mi in measured if mi["is_early"] and mi["pte_amt_dec"] is not None), ZERO)
    pte_pct_total = sum((pi["pct_dec"] * pte_measured_total / HUNDRED for pi in pct_items), ZERO)
    pte_fixed_total = sum((fi["fixed_dec"] for fi in fixed_items), ZERO)
    pte_grand_total = m.q(pte_measured_total + pte_pct_total + pte_fixed_total + provisional_sum) if pte_available else None
    pte_early_share_pct = (pte_early_total / pte_measured_total * HUNDRED) if (pte_available and pte_measured_total > 0) else None

    parsed: list[dict[str, Any]] = []
    for c in contractors:
        cname = str(c.get("name"))
        disc_pct = to_decimal(c.get("discount_pct"))
        if disc_pct is None or disc_pct < ZERO or disc_pct >= HUNDRED:
            raise gap(f"contractors[{cname}].discount_pct", f"must be >= 0 and < 100 ({c.get('discount_pct')!r})",
                      f"The discount of {cname} reads as {c.get('discount_pct')!r}. What percentage does the form of bid state?",
                      f"خصم {cname} يقرأ {c.get('discount_pct')!r}. ما النسبة المذكورة في نموذج العطاء؟")
        rates = {str(k): to_decimal(v) for k, v in (c.get("submitted_rates") or {}).items()}
        amounts = {str(k): to_decimal(v) for k, v in (c.get("submitted_amounts") or {}).items()}
        parsed.append({"cfg": c, "name": cname, "disc": disc_pct, "rates": rates, "amounts": amounts,
                       "disc_ps": bool(c.get("discount_applies_to_provisional_sum")) if disc_pct != ZERO else False})

    evaluations: list[dict[str, Any]] = []
    corrections_all: list[dict[str, Any]] = []
    for pb in parsed:
        c, cname, disc_pct = pb["cfg"], pb["name"], pb["disc"]
        stated_readout_total = to_decimal(c.get("opening_readout_total"))
        corrected_rates: dict[str, Decimal] = {}
        line_amounts: dict[str, Decimal] = {}
        missing_items: list[str] = []
        corrections: list[dict[str, Any]] = []
        non_responsive: list[str] = []
        rw_words = c.get("submitted_rates_in_words") or {}
        aw_words = c.get("submitted_amounts_in_words") or {}
        for mi in measured:
            mid = mi["id"]
            sr = pb["rates"].get(mid)
            sa = pb["amounts"].get(mid)
            for kind_w, words_map, fig in (("RATE", rw_words, sr), ("AMOUNT", aw_words, sa)):
                if mid not in words_map:
                    continue
                wv, wtext, wsrc = read_words(words_map[mid], f"contractors[{cname}].submitted_{kind_w.lower()}s_in_words.{mid}", c.get("source"))
                if wv is None:
                    continue
                if fig is None or m.q(wv) != m.q(fig):
                    wr = words_rule(f"{cname} item {mid}: {kind_w.lower()} in words '{wtext}' = {wv}, in figures {fig}") if fig is not None else "words_govern"
                    if wr is None:
                        continue
                    use = wv if wr == "words_govern" else fig
                    corrections.append({"contractor": cname, "item": mid, "type": f"WORDS_FIGURES_{kind_w}_DISCREPANCY", "stated_amount": str(fig),
                                        "words": wtext, "words_value": str(wv), "corrected_amount": str(use), "rule": wr,
                                        "delta": str(use - fig) if fig is not None else None})
                    if kind_w == "RATE":
                        sr = use
                    else:
                        sa = use
            if sr is None and sa is None:
                missing_items.append(mid)
                continue
            if sr is None and sa is not None:
                # Only an amount was written: the rate is derived from it, whichever rule applies.
                sr = sa / mi["qty_dec"] if mi["qty_dec"] != 0 else ZERO
                corrections.append({"contractor": cname, "item": mid, "type": "RATE_DERIVED_FROM_AMOUNT", "stated_amount": str(sa), "derived_rate": str(sr)})
            amt = ext(mi["qty_dec"], sr)
            if sa is not None and m.q(sa) != m.q(mi["qty_dec"] * sr):
                rule = correction_rule(f"{cname} item {mid}: {mi['qty_dec']} x {sr} = {m.q(mi['qty_dec'] * sr)}, stated {sa}")
                if rule is None:
                    corrected_rates[mid] = sr
                    line_amounts[mid] = amt
                    continue
                if rule == "error_is_major_deviation":
                    non_responsive.append(mid)
                    corrections.append({"contractor": cname, "item": mid, "type": "ARITHMETIC_ERROR_MAJOR_DEVIATION", "stated_rate": str(sr),
                                        "stated_amount": str(sa), "corrected_amount": str(m.q(sa)), "delta": "0"})
                    sr, amt = sa / mi["qty_dec"] if mi["qty_dec"] != 0 else sr, m.at("line_amounts", sa)
                elif rule == "amount_governs":
                    new_rate = sa / mi["qty_dec"] if mi["qty_dec"] != 0 else sr
                    corrections.append({"contractor": cname, "item": mid, "type": "EXTENSION_ERROR_AMOUNT_GOVERNS", "stated_rate": str(sr), "stated_amount": str(sa),
                                        "corrected_rate": str(new_rate), "corrected_amount": str(m.q(sa)), "delta": "0"})
                    sr, amt = new_rate, m.at("line_amounts", sa)
                else:
                    corrections.append({"contractor": cname, "item": mid, "type": "EXTENSION_ERROR_RATE_GOVERNS", "stated_rate": str(sr), "stated_amount": str(sa),
                                        "corrected_amount": str(m.q(amt)), "delta": str(m.q(amt) - m.q(sa))})
            corrected_rates[mid] = sr
            line_amounts[mid] = amt
        raw_measured = sum(line_amounts.values(), ZERO)
        measured_sub = subtotal(raw_measured)
        pct_amounts: dict[str, Decimal] = {}
        for pi in pct_items:
            val = pct_amt(pi["pct_dec"] * measured_sub / HUNDRED)
            pct_amounts[pi["id"]] = val
            stated = pb["amounts"].get(pi["id"], pb["rates"].get(pi["id"]))
            if stated is not None and m.q(stated) != m.q(val):
                corrections.append({"contractor": cname, "item": pi["id"], "type": "PERCENTAGE_ITEM_RECOMPUTED", "stated_amount": str(stated),
                                    "corrected_amount": str(m.q(val)), "delta": str(m.q(val) - m.q(stated))})
        fixed_amounts: dict[str, Decimal] = {}
        for fi in fixed_items:
            fixed_amounts[fi["id"]] = fi["fixed_dec"]
            stated = pb["amounts"].get(fi["id"], pb["rates"].get(fi["id"]))
            if stated is not None and m.q(stated) != m.q(fi["fixed_dec"]):
                corrections.append({"contractor": cname, "item": fi["id"], "type": "FIXED_ALLOWANCE_RESTORED", "stated_amount": str(stated),
                                    "corrected_amount": str(fi["fixed_dec"]), "delta": str(fi["fixed_dec"] - stated)})

        disc_factor = Decimal("1") - (disc_pct / HUNDRED)
        discountable = measured_sub + sum(pct_amounts.values(), ZERO)
        allowances = sum(fixed_amounts.values(), ZERO) + provisional_sum
        net_disc = discountable * disc_factor
        net_allow = allowances * disc_factor if pb["disc_ps"] else allowances
        if disc_pct != ZERO:
            net_disc = pct_amt(net_disc)
            net_allow = pct_amt(net_allow)
        corrected_net_total = m.q(net_disc + net_allow)
        # Tender sum in words vs figures (the read-out total): the governing rule comes from the bidding documents.
        words_total = None
        if c.get("total_in_words") is not None:
            wv, wtext, wsrc = read_words(c.get("total_in_words"), f"contractors[{cname}].total_in_words", c.get("source"))
            if wv is not None:
                words_total = wv
                if stated_readout_total is None:
                    stated_readout_total = wv
                elif m.q(wv) != m.q(stated_readout_total):
                    wr = words_rule(f"{cname} tender sum: words '{wtext}' = {wv}, figures {stated_readout_total}")
                    if wr is not None:
                        gov = wv if wr == "words_govern" else stated_readout_total
                        corrections.append({"contractor": cname, "item": "TENDER_SUM", "type": "WORDS_FIGURES_TOTAL_DISCREPANCY",
                                            "stated_amount": str(stated_readout_total), "words": wtext, "words_value": str(wv),
                                            "corrected_amount": str(gov), "rule": wr, "delta": str(gov - stated_readout_total)})
                        stated_readout_total = gov
        arith_correction = (corrected_net_total - stated_readout_total) if stated_readout_total is not None else ZERO

        # Unbalanced rates vs reference (thresholds are sourced Facts; an unsourced check is simply not run)
        unbalanced_items: list[dict[str, Any]] = []
        low_items: list[dict[str, Any]] = []
        for mi in measured:
            mid = mi["id"]
            sr = corrected_rates.get(mid)
            if sr is None or (hi_limit is None and lo_limit is None):
                continue
            if reference == "pte":
                ref = mi["pte_rate_dec"]
            else:
                ref = _median([o["rates"][mid] for o in parsed if o["name"] != cname and o["rates"].get(mid) is not None])
            if ref is None or ref <= 0:
                continue
            ratio = sr / ref
            entry = {"master_boq_id": mid, "submitted_rate": str(sr), "reference_rate": str(ref), "pte_rate": str(mi["pte_rate_dec"]) if mi["pte_rate_dec"] is not None else None,
                     "ratio_to_reference": str(ratio.normalize())}
            if hi_limit is not None and ratio > hi_limit:
                unbalanced_items.append(entry)
            elif lo_limit is not None and ratio < lo_limit:
                low_items.append(entry)

        early_sum = sum((line_amounts[mi["id"]] for mi in measured if mi["is_early"] and mi["id"] in line_amounts), ZERO)
        early_share_pct = (early_sum / raw_measured * HUNDRED) if raw_measured > 0 else ZERO
        evaluations.append({
            "contractor": cname,
            "raw_measured_sum": str(m.q(raw_measured)),
            "percentage_items_total": str(m.q(sum(pct_amounts.values(), ZERO))),
            "fixed_allowances_total": str(m.q(sum(fixed_amounts.values(), ZERO))),
            "discount_pct": str(disc_pct),
            "corrected_net_total": str(corrected_net_total),
            "opening_readout_total": str(stated_readout_total) if stated_readout_total is not None else None,
            "arithmetic_correction_delta": str(m.q(arith_correction)),
            "item_corrections_count": len(corrections),
            "early_works_share_pct": str(early_share_pct.normalize()),
            "unbalanced_check_applied": hi_limit is not None,
            "unbalanced_items_count": len(unbalanced_items),
            "unbalanced_items": unbalanced_items,
            "abnormally_low_items": low_items,
            "exceeds_stated_maximum": [
                {"master_boq_id": mi["id"], "amount": str(m.q(line_amounts[mi["id"]])), "max_amount": str(mi["max_amount"])}
                for mi in measured if mi["max_amount"] is not None and mi["id"] in line_amounts and line_amounts[mi["id"]] > mi["max_amount"]
            ],
            "missing_unpriced_items": missing_items,
            "priced_completeness": "COMPLETE" if not missing_items else "INCOMPLETE_UNPRICED_ITEMS",
            "responsive": not non_responsive,
            "non_responsive_reason": (f"arithmetic errors on {non_responsive} are a major deviation under the cited rule; the tender sum as read out "
                                      "is final and is not corrected") if non_responsive else None,
            "tender_sum_in_words": None if words_total is None else str(words_total),
            "_early": early_share_pct,
            "_line": line_amounts,
            "_rates": corrected_rates,
            "_disc_ps": pb["disc_ps"],
        })
        corrections_all.extend(corrections)
    if fb.missing:  # a governing rule or a reading of words is needed before any bid can be ranked
        raise NeedsEngineer(fb.missing)

    # Front-loading reference share: PTE share, else the median early share of the other complete bidders.
    for e in evaluations:
        if fl_limit is None:
            ref_share = None
        elif reference == "pte" and pte_early_share_pct is not None:
            ref_share = pte_early_share_pct
        else:
            ref_share = _median([o["_early"] for o in evaluations if o["contractor"] != e["contractor"] and o["priced_completeness"] == "COMPLETE"])
        if ref_share is None:
            e["frontload_reference_share_pct"] = None
            e["frontload_excess_pct"] = None
            e["front_loading_flagged"] = None  # not tested (not applied, or no reference exists): never reported as balanced
        else:
            excess = e["_early"] - ref_share
            e["frontload_reference_share_pct"] = str(ref_share.normalize())
            e["frontload_excess_pct"] = str(excess.normalize())
            e["front_loading_flagged"] = excess > fl_limit
        tot = Decimal(e["corrected_net_total"])
        e["variance_vs_pte_pct"] = str(((tot - pte_grand_total) / pte_grand_total * HUNDRED).normalize()) if pte_grand_total else None
        e["abnormally_low_tender"] = None if (al_pct is None or not pte_grand_total) else bool(tot < pte_grand_total * al_pct / HUNDRED)

    for e in evaluations:
        if not e["responsive"]:
            # Under a 'major deviation' rule the read-out sum is final: the bid is listed, never corrected or ranked.
            e["priced_completeness"] = "NON_RESPONSIVE_ARITHMETIC_ERROR"
    evaluations.sort(key=lambda x: (x["priced_completeness"] != "COMPLETE", Decimal(x["corrected_net_total"])))
    complete = [e for e in evaluations if e["priced_completeness"] == "COMPLETE"]
    lowest_total = Decimal(complete[0]["corrected_net_total"]) if complete else None
    ties = [e["contractor"] for e in complete if lowest_total is not None and Decimal(e["corrected_net_total"]) == lowest_total]
    rank = 0
    for e in evaluations:
        if e["priced_completeness"] == "COMPLETE":
            rank += 1
            e["rank"] = rank
            e["pct_over_lowest"] = str(((Decimal(e["corrected_net_total"]) - lowest_total) / lowest_total * HUNDRED).normalize()) if lowest_total else None
        else:
            e["rank"] = "UNRANKED"
            e["pct_over_lowest"] = None

    # ---------------- Workbook ----------------
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PQS_Tender_Evaluation"
    wi = wb.create_sheet("Priced_Items")
    hdr_i = ["Item", "Basis", "Qty / %", "PTE Rate", "PTE Amount"]
    for e in evaluations:
        hdr_i += [f"{e['contractor']} Rate", f"{e['contractor']} Amount"]
    wi.append(hdr_i)
    for cc in range(1, len(hdr_i) + 1):
        wi.cell(1, cc).font = FONT_HEADER
        wi.cell(1, cc).fill = FILL_NAVY

    def ext_formula(expr: str, stage: str = "line_amounts") -> str:
        if stage not in m.stages:
            return f"={expr}"
        return "=" + m.xl_at(stage, expr)

    r0 = 2
    for k, mi in enumerate(measured):
        rr = r0 + k
        row: list[Any] = [mi["id"], "measured", float(mi["qty_dec"]), float(mi["pte_rate_dec"]) if mi["pte_rate_dec"] is not None else None,
                          ext_formula(f"C{rr}*D{rr}") if mi["pte_rate_dec"] is not None else None]
        for j, e in enumerate(evaluations):
            rc = get_column_letter(6 + 2 * j)
            r_ = e["_rates"].get(mi["id"])
            row += [float(r_) if r_ is not None else None, ext_formula(f"C{rr}*{rc}{rr}") if r_ is not None else None]
        wi.append(row)
    m_last = r0 + len(measured) - 1
    sub_r = m_last + 1
    row = ["MEASURED SUBTOTAL", "", "", "", ext_formula(f"SUM(E{r0}:E{max(m_last, r0)})", "subtotals")]
    for j in range(len(evaluations)):
        ac = get_column_letter(7 + 2 * j)
        row += ["", ext_formula(f"SUM({ac}{r0}:{ac}{max(m_last, r0)})", "subtotals")]
    wi.append(row)
    for cc in range(5, len(hdr_i) + 1):
        wi.cell(sub_r, cc).font = FONT_FORMULA_BOLD
    rr = sub_r
    pct_rows = []
    for pi in pct_items:
        rr += 1
        pct_rows.append(rr)
        row = [pi["id"], "pct_of_measured_subtotal", float(pi["pct_dec"]), "", ext_formula(f"E{sub_r}*C{rr}/100", "percentage_amounts")]
        for j in range(len(evaluations)):
            ac = get_column_letter(7 + 2 * j)
            row += ["", ext_formula(f"{ac}{sub_r}*C{rr}/100", "percentage_amounts")]
        wi.append(row)
    fixed_rows = []
    for fi in fixed_items:
        rr += 1
        fixed_rows.append(rr)
        row = [fi["id"], "fixed_amount", "", "", float(fi["fixed_dec"])]
        for _ in evaluations:
            row += ["", float(fi["fixed_dec"])]
        wi.append(row)
    for row_c in wi.iter_rows(min_row=2, max_row=rr):
        for cell in row_c[3:]:
            cell.number_format = m.number_format
    auto_fit_columns(wi)

    headers = [
        "Rank", "Contractor", "Corrected Measured Works", "Percentage Items", "Fixed Allowances", "Discount %",
        "Provisional Sums", "Corrected Net Tender Total", "Read-Out Total", "Arithmetic Correction", "Variance vs PTE %",
        "Early-Stage Share %", "Front-Loading Flag", "Unbalanced Rates Count", "Priced Completeness",
    ]
    ws.append(headers)
    for cc in range(1, len(headers) + 1):
        ws.cell(1, cc).font = FONT_HEADER
        ws.cell(1, cc).fill = FILL_NAVY
    expected_cells: dict[str, Decimal] = {}
    for idx, ev in enumerate(evaluations):
        r = idx + 2
        ac = get_column_letter(7 + 2 * idx)
        pct_ref = "+".join(f"Priced_Items!{ac}{x}" for x in pct_rows) or "0"
        fix_ref = "+".join(f"Priced_Items!{ac}{x}" for x in fixed_rows) or "0"
        allow_factor = f"(1-F{r}/100)" if ev["_disc_ps"] else "1"
        disc_part = f"(C{r}+D{r})*(1-F{r}/100)"
        allow_part = f"(E{r}+G{r})*{allow_factor}"
        if Decimal(ev["discount_pct"]) != ZERO and "percentage_amounts" in m.stages:
            total_f = "=" + m.excel_round(m.xl_at("percentage_amounts", disc_part) + "+" + m.xl_at("percentage_amounts", allow_part))
        else:
            total_f = "=" + m.excel_round(f"{disc_part}+{allow_part}")
        flag_txt = "NOT_TESTED" if ev["front_loading_flagged"] is None else ("FRONT_LOADED_RISK" if ev["front_loading_flagged"] else "BALANCED")
        ws.append([
            ev["rank"], ev["contractor"], f"=Priced_Items!{ac}{sub_r}", f"={pct_ref}", f"={fix_ref}", float(Decimal(ev["discount_pct"])),
            float(provisional_sum), total_f,
            float(Decimal(ev["opening_readout_total"])) if ev["opening_readout_total"] else None,
            f"=IF(ISBLANK(I{r}),0,H{r}-I{r})",
            (float(Decimal(ev["variance_vs_pte_pct"])) / 100.0) if ev["variance_vs_pte_pct"] is not None else None,
            float(Decimal(ev["early_works_share_pct"])) / 100.0,
            flag_txt,
            ev["unbalanced_items_count"] if ev["unbalanced_check_applied"] else "NOT_TESTED",
            ev["priced_completeness"],
        ])
        for cc in (3, 4, 5, 7, 8, 9, 10):
            ws.cell(r, cc).number_format = m.number_format
        for cc in (11, 12):
            ws.cell(r, cc).number_format = "0.0%"
        ws.cell(r, 8).font = FONT_FORMULA_BOLD
        ws.cell(r, 3).font = FONT_FORMULA
        ws.cell(r, 13).fill = FILL_ALERT if ev["front_loading_flagged"] else FILL_BEST
        ws.cell(r, 15).fill = FILL_BEST if ev["priced_completeness"] == "COMPLETE" else FILL_ALERT
        expected_cells[f"H{r}"] = Decimal(ev["corrected_net_total"])
    auto_fit_columns(ws)

    wc = wb.create_sheet("Item_Correction_Log")
    wc.append(["Contractor", "Item", "Correction Type", "Stated", "Corrected", "Delta"])
    for cc in range(1, 7):
        wc.cell(1, cc).font = FONT_HEADER
        wc.cell(1, cc).fill = FILL_NAVY
    for co in corrections_all:
        wc.append([co["contractor"], co["item"], co["type"], co.get("stated_amount"), co.get("corrected_amount", co.get("derived_rate")), co.get("delta")])
    auto_fit_columns(wc)
    add_provenance_sheet(wb, fb.ledger())

    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_xlsx))
    recalc = recalculate_and_verify_xlsx(out_xlsx)
    res_lo = recalc_cell_values(out_xlsx, {k: ("PQS_Tender_Evaluation", k) for k in expected_cells})
    if res_lo["engine"] != "libreoffice_headless":
        recon = {"status": "NOT_VERIFIED", "engine": res_lo["engine"], "checked": 0, "mismatches": []}
    else:
        mism = []
        for ref, exp in expected_cells.items():
            got = to_decimal(res_lo["values"].get(ref))
            if got is None or m.q(got) != exp:
                mism.append({"cell": ref, "excel": str(res_lo["values"].get(ref)), "decimal_engine": str(exp)})
        recon = {"status": "ok" if not mism else "mismatch", "engine": "libreoffice_headless", "checked": len(expected_cells), "mismatches": mism}

    for e in evaluations:
        for k in ("_early", "_line", "_rates", "_disc_ps"):
            e.pop(k, None)

    return {
        "status": "ok",
        "evaluation_workbook": str(out_xlsx),
        "extension_rounding": f["rounding"],
        "rounding_stages": dict(m.stages),
        "arithmetic_correction_rule": lazy.get("arithmetic_correction_rule"),
        "words_figures_rule": lazy.get("words_figures_rule"),
        "non_responsive_bidders": [e["contractor"] for e in evaluations if e["priced_completeness"] == "NON_RESPONSIVE_ARITHMETIC_ERROR"],
        "unbalanced_reference": reference,
        "pte_grand_total": str(pte_grand_total) if pte_grand_total is not None else None,
        "pte_early_works_share_pct": str(pte_early_share_pct.normalize()) if pte_early_share_pct is not None else None,
        "lowest_corrected_bidder": complete[0]["contractor"] if complete else None,
        "tie_for_lowest": ties if len(ties) > 1 else [],
        "incomplete_bidders_not_rankable": [e["contractor"] for e in evaluations if e["priced_completeness"] != "COMPLETE"],
        "rankings": evaluations,
        "item_corrections": corrections_all,
        "provenance": fb.ledger(),
        "formula_verification": recalc,
        "formula_reconciliation": recon,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Evaluate multi-contractor tenders against PTE & detect front-loading.")
    parser.add_argument("--config-json", required=True)
    parser.add_argument("--out", required=True)
    args = parser.parse_args()
    run_engine(evaluate_tenders, load_config(args.config_json), Path(args.out))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
