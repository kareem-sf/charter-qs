#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""Rule-type Facts, document conflicts and rounding stages for the Consultant, Client and Subcontractor engines.

Canonical copy lives in consultant/skills/interim-valuation-certifier/scripts/ and is vendored byte-for-byte by
scripts/sync_skills.py (COMPANION_CLI_VENDORS) into every Consultant, Client and Subcontractor engine skill.

1. A RULE INFERRED FROM PRINTED FIGURES IS NOT A DOCUMENT FACT (CLAUDE.md section 2).
   Some Facts are rules: a rounding mode or rounding stage, a retention basis or rate, a limit, an approval band, an
   arithmetic-correction or words-versus-figures rule, a flag threshold. Reverse-engineering such a rule from a
   computed figure (a certificate line, a printed total, a bid tab) is an assumption. So a `document` source for a
   rule-type Fact is accepted only when it points at the WORDS of the rule:
     - a `quote` holding the rule as written (at least two words with letters, not just a figure), or a locator that
       itself quotes the rule's words in quotation marks (at least three words), or
     - a `locator` naming a clause, section, article, paragraph, condition, instruction, note or policy item
       (English or Arabic), and
     - neither the locator nor the quote says the rule was inferred / derived / reverse-engineered / implied.
   A locator that only names a page, sheet, row, cell, line or total is refused with a question; an Engineer
   source is always accepted (the Engineer may confirm a rule the documents do not state in words).

2. DOCUMENT CONFLICTS. When two documents (or two parts of one document) give different values for the same fact,
   `conflict()` builds a question whose options are both cited values, so `qs_eitl` ranks it DOCUMENT_CONFLICT and
   asks it first. The engine never picks one.

3. ROUNDING STAGES. Agencies round at different stages (each line extension; each subtotal; each percentage-derived
   amount such as retention, VAT, a discount or a percentage item). Each stage used by an engine is a rule-type Fact
   with the value "round" or "carry_unrounded", read only when the calculation reaches that stage; a printed total
   is never used to deduce it.
"""

from __future__ import annotations

import re
from typing import Any, Iterable

from qs_eitl import FactBook, NeedsEngineer, Question

ROUND = "round"
CARRY = "carry_unrounded"
STAGE_VALUES = (CARRY, ROUND)
STAGES = {
    "line_amounts": ("Is each line amount (quantity x rate, or % of an item) rounded to the currency unit before it is "
                     "added up, or carried unrounded to the subtotal?",
                     "هل يقرب مبلغ كل بند (الكمية × السعر أو نسبة من البند) قبل جمعه، أم يرحل دون تقريب إلى المجموع الفرعي؟"),
    "subtotals": ("Is each subtotal (a bill, a section, the measured work to date) rounded before a percentage or the next "
                  "total is taken from it, or carried unrounded?",
                  "هل يقرب كل مجموع فرعي (القسم، الأعمال المقاسة حتى تاريخه) قبل حساب النسبة أو المجموع التالي منه، أم يرحل دون تقريب؟"),
    "percentage_amounts": ("Is each amount computed as a percentage (retention, VAT, discount, advance recovery, a percentage "
                           "item) rounded where it is computed, or carried unrounded to the final total?",
                           "هل يقرب كل مبلغ محسوب كنسبة مئوية (المحتجزات، الضريبة، الخصم، استرداد الدفعة المقدمة، بند نسبي) عند حسابه، أم يرحل دون تقريب إلى الإجمالي النهائي؟"),
}

_RULE_WORDS = re.compile(
    r"\b(clause|cl\.|sub-?clause|section|sec\.|article|art\.|para(graph)?|condition|conditions|itb|itt|instructions?|"
    r"note|notes|preamble|policy|rule|regulation|statute|by-?law|contract data|appendix to (the )?tender|"
    r"particulars|specification|minute|resolution|letter|stat|statute|item\s+\d+\s+of\s+the\s+policy)\b|§|"
    r"\bss?\.\s*\d|\br\.\s*\d|"
    r"بند|البند|مادة|المادة|فقرة|الفقرة|شرط|الشروط|تعليمات|ملاحظة|لائحة|سياسة",
    re.IGNORECASE)
_INFERRED = re.compile(
    r"infer|deriv|reverse|back-?calc|computed|implied|deduced|reconstruct|estimated from|مستنتج|مستخلص من|محسوب|استنتاج",
    re.IGNORECASE)


_QUOTED = re.compile(r"'([^']{8,})'|\"([^\"]{8,})\"|“([^”]{8,})”|«([^»]{8,})»")


def _letter_words(text: Any) -> int:
    if isinstance(text, tuple):
        text = " ".join(t for t in text if t)
    return sum(1 for w in re.split(r"\s+", text or "") if sum(ch.isalpha() for ch in w) >= 2)


def rule_source_problem(source: Any) -> str | None:
    """Why a source cannot carry a rule-type Fact, or None when it can (see the module docstring)."""
    if not isinstance(source, dict) or source.get("type") != "document":
        return None  # engineer sources (and malformed ones, which qs_eitl rejects itself) are not judged here
    locator = str(source.get("locator") or "")
    quote = str(source.get("quote") or "")
    if _INFERRED.search(locator) or _INFERRED.search(quote):
        return ("is a rule, and its source says it was inferred from figures; a rule reverse-engineered from printed "
                "figures is not a document fact (cite the clause that states it, or ask the Engineer)")
    if quote.strip():
        if _letter_words(quote) >= 2:
            return None
        return ("is a rule, but its quote is a figure, not the words of the rule; quote the clause text "
                "(a rule inferred from printed figures is not a document fact)")
    if _RULE_WORDS.search(locator):
        return None
    if any(_letter_words(q) >= 3 for q in _QUOTED.findall(locator)):
        return None  # the locator itself quotes the words of the rule
    return ("is a rule, but its locator points at a page / sheet / row / figure, not at the clause that states the rule "
            "in words; add the clause locator or a `quote` of the rule (a rule inferred from printed figures is not a "
            "document fact), or ask the Engineer")


def get_rule(fb: FactBook, path: str, q: Question, **kw: Any) -> Any:
    """FactBook.get for a rule-type Fact: the value must also be cited to the words of the rule (or the Engineer)."""
    before = len(fb.used)
    value = fb.get(path, q, **kw)
    if value is None:
        return None
    src = fb.used[-1]["source"] if len(fb.used) > before else None
    problem = rule_source_problem(src)
    if problem is None:
        return value
    del fb.used[before:]
    fb.missing.append({"field": q.field, "reason": f"'{q.field}' {problem}", "question": q.as_dict()})
    return None


def check_rule_record(fb: FactBook, field: str, source: Any, q: Question) -> bool:
    """Validate a rule-type record's citation (an approval band, an escalation rule): words of the rule or Engineer."""
    problem = rule_source_problem(source)
    if problem is None:
        return True
    fb.missing.append({"field": field, "reason": f"'{field}' {problem}", "question": q.as_dict()})
    return False


def conflict(field: str, reason: str, en: str, ar: str, options: Iterable[dict[str, Any]], *, why: str = "",
             impact: str = "DECISIVE") -> dict[str, Any]:
    """One missing-Fact entry whose options are the cited values that disagree. qs_eitl asks it first."""
    q = Question(field, why or "the documents state two different values; the engine never picks one", en, ar,
                 [dict(o) for o in options], impact)
    return {"field": field, "reason": f"'{field}' {reason}", "question": q.as_dict()}


def raise_conflict(*args: Any, **kw: Any) -> None:
    raise NeedsEngineer([conflict(*args, **kw)])


def read_stage(fb: FactBook, prefix: str, stage: str) -> str | None:
    """Read one rounding stage ('round' | 'carry_unrounded') as a rule-type, PRESENTATION-impact Fact."""
    en, ar = STAGES[stage]
    path = f"{prefix}.{stage}"
    q = Question(path, "the rounding stage changes printed totals by cents; it is a stated rule, never deduced from them",
                 en + " Cite the clause / note that says so, or confirm it.", ar + " اذكر البند أو الملاحظة التي تنص على ذلك أو أكده.",
                 [{"value": ROUND}, {"value": CARRY}], "PRESENTATION")
    return get_rule(fb, path, q, kind="enum", choices=STAGE_VALUES, impact="PRESENTATION")
