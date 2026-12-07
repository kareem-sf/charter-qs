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

import json
import sys

from qs_eitl import EXIT_NEEDS_ENGINEER, FactBook, NeedsEngineer, Question, _ask_order, _write_utf8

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


# =====================================================================================================================
# 4. ENGINEER SOURCES THAT ARE ONLY THE TASK REQUEST
#    An Engineer Fact records a real question and the Engineer's real answer. The text of the task request (the
#    message that asked the agent to run the engine) is not an Engineer answer: an `engineer` source whose question or
#    answer is that text (an exact comparison with the request the agent records under `task_request`), or whose
#    question merely repeats the answer, is refused everywhere in the config (the fact it supported is asked again).
#    No wording heuristic is applied: whether a reply is a real Engineer answer is the agent's judgement, recorded with
#    the question and answer; the engine only checks what can be checked exactly.
# =====================================================================================================================
REFUSED_ENGINEER = "refused_engineer_source"
def _norm_text(s: Any) -> str:
    return re.sub(r"\s+", " ", str(s or "")).strip().casefold()


def engineer_source_problem(source: Any, task_texts: Iterable[str] = ()) -> str | None:
    """Why an `engineer` source is not a real Engineer answer, or None. Document sources are not judged here."""
    if not isinstance(source, dict) or source.get("type") != "engineer":
        return None
    q, a = _norm_text(source.get("question")), _norm_text(source.get("answer"))
    if not q or not a:
        return None  # qs_eitl itself refuses an engineer source without a question or an answer
    if q == a:
        return "the engineer source's question is the answer itself; record the real question asked and the Engineer's answer"
    if sum(ch.isalpha() for ch in q) < 3:
        return "the engineer source records no real question"
    for t in task_texts:
        t = _norm_text(t)
        if len(t) < 12:
            continue
        for part in (q, a):
            if len(part) >= 12 and (part in t or t in part):
                return "the engineer source's question or answer is the task request text; ask the Engineer and record the answer"
    return None


def _norm_decided(v: Any) -> Any:
    if isinstance(v, (list, tuple)):
        return sorted({str(_norm_decided(x)) for x in v})
    try:
        return str(Decimal(str(v).replace(",", "")).normalize())
    except (InvalidOperation, ValueError):
        return re.sub(r"\s+", " ", str(v)).strip().casefold()


def ruling_decides(ruling: Any, current: dict[str, Any]) -> str | None:
    """A ruling applies only to the exact values it decided. It must record them under `decided` ({key: value(s)});
    returns None when every current value equals what was decided, else why the ruling does not apply (so a leftover
    ruling never silently resolves a new mismatch)."""
    if not isinstance(ruling, dict):
        return "there is no ruling"
    decided = ruling.get("decided")
    if not isinstance(decided, dict):
        return "the ruling does not record the values it decided (`decided`), so it cannot be applied to these documents"
    for k, v in current.items():
        if _norm_decided(decided.get(k)) != _norm_decided(v):
            return f"the ruling decided {k} = {decided.get(k)!r} but the documents now read {v!r}"
    return None


def screen_engineer_sources(cfg: Any) -> list[dict[str, Any]]:
    """Refuse, in place, every engineer source of `cfg` that only repeats the task request. Returns the refusals.

    A refused source keeps its text but its type becomes `refused_engineer_source`, which qs_eitl rejects, so the fact
    it was meant to support is asked again. Call once on the loaded config, before any FactBook reads it."""
    if not isinstance(cfg, dict):
        return []
    raw_task = cfg.get("task_request")
    tasks = [raw_task] if isinstance(raw_task, str) else [str(t) for t in raw_task or [] if isinstance(t, str)]
    refusals: list[dict[str, Any]] = []

    def walk(node: Any, path: str) -> None:
        if isinstance(node, dict):
            if isinstance(node.get("statements"), list) and "ruling" in node:
                why = ruling_decides(node.get("ruling"), {"statements": [st.get("value") for st in node["statements"] if isinstance(st, dict)]})
                if why:
                    refusals.append({"flag": "RULING_NOT_APPLIED", "path": path or "(root)", "reason": why})
                    node["_stale_ruling"] = node.pop("ruling")
            if node.get("type") == "engineer":
                problem = engineer_source_problem(node, tasks)
                if problem:
                    node["type"] = REFUSED_ENGINEER
                    node["refusal"] = problem
                    refusals.append({"flag": "ENGINEER_SOURCE_REFUSED", "path": path or "(root)", "reason": problem,
                                     "question": node.get("question"), "answer": node.get("answer")})
                return
            for k, v in node.items():
                if k == "task_request" and not path:
                    continue
                walk(v, f"{path}.{k}" if path else str(k))
        elif isinstance(node, list):
            for i, v in enumerate(node):
                walk(v, f"{path}[{i}]")

    walk(cfg, "")
    return refusals


# =====================================================================================================================
# 5. FINDINGS BEFORE QUESTIONS
#    An engine computes every flag it can from the cited facts before it stops. `stop_with` raises the NeedsEngineer
#    with those flags attached (`err.findings`), so the envelope's `findings_so_far` shows them next to `ask_now`.
#    Within one impact rank, conflicts with more money at stake are asked first (`at_stake`), never by read order.
# =====================================================================================================================
def attach_findings(err: NeedsEngineer, findings: Iterable[dict[str, Any]]) -> NeedsEngineer:
    old = list(getattr(err, "findings", []) or [])
    err.findings = old + [f for f in findings if f not in old]  # type: ignore[attr-defined]
    return err


def order_by_stake(missing: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Stable order by money at stake (largest first). qs_eitl then orders by impact and conflicts-first; a stable
    sort keeps this order inside each rank, so ties are not decided by the order the engine read the records."""
    return sorted(missing, key=lambda m: -abs(_dec(m.get("at_stake")) or Decimal(0)))


def stop_with(fb: FactBook, findings: Iterable[dict[str, Any]], provisional: dict[str, Any] | None = None) -> None:
    """`fb.require_complete()` that carries the findings already established and, when the engine could compute one,
    a PROVISIONAL result whose pending items are left blank (never filled)."""
    if fb.missing:
        err = attach_findings(NeedsEngineer(order_by_stake(list(fb.missing))), findings)
        if provisional is not None:
            err.provisional = provisional  # type: ignore[attr-defined]
        raise err


def confirmation_table(ordered: list[dict[str, Any]]) -> dict[str, Any]:
    """Every pending item in one cited table, so one turn can confirm several facts. PRESENTATION items (rounding,
    display) are deferred while any DECISIVE or MATERIAL item is still open."""
    def row(m: dict[str, Any]) -> dict[str, Any]:
        q = m.get("question") or {}
        return {"field": m.get("field"), "impact": q.get("impact"), "question_en": q.get("question_en"), "question_ar": q.get("question_ar"),
                "options": q.get("options") or [], "reason": m.get("reason")}
    main = [row(m) for m in ordered if (m.get("question") or {}).get("impact") != "PRESENTATION"]
    later = [row(m) for m in ordered if (m.get("question") or {}).get("impact") == "PRESENTATION"]
    return {"confirm_now": main or later, "deferred_presentation": later if main else []}


# =====================================================================================================================
# 6. ONE FACT STATED MORE THAN ONCE IN A RECORD (multi-statement record values)
#    A record value may be a bare figure (covered by the record's citation), a Fact {"value", "source"}, or
#    {"statements": [{"value", "source"}, ...], "ruling": {...}}. Agreeing statements are accepted and every citation is
#    ledgered; differing ones are a DOCUMENT_CONFLICT whose options are the cited statements (qs_eitl rules).
# =====================================================================================================================
from decimal import Decimal, InvalidOperation  # noqa: E402


def _dec(v: Any) -> Decimal | None:
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, float):
        # A spreadsheet number read as a binary float (1234.5600000000002 from a formula cell): Excel itself holds 15
        # significant digits, so the stored value is read at that precision, never with binary noise.
        v = format(v, ".15g")
    try:
        d = Decimal(str(v).strip().replace(",", "").replace("$", ""))
    except (InvalidOperation, ValueError):
        return None
    return d if d.is_finite() else None


def is_fact_shape(raw: Any) -> bool:
    return isinstance(raw, dict) and ("statements" in raw or "value" in raw)


def stated(fb: FactBook, raw: Any, field: str, en: str, ar: str, *, record_source: Any = None, impact: str = "MATERIAL",
           kind: str = "decimal", required: bool = True, at_stake: Any = None, **kw: Any) -> Any:
    """Read one value of a cited record, accepting the multi-statement shape. Returns the value or None (asked)."""
    q = Question(field, "the documents' own statement of this value", en, ar, [], impact)
    if raw is None:
        if required:
            fb.missing.append({"field": field, "reason": f"'{field}' is not in the record", "question": q.as_dict()})
        return None
    if not is_fact_shape(raw):
        if record_source is None:  # a bare figure: its record's citation is validated by the engine
            v = _dec(raw) if kind in ("decimal", "percent") else raw
            if v is None and required:
                fb.missing.append({"field": field, "reason": f"'{field}' is not numeric ({raw!r})", "question": q.as_dict()})
            return v
        raw = {"value": raw, "source": record_source}
    sub = FactBook({"x": raw})
    v = sub.get("x", q, kind=kind, **kw)
    for m in sub.missing:
        if at_stake is not None:
            m["at_stake"] = str(at_stake)
        fb.missing.append(m)
    fb.used.extend(sub.used)
    return v


def statement_values(raw: Any) -> list[tuple[Decimal, Any]]:
    """Every cited numeric reading of a record value (one for a bare figure or a Fact, one per statement)."""
    if isinstance(raw, dict) and isinstance(raw.get("statements"), list):
        return [(d, st.get("source")) for st in raw["statements"] if isinstance(st, dict) and (d := _dec(st.get("value"))) is not None]
    if isinstance(raw, dict) and "value" in raw:
        d = _dec(raw.get("value"))
        return [] if d is None else [(d, raw.get("source"))]
    d = _dec(raw)
    return [] if d is None else [(d, None)]


def is_engineer_ruled(raw: Any) -> bool:
    """True when the value was decided by the Engineer (an engineer-sourced Fact or a statements ruling)."""
    if not isinstance(raw, dict):
        return False
    src = (raw.get("ruling") or {}).get("source") if "statements" in raw else raw.get("source")
    return isinstance(src, dict) and src.get("type") == "engineer"


# =====================================================================================================================
# 7. ARITHMETIC OF A DOCUMENT, JUDGED AT THE DOCUMENT'S OWN PRINTED PRECISION (never a rounding rule)
#    Two printed figures that must agree (qty x rate and the amount; previous + this period and the to-date figure; a
#    summary total and the sum of its schedule) are compared without any rounding rule:
#      - a difference smaller than the figures' own printed unit (times the number of figures that were each printed
#        rounded) can be produced by rounding alone: it is reported as PRESENTATION and never blocks;
#      - a larger difference cannot come from rounding: it is a DOCUMENT_CONFLICT with both cited readings (and any
#        adjacent-digit transposition that explains it), decided only by the Engineer. The engine never picks.
# =====================================================================================================================
def places(raw: Any) -> int:
    """Decimal places as printed ('1,323.00' -> 2; 4500 -> 0)."""
    d = _dec(raw)
    if d is None:
        return 0
    return max(0, -int(d.as_tuple().exponent))


def unit_of(*raws: Any, decimals: int | None = None) -> Decimal:
    """The smallest printed unit among the figures (a cited minor-unit count may make it finer)."""
    p = max([places(r) for r in raws if r is not None] + ([int(decimals)] if decimals is not None else []) + [0])
    return Decimal(1).scaleb(-p)


def transpositions(raw: Any) -> list[Decimal]:
    """Every value obtained by swapping two adjacent different digits of a printed number."""
    s = str(raw).replace(",", "").replace("$", "").strip()
    out: list[Decimal] = []
    idx = [i for i, ch in enumerate(s) if ch.isdigit()]
    for a, b in zip(idx, idx[1:]):
        if s[a] != s[b]:
            t = list(s)
            t[a], t[b] = t[b], t[a]
            d = _dec("".join(t))
            if d is not None and d not in out:
                out.append(d)
    return out


def extension_check(qty_raw: Any, rate_raw: Any, amount_raw: Any, *, decimals: int | None = None) -> dict[str, Any] | None:
    """qty x rate against the printed amount. None when they agree at the printed precision, else a finding dict with
    `kind` = QTY_PRECISION (explainable by the quantity's own printed precision: PRESENTATION) or ARITHMETIC (a
    document conflict) and the transposed readings that would make the line agree."""
    qty, rate, amt = _dec(qty_raw), _dec(rate_raw), _dec(amount_raw)
    if qty is None or rate is None or amt is None:
        return None
    exact = qty * rate
    diff = amt - exact
    unit = unit_of(amount_raw, decimals=decimals)
    if abs(diff) < unit:
        return None
    qty_unit = unit_of(qty_raw)
    out: dict[str, Any] = {"qty": str(qty), "rate": str(rate), "amount": str(amt), "qty_x_rate": str(exact), "difference": str(diff)}
    if abs(diff) < abs(rate) * qty_unit + unit:
        out["kind"] = "QTY_PRECISION"
        return out
    out["kind"] = "ARITHMETIC"
    readings = []
    for q2 in transpositions(qty_raw):
        if abs(amt - q2 * rate) < unit + abs(rate) * qty_unit:
            readings.append({"reading": f"quantity transposed: {q2} (printed {qty})", "qty": str(q2), "amount": str(q2 * rate)})
    for a2 in transpositions(amount_raw):
        if abs(a2 - exact) < unit + abs(rate) * qty_unit:
            readings.append({"reading": f"amount transposed: {a2} (printed {amt})", "amount": str(a2)})
    for r2 in transpositions(rate_raw):
        if abs(amt - qty * r2) < unit + abs(r2) * qty_unit:
            readings.append({"reading": f"rate transposed: {r2} (printed {rate})", "rate": str(r2), "amount": str(qty * r2)})
    if amt and exact and (amt / exact).quantize(Decimal("0.0001")) in (Decimal("10"), Decimal("0.1"), Decimal("100"), Decimal("0.01")):
        readings.append({"reading": "decimal point shifted (factor of 10 or 100)", "amount": str(exact)})
    out["transposition_readings"] = readings
    return out


def sum_check(total_raw: Any, parts_raw: Iterable[Any], *, decimals: int | None = None, rounded_terms: int | None = None) -> dict[str, Any] | None:
    """A printed total against the sum of its printed parts. None when equal; else `kind` ROUNDING_LEVEL (smaller than
    one printed unit per independently rounded term: PRESENTATION) or ARITHMETIC (a document conflict)."""
    parts = [p for p in parts_raw if p is not None]
    total = _dec(total_raw)
    vals = [_dec(p) for p in parts]
    if total is None or any(v is None for v in vals):
        return None
    s = sum(vals, Decimal(0))  # type: ignore[arg-type]
    diff = total - s
    if diff == 0:
        return None
    unit = unit_of(total_raw, *parts, decimals=decimals)
    n = rounded_terms if rounded_terms is not None else len(parts) + 1
    out = {"stated_total": str(total), "sum_of_parts": str(s), "difference": str(diff), "parts": len(parts)}
    out["kind"] = "ROUNDING_LEVEL" if abs(diff) < unit * n else "ARITHMETIC"
    return out


def arithmetic_conflict(fb: FactBook, field: str, what: str, src: Any, readings: list[dict[str, Any]], *,
                        impact: str = "DECISIVE", at_stake: Any = None, ruling: Any = None) -> bool:
    """Record a DOCUMENT_CONFLICT whose options are every cited reading (printed, computed, transposed), unless the
    Engineer has ruled (`ruling` = an engineer-sourced Fact). Returns True when it is still open."""
    stale = None
    if ruling is not None:
        stale = ruling_decides(ruling, {"readings": [r["value"] for r in readings]})
        sub = FactBook({"r": ruling})
        v = sub.get("r", Question(field, what, "", ""), kind="decimal")
        if stale is None and v is not None and (ruling.get("source") or {}).get("type") == "engineer":
            fb.used.extend({**u, "field": field} for u in sub.used)
            return False
    opts: list[dict[str, Any]] = []
    by_key: dict[str, dict[str, Any]] = {}
    for r in readings:  # readings with the same value are one option whose explanations are joined
        key = str(_dec(r["value"]).normalize()) if _dec(r["value"]) is not None else str(r["value"])
        if key in by_key:
            by_key[key]["reading"] += " / " + r["reading"]
            continue
        by_key[key] = {"value": str(r["value"]), "reading": r["reading"], "source": src}
        opts.append(by_key[key])
    en = (f"{what}. The document states this figure in more than one way and they cannot all be true (the difference is "
          f"larger than the printed precision, so it is not rounding). Which reading is correct? Options: "
          + "; ".join(f"{o['reading']} = {o['value']}" for o in opts))
    ar = (f"{what}. المستند يذكر هذا الرقم بأكثر من صيغة ولا يمكن أن تصح جميعها (الفرق أكبر من دقة الطباعة فليس تقريبا). "
          "أي القراءات هي الصحيحة؟ " + "؛ ".join(f"{o['reading']} = {o['value']}" for o in opts))
    entry = conflict(field, f"is stated two ways that disagree ({what})" + (f"; the recorded ruling does not apply: {stale}" if stale else ""),
                     en, ar, opts, why="a document that states one fact two ways is asked, never resolved by the engine; record the "
                     "answer with `decided: {\"readings\": [...]}` (the option values shown)", impact=impact)
    if at_stake is not None:
        entry["at_stake"] = str(at_stake)
    fb.missing.append(entry)
    return True


def line_arithmetic(fb: FactBook, tag: str, line: dict[str, Any], src: Any, *, decimals: int | None = None,
                    impact: str = "DECISIVE") -> list[dict[str, Any]]:
    """Check one schedule line's own arithmetic: contract / previous / this-period / to-date `qty x rate = amount`
    and `previous + this period = to date` for quantities and amounts. Keys (all optional, printed figures):
    rate, contract_qty, contract_amount, previous_qty, previous_amount, current_qty, current_amount, cumulative_qty,
    cumulative_amount; `arithmetic_rulings` {check: engineer Fact} records the Engineer's decision on a conflict.
    Returns findings; open conflicts are appended to `fb.missing`."""
    findings: list[dict[str, Any]] = []
    rulings = line.get("arithmetic_rulings") or {}
    rate = line.get("rate")

    def plain(k: str) -> Any:
        v = line.get(k)
        vals = statement_values(v)
        return v if not isinstance(v, dict) else (str(vals[0][0]) if len(vals) == 1 else None)

    for stage in ("contract", "previous", "current", "cumulative"):
        qty, amt = plain(f"{stage}_qty"), plain(f"{stage}_amount")
        res = extension_check(qty, plain("rate") if rate is not None else None, amt, decimals=decimals)
        if res is None:
            continue
        check = f"{stage}_extension"
        f = {"flag": "LINE_EXTENSION_" + ("WITHIN_QTY_PRECISION" if res["kind"] == "QTY_PRECISION" else "ARITHMETIC"),
             "line": tag, "check": check, **{k: v for k, v in res.items() if k != "kind"}}
        if res["kind"] == "QTY_PRECISION":
            f["impact"] = "PRESENTATION"
            findings.append(f)
            continue
        readings = [{"value": res["amount"], "reading": f"{stage} amount as printed"},
                    {"value": res["qty_x_rate"], "reading": f"{stage} quantity {res['qty']} x rate {res['rate']}"}]
        readings += [{"value": r["amount"], "reading": r["reading"]} for r in res["transposition_readings"]]
        if res["transposition_readings"]:
            f["flag"] = "LINE_TRANSPOSITION_SUSPECTED"
        f["open"] = arithmetic_conflict(fb, f"{tag}.arithmetic_rulings.{check}",
                                        f"Line {tag}: {stage} quantity {res['qty']} x rate {res['rate']} = {res['qty_x_rate']} but the "
                                        f"{stage} amount printed is {res['amount']}", src, readings, impact=impact,
                                        at_stake=res["difference"], ruling=rulings.get(check))
        findings.append(f)
    for what in ("qty", "amount"):
        prev, cur, cum = plain(f"previous_{what}"), plain(f"current_{what}"), plain(f"cumulative_{what}")
        if prev is None or cur is None or cum is None:
            continue
        res = sum_check(cum, [prev, cur], decimals=decimals if what == "amount" else None, rounded_terms=3)
        if res is None:
            continue
        check = f"period_{what}_sum"
        f = {"flag": "LINE_PERIOD_SUM_" + ("ROUNDING_LEVEL" if res["kind"] == "ROUNDING_LEVEL" else "ARITHMETIC"), "line": tag,
             "check": check, "previous": str(prev), "current": str(cur), "to_date": str(cum), "difference": res["difference"]}
        if res["kind"] == "ROUNDING_LEVEL":
            f["impact"] = "PRESENTATION"
            findings.append(f)
            continue
        p, c, t = _dec(prev), _dec(cur), _dec(cum)
        # Which of the three printed figures is wrong is a tie: every reading is shown, none is preferred.
        readings = [{"value": str(t), "reading": f"to-date {what} as printed {t} (then this period would read {t - p}, "
                                                 f"or previous would read {t - c})"},
                    {"value": str(p + c), "reading": f"previous {p} + this period {c}"}]
        for t2 in transpositions(cum):
            if t2 == p + c:
                readings.insert(1, {"value": str(t2), "reading": f"to-date {what} transposed: {t2} (printed {t})"})
                f["flag"] = "LINE_TRANSPOSITION_SUSPECTED"
        for c2 in transpositions(cur):
            if p + c2 == t:
                readings.append({"value": str(t), "reading": f"this-period {what} transposed: {c2} (printed {c})"})
                f["flag"] = "LINE_TRANSPOSITION_SUSPECTED"
        stake = res["difference"] if what == "amount" else (Decimal(res["difference"]) * (_dec(plain("rate")) or 0))
        f["open"] = arithmetic_conflict(fb, f"{tag}.arithmetic_rulings.{check}",
                                        f"Line {tag}: previous {what} {p} + this period {c} = {p + c} but to date is printed {t}",
                                        src, readings, impact=impact, at_stake=stake, ruling=rulings.get(check))
        findings.append(f)
    return findings


# =====================================================================================================================
# 8. ONE FACT IN TWO UNITS (definitional constants only)
#    1 ft = 0.3048 m exactly (international yard and pound agreement, 1959), so 1 ft2 = 0.09290304 m2 and
#    1 yd2 = 0.83612736 m2; 1 ha = 10,000 m2; 1 acre = 4,046.8564224 m2. These are definitions, not assumptions.
#    Two statements of one area agree when some true area rounds to both printed figures (each judged at its own
#    printed unit, one full unit either side so no rounding mode is assumed); otherwise it is a DOCUMENT_CONFLICT.
# =====================================================================================================================
AREA_TO_M2 = {
    "m2": Decimal("1"), "sqm": Decimal("1"), "m²": Decimal("1"), "ft2": Decimal("0.09290304"), "sqft": Decimal("0.09290304"),
    "sq ft": Decimal("0.09290304"), "sf": Decimal("0.09290304"), "ft²": Decimal("0.09290304"), "yd2": Decimal("0.83612736"),
    "sq yd": Decimal("0.83612736"), "sy": Decimal("0.83612736"), "ha": Decimal("10000"), "acre": Decimal("4046.8564224"),
    "م2": Decimal("1"), "م²": Decimal("1"),
}
LENGTH_TO_M = {"m": Decimal("1"), "ft": Decimal("0.3048"), "lf": Decimal("0.3048"), "yd": Decimal("0.9144"), "mm": Decimal("0.001"), "km": Decimal("1000")}
DURATION_TO_DAYS = {"day": Decimal("1"), "days": Decimal("1"), "week": Decimal("7"), "weeks": Decimal("7")}


def unit_statements(fb: FactBook, path: str, q: Question, table: dict[str, Decimal], base_unit: str, **kw: Any) -> Decimal | None:
    """A fact whose statements may be in different units of one dimension (`unit` on each statement). Converts each
    by the definitional constant, accepts them when one true value rounds to every printed figure, and otherwise
    raises a DOCUMENT_CONFLICT with every cited reading (and its conversion). A single fact passes through FactBook."""
    raw = fb.cfg.get(path) if "." not in path else None
    if raw is None:
        from qs_eitl import _get_path  # noqa: PLC0415
        raw = _get_path(fb.cfg, path)
    if not (isinstance(raw, dict) and isinstance(raw.get("statements"), list)
            and any(isinstance(s, dict) and s.get("unit") for s in raw["statements"])):
        return fb.get(path, q, **kw)
    stmts = raw["statements"]
    lo_hi = []
    for st in stmts:
        u = _norm_text(st.get("unit") or base_unit)
        d = _dec(st.get("value"))
        if u not in table or d is None:
            fb.missing.append({"field": q.field, "reason": f"'{q.field}' has a statement in an unknown unit or not numeric ({st.get('value')!r} {st.get('unit')!r}); "
                               f"known units {sorted(table)}", "question": q.as_dict()})
            return None
        k = table[u] / table[_norm_text(base_unit)]
        unit = unit_of(st.get("value"))
        lo_hi.append(((d - unit) * k, (d + unit) * k, d * k, st, u))
    lo = max(x[0] for x in lo_hi)
    hi = min(x[1] for x in lo_hi)
    if lo < hi:
        # One true value is consistent with every printed figure: accepted. The base-unit statement is used when
        # there is one; otherwise the first statement's exact conversion.
        base = [x for x in lo_hi if table[x[4]] == table[_norm_text(base_unit)]]
        use = (base or lo_hi)[0]
        sub = FactBook({"x": {"value": str(use[2]), "source": use[3]["source"]}})
        v = sub.get("x", q, **kw)
        fb.missing.extend(sub.missing)
        for x in lo_hi:
            fb.used.append({"field": q.field, "value": f"{x[3].get('value')} {x[4]} (= {x[2].normalize()} {base_unit})", "source": x[3].get("source"),
                            "role": "unit_statement"})
        return v
    ruling = raw.get("ruling")
    if isinstance(ruling, dict) and (ruling.get("source") or {}).get("type") == "engineer":
        sub = FactBook({"x": ruling})
        v = sub.get("x", q, **kw)
        fb.missing.extend(sub.missing)
        fb.used.extend(sub.used)
        return v
    opts = [{"value": str(x[2].normalize()), "reading": f"{x[3].get('value')} {x[4]} = {x[2].normalize()} {base_unit}", "source": x[3].get("source")}
            for x in lo_hi]
    fb.missing.append(conflict(q.field, f"is stated in two units that do not convert to one value ({[o['reading'] for o in opts]})",
                               q.en + " The documents state it in two units that do not agree after exact conversion: "
                               + "; ".join(o["reading"] for o in opts) + ". Which is correct?",
                               q.ar + " المستندات تذكرها بوحدتين لا تتطابقان بعد التحويل الدقيق: " + "؛ ".join(o["reading"] for o in opts),
                               opts, impact=q.impact))
    return None


def parts_vs_total(fb: FactBook, field: str, what: str, total: Any, parts: list[tuple[Any, Any]], *, impact: str = "MATERIAL",
                   decimals: int | None = None, rounded_terms: int | None = None, ruling: Any = None,
                   at_stake: Any = None) -> dict[str, Any] | None:
    """A stated total (a Fact or statements) against the sum of its cited parts (a duration and its phases, a summary
    and its schedule). Returns a finding or None; an ARITHMETIC difference is a DOCUMENT_CONFLICT (open unless ruled)."""
    tv = statement_values(total)
    if len(tv) != 1 or any(p is None for p, _ in parts):
        return None
    t_raw = total.get("value") if isinstance(total, dict) and "value" in total else (total["statements"][0]["value"] if isinstance(total, dict) else total)
    res = sum_check(t_raw, [p for p, _ in parts], decimals=decimals, rounded_terms=rounded_terms)
    if res is None:
        return None
    f = {"flag": f"TOTAL_VS_PARTS_{res['kind']}", "field": field, "what": what, **{k: v for k, v in res.items() if k != "kind"}}
    if res["kind"] == "ROUNDING_LEVEL":
        f["impact"] = "PRESENTATION"
        return f
    t_src = total.get("source") if isinstance(total, dict) and "source" in total else tv[0][1]
    parts_src = {"type": "document", "file": "; ".join(sorted({str((s or {}).get("file")) for _, s in parts if isinstance(s, dict)})) or "parts",
                 "locator": "; ".join(str((s or {}).get("locator")) for _, s in parts if isinstance(s, dict))[:400] or "parts"}
    opts = [{"value": res["stated_total"], "reading": f"{what}: total as stated", "source": t_src},
            {"value": res["sum_of_parts"], "reading": f"{what}: sum of the {res['parts']} parts", "source": parts_src}]
    f["open"] = arithmetic_conflict(fb, field, f"{what}: the stated total {res['stated_total']} differs from the sum of its parts "
                                    f"{res['sum_of_parts']}", t_src, [{"value": o["value"], "reading": o["reading"]} for o in opts],
                                    impact=impact, at_stake=at_stake if at_stake is not None else res["difference"], ruling=ruling)
    if f["open"]:
        fb.missing[-1]["question"]["options"] = opts  # each reading keeps its own citation
    return f


def emit_provisional(err: NeedsEngineer, *, language: str | None = None, findings: list[dict[str, Any]] | None = None,
                     provisional: dict[str, Any] | None = None) -> None:
    """The shared NEEDS_ENGINEER envelope (same keys and exit code 3 as qs_eitl.emit_needs_engineer) plus what a
    non-blocking engine already computed: `provisional` (the result with every pending item left blank, never filled)
    and `confirmation_table` (every pending item with its cited options, so one turn can confirm several facts;
    PRESENTATION items are deferred until the rest is settled)."""
    ordered = _ask_order(order_by_stake(list(err.missing)))
    envelope = {
        "status": "NEEDS_ENGINEER",
        "exit_code": EXIT_NEEDS_ENGINEER,
        "rule": "No default, no guess, no probability: every fact is cited from the documents or confirmed by the Engineer.",
        "instruction_to_agent": (
            "First search the tender documents for each missing fact and cite it. Only if it is not written there, ask the Engineer "
            "ask_now (or the confirm_now rows of confirmation_table in one cited table), record the answers as engineer-sourced facts, "
            "and re-run. The provisional result is not a certificate: its pending items are blank."),
        "language": language,
        "missing_count": len(err.missing),
        "ask_now": ordered[0]["question"] if ordered else None,
        "missing": ordered,
        "findings_so_far": list(findings or []),
        "confirmation_table": confirmation_table(ordered),
        "provisional": provisional,
    }
    _write_utf8(json.dumps(envelope, ensure_ascii=False, indent=2, default=str))
    sys.exit(EXIT_NEEDS_ENGINEER)
