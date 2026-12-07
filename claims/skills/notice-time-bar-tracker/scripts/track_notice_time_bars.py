#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""CharterQS contractual notice and time-bar tracker.

Every value is a Fact (`qs_eitl`: cited from the contract or confirmed by the Engineer): the as-of date, each
clause's period, unit (calendar or working days), day-count convention (is the trigger day day 1?), rollover of a
deadline that falls on a non-working day, condition-precedent wording, the events it governs, each working
calendar's weekend and holidays, every trigger date (or the fact that it has NOT_YET_OCCURRED) and every submission
(a dated record, or the fact that it was NOT_SUBMITTED). An absent record is never read as "not happened" or
"not sent", and there is no built-in "28 days". A missing Fact stops the run with exit 3 and one question.

The engine classifies each event/rule pair as ON_TIME, LATE (TIME_BARRED when the clause is a condition
precedent), OUTSTANDING (days remaining at the as-of date), OVERDUE, or TRIGGER_NOT_YET_OCCURRED, and writes
`Notice_Register.xlsx` with live date formulas (WORKDAY.INTL for working days and rollover) reconciled in
LibreOffice, plus a `Provenance` sheet.

Exit codes: 3 = NEEDS_ENGINEER / Zero-Assumption gate (also with no contract: the clause list is asked; a pending
question carries the rows already evaluated as a provisional register), 5 = reconciliation mismatch.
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
from openpyxl.styles import Alignment

sys.path.insert(0, str(Path(__file__).resolve().parent))
from qs_commercial_xlsx import excel_serial, reconcile_cells  # noqa: E402
from qs_eitl import FactBook, NeedsEngineer, Question, emit_needs_engineer  # noqa: E402
from qs_excel_engine import FILL_ALERT, FILL_INPUT, FILL_NAVY, FONT_HEADER, auto_fit_columns  # noqa: E402

UNITS = ("CALENDAR_DAYS", "WORKING_DAYS")
DAY_COUNT = ("TRIGGER_DAY_EXCLUDED", "TRIGGER_DAY_INCLUDED")
ROLLOVER = ("NO_ROLLOVER", "NEXT_WORKING_DAY", "PREVIOUS_WORKING_DAY")
NOT_YET = "NOT_YET_OCCURRED"
NOT_SUBMITTED = "NOT_SUBMITTED"


class GateError(ValueError):
    """A contract state that needs a decision; the CLI renders it as one NEEDS_ENGINEER question."""

    def __init__(self, msg: str, *, field: str = "contract", en: str | None = None, ar: str | None = None,
                 options: list[dict[str, Any]] | None = None, impact: str = "DECISIVE") -> None:
        super().__init__(msg)
        self.field, self.en, self.ar, self.options, self.impact = field, en, ar, list(options or []), impact


def _gate(cond: bool, msg: str, **q: Any) -> None:
    if not cond:
        raise GateError(f"[ZERO_ASSUMPTION_GATE] {msg}", **q)


def _gate_question(exc: GateError) -> NeedsEngineer:
    en = exc.en or f"The notice register stopped: {exc}. Please correct or confirm this point so it can be re-run."
    ar = exc.ar or f"توقف سجل الإخطارات: {exc}. يرجى تصحيح هذه النقطة أو تأكيدها لإعادة التشغيل."
    q = Question(exc.field, str(exc), en, ar, exc.options, exc.impact)
    return NeedsEngineer([{"field": exc.field, "reason": f"'{exc.field}': {exc}", "question": q.as_dict()}])


# ------------------------------------------------------------------------------------------------------------------
# Period statements: a period written in words and in figures ("fourteen (14) days") must say the same number twice,
# and the same obligation stated in two places must carry the same period. The engine reads the cited wording; when
# it says two things, both readings are shown as cited options (a DOCUMENT_CONFLICT) and the Engineer decides.
# Number words are a reading aid only: they never supply a value, they can only reveal a disagreement.
# ------------------------------------------------------------------------------------------------------------------
# ONE number-word reader: the shared engine's lexicon and tokenisation (qs_excel_engine), the same one the bills use.
# A written number may run across a line break or a hyphen ("twenty-\nfour", "twenty- four"): tokens are words only,
# separated by blanks, hyphens or commas, exactly as the bills' reader joins them.
from qs_excel_engine import _AR_SCALE, _AR_SELF_COUNTED, _AR_UNITS, _EN_FILLER, _EN_SCALE, _EN_SMALL, _ar_norm  # noqa: E402

_AR_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789")
_FIGURE_RE = re.compile(r"\(\s*([0-9٠-٩]{1,4})\s*\)")
_NUM_WORD_RE = re.compile(r"[A-Za-z]+|[\u0600-\u06FF]+")


def _word_kind(raw: str) -> tuple[str, int, str] | None:
    low = raw.lower()
    if low in _EN_SMALL:
        return "unit", _EN_SMALL[low], "en"
    if low in _EN_SCALE:
        return "scale", _EN_SCALE[low], "en"
    if low in _EN_FILLER:
        return "filler", 0, "en"
    n = _ar_norm(raw)
    if n in ("و",):
        return "filler", 0, "ar"
    base = n[1:] if n.startswith("و") and len(n) > 2 and (n[1:] in _AR_UNITS or n[1:] in _AR_SCALE) else n
    if base in _AR_UNITS:
        return "unit", _AR_UNITS[base], "ar"
    if base in _AR_SCALE:
        return "scale", _AR_SCALE[base], "ar:self" if base in _AR_SELF_COUNTED else "ar"
    return None


def _value_of(run: list[tuple[str, int, str]]) -> int | None:
    total = current = 0
    seen = False
    for kind, val, lang in run:
        if kind == "unit":
            current += val
            seen = True
        elif kind == "scale":
            seen = True
            if val == 100:
                current = (current or 1) * 100
            elif lang == "ar:self":
                total, current = total + current + val, 0
            else:
                total, current = total + (current or 1) * val, 0
    return total + current if seen else None


def words_to_int(tokens: list[str]) -> int | None:
    """Value of a run of English or Arabic number words ('three hundred and thirty-five', 'ثمانية وعشرين')."""
    run = []
    for raw in tokens:
        for part in _NUM_WORD_RE.findall(raw):
            k = _word_kind(part)
            if k is None:
                return None
            run.append(k)
    return _value_of(run)


def _trailing_number_words(text: str) -> tuple[int, str] | None:
    """The run of number words that ends right before `text`'s end (only blanks, hyphens and commas between words)."""
    toks = list(_NUM_WORD_RE.finditer(text))
    run: list[tuple[str, int, str]] = []
    first = None
    for i in range(len(toks) - 1, -1, -1):
        m = toks[i]
        gap = text[m.end(): (toks[i + 1].start() if i + 1 < len(toks) else len(text))]
        if re.search(r"[^\s\-,،]", gap):
            break
        k = _word_kind(m.group(0))
        if k is None:
            break
        run.insert(0, k)
        first = m.start()
    while run and run[0][0] == "filler":
        run.pop(0)
    v = _value_of(run)
    return (v, " ".join(text[first:].split())) if v is not None and first is not None else None


def word_figure_readings(text: str) -> list[dict[str, Any]]:
    """Every 'words (figure)' pair in `text` with both readings; `agree` is False when they differ."""
    out = []
    for m in _FIGURE_RE.finditer(text):
        fig = int(m.group(1).translate(_AR_DIGITS))
        best = _trailing_number_words(text[max(0, m.start() - 120):m.start()])
        if best is not None:
            out.append({"words": best[1], "words_value": best[0], "figure": fig, "agree": best[0] == fig,
                        "excerpt": text[max(0, m.start() - 60):m.end() + 20].replace("\n", " "), "offset": m.start()})
    return out


def _period_statements(r: dict[str, Any]) -> list[dict[str, Any]]:
    """Every cited statement of this rule's period: the period Fact itself and `period_statements[]` (other places
    the documents state the same obligation). A quoted 'words (figure)' disagreement yields both readings."""
    stmts: list[dict[str, Any]] = []
    raw = [r.get("period")] + list(r.get("period_statements") or [])
    for st in raw:
        if not isinstance(st, dict) or not isinstance(st.get("source"), dict) or st["source"].get("type") != "document":
            continue
        src = st["source"]
        quote = str(src.get("quote") or "")
        pairs = [x for x in word_figure_readings(quote) if not x["agree"]]
        if pairs:
            for x in pairs:
                stmts.append({"value": x["words_value"], "source": {**src, "locator": f"{src.get('locator')} (in words: "
                                                                     f"'{x['words']}')"}})
                stmts.append({"value": x["figure"], "source": {**src, "locator": f"{src.get('locator')} (in figures: "
                                                                 f"'({x['figure']})')"}})
        elif st.get("value") is not None:
            # A quote that states its period in figures only: when it states exactly one period and it is not the
            # value given with it, the quote and the value are two readings of the same statement.
            in_quote = {x["value"] for x in period_statements_in_text([quote], str(src.get("file") or ""), None)}
            if len(in_quote) == 1 and str(next(iter(in_quote))) != str(st.get("value")).strip():
                stmts.append({"value": st.get("value"), "source": {**src, "locator": f"{src.get('locator')} (value given)"}})
                stmts.append({"value": next(iter(in_quote)), "source": {**src, "locator": f"{src.get('locator')} "
                                                                         "(figure in the quoted text)"}})
            else:
                stmts.append({"value": st.get("value"), "source": src})
    return stmts


# Figures-only period statements ("within 28 days", "30 working days", "خلال 28 يوماً"). The unit words are a reading
# aid (overridable with --period-unit-pattern); they never supply a value, they only locate a statement for the agent.
DEFAULT_PERIOD_UNITS = (r"(?:calendar\s+|working\s+|business\s+|clear\s+)?(?:days?|weeks?|months?|years?)\b"
                        r"|(?:يوم(?:اً|ا)?|أيام|ايام|أسابيع|اسابيع|أسبوع|اسبوع|أشهر|اشهر|شهور|شهر)")
_SENT_SPLIT = re.compile(r"(?<=[.;!?\u061F\u061B])\s+")


def _unit_norm(u: str) -> str:
    u = u.lower()
    q = next((w for w in ("calendar", "working", "business", "clear") if u.startswith(w)), "")
    for k, keys in (("day", ("day", "يوم", "أيام", "ايام")), ("week", ("week", "أسبوع", "اسبوع", "أسابيع", "اسابيع")),
                    ("month", ("month", "شهر", "أشهر", "اشهر", "شهور")), ("year", ("year",))):
        if any(x in u for x in keys):
            return f"{q + ' ' if q else ''}{k}"
    return u


def period_statements_in_text(pages: list[str], file: str, clause_pattern: str | None,
                              unit_pattern: str | None = None) -> list[dict[str, Any]]:
    """Every period stated in figures (with or without words) as {value, unit, sentence, page, clause, cites[],
    source}. `clause` is the clause the sentence sits in (the contract's own clause pattern); `cites` are the clause
    numbers the sentence itself refers to."""
    unit_re = re.compile(rf"(?<![\w.])\(?\s*([0-9٠-٩]{{1,4}})\s*\)?\s*({unit_pattern or DEFAULT_PERIOD_UNITS})",
                         re.I)
    clause_re = re.compile(clause_pattern, re.M) if clause_pattern else None
    out: list[dict[str, Any]] = []
    clause = None
    known_ids: list[str] = []
    for pno, text in enumerate(pages, start=1):
        marks = [(m.start(), m.group(0).strip()) for m in clause_re.finditer(text)] if clause_re else []
        for _, mk in marks:
            mid = re.search(r"\d+(?:[.\-]\d+)+", mk)
            if mid and mid.group(0) not in known_ids:
                known_ids.append(mid.group(0))
        pos = 0
        for sent in _SENT_SPLIT.split(text):
            start = text.find(sent, pos)
            pos = start + len(sent) if start >= 0 else pos
            cl = clause
            for at, mk in marks:
                if at <= max(start, 0):
                    cl = mk
            for at, mk in marks:  # a clause heading inside the sentence span belongs to the heading, not the sentence
                if start >= 0 and start <= at < start + len(sent):
                    cl = mk
                    eol = text.find("\n", at)
                    sent = text[eol + 1:start + len(sent)] if 0 <= eol < start + len(sent) else sent
            for m in unit_re.finditer(sent):
                flat = " ".join(sent.split())
                cites = sorted({c for c in re.findall(r"(?<![\d.\-])\d+(?:[.\-]\d+)+(?![\d.\-])", sent)
                                if c in known_ids and not (cl and c in cl)})
                out.append({"value": int(m.group(1).translate(_AR_DIGITS)), "unit": _unit_norm(m.group(2)),
                            "sentence": flat[:400], "page": pno, "clause": cl, "cites": cites,
                            "occurrence": f"{pno}:{start}",
                            "template": re.sub(r"[0-9٠-٩]+", "#", flat.lower()),
                            "source": {"type": "document", "file": file,
                                       "locator": f"Page {pno}" + (f", {cl}" if cl else ""), "quote": flat[:300]}})
        if marks:
            clause = marks[-1][1]
    return out


def _restated_periods(stmts: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Candidate DOCUMENT_CONFLICTs among figures-only statements (the agent judges each):
    * RESTATED_SENTENCE: the same sentence (numbers aside) appears twice with different periods;
    * CROSS_REFERENCE: a sentence that cites clause C states a period in a unit for which clause C's own text never
      states that value (e.g. '... notice under Sub-Clause 20.1 within 30 days' while 20.1 says 28 days)."""
    out: list[dict[str, Any]] = []
    by_tpl: dict[str, dict[str, list[dict[str, Any]]]] = {}
    for st in stmts:  # one sentence may state several periods: compare whole sentences, never periods inside one
        by_tpl.setdefault(st["template"], {}).setdefault(st["occurrence"], []).append(st)
    for tpl, occ in by_tpl.items():
        seqs = {o: tuple((g["value"], g["unit"]) for g in grp) for o, grp in occ.items()}
        if len(occ) > 1 and len(set(seqs.values())) > 1:
            grp = [g for gs in occ.values() for g in gs]
            out.append({"kind": "RESTATED_SENTENCE", "unit": grp[0]["unit"], "values": sorted({g["value"] for g in grp}),
                        "readings": [list(v) for v in dict.fromkeys(seqs.values())],
                        "statements": [{"value": g["value"], "source": g["source"]} for g in grp]})
    own: dict[str, list[dict[str, Any]]] = {}
    for st in stmts:
        if st["clause"]:
            cid = re.search(r"\d+(?:[.\-]\d+)+", st["clause"])
            if cid:
                own.setdefault(cid.group(0), []).append(st)
    for st in stmts:
        for c in st["cites"]:
            same_unit = [o for o in own.get(c, []) if o["unit"] == st["unit"]]
            if same_unit and st["value"] not in {o["value"] for o in same_unit}:
                out.append({"kind": "CROSS_REFERENCE", "cited_clause": c, "unit": st["unit"],
                            "values": sorted({st["value"]} | {o["value"] for o in same_unit}),
                            "statements": [{"value": st["value"], "source": st["source"]}]
                            + [{"value": o["value"], "source": o["source"]} for o in same_unit]})
    return out


def scan_notice_periods(pages: list[str], file: str, clause_pattern: str | None,
                        unit_pattern: str | None = None) -> dict[str, Any]:
    """Pass 1 aid: every period written in words and figures, each disagreement, and (with the contract's own
    clause-numbering pattern) every clause that states two different periods. Nothing is chosen."""
    clause_re = re.compile(clause_pattern, re.M) if clause_pattern else None
    found, mismatches, by_clause = [], [], {}
    clause = None
    for pno, text in enumerate(pages, start=1):
        marks = [(m.start(), m.group(0).strip()) for m in clause_re.finditer(text)] if clause_re else []
        for x in word_figure_readings(text):
            cl = clause
            for at, cid in marks:
                if at <= x["offset"]:
                    cl = cid
            row = {**{k: v for k, v in x.items() if k != "offset"}, "page": pno, "clause": cl,
                   "source": {"type": "document", "file": file, "locator": f"Page {pno}" + (f", {cl}" if cl else ""),
                              "quote": x["excerpt"]}}
            found.append(row)
            if not x["agree"]:
                mismatches.append(row)
            if cl:
                by_clause.setdefault(cl, set()).add(x["figure"])
        if marks:
            clause = marks[-1][1]
    multi = {cl: sorted(v) for cl, v in by_clause.items() if len(v) > 1}
    figs = period_statements_in_text(pages, file, clause_pattern, unit_pattern)
    return {"file": file, "word_figure_statements": found, "word_figure_mismatches": mismatches,
            "clauses_stating_several_periods": multi,
            "period_statements": figs,
            "periods_stated_differently": _restated_periods(figs),
            "note": "Reading aid only. A mismatch or a clause with several periods is a DOCUMENT_CONFLICT the Engineer "
                    "resolves; cite each statement in the rule's `period_statements`."}


def _date(v: Any, where: str) -> date:
    try:
        return date.fromisoformat(str(v))
    except (TypeError, ValueError):
        raise GateError(f"[ZERO_ASSUMPTION_GATE] {where} must be an ISO date (YYYY-MM-DD), got {v!r}.") from None


def _fact(fb: FactBook, obj: Any, key: str, field: str, why: str, en: str, ar: str, **kw: Any) -> Any:
    sub = FactBook({key: obj.get(key)} if isinstance(obj, dict) and obj.get(key) is not None else {})
    v = sub.get(key, Question(field, why, en, ar), **kw)
    fb.used.extend(sub.used)
    fb.missing.extend(sub.missing)
    return v


def add_working_days(start: date, n: int, weekend: set[int], holidays: set[date]) -> date:
    """Same convention as Excel WORKDAY.INTL: the start day is not counted; returns the n-th working day after it."""
    d = start
    step = 1 if n >= 0 else -1
    left = abs(n)
    while left:
        d += timedelta(days=step)
        if d.isoweekday() not in weekend and d not in holidays:
            left -= 1
    return d


def _is_working(d: date, cal: dict[str, Any]) -> bool:
    return d.isoweekday() not in cal["weekend"] and d not in cal["holidays"]


def _calendar(fb: FactBook, cid: str, c: Any) -> dict[str, Any] | None:
    wk = _fact(fb, c, "weekend_isoweekdays", f"calendars.{cid}.weekend_isoweekdays", "decides which days are working days",
               f"Which weekdays are non-working on calendar '{cid}' (ISO 1=Mon .. 7=Sun)?",
               f"ما أيام العطلة الأسبوعية في التقويم '{cid}' (1=الاثنين .. 7=الأحد)؟", kind="text")
    hol = _fact(fb, c, "holidays", f"calendars.{cid}.holidays", "decides which days are working days",
                f"Which dated holidays apply on calendar '{cid}' (an empty list if the contract names none)?",
                f"ما العطل الرسمية المؤرخة في التقويم '{cid}' (قائمة فارغة إن لم يذكر العقد أيًا منها)؟", kind="text")
    if wk is None or hol is None:
        return None
    _gate(isinstance(wk, list) and {int(x) for x in wk} <= set(range(1, 8)) and len(set(wk)) < 7,
          f"calendar '{cid}': weekend_isoweekdays must be a list of ISO weekdays 1-7.")
    _gate(isinstance(hol, list), f"calendar '{cid}': holidays must be a list of ISO dates.")
    return {"weekend": {int(x) for x in wk}, "holidays": {_date(h, f"calendar '{cid}' holiday") for h in hol}}


def evaluate(cfg: dict[str, Any]) -> tuple[dict[str, Any], FactBook]:
    fb = FactBook(cfg)
    as_of_raw = fb.get("as_of_date", Question(
        "as_of_date", "outstanding notices are measured to it",
        "At which date is the register stated (normally today, as confirmed by you)?",
        "في أي تاريخ يُعدّ السجل (عادة اليوم، بتأكيدك)؟"), kind="text")
    cals: dict[str, dict[str, Any]] = {}
    for cid, c in (cfg.get("calendars") or {}).items():
        cal = _calendar(fb, cid, c)
        if cal is not None:
            cals[cid] = cal
    rules: dict[str, dict[str, Any]] = {}
    events = cfg.get("events") or []
    event_ids = [str(e.get("event_id") or "") for e in events]
    _gate(all(event_ids) and len(set(event_ids)) == len(event_ids), "each event needs a unique event_id.")
    for r in cfg.get("rules") or []:
        rid = str(r.get("rule_id") or "")
        _gate(bool(rid) and rid not in rules, f"rule_id '{rid}' missing or duplicated.")
        _gate(bool(str(r.get("trigger") or "").strip()), f"rule {rid} needs a trigger (an event date field name).")
        f = {"rule_id": rid, "trigger": str(r["trigger"]), "description": str(r.get("description") or ""),
             "consequence": str(r.get("consequence") or "")}
        tag = f"rules[{rid}]"
        stmts = _period_statements(r)
        resolved = isinstance(r.get("period"), dict) and (r["period"].get("source") or {}).get("type") == "engineer"
        if len({str(x["value"]) for x in stmts}) > 1 and not resolved:
            # the documents state this period two ways: both cited readings are offered, the Engineer decides
            fb.missing.append({"field": f"{tag}.period",
                               "reason": f"'{tag}.period' is stated with different values in the documents",
                               "question": Question(
                                   f"{tag}.period", "the documents state two different notice periods for this clause",
                                   f"Clause {rid} states its notice period in two different ways ("
                                   + "; ".join(f"{x['value']} at {x['source'].get('locator')}" for x in stmts)
                                   + "). Which period governs (per the contract's precedence clause or a correction)?",
                                   f"البند {rid} يذكر مهلة الإشعار بقيمتين مختلفتين ("
                                   + "؛ ".join(f"{x['value']} في {x['source'].get('locator')}" for x in stmts)
                                   + "). أي مهلة هي النافذة (حسب بند أسبقية المستندات أو تصحيح رسمي)؟",
                                   stmts, "DECISIVE").as_dict()})
            f["period"] = None
        else:
            f["period"] = _fact(fb, r, "period", f"{tag}.period", "the notice period is written in the clause",
                                f"What notice period does clause {rid} state?", f"ما مهلة الإشعار التي يحددها البند {rid}؟",
                                kind="int", minimum=Decimal(0), impact="DECISIVE")
            if resolved and len({str(x["value"]) for x in stmts}) > 1:
                f["period_conflict_resolved_by_engineer"] = [{"value": x["value"], "source": x["source"]} for x in stmts]
        f["unit"] = _fact(fb, r, "unit", f"{tag}.unit", "calendar or working days changes the deadline",
                          f"Is the period in clause {rid} counted in calendar days or working days?",
                          f"هل تُحسب مهلة البند {rid} بالأيام التقويمية أم بأيام العمل؟", kind="enum", choices=UNITS,
                          impact="DECISIVE")
        f["day_count"] = _fact(fb, r, "day_count", f"{tag}.day_count", "whether the trigger day counts moves the deadline",
                               f"Under clause {rid} (or the contract's interpretation clause), is the trigger day itself "
                               "counted as day 1?", f"وفق البند {rid} (أو بند التفسير)، هل يُحتسب يوم الحدث نفسه اليوم الأول؟",
                               kind="enum", choices=DAY_COUNT)
        f["condition_precedent"] = _fact(fb, r, "condition_precedent", f"{tag}.condition_precedent",
                                         "a late notice is time-barred only if the clause makes it a condition precedent",
                                         f"Does clause {rid} make the notice a condition precedent (late = barred)?",
                                         f"هل يجعل البند {rid} الإشعار شرطًا مسبقًا (التأخير = سقوط الحق)؟", kind="bool",
                                         impact="DECISIVE")
        f["applies_to_events"] = _fact(fb, r, "applies_to_events", f"{tag}.applies_to_events",
                                       "which events the clause governs", f"Which events does clause {rid} apply to?",
                                       f"على أي أحداث ينطبق البند {rid}؟", kind="text")
        if f["unit"] == "WORKING_DAYS":
            f["calendar"] = _fact(fb, r, "calendar", f"{tag}.calendar", "working days need a calendar",
                                  f"Which working calendar counts the days under clause {rid}?",
                                  f"ما تقويم العمل الذي تُحسب عليه أيام البند {rid}؟", kind="enum", choices=sorted(cfg.get("calendars") or {}))
            f["rollover"] = "NO_ROLLOVER"
        elif f["unit"] == "CALENDAR_DAYS":
            f["rollover"] = _fact(fb, r, "rollover", f"{tag}.rollover",
                                  "a deadline on a non-working day may move under the contract",
                                  f"If the clause {rid} deadline falls on a non-working day, does it move?",
                                  f"إذا وقع موعد البند {rid} في يوم عطلة، هل ينتقل؟", kind="enum", choices=ROLLOVER)
            if f["rollover"] in ("NEXT_WORKING_DAY", "PREVIOUS_WORKING_DAY"):
                f["calendar"] = _fact(fb, r, "calendar", f"{tag}.calendar", "rollover needs a working calendar",
                                      f"Which calendar defines non-working days for the clause {rid} rollover?",
                                      f"ما التقويم الذي يحدد أيام العطلة لترحيل موعد البند {rid}؟", kind="enum",
                                      choices=sorted(cfg.get("calendars") or {}))
            else:
                f["calendar"] = ""
        rules[rid] = f
    _gate(bool(rules), "at least one rule is required.")
    subs = {}
    for s in cfg.get("submissions") or []:
        key = (str(s.get("event_id")), str(s.get("rule_id")))
        _gate(key[1] in rules and key[0] in event_ids, f"submission for unknown event/rule {key}.")
        subs[key] = s
    rows = []
    trig_cache: dict[tuple[str, str], Any] = {}
    for ev in events:
        eid = str(ev["event_id"])
        dates = ev.get("dates") or {}
        for rid, f in rules.items():
            ap = f["applies_to_events"]
            if ap is None:
                continue
            _gate(ap == "ALL" or isinstance(ap, list), f"rule {rid}: applies_to_events must be \"ALL\" or a list of event ids.")
            if ap != "ALL" and eid not in [str(x) for x in ap]:
                continue
            tkey = (eid, f["trigger"])
            if tkey not in trig_cache:  # one question per trigger date, however many clauses run from it
                trig_cache[tkey] = _fact(fb, dates, f["trigger"], f"events[{eid}].dates.{f['trigger']}",
                                         "the deadline runs from it; an absent record is not proof it has not happened",
                                         f"For event {eid}, on what date did '{f['trigger']}' occur (or has it not yet "
                                         "occurred)?", f"للحدث {eid}، في أي تاريخ وقع '{f['trigger']}' (أم لم يقع بعد)؟",
                                         kind="text")
            trig = trig_cache[tkey]
            sub = _fact(fb, subs.get((eid, rid)) or {}, "date", f"submissions[{eid}|{rid}].date",
                        "an absent record is not proof the notice was not sent",
                        f"Was the clause {rid} submission for event {eid} sent? If so, on what date and under which reference?",
                        f"هل أُرسل إشعار البند {rid} للحدث {eid}؟ إن نعم، في أي تاريخ وبأي مرجع؟", kind="text")
            if trig is None or sub is None or f["period"] is None or f["unit"] is None or f["day_count"] is None \
                    or f["condition_precedent"] is None or f.get("rollover") is None or f.get("calendar") is None \
                    or (f["calendar"] and f["calendar"] not in cals):
                continue  # pending: this pair waits for its question
            rows.append({"event_id": eid, "event": str(ev.get("description") or ""), "rule": f, "trigger_raw": trig,
                         "sub_raw": sub})
    # Non-blocking: every event / rule pair whose facts are complete is evaluated now; a missing as-of date leaves only
    # the days remaining of unsubmitted notices pending. The questions carry these rows as a provisional register.
    as_of = _date(as_of_raw, "as_of_date") if as_of_raw is not None else None
    out_rows = []
    for x in rows:
        f = x["rule"]
        row = {"event_id": x["event_id"], "event": x["event"], "rule_id": f["rule_id"], "rule": f["description"],
               "trigger": f["trigger"], "period": f["period"], "unit": f["unit"], "day_count": f["day_count"],
               "rollover": f["rollover"], "calendar": f["calendar"], "condition_precedent": f["condition_precedent"],
               "consequence": f["consequence"]}
        sub = x["sub_raw"]
        if x["trigger_raw"] == NOT_YET:
            _gate(sub == NOT_SUBMITTED, f"{x['event_id']}/{f['rule_id']}: a submission is recorded for a trigger "
                  "that has not occurred; one of the two facts is wrong.")
            row.update(trigger_date=None, deadline=None, submitted=None, status="TRIGGER_NOT_YET_OCCURRED",
                       days_late=None, days_remaining=None)
            out_rows.append(row)
            continue
        t = _date(x["trigger_raw"], f"event {x['event_id']} {f['trigger']}")
        n = f["period"] - (1 if f["day_count"] == "TRIGGER_DAY_INCLUDED" else 0)
        if f["unit"] == "CALENDAR_DAYS":
            deadline = t + timedelta(days=n)
            if f["rollover"] != "NO_ROLLOVER":
                c = cals[f["calendar"]]
                step = 1 if f["rollover"] == "NEXT_WORKING_DAY" else -1
                while not _is_working(deadline, c):
                    deadline += timedelta(days=step)
        else:
            c = cals[f["calendar"]]
            base = t - timedelta(days=1) if f["day_count"] == "TRIGGER_DAY_INCLUDED" else t
            deadline = add_working_days(base, f["period"], c["weekend"], c["holidays"])
        row.update(trigger_date=t, deadline=deadline)
        if sub != NOT_SUBMITTED:
            sd = _date(sub, f"submission {x['event_id']}/{f['rule_id']} date")
            late = (sd - deadline).days
            row.update(submitted=sd, days_late=late, days_remaining=None,
                       status="ON_TIME" if late <= 0 else ("TIME_BARRED" if f["condition_precedent"] else "LATE"))
        elif as_of is None:
            row.update(submitted=None, days_late=None, days_remaining=None, status="PENDING_AS_OF_DATE")
        else:
            rem = (deadline - as_of).days
            row.update(submitted=None, days_late=None, days_remaining=rem,
                       status="OUTSTANDING" if rem >= 0 else ("TIME_BARRED" if f["condition_precedent"] else "OVERDUE"))
        out_rows.append(row)
    if fb.missing:
        err = NeedsEngineer(fb.missing)
        err.provisional = {"status": "PROVISIONAL", "as_of_date": None if as_of is None else as_of.isoformat(),  # type: ignore[attr-defined]
                           "rows": [{k: (v.isoformat() if isinstance(v, date) else v) for k, v in r.items()} for r in out_rows],
                           "note": "rows whose facts are complete; every other event / rule pair waits for the questions"}
        raise err
    _gate(bool(out_rows), "no event/rule pairs to evaluate.")
    return {"as_of_date": as_of, "rows": out_rows, "calendars": cals}, fb


def _weekend_mask(weekend: set[int]) -> str:
    return "".join("1" if d in weekend else "0" for d in range(1, 8))


def _deadline_formula(i: int, r: dict[str, Any], res: dict[str, Any], hol_ranges: dict[str, str]) -> str:
    inc = r["day_count"] == "TRIGGER_DAY_INCLUDED"
    if r["unit"] == "WORKING_DAYS" or r["rollover"] != "NO_ROLLOVER":
        c = res["calendars"][r["calendar"]]
        hr = hol_ranges.get(r["calendar"])
        tail = f',"{_weekend_mask(c["weekend"])}"' + (f",{hr})" if hr else ")")
        if r["unit"] == "WORKING_DAYS":
            return f"=WORKDAY.INTL(D{i}{'-1' if inc else ''},E{i}{tail}"
        raw = f"D{i}+E{i}{'-1' if inc else ''}"
        if r["rollover"] == "NEXT_WORKING_DAY":
            return f"=WORKDAY.INTL({raw}-1,1{tail}"
        return f"=WORKDAY.INTL({raw}+1,-1{tail}"
    return f"=D{i}+E{i}{'-1' if inc else ''}"


def write_register(out: Path, res: dict[str, Any], ledger: list[dict[str, Any]]) -> list[tuple[str, str, Decimal]]:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Notice_Register"
    hdr = ["Event", "Rule", "Trigger", "Trigger date", "Period", "Unit", "Deadline", "Submitted", "Days late",
           "Days remaining at as-of", "Status", "Condition precedent", "Consequence", "Day count", "Rollover"]
    ws.append(hdr)
    for c in range(1, len(hdr) + 1):
        ws.cell(1, c).font = FONT_HEADER
        ws.cell(1, c).fill = FILL_NAVY
    ws["Q1"], ws["R1"] = "As-of date", res["as_of_date"]
    ws["R1"].number_format = "yyyy-mm-dd"
    hol = wb.create_sheet("Holidays")
    hol.append(["Calendar", "Holiday"])
    hol_ranges: dict[str, str] = {}
    for cid, c in res["calendars"].items():
        first = hol.max_row + 1
        for h in sorted(c["holidays"]):
            hol.append([cid, h])
            hol.cell(hol.max_row, 2).number_format = "yyyy-mm-dd"
        last = hol.max_row
        hol_ranges[cid] = f"Holidays!$B${first}:$B${last}" if last >= first else ""
    expected: list[tuple[str, str, Decimal]] = []
    for r in res["rows"]:
        ws.append([r["event_id"], f"{r['rule_id']} {r['rule']}", r["trigger"], r["trigger_date"], r["period"], r["unit"],
                   None, r["submitted"], None, None, r["status"], "YES" if r["condition_precedent"] else "NO",
                   r["consequence"], r["day_count"], r["rollover"]])
        i = ws.max_row
        for col in ("D", "H"):
            ws[f"{col}{i}"].number_format = "yyyy-mm-dd"
        ws[f"E{i}"].fill = FILL_INPUT
        if r["trigger_date"] is not None:
            ws[f"G{i}"] = _deadline_formula(i, r, res, hol_ranges)
            ws[f"G{i}"].number_format = "yyyy-mm-dd"
            expected.append(("Notice_Register", f"G{i}", excel_serial(r["deadline"])))
            if r["submitted"] is not None:
                ws[f"I{i}"] = f"=H{i}-G{i}"
                expected.append(("Notice_Register", f"I{i}", Decimal(r["days_late"])))
            else:
                ws[f"J{i}"] = f"=G{i}-$R$1"
                expected.append(("Notice_Register", f"J{i}", Decimal(r["days_remaining"])))
        if r["status"] in ("TIME_BARRED", "OVERDUE", "LATE"):
            ws[f"K{i}"].fill = FILL_ALERT
        ws[f"M{i}"].alignment = Alignment(wrap_text=True)
    auto_fit_columns(ws)
    auto_fit_columns(hol)
    pv = wb.create_sheet("Provenance")
    pv.append(["Fact", "Value", "Source type", "File / Question", "Locator / Answer"])
    for c in range(1, 6):
        pv.cell(1, c).font = FONT_HEADER
        pv.cell(1, c).fill = FILL_NAVY
    for e in ledger:
        src = e["source"]
        pv.append([e["field"], e["value"], src.get("type"), src.get("file") or src.get("question"),
                   src.get("locator") or src.get("answer")])
    auto_fit_columns(pv)
    wb.save(str(out))
    return expected


def main() -> None:
    ap = argparse.ArgumentParser(description="Contractual notice deadlines and time bars with cited periods.")
    ap.add_argument("--config-json")
    ap.add_argument("--out", default="Notice_Register.xlsx")
    ap.add_argument("--scan-text", action="append", help="Pass 1: contract text (.txt or .pdf) to scan for periods "
                    "written in words and figures that disagree, and clauses stating several periods.")
    ap.add_argument("--clause-pattern", help="With --scan-text: the contract's own clause-number regex (from the probe).")
    ap.add_argument("--period-unit-pattern", help="With --scan-text: regex of the period unit words in the contract's "
                    "language (default: English and Arabic days / weeks / months / years).")
    args = ap.parse_args()
    if args.scan_text:
        res = []
        for fp in args.scan_text:
            path = Path(fp)
            if path.suffix.lower() == ".pdf":
                import pdfplumber
                with pdfplumber.open(str(path)) as pdf:
                    pages = [pg.extract_text() or "" for pg in pdf.pages]
            else:
                pages = path.read_text(encoding="utf-8-sig", errors="replace").split("\f")
            res.append(scan_notice_periods(pages, path.name, args.clause_pattern, args.period_unit_pattern))
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return
    cfg = json.loads(Path(args.config_json).read_text(encoding="utf-8-sig")) if args.config_json else {}
    if not cfg.get("rules"):
        # No notice contract yet: not a bare stop. The first fact is the clause list itself; scan the contract with
        # --scan-text to find every period (words, figures, restatements) before writing the rules.
        q = Question("rules", "the register is built clause by clause from the contract's own notice provisions",
                     "Which notice / time-bar clauses of the contract apply (clause number, period, unit, trigger and "
                     "whether late notice bars the claim)? Run --scan-text on the conditions first to list them.",
                     "ما بنود الإخطار ومدد سقوط الحق في العقد (رقم البند، المهلة، الوحدة، الحدث المنشئ، وهل التأخير يسقط "
                     "الحق)؟ شغّل --scan-text على الشروط أولاً لاستخراجها.", impact="DECISIVE")
        emit_needs_engineer(NeedsEngineer([{"field": "rules", "reason": "'rules' is not stated yet",
                                            "question": q.as_dict()}]), language=cfg.get("language"))
        return
    try:
        res, fb = evaluate(cfg)
    except NeedsEngineer as err:
        prov = getattr(err, "provisional", None)
        emit_needs_engineer(err, language=cfg.get("language"),
                            findings=[{"flag": "PROVISIONAL_RESULT", "result": prov}] if prov else [])
        return
    except GateError as exc:
        emit_needs_engineer(_gate_question(exc), language=cfg.get("language"))
        return
    out = Path(args.out)
    expected = write_register(out, res, fb.ledger())
    rec = reconcile_cells(out, expected, 0)  # dates and whole days
    status = "ok" if rec["status"] in ("ok", "NOT_VERIFIED") else "RECONCILIATION_MISMATCH"
    urgent = sorted((r for r in res["rows"] if r["status"] == "OUTSTANDING"), key=lambda r: r["days_remaining"])
    barred = [r for r in res["rows"] if r["status"] == "TIME_BARRED"]
    out_rows = [{k: (v.isoformat() if isinstance(v, date) else v) for k, v in r.items()} for r in res["rows"]]
    print(json.dumps({
        "status": status, "as_of_date": res["as_of_date"].isoformat(), "register_xlsx": str(out), "rows": out_rows,
        "time_barred": [f"{r['event_id']} / {r['rule_id']}" for r in barred],
        "next_deadline": ({"event_id": urgent[0]["event_id"], "rule_id": urgent[0]["rule_id"],
                           "deadline": urgent[0]["deadline"].isoformat(), "days_remaining": urgent[0]["days_remaining"]}
                          if urgent else None),
        "formula_verification": rec,
        "provenance": fb.ledger(),
        "eitl_next_question": (f"{urgent[0]['event_id']} needs a {urgent[0]['rule_id']} submission by "
                               f"{urgent[0]['deadline'].isoformat()}. A) Draft the notice now  B) The notice was already "
                               "sent (give date and reference)  C) The event is not a claim event") if urgent else "",
    }, ensure_ascii=False, indent=2))
    if status != "ok":
        sys.exit(5)


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
