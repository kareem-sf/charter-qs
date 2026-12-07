#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""CharterQS fact helpers shared by the Supplier and Lender role packs (canonical copy; vendored by sync_skills.py).

Everything here enforces the strict EITL rule on top of `qs_eitl.FactBook` and adds nothing of its own to it:

- `cited()` reads one Fact from a sub-object (keys may contain dots and are never path-split). A fact the documents
  state more than once uses the shared qs_eitl shape `{"statements": [{"value", "source"}, ...], "ruling": {...}}`:
  agreeing statements are accepted with every citation ledgered; differing ones are a DOCUMENT_CONFLICT whose options
  are the cited statements, resolved only by an Engineer `ruling`. (The round-3 `stated` form is refused: one
  mechanism only.)
- `printed_check()` compares a computed figure with the figure printed in a document; `printed_parts_check()` compares
  a printed total with its own printed parts, exactly. A difference is never silently accepted: it is asked as a
  DOCUMENT_CONFLICT unless the Engineer recorded which governs in `printed_resolution`.
- `read_calendar()` / `wd_add()` / `wd_latest_start()`: working-day arithmetic on a calendar whose working weekdays,
  holidays (with the period the holiday list covers) and counting rule are each cited Facts. No weekday, holiday or
  counting convention is built in; a date outside the period the holiday list covers is asked, never assumed.
- `Ctx` carries the flags and printed-check findings an engine has already established, so `emit()` returns them WITH
  the pending question (`findings_so_far`): a question never hides what the documents already show.
- Workbook helpers style every sheet header with the role colour from brand/tokens/tokens.json (presentation only).
"""

from __future__ import annotations

import json
import sys
from dataclasses import dataclass, field
from datetime import date, timedelta
from decimal import Decimal, InvalidOperation
from typing import Any, Iterable

from openpyxl.styles import Font, PatternFill

from qs_eitl import (EXIT_NEEDS_ENGINEER, FactBook, NeedsEngineer, Question, _ask_order, _source_problem,  # noqa: F401
                     _write_utf8, emit_needs_engineer)
from qs_excel_engine import auto_fit_columns

# brand/tokens/tokens.json -> role.<name>.light.fg (text-safe on white); header text is white for contrast.
ROLE_FG = {"supplier": "5F6A00", "lender": "2E3FB5"}
FONT_HEAD = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
FONT_IN = Font(name="Calibri", size=10, color="0000FF")
FILL_IN = PatternFill("solid", fgColor="FFFDF0")
FILL_FLAG = PatternFill("solid", fgColor="FDE8E8")
WEEKDAYS = ("MON", "TUE", "WED", "THU", "FRI", "SAT", "SUN")


class GateError(ValueError):
    """A structural problem in the contract JSON (not a missing fact): exit 3 with the message."""


def gate(cond: bool, msg: str) -> None:
    if not cond:
        raise GateError(f"[ZERO_ASSUMPTION_GATE] {msg}")


@dataclass
class Ctx:
    """What an engine has established so far: flags and printed-check findings (returned with any question)."""

    flags: list[dict[str, Any]] = field(default_factory=list)
    findings: list[dict[str, Any]] = field(default_factory=list)
    partial: dict[str, Any] = field(default_factory=dict)
    result: Any = None          # the engine's computed state, for a PROVISIONAL deliverable with pending cells blank

    def so_far(self) -> list[dict[str, Any]]:
        out = [dict(f, kind="flag") for f in self.flags]
        out += [dict(f, kind="printed_check") for f in self.findings if f.get("status") != "MATCHES_PRINTED"]
        if self.partial:
            out.append({"kind": "partial_result", "note": "computed from cited facts only; final figures wait for the "
                        "pending answers", **{k: str(v) for k, v in self.partial.items()}})
        return out


def _is_conflict(m: dict[str, Any]) -> bool:
    opts = (m.get("question") or {}).get("options") or []
    return len({str(o.get("value")) for o in opts if isinstance(o, dict)
                and (o.get("source") or {}).get("type") == "document"}) >= 2


def emit(err: NeedsEngineer, cfg: dict[str, Any], ctx: Ctx, *, provisional: dict[str, Any] | None = None) -> None:
    """NEEDS_ENGINEER envelope (same keys as qs_eitl.emit_needs_engineer) plus, so the agent asks less and smarter:

    - `ask_table`: every pending item of the same impact as `ask_now`, as ONE consolidated confirmation table (each row
      with its cited options) the agent may put to the Engineer in a single turn;
    - `deferred_presentation`: PRESENTATION items (rounding, display) held back until nothing else is pending;
    - `findings_so_far` and `provisional`: what the cited facts already establish; pending figures stay blank.
    """
    ordered = _ask_order(err.missing)
    top = ordered[0]["question"].get("impact") if ordered else None
    rows = [m for m in ordered if m["question"].get("impact") == top]
    deferred = [m["field"] for m in ordered if m["question"].get("impact") == "PRESENTATION" and top != "PRESENTATION"]
    envelope = {
        "status": "NEEDS_ENGINEER", "exit_code": EXIT_NEEDS_ENGINEER,
        "rule": "No default, no guess, no probability: every fact is cited from the documents or confirmed by the Engineer.",
        "instruction_to_agent": (
            "First search the documents for each pending fact and cite it. Only if it is not written there, put "
            "ask_table to the Engineer as ONE confirmation table (or ask_now alone), in their language, options only "
            "from the documents; record each answer as an engineer-sourced fact (a conflict's answer as its 'ruling') "
            "and re-run. findings_so_far and the provisional deliverable may be shown now, marked PROVISIONAL."),
        "language": cfg.get("language"), "missing_count": len(err.missing),
        "ask_now": ordered[0]["question"] if ordered else None,
        "ask_table": {"impact": top, "rows": [{"field": m["field"], "document_conflict": _is_conflict(m),
                                               "question_en": m["question"]["question_en"],
                                               "question_ar": m["question"]["question_ar"],
                                               "options": m["question"]["options"]} for m in rows]},
        "deferred_presentation": deferred, "missing": ordered, "findings_so_far": ctx.so_far(),
        "provisional": provisional}
    _write_utf8(json.dumps(envelope, ensure_ascii=False, indent=2, default=str))
    sys.exit(EXIT_NEEDS_ENGINEER)


def dec(v: Any) -> Decimal | None:
    if v is None or isinstance(v, bool):
        return None
    try:
        d = Decimal(str(v).replace(",", "").strip())
    except (InvalidOperation, ValueError):
        return None
    return d if d.is_finite() else None


def src_text(src: Any) -> str:
    if not isinstance(src, dict):
        return str(src)
    if src.get("type") == "document":
        return f"[{src.get('file')} - {src.get('locator')}]"
    return f"[Engineer: {src.get('question')} -> {src.get('answer')}]"


def _norm(v: Any) -> str:
    d = dec(v)
    return f"#{d.normalize()}" if d is not None else str(v).strip()


def _same(a: Any, b: Any) -> bool:
    return _norm(a) == _norm(b)


def _stale_ruling(raw: Any) -> str | None:
    """A ruling decides between the statements it saw. It must record them (`ruling.decided`: the list of values) and
    it does not apply once the statements change: a new or edited statement is a new conflict, asked again."""
    if not (isinstance(raw, dict) and isinstance(raw.get("ruling"), dict) and isinstance(raw.get("statements"), list)):
        return None
    now = sorted(_norm(s.get("value")) for s in raw["statements"] if isinstance(s, dict))
    seen = raw["ruling"].get("decided")
    if not isinstance(seen, list):
        return "the ruling does not record the statements it decided (ruling.decided)"
    if sorted(_norm(v) for v in seen) != now:
        return f"the ruling decided {seen}, but the documents now state {[s.get('value') for s in raw['statements']]}"
    return None


def cited(fb: FactBook, obj: Any, key: str, field: str, en: str, ar: str, *, why: str = "the result depends on it",
          kind: str = "decimal", impact: str | None = None, choices: Iterable[str] | None = None,
          minimum: Decimal | None = None, maximum: Decimal | None = None,
          candidates: Iterable[dict[str, Any]] | None = None) -> Any:
    """Read `obj[key]` as a Fact into `fb`: `{value, source}` or the shared `{statements, ruling}` shape."""
    raw = obj.get(key) if isinstance(obj, dict) else None
    gate(not (isinstance(raw, dict) and "stated" in raw),
         f"'{field}': give every document statement as {{\"statements\": [{{\"value\", \"source\"}}, ...]}} and an "
         "Engineer decision as \"ruling\" (shared qs_eitl shape); the old 'stated' form is not read.")
    q = Question(field, why, en, ar)
    stale = _stale_ruling(raw)
    if stale:
        raw = {k: v for k, v in raw.items() if k != "ruling"}
        en = f"[{stale}: asked again] {en}"
    sub = FactBook({"fact": raw} if raw is not None else {})  # keys may contain dots: never path-split them
    v = sub.get("fact", q, kind=kind, choices=choices, minimum=minimum, maximum=maximum, candidates=candidates,
                impact=impact)
    if v is None and isinstance(raw, dict) and isinstance(raw.get("statements"), list):
        stm = [s for s in raw["statements"] if isinstance(s, dict) and "value" in s]
        if len({_norm(s["value"]) for s in stm}) >= 2:
            listed = "; ".join(f"{s['value']} {src_text(s.get('source'))}" for s in stm)
            for m in sub.missing:
                m["question"]["question_en"] = f"The documents state different values for '{field}': {listed}. " \
                                               f"Which one governs? {en}"
                m["question"]["question_ar"] = f"تذكر المستندات قيمًا مختلفة للبند '{field}': {listed}. أيها المعتمد؟ {ar}"
                m["document_conflict"] = True
                m["record_ruling_as"] = {"ruling": {"value": "<the Engineer's choice>", "source": "<engineer source>",
                                                    "decided": [s["value"] for s in stm]}}
    fb.used.extend(sub.used)
    fb.missing.extend(sub.missing)
    return v


def fact_source(obj: Any, key: str) -> Any:
    raw = obj.get(key) if isinstance(obj, dict) else None
    if not isinstance(raw, dict):
        return None
    if isinstance(raw.get("ruling"), dict) and isinstance(raw["ruling"].get("source"), dict):
        return raw["ruling"]["source"]
    if isinstance(raw.get("source"), dict):
        return raw["source"]
    st = raw.get("statements") or []
    return st[0].get("source") if st and isinstance(st[0], dict) else None


def is_provisional(obj: Any, key: str) -> bool:
    raw = obj.get(key) if isinstance(obj, dict) else None
    if not isinstance(raw, dict):
        return False
    if raw.get("provisional") is True:
        return True
    return any(isinstance(s, dict) and s.get("provisional") is True for s in raw.get("statements") or [])


def parse_date(v: Any, where: str) -> date:
    try:
        return date.fromisoformat(str(v).strip()[:10])
    except ValueError:
        raise GateError(f"[ZERO_ASSUMPTION_GATE] {where} must be an ISO date YYYY-MM-DD, got {v!r}.") from None


def printed_decimals(v: Any) -> int:
    s = str(v).replace(",", "").strip()
    return len(s.split(".", 1)[1]) if "." in s else 0


def _printed_value(fb: FactBook, printed: Any, key: str, label: str) -> tuple[Decimal | None, Any, str | None]:
    """A printed figure may itself be stated twice (`statements`): read it as a Fact like any other."""
    if isinstance(printed, dict) and "statements" in printed:
        v = cited(fb, {"p": printed}, "p", f"printed.{key}", f"Which printed figure for '{label}' governs?",
                  f"أي رقم مطبوع للبند '{label}' هو المعتمد؟", impact="DECISIVE",
                  why="the documents print this figure more than once with different values")
        if v is None:
            return None, None, None
        src = fact_source({"p": printed}, "p")
        raw_txt = next((str(s["value"]) for s in printed["statements"] if dec(s["value"]) == v), str(v))
        return v, src, raw_txt
    pv = dec(printed.get("value"))
    gate(pv is not None, f"printed figure '{key}' is not a number ({printed.get('value')!r}).")
    return pv, printed.get("source"), str(printed.get("value"))


def _resolution(fb: FactBook, cfg: dict[str, Any], key: str, en: str, ar: str, impact: str,
                options: list[dict[str, Any]], choices: list[str], decided: dict[str, str]) -> Any:
    """A printed-figure ruling applies only to the exact mismatch it decided (`decided`: printed and computed values).
    A leftover ruling whose figures differ from today's mismatch is not applied: the new mismatch is asked."""
    res = dict(cfg.get("printed_resolution") or {})
    raw = res.get(key)
    if isinstance(raw, dict) and "value" in raw:
        seen = raw.get("decided") if isinstance(raw.get("decided"), dict) else {}
        if not all(_same(seen.get(k), v) for k, v in decided.items()):
            res.pop(key)
            en = (f"[a previous ruling ({raw.get('value')}) decided {seen or 'figures it did not record'}; today's mismatch "
                  f"is {decided}: asked again] {en}")
    n0 = len(fb.missing)
    v = cited(fb, res, key, f"printed_resolution.{key}", en, ar, kind="enum", choices=choices, impact=impact,
              why="a printed figure contradicts the figure its own cited inputs give", candidates=options)
    for m in fb.missing[n0:]:
        m["record_ruling_as"] = {"value": "<INPUTS / PRINTED>", "source": "<engineer source>", "decided": decided}
    return v


def printed_check(fb: FactBook, cfg: dict[str, Any], key: str, label: str, computed: Decimal,
                  printed: dict[str, Any] | None, findings: list[dict[str, Any]], *, inputs_note: str,
                  impact: str = "DECISIVE", exact: bool = False, tolerance: Decimal | None = None) -> None:
    """Compare `computed` with a printed figure at the printed figure's own precision.

    Tolerance: half a unit of the last printed decimal (display rounding) - unless `exact` (the engine already applied
    the document's own stated rounding to `computed`, so the two must be identical) or the computed figure is itself
    exact at the printed precision (no rounding was needed, so any difference is an error, not display).
    `tolerance` is used instead when the document itself states that its figures are rounded (a cited rule such as
    "figures rounded to the first decimal; totals may not equal the sum of lines"): the caller passes the bound that
    rule allows (number of rounded figures combined x half the stated unit), and a difference inside it is recorded
    as WITHIN_STATED_ROUNDING, not asked.
    A difference is a DOCUMENT_CONFLICT: INPUTS (the printed figure is an error) or PRINTED (an input is wrong).
    """
    if not isinstance(printed, dict) or not ("value" in printed or "statements" in printed):
        return
    pv, psrc, ptxt = _printed_value(fb, printed, key, label)
    if pv is None:
        return
    dp = printed_decimals(ptxt)
    unit = Decimal(1).scaleb(-dp)
    exact_at_print = computed == computed.quantize(unit)
    tol = Decimal(0) if (exact or exact_at_print) else unit / 2
    if tolerance is not None:
        tol = max(tol, tolerance)
    if abs(computed - pv) <= tol:
        findings.append({"check": key, "label": label, "printed": str(pv), "computed": str(computed), "source": psrc,
                         "status": "MATCHES_PRINTED" if abs(computed - pv) <= (unit / 2 if not (exact or exact_at_print)
                                                                               else 0) else "WITHIN_STATED_ROUNDING"})
        return
    within_display = abs(computed - pv) <= unit / 2
    why_note = (" (smaller than half a unit of the printed precision, but not a display rounding: "
                + (f"the stated rounding rule gives exactly {computed}" if exact else
                   f"{computed} needs no rounding at {dp} decimals") + ")") if within_display else ""
    res = _resolution(fb, cfg, key,
                      f"{label}: the document prints {pv} {src_text(psrc)} but its cited inputs give {computed} "
                      f"({inputs_note}){why_note}. Which governs? INPUTS (the printed figure is an error) or PRINTED "
                      "(one of the inputs is wrong: name it and correct it).",
                      f"{label}: يطبع المستند {pv} بينما تعطي مدخلاته الموثقة {computed}. أيهما المعتمد؟ INPUTS أم PRINTED؟",
                      impact, [{"value": "PRINTED", "source": psrc},
                               {"value": "INPUTS", "source": {"type": "document", "file": "cited inputs",
                                                              "locator": inputs_note}}], ["INPUTS", "PRINTED"],
                      {"printed": str(pv), "computed": str(computed)})
    findings.append({"check": key, "label": label, "status": "PRINTED_FIGURE_MISMATCH", "printed": str(pv),
                     "computed": str(computed), "difference": str(computed - pv), "source": psrc,
                     "inside_display_rounding": within_display, "resolution": res})
    gate(res != "PRINTED", f"{label}: the Engineer says the printed figure {pv} governs, so one of the cited inputs is "
                           "wrong. Correct that input (with its citation) and re-run.")


def printed_parts_check(fb: FactBook, cfg: dict[str, Any], key: str, label: str, parts: list[dict[str, Any]],
                        total: dict[str, Any] | None, findings: list[dict[str, Any]], *,
                        impact_if_rounding: str = "PRESENTATION") -> None:
    """The document's own arithmetic: a printed total against the exact sum of its own printed parts.

    Every number here is printed, so the sum is exact and any difference - however small - is a document
    inconsistency. If the difference is within what rounding each part independently could produce (n parts x half
    a unit of the parts' precision) it is asked as `impact_if_rounding`; beyond that bound it cannot be rounding and is
    asked as DECISIVE. Which governs (PARTS or TOTAL) is the Engineer's ruling, never the engine's.
    """
    if not isinstance(total, dict) or not parts:
        return
    tv, tsrc, _ = _printed_value(fb, total, f"{key}.total", label)
    vals = []
    for i, p in enumerate(parts):
        pv, _, ptxt = _printed_value(fb, p, f"{key}.part{i + 1}", f"{label} part {i + 1}")
        if pv is None:
            return
        vals.append((pv, ptxt))
    if tv is None:
        return
    s = sum((v for v, _ in vals), Decimal(0))
    if s == tv:
        findings.append({"check": f"{key}.parts", "label": label, "status": "MATCHES_PRINTED", "printed": str(tv),
                         "computed": str(s), "basis": "sum of the printed parts", "source": tsrc})
        return
    pdp = max(printed_decimals(t) for _, t in vals)
    bound = Decimal(len(vals)) * Decimal(1).scaleb(-pdp) / 2
    rounding_possible = abs(s - tv) <= bound
    res = _resolution(fb, cfg, f"{key}.parts",
                      f"{label}: the printed parts add up to {s} but the document prints the total as {tv} "
                      f"{src_text(tsrc)} (difference {s - tv}; "
                      + (f"within what rounding each of the {len(vals)} parts could produce" if rounding_possible
                         else "larger than any rounding of the parts could produce")
                      + "). Which governs? PARTS (the total is wrong) or TOTAL (a part is wrong, or the parts are "
                        "rounded displays of unrounded figures)?",
                      f"{label}: مجموع الأجزاء المطبوعة {s} بينما الإجمالي المطبوع {tv}. أيهما المعتمد؟ PARTS أم TOTAL؟",
                      impact_if_rounding if rounding_possible else "DECISIVE",
                      [{"value": "TOTAL", "source": tsrc},
                       {"value": "PARTS", "source": {"type": "document", "file": "printed parts",
                                                     "locator": " + ".join(t for _, t in vals)}}], ["PARTS", "TOTAL"],
                      {"printed": str(tv), "computed": str(s)})
    findings.append({"check": f"{key}.parts", "label": label, "status": "PRINTED_PARTS_DO_NOT_ADD", "printed": str(tv),
                     "computed": str(s), "difference": str(s - tv), "source": tsrc,
                     "within_rounding_of_parts": rounding_possible, "resolution": res})


# ------------------------------------------------------------------------------------------ working-day calendars
def read_calendar(fb: FactBook, cals: Any, name: str, field: str) -> dict[str, Any] | None:
    """A working calendar made of cited Facts: working weekdays, holidays (with the period the list covers), and
    the counting rule (does day 1 fall on the day after the event, or on the event day if it is a working day)."""
    gate(isinstance(cals, dict) and name in cals, f"{field}: calendar '{name}' is not defined under 'calendars'.")
    c = cals[name]
    wd = cited(fb, c, "working_weekdays", f"calendars[{name}].working_weekdays",
               f"Which weekdays are working days on the '{name}' calendar (e.g. MON..FRI)? Cite the quotation / "
               "supplier's terms / site calendar.", f"ما أيام العمل الأسبوعية في التقويم '{name}'؟", kind="text",
               impact="MATERIAL")
    hol = cited(fb, c, "holidays", f"calendars[{name}].holidays",
                f"Which holidays does the '{name}' calendar exclude, and for which period does that list apply? Give "
                "{\"from\", \"to\", \"dates\": [...]} cited to the published holiday list (an empty list must be "
                "stated too).", f"ما العطل المستثناة في التقويم '{name}' وللفترة من وإلى؟", kind="text",
                impact="MATERIAL")
    rule = cited(fb, c, "count_from", f"calendars[{name}].count_from",
                 f"How are working days counted on the '{name}' calendar: DAY_AFTER_EVENT (day 1 is the first working "
                 "day after the order / event) or EVENT_DAY (the event day counts if it is a working day)?",
                 f"كيف تُعد أيام العمل في التقويم '{name}': من اليوم التالي للحدث أم من يوم الحدث؟", kind="enum",
                 choices=["DAY_AFTER_EVENT", "EVENT_DAY"], impact="MATERIAL")
    if wd is None or hol is None or rule is None:
        return None
    gate(isinstance(wd, list) and wd and all(str(x).upper() in WEEKDAYS for x in wd),
         f"calendars[{name}].working_weekdays must be a list of {WEEKDAYS}.")
    gate(isinstance(hol, dict) and {"from", "to", "dates"} <= set(hol) and isinstance(hol["dates"], list),
         f"calendars[{name}].holidays must be {{\"from\", \"to\", \"dates\": [...]}}.")
    days = {WEEKDAYS.index(str(x).upper()) for x in wd}
    h_from, h_to = parse_date(hol["from"], f"{name} holidays.from"), parse_date(hol["to"], f"{name} holidays.to")
    hdates = sorted({parse_date(x, f"{name} holiday") for x in hol["dates"]})
    gate(all(h_from <= d <= h_to for d in hdates), f"calendars[{name}]: a holiday lies outside its stated period.")
    mask = "".join("0" if i in days else "1" for i in range(7))  # WORKDAY.INTL weekend mask, Monday first
    return {"name": name, "days": days, "holidays": set(hdates), "holiday_list": hdates, "from": h_from, "to": h_to,
            "count_from": rule, "mask": mask}


class CalendarGap(Exception):
    """Working-day arithmetic reached a date outside the period the cited holiday list covers."""

    def __init__(self, cal: str, when: date) -> None:
        self.cal, self.when = cal, when
        super().__init__(f"{cal}: {when}")


def _is_working(cal: dict[str, Any], d: date) -> bool:
    if not cal["from"] <= d <= cal["to"]:
        raise CalendarGap(cal["name"], d)
    return d.weekday() in cal["days"] and d not in cal["holidays"]


def wd_add(start: date, n: int, cal: dict[str, Any]) -> date:
    """The date of the n-th working day counted from `start` under the calendar's cited counting rule."""
    d = start - timedelta(days=1) if cal["count_from"] == "EVENT_DAY" else start
    count = 0
    while count < n:
        d += timedelta(days=1)
        if _is_working(cal, d):
            count += 1
    return d


def wd_latest_start(end: date, n: int, cal: dict[str, Any]) -> date:
    """The latest event date whose n-th working day (cited counting rule) is on or before `end`."""
    if n == 0:
        return end
    w = end
    while not _is_working(cal, w):           # last working day on or before `end`
        w -= timedelta(days=1)
    v, count = w, 1
    while count < n:                         # first working day of the n-day window ending at w
        v -= timedelta(days=1)
        if _is_working(cal, v):
            count += 1
    return v if cal["count_from"] == "EVENT_DAY" else v - timedelta(days=1)


def ask_calendar_gap(fb: FactBook, gap: CalendarGap) -> None:
    q = Question(f"calendars[{gap.cal}].holidays", "working-day arithmetic left the period the holiday list covers",
                 f"The working-day count on the '{gap.cal}' calendar reaches {gap.when}, outside the period its cited "
                 "holiday list covers. Which holidays apply in that period (cite the published list)?",
                 f"يصل عدّ أيام العمل في التقويم '{gap.cal}' إلى {gap.when} خارج فترة قائمة العطل الموثقة. ما العطل "
                 "المطبقة في تلك الفترة؟", impact="MATERIAL")
    fb.missing.append({"field": q.field, "reason": f"holidays not stated for {gap.when}", "question": q.as_dict()})


def xl_hol(cal: dict[str, Any], hol_ref: str | None) -> str:
    return f',"{cal["mask"]}"' + (f",{hol_ref}" if hol_ref and cal["holiday_list"] else "")


def xl_wd_add(start: str, n: str, cal: dict[str, Any], hol_ref: str | None) -> str:
    base = f"({start})-1" if cal["count_from"] == "EVENT_DAY" else f"({start})"
    return f"WORKDAY.INTL({base},{n}{xl_hol(cal, hol_ref)})"


def xl_wd_latest(end: str, n: int, cal: dict[str, Any], hol_ref: str | None) -> str:
    if n == 0:
        return f"({end})"
    w = f"WORKDAY.INTL(({end})+1,-1{xl_hol(cal, hol_ref)})"
    v = f"WORKDAY.INTL({w},{-(n - 1)}{xl_hol(cal, hol_ref)})" if n > 1 else w
    return v if cal["count_from"] == "EVENT_DAY" else f"{v}-1"


def write_holidays(wb: Any, cals: dict[str, dict[str, Any]], role: str) -> dict[str, str]:
    """One 'Holidays' sheet, a column per calendar; returns the absolute range of each calendar's dates."""
    if not cals:
        return {}
    ws = wb.create_sheet("Holidays")
    refs: dict[str, str] = {}
    for j, (name, cal) in enumerate(sorted(cals.items()), start=1):
        ws.cell(1, j).value = f"{name} ({cal['from']} to {cal['to']})"
        for i, d in enumerate(cal["holiday_list"], start=2):
            ws.cell(i, j).value = d
            ws.cell(i, j).number_format = "yyyy-mm-dd"
        col = ws.cell(1, j).column_letter
        refs[name] = f"Holidays!${col}$2:${col}${max(2, len(cal['holiday_list']) + 1)}"
    style_header(ws, len(cals), role)
    auto_fit_columns(ws)
    return refs


# ------------------------------------------------------------------------------------------ programme date fields
def xer_task_dates(path: Any) -> dict[str, dict[str, str]]:
    """Every date field a P6 TASK row states, read raw from the file (remaining, early, late, target, actual), so an
    engine can cite whichever the file provides and ask only when they conflict or are all absent. Read-only."""
    from pathlib import Path as _P
    p = _P(path)
    if p.suffix.lower() != ".xer":
        return {}
    from qs_schedule_engine import _decode_xer, _read_xer_tables  # vendored only where programmes are read
    tables = _read_xer_tables(_decode_xer(p.read_bytes(), None)[0])[0]
    keys = ("restart_date", "reend_date", "early_start_date", "early_end_date", "late_start_date", "late_end_date",
            "target_start_date", "target_end_date", "act_start_date", "act_end_date")
    return {t.get("task_code", ""): {k: (t.get(k) or "")[:10] for k in keys if (t.get(k) or "").strip()}
            for t in tables.get("TASK", [])}


FORECAST_FIELDS = {"START": ("restart_date", "early_start_date"), "FINISH": ("reend_date", "early_end_date")}


def forecast_statements(dates: dict[str, str], which: str, fname: str, code: str) -> list[dict[str, Any]]:
    """The forecast dates the file itself states for an unstarted activity (P6 remaining and early dates), each cited
    to its TASK field. Target (planned) dates are a different fact and are not offered as a forecast."""
    return [{"value": dates[k], "source": {"type": "document", "file": fname, "locator": f"TASK {code} {k}"}}
            for k in FORECAST_FIELDS[which] if dates.get(k)]


# ------------------------------------------------------------------------------------------ workbook helpers
def style_header(ws: Any, ncols: int, role: str, row: int = 1) -> None:
    fill = PatternFill("solid", fgColor=ROLE_FG[role])
    for c in range(1, ncols + 1):
        ws.cell(row, c).font = FONT_HEAD
        ws.cell(row, c).fill = fill


def mark_input(cell: Any) -> None:
    cell.font = FONT_IN
    cell.fill = FILL_IN


def write_provenance(wb: Any, ledger: list[dict[str, Any]], role: str) -> None:
    pv = wb.create_sheet("Provenance")
    pv.append(["Fact", "Value", "Source", "Role"])
    style_header(pv, 4, role)
    for e in ledger:
        pv.append([e["field"], e["value"], src_text(e["source"]), e.get("role", "")])
    auto_fit_columns(pv)


def write_flags(wb: Any, flags: list[dict[str, Any]], role: str) -> None:
    ws = wb.create_sheet("Flags")
    ws.append(["Flag", "Subject", "Detail", "Citation"])
    style_header(ws, 4, role)
    for f in flags:
        ws.append([f.get("flag"), f.get("subject", ""), f.get("detail", ""), src_text(f.get("source")) if f.get("source") else ""])
        ws.cell(ws.max_row, 1).fill = FILL_FLAG
    auto_fit_columns(ws)
