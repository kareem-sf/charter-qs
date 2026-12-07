#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""CharterQS delay analysis on Primavera P6 `.xer` programmes: Time Impact Analysis or contemporaneous windows.

Pass 1 (`--probe`): schedules each programme with the calendar-aware CPM engine, proves it reproduces the
early/late dates and total float P6 stored in the same file, and lists the data date, calendars, scheduling
options (progress semantics included), candidate key dates and the lowest-float activities. Nothing is chosen.

Pass 2 (`--contract-json`): every value that changes a number is a Fact (`qs_eitl`): the analysis method,
the key activity, the critical-float threshold, the reporting precision and rounding of the delay, fragnet
durations, calendars and lags, and the Engineer's acceptance when P6's dates are not reproduced. A missing
Fact stops the run with exit 3 and one question; nothing is defaulted.

  * TIA_PROSPECTIVE: inserts each cited fragnet into the update, reschedules, and reports the delay to the
    key activity individually and cumulatively.
  * WINDOWS_CONTEMPORANEOUS: schedules two or more updates of the same project (ordered by their data dates),
    measures the key activity's movement in each window, and lists the critical-path activities of the
    opening update that slipped during the window. Causation is not assigned: that is the Engineer's call.

Results go to `Delay_Analysis.xlsx` (live formulas reconciled through LibreOffice) with a `Provenance` sheet.

Exit codes: 3 = NEEDS_ENGINEER / zero-assumption gate (also when no contract is given: the questions come with
every flag the programmes establish, and with a PROVISIONAL result whenever the key facts are known),
5 = Engineer rejected an unreproduced programme, or workbook reconciliation mismatch.
"""

from __future__ import annotations

import argparse
import json
import sys
from datetime import datetime
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment

sys.path.insert(0, str(Path(__file__).resolve().parent))
from qs_commercial_xlsx import ROUNDING_MODES, Rounding, reconcile_cells  # noqa: E402
from qs_cpm_engine import (  # noqa: E402
    Activity,
    EngineerDecision,
    Link,
    MissingOptions,
    Network,
    ScheduleError,
    compare_with_p6,
    critical_path,
    fmt_dt,
    load_network,
    schedule,
)
from qs_eitl import FactBook, NeedsEngineer, Question, emit_needs_engineer  # noqa: E402
from qs_schedule_engine import compare_schedule_updates  # noqa: E402
from qs_excel_engine import FILL_ALERT, FILL_INPUT, FILL_NAVY, FONT_HEADER, auto_fit_columns  # noqa: E402

METHODS = ("TIA_PROSPECTIVE", "WINDOWS_CONTEMPORANEOUS")
ACCEPT = ("ACCEPT_UNREPRODUCED_PROGRAMME", "REJECT")
PROGRESS_OPTION_KEYS = ("sched_calendar_on_relationship_lag", "sched_float_type", "sched_use_project_end_date_for_float",
                        "sched_retained_logic", "sched_progress_override", "sched_lag_early_start_flag",
                        "sched_use_expect_end_flag", "sched_outer_depend_type")


class GateError(ValueError):
    """A contract or programme state the engine cannot resolve by itself. When `field` is given the CLI asks it as
    one NEEDS_ENGINEER question (with cited options where the files offer them); otherwise the question names the
    contract defect for the agent to correct."""

    def __init__(self, msg: str, *, field: str = "contract", en: str | None = None, ar: str | None = None,
                 options: list[dict[str, Any]] | None = None, impact: str = "DECISIVE") -> None:
        super().__init__(msg)
        self.field, self.en, self.ar, self.options, self.impact = field, en, ar, list(options or []), impact


def _gate(cond: bool, msg: str, **q: Any) -> None:
    if not cond:
        raise GateError(f"[ZERO_ASSUMPTION_GATE] {msg}", **q)


def _stop_as_question(exc: Exception) -> NeedsEngineer:
    """Every stop that needs a human decision is one NEEDS_ENGINEER question, never a bare message."""
    if isinstance(exc, EngineerDecision):
        return NeedsEngineer([exc.as_missing()])
    if isinstance(exc, GateError):
        en = exc.en or (f"The analysis stopped: {exc}. Please correct or confirm this point so it can be re-run.")
        ar = exc.ar or (f"توقف التحليل: {exc}. يرجى تصحيح هذه النقطة أو تأكيدها لإعادة التشغيل.")
        q = Question(exc.field, str(exc), en, ar, exc.options, exc.impact)
        return NeedsEngineer([{"field": exc.field, "reason": f"'{exc.field}': {exc}", "question": q.as_dict()}])
    q = Question("programme.schedule_error", str(exc),
                 f"The programme cannot be scheduled exactly ({exc}). A) Supply a fresh P6 export of this update  "
                 "B) Stop the analysis on this programme",
                 f"لا يمكن جدولة البرنامج بدقة ({exc}). أ) تصدير جديد من بريمافيرا  ب) إيقاف التحليل على هذا البرنامج",
                 [{"value": "FRESH_EXPORT"}, {"value": "STOP"}], "DECISIVE")
    return NeedsEngineer([{"field": q.field, "reason": f"'{q.field}': {exc}", "question": q.as_dict()}])


def _by_code(net: Network) -> dict[str, Activity]:
    return {a.code: a for a in net.acts.values()}


def _doc(xer: Path, locator: str) -> dict[str, str]:
    return {"type": "document", "file": xer.name, "locator": locator}


def _sub(fb: FactBook, obj: Any, key: str, field: str, why: str, en: str, ar: str, **kw: Any) -> Any:
    """Read one Fact nested in a list item (fragnet activity, link) into the master FactBook."""
    sub = FactBook({key: obj.get(key)} if isinstance(obj, dict) and obj.get(key) is not None else {})
    val = sub.get(key, Question(field, why, en, ar), **kw)
    fb.used.extend(sub.used)
    fb.missing.extend(sub.missing)
    return val


# --------------------------------------------------------------------------------------------
# Pass 1
# --------------------------------------------------------------------------------------------
def probe(xer: Path, overrides: dict[str, str] | None, proj_id: str | None) -> dict[str, Any]:
    net = load_network(xer, proj_id=proj_id, option_overrides=overrides)
    summ = schedule(net)
    cmp_ = compare_with_p6(net)
    has_succ = {ln.pred for ln in net.links}
    candidates = [
        {"code": a.code, "name": a.name, "type": a.task_type, "early_finish": fmt_dt(a.ef),
         "total_float_hr": round(a.total_float_min / 60, 2) if a.total_float_min is not None else None,
         "source": _doc(xer, f"TASK task_code={a.code}")}
        for a in net.acts.values()
        if a.is_finish_milestone or (a.task_id not in has_succ and not a.is_level_of_effort)
    ]
    cals = [{"clndr_id": c.clndr_id, "name": c.name, "hours_per_day": c.hours_per_day,
             "weekly_working_minutes": {str(d): sum(e - s for s, e in p) for d, p in c.week.items()},
             "exceptions": len(c.exceptions), "read_exactly": not c.problems, "problems": c.problems}
            for c in {id(c): c for c in net.calendars.values()}.values()]
    open_acts = sorted((a for a in net.acts.values() if a.total_float_min is not None),
                       key=lambda a: (a.total_float_min, a.ef))
    return {
        "file": xer.name, "project": net.project.get("proj_short_name"), "proj_id": net.project.get("proj_id"),
        "data_date": {"value": fmt_dt(net.data_date), "source": _doc(xer, "PROJECT last_recalc_date")},
        "schedule": summ, "p6_reproduction": cmp_,
        "scheduling_options": {k: {"value": net.options.get(k), "source": _doc(xer, f"SCHEDOPTIONS {k}")}
                               for k in PROGRESS_OPTION_KEYS if net.options.get(k) is not None},
        "calendars": cals, "key_date_candidates": sorted(candidates, key=lambda x: x["early_finish"])[-40:],
        "lowest_float_activities": [{"code": a.code, "total_float_hr": round(a.total_float_min / 60, 2)}
                                    for a in open_acts[:200]],
        "note": "No threshold is applied here: the critical-float threshold is a Fact for Pass 2.",
    }


def compare_updates(xers: list[Path], overrides: dict[str, str] | None, proj_id: str | None) -> dict[str, Any]:
    """Pass 1 for two or more programmes of one project: what changed between consecutive updates (activities,
    recorded actuals, calendars, logic) and whether each file still reproduces its own stored P6 dates."""
    nets = []
    for x in xers:
        n = load_network(x, proj_id=proj_id, option_overrides=overrides)
        schedule(n)
        r = compare_with_p6(n)
        nets.append((x, n, {"values_checked": r["values_checked"], "mismatched_values": r["mismatched_values"],
                            "mismatch_by_field": r["mismatch_by_field"], "reproduces_own_stored_dates":
                            r["mismatched_values"] == 0, "sample_mismatches": r["sample_mismatches"][:10]}))
    nets.sort(key=lambda t: t[1].data_date)
    windows = []
    for (xa, na, ra), (xb, nb, rb) in zip(nets, nets[1:]):
        d = compare_schedule_updates(xa, xb)
        d["earlier"]["cpm_reproduction"], d["later"]["cpm_reproduction"] = ra, rb
        windows.append(d)
    flags = []
    for w in windows:
        s_ = w["summary"]
        if s_["recorded_actuals_changed"]:
            flags.append(f"{w['later']['file']}: {s_['recorded_actuals_changed']} recorded actual dates / statuses were "
                         f"re-written, removed or back-dated since {w['earlier']['file']}")
        if s_["calendars_changed"]:
            flags.append(f"{w['later']['file']}: {s_['calendars_changed']} calendars changed since {w['earlier']['file']}")
        if not w["later"]["cpm_reproduction"]["reproduces_own_stored_dates"]:
            flags.append(f"{w['later']['file']} does not reproduce {w['later']['cpm_reproduction']['mismatched_values']} "
                         "of its own stored dates")
    return {"updates_in_data_date_order": [{"file": x.name, "data_date": fmt_dt(n.data_date),
                                            "project": n.project.get("proj_short_name")} for x, n, _ in nets],
            "windows": windows, "flags": flags,
            "note": "Evidence only: whether a change is progress, a revision or something to be explained is the "
                    "Engineer's call. Windows analysis on these updates needs facts.updates_are_same_project."}


# --------------------------------------------------------------------------------------------
# Facts
# --------------------------------------------------------------------------------------------
def _threshold_fact(fb: FactBook, contract: dict[str, Any], sources: list[tuple[Path, Network]]) -> Any:
    """The critical-float threshold a programme states (PROJECT.critical_drtn_hr_cnt) is a document Fact: it is read
    and cited, never asked. Several updates or a contract value that disagree are a DOCUMENT_CONFLICT; an Engineer
    value is a ruling (it decides only where the statements differ, and is ledgered with them)."""
    q = Question("facts.critical_float_threshold_hours", "decides which activities are reported as critical",
                 "At or below how many hours of total float is an activity critical for this analysis?",
                 "عند أي عدد من ساعات الفائض الكلي أو أقل يُعد النشاط حرجًا في هذا التحليل؟")
    stmts = []
    for x, n in sources:
        v = str(n.project.get("critical_drtn_hr_cnt") or "").strip()
        if v:
            cpt = str(n.project.get("critical_path_type") or "").strip()
            stmts.append({"value": v, "source": _doc(x, f"PROJECT proj_id={n.project.get('proj_id')} critical_drtn_hr_cnt"
                                                        + (f" (critical_path_type {cpt})" if cpt else ""))})
    given = (contract.get("facts") or {}).get("critical_float_threshold_hours")
    if not stmts:
        return fb.get("facts.critical_float_threshold_hours", q, kind="decimal", impact="DECISIVE")
    local: dict[str, Any] = {"statements": list(stmts)}
    if isinstance(given, dict):
        if "statements" in given:
            local["statements"] += list(given["statements"])
            if "ruling" in given:
                local["ruling"] = given["ruling"]
        elif (given.get("source") or {}).get("type") == "engineer":
            local["statements"].append(given)
            local["ruling"] = given
        else:
            local["statements"].append(given)
    elif given is not None:
        local["statements"].append({"value": given})  # a bare value: refused by the fact gate with the question
    sub = FactBook({"facts": {"critical_float_threshold_hours": local}})
    v = sub.get("facts.critical_float_threshold_hours", q, kind="decimal", impact="DECISIVE")
    fb.used.extend(sub.used)
    fb.missing.extend(sub.missing)
    return v


def _common_facts(fb: FactBook, contract: dict[str, Any], key_candidates: list[dict[str, Any]],
                  sources: list[tuple[Path, Network]] | None = None) -> dict[str, Any]:
    f: dict[str, Any] = {}
    f["key"] = fb.get("facts.key_activity_code", Question(
        "facts.key_activity_code", "the delay is measured to this activity (contract or sectional completion)",
        "Which activity represents the contractual completion date the delay is measured to?",
        "ما هو النشاط الذي يمثل تاريخ الإنجاز التعاقدي الذي يُقاس التأخير إليه؟"), kind="text", candidates=key_candidates,
        impact="DECISIVE")
    f["threshold_h"] = _threshold_fact(fb, contract, sources or [])
    dec = fb.get("facts.delay_reporting.decimals", Question(
        "facts.delay_reporting.decimals", "the precision the delay is stated in",
        "To how many decimal places is the delay to be stated (days)?",
        "إلى كم منزلة عشرية يُذكر التأخير (بالأيام)؟"), kind="int", minimum=Decimal(0), maximum=Decimal(6), impact="PRESENTATION")
    mode = fb.get("facts.delay_reporting.rounding_mode", Question(
        "facts.delay_reporting.rounding_mode", "how part-days are rounded",
        "How is a part-day of delay rounded?", "كيف يُقرَّب جزء اليوم من التأخير؟"),
        kind="enum", choices=sorted(ROUNDING_MODES), impact="PRESENTATION")
    f["rounding"] = Rounding(dec, mode) if dec is not None and mode is not None else None
    return f


def _acceptance(fb: FactBook, contract: dict[str, Any], label: str,
                repros: list[tuple[Path, dict[str, Any]]] | None = None) -> str | None:
    """DECISIVE and asked first: the programme does not reproduce its own stored dates. The two readings of the same
    file (P6's stored dates vs. its logic, calendars and options recomputed) are the cited options."""
    detail = "; ".join(f"{x.name}: {r['mismatched_values']} of {r['values_checked']} stored values not reproduced "
                       f"({', '.join(f'{k} {v}' for k, v in list(r.get('mismatch_by_field', {}).items())[:4])})"
                       for x, r in (repros or []) if r.get("mismatched_values"))
    files = ", ".join(x.name for x, r in (repros or []) if r.get("mismatched_values")) or label
    opts = [{"value": "ACCEPT_UNREPRODUCED_PROGRAMME",
             "label": "analyse on the programme as it is (its logic recomputed; the stored dates are not relied on)",
             "source": {"type": "document", "file": files, "locator": "TASKPRED logic, CALENDAR, SCHEDOPTIONS (recomputed)"}},
            {"value": "REJECT", "label": "do not analyse on it: ask for a rescheduled export / the native schedule",
             "source": {"type": "document", "file": files, "locator": "TASK early/late dates and total float as stored"}}]
    val = fb.get("facts.unreproduced_programme_acceptance", Question(
        "facts.unreproduced_programme_acceptance",
        f"the programme does not reproduce its own stored dates ({detail or label}); every delay figure rests on "
        "which reading is accepted",
        f"The programme does not reproduce its stored dates ({detail or label}). Accept it as it is, or reject it?",
        f"البرنامج لا يعيد إنتاج تواريخه المخزنة ({detail or label}). هل نقبله كما هو أم نرفضه؟",
        options=opts), kind="enum", choices=ACCEPT, impact="DECISIVE")
    raw = (contract.get("facts") or {}).get("unreproduced_programme_acceptance") or {}
    if val is not None and (raw.get("source") or {}).get("type") != "engineer":
        fb.used.pop()
        fb.missing.append({"field": "facts.unreproduced_programme_acceptance",
                           "reason": "'facts.unreproduced_programme_acceptance' can only be the Engineer's decision",
                           "question": Question("facts.unreproduced_programme_acceptance",
                                                "only the Engineer can accept an unreproduced programme",
                                                "The programme does not reproduce its stored dates. Accept it as it is, "
                                                "or reject it?", "البرنامج لا يعيد إنتاج تواريخه المخزنة. هل نقبله أم نرفضه؟",
                                                opts, "DECISIVE").as_dict()})
        return None
    return val


def _day_minutes(fb: FactBook, k: Activity, xer: Path) -> int | None:
    if k.cal.hours_per_day is not None:
        fb.used.append({"field": "key_calendar.hours_per_day", "value": str(k.cal.hours_per_day),
                        "source": _doc(xer, f"CALENDAR clndr_id={k.cal.clndr_id} day_hr_cnt")})
        return int(round(k.cal.hours_per_day * 60))
    hpd = fb.get("facts.working_day_hours", Question(
        "facts.working_day_hours", f"calendar {k.cal.name} states no hours per day, needed to express working days",
        f"How many working hours make one working day on calendar '{k.cal.name}'?",
        f"كم ساعة عمل تشكّل يوم عمل واحدًا في التقويم '{k.cal.name}'؟"), kind="decimal", minimum=Decimal("0.01"))
    return int(hpd * 60) if hpd is not None else None


def _scheduling_overrides(fb: FactBook, contract: dict[str, Any]) -> dict[str, str] | None:
    raw = contract.get("scheduling_options") or {}
    out: dict[str, str] = {}
    for k in raw:
        v = fb.get(f"scheduling_options.{k}", Question(
            f"scheduling_options.{k}", "the XER does not state this scheduling option",
            f"What is the scheduling option '{k}' in the project's scheduling specification?",
            f"ما قيمة خيار الجدولة '{k}' في مواصفات الجدولة للمشروع؟"), kind="text", impact="DECISIVE")
        if v is not None:
            out[k] = str(v)
    # A blank XER cell (e.g. a relationship lag) is filled only by an Engineer-confirmed value for that exact row.
    for k in contract.get("xer_field_values") or {}:
        v = fb.get(f"xer_field_values.{k}", Question(
            f"xer_field_values.{k}", "the XER leaves this cell blank and CharterQS never fills it with a P6 default",
            f"The schedule export leaves '{k}' blank. What is the value in the native P6 schedule?",
            f"خانة '{k}' فاضية في ملف البرنامج الزمني. ما قيمتها في برنامج بريمافيرا الأصلي؟"), kind="text",
            impact="DECISIVE")
        if v is not None:
            out[k if k.startswith("xer_field:") else f"xer_field:{k}"] = str(v)
    return out or None


# --------------------------------------------------------------------------------------------
# TIA
# --------------------------------------------------------------------------------------------
def _apply_fragnet(fb: FactBook, net: Network, frag: dict[str, Any], idx: int, read_facts: bool) -> None:
    codes = _by_code(net)
    eid = str(frag.get("event_id") or "")
    _gate(bool(eid), f"fragnet #{idx} needs an event_id.")
    book = fb if read_facts else FactBook({})
    src = frag.get("source")
    if read_facts:
        if not isinstance(src, dict) or src.get("type") not in ("document", "engineer"):
            fb.missing.append({"field": f"fragnets[{eid}].source",
                               "reason": f"'fragnets[{eid}].source' must cite the notice/instruction/record",
                               "question": Question(f"fragnets[{eid}].source", "the event must be traceable",
                                                    f"Which notice, instruction or record evidences delay event {eid}?",
                                                    f"ما الإشعار أو السجل الذي يثبت حدث التأخير {eid}؟").as_dict()})
    pending: set[str] = set()  # activities whose facts are still missing
    for i, fa in enumerate(frag.get("activities") or []):
        code = str(fa.get("code") or "")
        _gate(bool(code) and code not in codes, f"fragnet {eid} activity code '{code}' is empty or already exists.")
        cid = _sub(book, fa, "calendar_id", f"fragnets[{eid}].activities[{code}].calendar_id",
                   "the fragnet activity's working time", f"Which calendar does fragnet activity {code} work to?",
                   f"ما التقويم الذي يعمل عليه نشاط الشبكة الفرعية {code}؟", kind="text")
        hrs = _sub(book, fa, "duration_hours", f"fragnets[{eid}].activities[{code}].duration_hours",
                   "the fragnet activity's duration", f"What is the duration in working hours of fragnet activity {code}?",
                   f"ما مدة نشاط الشبكة الفرعية {code} بساعات العمل؟", kind="decimal", minimum=Decimal(0))
        cal = net.calendars.get(str(cid)) if cid is not None else None
        if cid is not None:
            _gate(cal is not None, f"fragnet {eid} activity {code}: calendar_id '{cid}' is not in the XER.",
                  field=f"fragnets[{eid}].activities[{code}].calendar_id",
                  en=f"Calendar '{cid}' is not in the programme. Which of its calendars does fragnet activity {code} use?",
                  ar=f"التقويم '{cid}' غير موجود في البرنامج. أي تقويم يستخدمه نشاط الشبكة الفرعية {code}؟",
                  options=[{"value": c.clndr_id, "label": c.name, "source": {"type": "document", "file": "programme",
                            "locator": f"CALENDAR clndr_id={c.clndr_id}"}} for c in {id(c): c for c in net.calendars.values()}.values()],
                  impact="MATERIAL")
        if cal is None or hrs is None:
            pending.add(code)
            continue
        mins = int(hrs * 60)
        tid = f"FRAG::{eid}::{i}"
        act = Activity(task_id=tid, code=code, name=str(fa.get("name") or code), cal=cal,
                       task_type="TT_Mile" if mins == 0 else "TT_Task", status="TK_NotStart",
                       remaining_min=mins, original_min=mins)
        net.acts[tid] = act
        codes[code] = act
    for ln in frag.get("links") or []:
        p, s = codes.get(str(ln.get("pred"))), codes.get(str(ln.get("succ")))
        tag = f"fragnets[{eid}].links[{ln.get('pred')}->{ln.get('succ')}]"
        kind = _sub(book, ln, "type", f"{tag}.type", "the logic tie", f"What relationship type ties {tag}?",
                    f"ما نوع العلاقة في {tag}؟", kind="enum", choices=("FS", "SS", "FF", "SF"))
        lag = _sub(book, ln, "lag_hours", f"{tag}.lag_hours", "the lag on the tie",
                   f"What lag (working hours) applies to {tag}?", f"ما التأخير الزمني (ساعات عمل) في {tag}؟",
                   kind="decimal")
        if kind is None or lag is None or {str(ln.get("pred")), str(ln.get("succ"))} & pending:
            continue
        _gate(p is not None and s is not None, f"fragnet {eid} link {ln.get('pred')} -> {ln.get('succ')} "
              "references an unknown activity code.")
        net.links.append(Link(p.task_id, s.task_id, kind, int(lag * 60)))


def _fragnet_checks(fb: FactBook, net: Network, frags: list[dict[str, Any]], xer: Path) -> list[dict[str, Any]]:
    """Findings on each fragnet, from cited facts only: its event date against the update's data date (a TIA inserts
    an event into the last update BEFORE it; an earlier-dated event may already be in the progress) and its logic
    ties into the programme (a fragnet with no tie in or no tie out cannot move any programme date)."""
    findings: list[dict[str, Any]] = []
    prog_codes = {a.code for a in net.acts.values()}
    dd = net.data_date
    for i, fr in enumerate(frags):
        eid = str(fr.get("event_id") or f"#{i}")
        tag = f"fragnets[{eid}]"
        if fr.get("event_date") is not None:
            ed = _sub(fb, fr, "event_date", f"{tag}.event_date", "the event date decides which update the TIA uses",
                      f"On what date did delay event {eid} occur (cite the notice / record)?",
                      f"في أي تاريخ وقع حدث التأخير {eid} (اذكر الإشعار أو السجل)؟", kind="text")
            try:
                edt = datetime.fromisoformat(str(ed)) if ed is not None else None
            except ValueError:
                edt = None
                fb.missing.append({"field": f"{tag}.event_date", "reason": f"'{tag}.event_date' is not an ISO date",
                                   "question": Question(f"{tag}.event_date", "an ISO date is needed",
                                                        f"What is the date of event {eid} (YYYY-MM-DD)?",
                                                        f"ما تاريخ الحدث {eid}؟").as_dict()})
            if edt is not None and edt < dd:
                fnd = {"flag": "EVENT_BEFORE_DATA_DATE", "event": eid, "event_date": str(ed),
                       "data_date": fmt_dt(dd), "data_date_source": _doc(xer, "PROJECT last_recalc_date"),
                       "event_date_source": (fr.get("event_date") or {}).get("source")}
                findings.append(fnd)
                _sub(fb, fr, "update_selection", f"{tag}.update_selection",
                     f"event {eid} ({ed}) is dated before the update's data date ({fmt_dt(dd)}): its effect may "
                     "already be in the recorded progress",
                     f"Event {eid} is dated {ed}, before the data date {fmt_dt(dd)} of {xer.name}. A) Re-run on the last "
                     "update whose data date precedes the event  B) Proceed on this update  C) Stop",
                     f"الحدث {eid} بتاريخ {ed} قبل تاريخ بيانات {xer.name} ({fmt_dt(dd)}). أ) إعادة التحليل على آخر تحديث "
                     "يسبق الحدث  ب) المتابعة على هذا التحديث  ج) إيقاف",
                     kind="enum", choices=("USE_EARLIER_UPDATE", "PROCEED_ON_THIS_UPDATE", "STOP"), impact="DECISIVE")
        elif fr.get("event_id"):
            findings.append({"flag": "EVENT_DATE_NOT_STATED", "event": eid,
                             "note": "event-vs-data-date check not run: give fragnets[].event_date (cited)"})
        acts = {str(a.get("code")) for a in fr.get("activities") or []}
        links = fr.get("links") or []
        tie_in = [ln for ln in links if str(ln.get("pred")) in prog_codes and str(ln.get("succ")) in acts]
        tie_out = [ln for ln in links if str(ln.get("pred")) in acts and str(ln.get("succ")) in prog_codes]
        if acts and (not tie_in or not tie_out):
            kind = "FRAGNET_HAS_NO_LOGIC" if not links else ("FRAGNET_NOT_TIED_OUT" if not tie_out else "FRAGNET_NOT_TIED_IN")
            findings.append({"flag": kind, "event": eid, "activities": sorted(acts), "links": len(links),
                             "note": "without a tie out to the programme the fragnet cannot move any programme date; "
                                     "without a tie in it floats from the data date"})
            _sub(fb, fr, "logic_ties_confirmed", f"{tag}.logic_ties_confirmed",
                 f"fragnet {eid} has {len(tie_in)} ties in and {len(tie_out)} ties out to the programme",
                 f"Fragnet {eid} has {len(tie_in)} logic ties into and {len(tie_out)} out of the programme, so it "
                 "cannot show its effect. A) Add the ties from the event record  B) Confirm it as it is",
                 f"الشبكة الفرعية {eid} لها {len(tie_in)} علاقة داخلة و{len(tie_out)} خارجة. أ) إضافة العلاقات  ب) تأكيدها كما هي",
                 kind="enum", choices=("ADD_TIES", "CONFIRMED_AS_IS"), impact="DECISIVE")
    return findings


def _raise_with(fb: FactBook, findings: list[dict[str, Any]], provisional: dict[str, Any] | None) -> None:
    """Every pending fact is asked together; the flags and any provisional result travel with the questions."""
    if not fb.missing:
        return
    err = NeedsEngineer(fb.missing)
    err.findings = findings  # type: ignore[attr-defined]
    err.provisional = provisional  # type: ignore[attr-defined]
    raise err


def run_tia(xer: Path, contract: dict[str, Any]) -> tuple[dict[str, Any], FactBook]:
    fb = FactBook(contract)
    overrides = _scheduling_overrides(fb, contract)
    fb.require_complete()
    proj_id = None
    if (contract.get("facts") or {}).get("proj_id") is not None:
        proj_id = fb.get("facts.proj_id", Question("facts.proj_id", "the XER holds several projects",
                                                   "Which project in the XER is the programme under analysis?",
                                                   "أي مشروع في ملف XER هو البرنامج محل التحليل؟"), kind="text",
                            impact="DECISIVE")
    base = load_network(xer, proj_id=proj_id, option_overrides=overrides)
    schedule(base)
    repro = compare_with_p6(base)
    # DECISIVE and first: whether the programme reproduces its own stored dates decides whether anything follows.
    acc = _acceptance(fb, contract, xer.name, [(xer, repro)]) if repro["mismatched_values"] else None
    has_succ = {ln.pred for ln in base.links}
    cands = [{"value": a.code, "source": _doc(xer, f"TASK task_code={a.code} ({a.name})")}
             for a in base.acts.values() if a.is_finish_milestone or (a.task_id not in has_succ and not a.is_level_of_effort)]
    f = _common_facts(fb, contract, cands[:12], [(xer, base)])
    frags = contract.get("fragnets") or []
    _gate(bool(frags), "at least one fragnet is required for a TIA.")
    probe_net = load_network(xer, proj_id=proj_id, option_overrides=overrides)
    for i, fr in enumerate(frags):
        _apply_fragnet(fb, probe_net, fr, i, read_facts=True)
    findings = _fragnet_checks(fb, base, frags, xer)
    if repro["mismatched_values"]:
        findings.insert(0, {"flag": "PROGRAMME_DOES_NOT_REPRODUCE_STORED_DATES", "file": xer.name,
                            "mismatched_values": repro["mismatched_values"], "values_checked": repro["values_checked"],
                            "mismatch_by_field": repro.get("mismatch_by_field"),
                            "sample": repro.get("sample_mismatches", [])[:5]})
    base_key = _by_code(base).get(f["key"]) if f["key"] else None
    if f["key"]:
        _gate(base_key is not None, f"key_activity_code '{f['key']}' is not in the programme.",
              field="facts.key_activity_code",
              en=f"Activity '{f['key']}' is not in {xer.name}. Which activity is the contractual completion?",
              ar=f"النشاط '{f['key']}' غير موجود في {xer.name}. ما النشاط الذي يمثل الإنجاز التعاقدي؟",
              options=cands[:12])
    day_min = _day_minutes(fb, base_key, xer) if base_key is not None else None
    if fb.missing:
        prov = None
        frag_def = (".activities[", ".links[", ".source", ".event_date")  # facts the fragnet itself needs
        if base_key is not None and day_min and not any(m_["field"].startswith("fragnets[") and
                                                        any(t in m_["field"] for t in frag_def) for m_ in fb.missing):
            try:  # provisional: exact working hours and unrounded days; never rounded or filled
                prov = _tia_scenarios(xer, proj_id, overrides, frags, f, base_key, day_min, fb, provisional=True)
            except Exception as exc:  # noqa: BLE001 - a provisional figure is a convenience, never a reason to stop
                prov = {"not_computed": str(exc)}
        _raise_with(fb, findings, {"method": "TIA_PROSPECTIVE", "data_date": fmt_dt(base.data_date),
                                   "p6_reproduction": {k: repro[k] for k in ("values_checked", "mismatched_values")},
                                   "scenarios": prov, "status": "PROVISIONAL"})
    if acc == "REJECT":
        return {"status": "PROGRAMME_REJECTED_BY_ENGINEER", "p6_reproduction": repro, "findings": findings}, fb
    res = _tia_scenarios(xer, proj_id, overrides, frags, f, base_key, day_min, fb, provisional=False)
    return {"method": "TIA_PROSPECTIVE", "data_date": fmt_dt(base.data_date),
            "key_activity": {"code": f["key"], "name": base_key.name, "unimpacted_early_finish": fmt_dt(base_key.ef),
                             "unimpacted_dt": base_key.ef, "calendar": base_key.cal.name},
            "rounding": f["rounding"].as_dict(), "critical_float_threshold_hours": str(f["threshold_h"]),
            "p6_reproduction": repro, "findings": findings, "scenarios": res}, fb


def _tia_scenarios(xer: Path, proj_id: str | None, overrides: dict[str, str] | None, frags: list[dict[str, Any]],
                   f: dict[str, Any], base_key: Activity, day_min: int, fb: FactBook, *, provisional: bool
                   ) -> list[dict[str, Any]]:
    rnd: Rounding | None = f["rounding"]
    thr_min = int(f["threshold_h"] * 60) if f["threshold_h"] is not None else None

    def q(v: Decimal) -> Any:
        return rnd.q(v) if rnd is not None else str(v)

    def run(name: str, chosen: list[dict[str, Any]]) -> dict[str, Any]:
        net = load_network(xer, proj_id=proj_id, option_overrides=overrides)
        for i, fr in enumerate(chosen):
            _apply_fragnet(fb, net, fr, i, read_facts=False)
        schedule(net)
        k = _by_code(net)[f["key"]]
        wd_min = k.cal.work_between(base_key.ef, k.ef)
        crit = set(critical_path(net, thr_min)) if thr_min is not None else None
        out = {
            "scenario": name, "fragnets": [fr["event_id"] for fr in chosen],
            "key_early_finish": fmt_dt(k.ef), "key_early_finish_dt": k.ef,
            "delay_calendar_days": q(Decimal(int((k.ef - base_key.ef).total_seconds())) / Decimal(86400)),
            "delay_working_days": q(Decimal(wd_min) / Decimal(day_min)),
            "delay_working_hours": Decimal(wd_min) / Decimal(60),
            "key_total_float_hr": Decimal(k.total_float_min) / Decimal(60) if k.total_float_min is not None else None,
            "critical_fragnet_activities": None if crit is None else [
                a.code for a in net.acts.values() if a.task_id.startswith("FRAG::") and a.code in crit],
            "sources": [fr.get("source") for fr in chosen],
        }
        if provisional:
            out.pop("key_early_finish_dt")
            out["delay_working_hours"] = str(out["delay_working_hours"])
            out["key_total_float_hr"] = None if out["key_total_float_hr"] is None else str(out["key_total_float_hr"])
            out["note"] = ("PROVISIONAL: " + ("unrounded (rounding pending); " if rnd is None else "")
                           + ("critical list pending the threshold" if crit is None else ""))
        return out

    scenarios: list[dict[str, Any]] = []
    if len(frags) > 1:
        for fr in frags:
            scenarios.append(run(f"Individual: {fr.get('event_id')}", [fr]))
    scenarios.append(run("Cumulative: all fragnets", frags))
    return scenarios


# --------------------------------------------------------------------------------------------
# Windows (contemporaneous period analysis)
# --------------------------------------------------------------------------------------------
def _finish(a: Activity) -> datetime:
    return a.act_end if a.status == "TK_Complete" and a.act_end is not None else a.ef


def run_windows(xers: list[Path], contract: dict[str, Any]) -> tuple[dict[str, Any], FactBook]:
    fb = FactBook(contract)
    _gate(len(xers) >= 2, "a windows analysis needs at least two updates of the same project.")
    overrides = _scheduling_overrides(fb, contract)
    fb.require_complete()
    nets: list[tuple[Path, Network, dict[str, Any]]] = []
    for x in xers:
        n = load_network(x, option_overrides=overrides)
        schedule(n)
        nets.append((x, n, compare_with_p6(n)))
    nets.sort(key=lambda t: t[1].data_date)
    names = {t[1].project.get("proj_short_name") for t in nets}
    dds = [t[1].data_date for t in nets]
    _gate(len(set(dds)) == len(dds), "two updates share the same data date; a window needs distinct data dates.",
          field="windows.updates",
          en=("Two of the updates carry the same data date "
              f"({', '.join(f'{x.name}: {fmt_dt(n.data_date)}' for x, n, _ in nets)}). Which files are the successive "
              "updates? A) Replace the duplicate with the correct update  B) Remove one file  C) Stop"),
          ar="تحديثان يحملان نفس تاريخ البيانات. أ) استبدال المكرر بالتحديث الصحيح  ب) حذف أحد الملفين  ج) إيقاف",
          options=[{"value": "REPLACE_DUPLICATE"}, {"value": "REMOVE_ONE"}, {"value": "STOP"}])
    unrepro = [x.name for x, _, r in nets if r["mismatched_values"]]
    acc = _acceptance(fb, contract, ", ".join(unrepro), [(x, r) for x, _, r in nets]) if unrepro else None
    findings = [{"flag": "PROGRAMME_DOES_NOT_REPRODUCE_STORED_DATES", "file": x.name,
                 "mismatched_values": r["mismatched_values"], "values_checked": r["values_checked"]}
                for x, _, r in nets if r["mismatched_values"]]
    first = nets[0][1]
    has_succ = {ln.pred for ln in first.links}
    cands = [{"value": a.code, "source": _doc(nets[0][0], f"TASK task_code={a.code} ({a.name})")}
             for a in first.acts.values() if a.is_finish_milestone or (a.task_id not in has_succ and not a.is_level_of_effort)]
    f = _common_facts(fb, contract, cands[:12], [(x, n) for x, n, _ in nets])
    same = fb.get("facts.updates_are_same_project", Question(
        "facts.updates_are_same_project", f"the files carry project names {sorted(map(str, names))}",
        "Are these files successive updates of the same project programme?",
        "هل هذه الملفات تحديثات متتالية لبرنامج المشروع نفسه؟"), kind="bool", impact="DECISIVE")
    keys = [(_by_code(n).get(f["key"]) if f["key"] else None) for _, n, _ in nets]
    if f["key"]:
        missing_in = [x.name for (x, _, _), k in zip(nets, keys) if k is None]
        _gate(not missing_in, f"key activity '{f['key']}' is missing from {missing_in}.",
              field="facts.key_activity_code",
              en=(f"The key activity '{f['key']}' is not in {', '.join(missing_in)} (renumbered or deleted between "
                  "updates?). Which activity carries the contractual completion in every update?"),
              ar=f"النشاط الرئيسي '{f['key']}' غير موجود في {', '.join(missing_in)}. ما النشاط الذي يمثل الإنجاز في كل تحديث؟",
              options=cands[:12])
    day_min = _day_minutes(fb, keys[0], nets[0][0]) if keys[0] is not None else None
    for (xa, _, _), (xb, _, _) in zip(nets, nets[1:]):
        chg = compare_schedule_updates(xa, xb)
        if chg["summary"]["recorded_actuals_changed"]:
            findings.append({"flag": "RECORDED_ACTUALS_CHANGED_BETWEEN_UPDATES", "earlier": xa.name, "later": xb.name,
                             "changes": chg["recorded_actuals_changed"][:20]})
    if fb.missing:
        prov = None
        if f["key"] and all(k is not None for k in keys) and day_min:
            prov = [{"window": f"{fmt_dt(na.data_date)} -> {fmt_dt(nb.data_date)}", "opening_update": xa.name,
                     "closing_update": xb.name, "key_finish_opening": fmt_dt(_finish(ka)),
                     "key_finish_closing": fmt_dt(_finish(kb)),
                     "delay_working_hours": str(Decimal(ka.cal.work_between(_finish(ka), _finish(kb))) / Decimal(60)),
                     "delay_working_days_unrounded": str(Decimal(ka.cal.work_between(_finish(ka), _finish(kb)))
                                                         / Decimal(day_min)), "note": "PROVISIONAL"}
                    for (xa, na, _), (xb, nb, _), ka, kb in zip(nets, nets[1:], keys, keys[1:])]
        _raise_with(fb, findings, {"method": "WINDOWS_CONTEMPORANEOUS", "windows": prov, "status": "PROVISIONAL"})
    _gate(same is True, "the Engineer did not confirm the files are updates of the same project.",
          field="facts.updates_are_same_project",
          en="You stated these files are not updates of the same programme; a windows analysis needs one programme's "
             "updates. Which files should be analysed?",
          ar="ذكرت أن الملفات ليست تحديثات للبرنامج نفسه. ما الملفات التي يجب تحليلها؟")
    if acc == "REJECT":
        return {"status": "PROGRAMME_REJECTED_BY_ENGINEER", "p6_reproduction": {x.name: r for x, _, r in nets}}, fb
    rnd: Rounding = f["rounding"]
    thr_min = int(f["threshold_h"] * 60)
    windows = []
    for i in range(len(nets) - 1):
        (xa, na, _), (xb, nb, _) = nets[i], nets[i + 1]
        ka, kb = keys[i], keys[i + 1]
        fa, fbn = _finish(ka), _finish(kb)
        wmin = ka.cal.work_between(fa, fbn)
        crit_a = critical_path(na, thr_min)
        by_a = _by_code(na)
        by_b = _by_code(nb)
        movers = []
        for code in crit_a:
            a = by_a[code]
            b = by_b.get(a.code)
            if b is None:
                movers.append({"code": a.code, "change": "DELETED_IN_NEXT_UPDATE"})
                continue
            slip = a.cal.work_between(_finish(a), _finish(b))
            if slip > 0:
                movers.append({"code": a.code, "name": a.name, "finish_opening": fmt_dt(_finish(a)),
                               "finish_closing": fmt_dt(_finish(b)), "slip_working_hours": str(Decimal(slip) / 60)})
        chg = compare_schedule_updates(xa, xb)
        windows.append({
            "programme_changes": {"summary": chg["summary"], "recorded_actuals_changed": chg["recorded_actuals_changed"],
                                  "calendar_changes": chg["calendar_changes"], "logic_changes": chg["logic_changes"],
                                  "activities_added": chg["activities_added"], "activities_deleted": chg["activities_deleted"]},
            "window": f"{fmt_dt(na.data_date)} -> {fmt_dt(nb.data_date)}", "opening_update": xa.name,
            "closing_update": xb.name, "key_finish_opening": fmt_dt(fa), "key_finish_closing": fmt_dt(fbn),
            "key_finish_opening_dt": fa, "key_finish_closing_dt": fbn,
            "delay_calendar_days": rnd.q(Decimal(int((fbn - fa).total_seconds())) / Decimal(86400)),
            "delay_working_days": rnd.q(Decimal(wmin) / Decimal(day_min)),
            "critical_activities_opening": len(crit_a), "critical_path_slippers": movers[:200],
        })
    return {"method": "WINDOWS_CONTEMPORANEOUS", "key_activity": {"code": f["key"], "name": keys[0].name},
            "rounding": rnd.as_dict(), "critical_float_threshold_hours": str(f["threshold_h"]), "findings": findings,
            "updates": [{"file": x.name, "data_date": fmt_dt(n.data_date), "p6_reproduction": r} for x, n, r in nets],
            "windows": windows,
            "causation": "NOT_ASSIGNED: the windows measure movement; attributing it to events is the Engineer's call."}, fb


# --------------------------------------------------------------------------------------------
# Report
# --------------------------------------------------------------------------------------------
def _hdr(ws: Any, row: int, n: int) -> None:
    for c in range(1, n + 1):
        ws.cell(row, c).font = FONT_HEADER
        ws.cell(row, c).fill = FILL_NAVY


def write_report(out: Path, res: dict[str, Any], contract: dict[str, Any], ledger: list[dict[str, Any]],
                 label: str) -> list[tuple[str, str, Decimal]]:
    rnd = Rounding(res["rounding"]["decimals"], res["rounding"]["mode"])
    wb = openpyxl.Workbook()
    ws = wb.active
    expected: list[tuple[str, str, Decimal]] = []
    if res["method"] == "TIA_PROSPECTIVE":
        ws.title = "TIA_Summary"
        ws.append(["Programme", label])
        ws.append(["Key activity", f"{res['key_activity']['code']} {res['key_activity']['name']}"])
        ws.append(["Unimpacted early finish", res["key_activity"]["unimpacted_dt"]])
        ws["B3"].number_format = "yyyy-mm-dd hh:mm"
        ws.append(["P6 reproduction (mismatched values / checked)",
                   f"{res['p6_reproduction']['mismatched_values']} / {res['p6_reproduction']['values_checked']}"])
        ws.append([])
        hdr = ["Scenario", "Fragnets", "Impacted early finish", "Delay (calendar days)", "Delay (working days)",
               "Delay (working hours)", "Critical fragnet activities", "Sources"]
        ws.append(hdr)
        _hdr(ws, 6, len(hdr))
        for i, sc in enumerate(res["scenarios"], start=7):
            ws.cell(i, 1, sc["scenario"])
            ws.cell(i, 2, ", ".join(sc["fragnets"]))
            ws.cell(i, 3, sc["key_early_finish_dt"]).number_format = "yyyy-mm-dd hh:mm"
            ws.cell(i, 4, "=" + rnd.xl(f"C{i}-$B$3"))
            ws.cell(i, 5, float(sc["delay_working_days"]))
            ws.cell(i, 6, float(sc["delay_working_hours"]))
            ws.cell(i, 7, ", ".join(sc["critical_fragnet_activities"]))
            ws.cell(i, 8, json.dumps(sc["sources"], ensure_ascii=False)).alignment = Alignment(wrap_text=True)
            if sc["delay_working_hours"] > 0:
                for c in (4, 5, 6):
                    ws.cell(i, c).fill = FILL_ALERT
            expected.append(("TIA_Summary", f"D{i}", sc["delay_calendar_days"]))
        auto_fit_columns(ws)
        fl = wb.create_sheet("Fragnet_Log")
        fl.append(["Event", "Description", "Source", "Activity", "Name", "Calendar", "Duration (h)"])
        _hdr(fl, 1, 7)
        for fr in contract.get("fragnets") or []:
            for a in fr.get("activities") or []:
                fl.append([fr.get("event_id"), fr.get("description", ""), json.dumps(fr.get("source"), ensure_ascii=False),
                           a.get("code"), a.get("name"), str(a["calendar_id"]["value"]),
                           float(Decimal(str(a["duration_hours"]["value"])))])
                fl.cell(fl.max_row, 7).fill = FILL_INPUT
        auto_fit_columns(fl)
    else:
        ws.title = "Windows_Summary"
        ws.append(["Key activity", f"{res['key_activity']['code']} {res['key_activity']['name']}"])
        ws.append([])
        hdr = ["Window", "Opening update", "Closing update", "Key finish (opening)", "Key finish (closing)",
               "Delay (calendar days)", "Delay (working days)", "Critical-path activities that slipped"]
        ws.append(hdr)
        _hdr(ws, 3, len(hdr))
        for i, w in enumerate(res["windows"], start=4):
            ws.cell(i, 1, w["window"])
            ws.cell(i, 2, w["opening_update"])
            ws.cell(i, 3, w["closing_update"])
            ws.cell(i, 4, w["key_finish_opening_dt"]).number_format = "yyyy-mm-dd hh:mm"
            ws.cell(i, 5, w["key_finish_closing_dt"]).number_format = "yyyy-mm-dd hh:mm"
            ws.cell(i, 6, "=" + rnd.xl(f"E{i}-D{i}"))
            ws.cell(i, 7, float(w["delay_working_days"]))
            ws.cell(i, 8, ", ".join(m["code"] for m in w["critical_path_slippers"][:60]))
            expected.append(("Windows_Summary", f"F{i}", w["delay_calendar_days"]))
        auto_fit_columns(ws)
    pv = wb.create_sheet("Provenance")
    pv.append(["Fact", "Value", "Source type", "File / Question", "Locator / Answer"])
    _hdr(pv, 1, 5)
    for e in ledger:
        s = e["source"]
        pv.append([e["field"], e["value"], s.get("type"), s.get("file") or s.get("question"),
                   s.get("locator") or s.get("answer")])
    auto_fit_columns(pv)
    wb.save(str(out))
    return expected


def _pre_findings(xers: list[Path], contract: dict[str, Any]) -> dict[str, Any]:
    """Flags each programme establishes before any analysis fact is known: reproduction of its own stored dates, the
    critical-float threshold it states, and its progress integrity (out-of-sequence, actuals after the data date,
    dates stated twice). A programme that cannot be loaded yet is reported, never guessed."""
    from qs_schedule_engine import parse_schedule_file, schedule_findings

    out: dict[str, Any] = {"findings": [], "repros": [], "decisions": []}
    try:
        fbx = FactBook(contract)
        ov = _scheduling_overrides(fbx, contract)
    except Exception:  # noqa: BLE001
        ov = None
    for x in xers:
        try:
            n = load_network(x, option_overrides=ov)
            schedule(n)
            r = compare_with_p6(n)
            out["findings"].append({"flag": "P6_REPRODUCTION", "file": x.name, "values_checked": r["values_checked"],
                                    "mismatched_values": r["mismatched_values"],
                                    "critical_float_threshold_stated": n.project.get("critical_drtn_hr_cnt") or None,
                                    "data_date": fmt_dt(n.data_date)})
            if r["mismatched_values"]:
                out["repros"].append((x, r))
        except ScheduleError as exc:
            out["findings"].append({"flag": "PROGRAMME_NOT_YET_SCHEDULABLE", "file": x.name, "detail": str(exc)})
            if isinstance(exc, EngineerDecision):  # asked with the others, ranked by impact (conflicts first)
                out["decisions"].append(exc.as_missing())
            elif isinstance(exc, MissingOptions):
                out["decisions"] += _options_question(exc).missing
        try:
            out["findings"] += schedule_findings(parse_schedule_file(x))
        except Exception as exc:  # noqa: BLE001
            out["findings"].append({"flag": "PROGRAMME_NOT_READ", "file": x.name, "detail": str(exc)})
    return out


def _options_question(err: MissingOptions) -> NeedsEngineer:
    return NeedsEngineer([{"field": f"scheduling_options.{k}",
                           "reason": f"'scheduling_options.{k}' is not stated in the XER",
                           "question": Question(f"scheduling_options.{k}", "the CPM result depends on this P6 option",
                                                f"The XER does not state the scheduling option '{k}'. What does the "
                                                "project's scheduling specification set it to?",
                                                f"ملف XER لا يذكر خيار الجدولة '{k}'. ما قيمته في مواصفات الجدولة للمشروع؟",
                                                impact="DECISIVE").as_dict()} for k in err.keys])


def main() -> None:
    ap = argparse.ArgumentParser(description="TIA or contemporaneous windows analysis on P6 XER updates.")
    ap.add_argument("--xer", action="append", required=True, help="Programme update (repeat for windows).")
    ap.add_argument("--probe", action="store_true")
    ap.add_argument("--compare-updates", action="store_true",
                    help="Pass 1 for 2+ updates: changes between them and each file's reproduction of its own dates.")
    ap.add_argument("--contract-json")
    ap.add_argument("--options-json", help="Probe only: scheduling options the XER lacks, as {key: {value, source}} facts.")
    ap.add_argument("--proj-id", help="Probe only: which project of a multi-project XER to schedule.")
    ap.add_argument("--out-xlsx", default="Delay_Analysis.xlsx")
    args = ap.parse_args()
    xers = [Path(x) for x in args.xer]
    contract: dict[str, Any] = {}
    try:
        if args.probe or args.compare_updates:
            raw = json.loads(Path(args.options_json).read_text(encoding="utf-8")) if args.options_json else {}
            fbp = FactBook({"scheduling_options": raw})
            ov = _scheduling_overrides(fbp, {"scheduling_options": raw})
            fbp.require_complete()
            if args.compare_updates:
                _gate(len(xers) >= 2, "--compare-updates needs two or more --xer files of the same project.")
                print(json.dumps(compare_updates(xers, ov, args.proj_id), ensure_ascii=False, indent=2, default=str))
                return
            print(json.dumps([probe(x, ov, args.proj_id) for x in xers], ensure_ascii=False, indent=2, default=str))
            return
        # No contract is not a bare stop: the method (and, first, the acceptance of a programme that does not
        # reproduce its own dates) is asked, with every flag the programmes already establish.
        contract = json.loads(Path(args.contract_json).read_text(encoding="utf-8-sig")) if args.contract_json else {}
        fb0 = FactBook(contract)
        pre = _pre_findings(xers, contract)
        if pre["repros"] and "unreproduced_programme_acceptance" not in (contract.get("facts") or {}):
            _acceptance(fb0, contract, ", ".join(x.name for x, _ in pre["repros"]), pre["repros"])
        seen_q = set()
        for dq in pre["decisions"]:
            if dq["field"] not in seen_q:
                seen_q.add(dq["field"])
                fb0.missing.append(dq)
        method = fb0.get("facts.analysis_method", Question(
            "facts.analysis_method", "the method decides what is measured; CharterQS never chooses it",
            "Which delay-analysis method applies (as the contract or the Engineer requires)?",
            "ما طريقة تحليل التأخير المطلوبة (حسب العقد أو المهندس)؟",
            [{"value": m} for m in METHODS]), kind="enum", choices=METHODS, impact="DECISIVE")
        _raise_with(fb0, pre["findings"], None)
        if method == "TIA_PROSPECTIVE":
            _gate(len(xers) == 1, "a TIA runs on one update (pass a single --xer).")
            res, fb = run_tia(xers[0], contract)
        else:
            res, fb = run_windows(xers, contract)
        ledger = fb0.ledger() + fb.ledger()
    except NeedsEngineer as err:
        fnd = list(getattr(err, "findings", None) or [])
        if getattr(err, "provisional", None):
            fnd.append({"flag": "PROVISIONAL_RESULT", "result": json.loads(json.dumps(err.provisional, default=str))})
        emit_needs_engineer(err, language=contract.get("language"), findings=fnd)
        return
    except MissingOptions as err:
        emit_needs_engineer(_options_question(err), language=contract.get("language"))
        return
    except (GateError, ScheduleError) as exc:
        emit_needs_engineer(_stop_as_question(exc), language=contract.get("language"))
        return

    seen_ledger: set[str] = set()
    ledger = [e for e in ledger if not (json.dumps(e, sort_keys=True, default=str) in seen_ledger
                                        or seen_ledger.add(json.dumps(e, sort_keys=True, default=str)))]
    if res.get("status") == "PROGRAMME_REJECTED_BY_ENGINEER":
        print(json.dumps({**res, "provenance": ledger}, ensure_ascii=False, indent=2, default=str))
        sys.exit(5)
    out = Path(args.out_xlsx)
    expected = write_report(out, res, contract, ledger, ", ".join(x.name for x in xers))
    rec = reconcile_cells(out, expected, res["rounding"]["decimals"])
    for sc in res.get("scenarios", []):
        sc.pop("key_early_finish_dt", None)
    for w in res.get("windows", []):
        w.pop("key_finish_opening_dt", None)
        w.pop("key_finish_closing_dt", None)
    res.get("key_activity", {}).pop("unimpacted_dt", None)
    status = "ok" if rec["status"] in ("ok", "NOT_VERIFIED") else "RECONCILIATION_MISMATCH"
    print(json.dumps({"status": status, "report_xlsx": str(out), **res, "formula_verification": rec,
                      "provenance": ledger,
                      "eitl_next_question": "Is each delay event excusable, and is it compensable? "
                      "A) Excusable and compensable  B) Excusable, not compensable  C) Review causation first"},
                     ensure_ascii=False, indent=2, default=str))
    if status != "ok":
        sys.exit(5)


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
