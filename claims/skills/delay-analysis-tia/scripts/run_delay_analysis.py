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

Exit codes: 3 = NEEDS_ENGINEER / zero-assumption gate, 4 = agent contract required,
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
def _common_facts(fb: FactBook, contract: dict[str, Any], key_candidates: list[dict[str, Any]]) -> dict[str, Any]:
    f: dict[str, Any] = {}
    f["key"] = fb.get("facts.key_activity_code", Question(
        "facts.key_activity_code", "the delay is measured to this activity (contract or sectional completion)",
        "Which activity represents the contractual completion date the delay is measured to?",
        "ما هو النشاط الذي يمثل تاريخ الإنجاز التعاقدي الذي يُقاس التأخير إليه؟"), kind="text", candidates=key_candidates,
        impact="DECISIVE")
    f["threshold_h"] = fb.get("facts.critical_float_threshold_hours", Question(
        "facts.critical_float_threshold_hours", "decides which activities are reported as critical",
        "At or below how many hours of total float is an activity critical for this analysis?",
        "عند أي عدد من ساعات الفائض الكلي أو أقل يُعد النشاط حرجًا في هذا التحليل؟"), kind="decimal", impact="DECISIVE")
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


def _acceptance(fb: FactBook, contract: dict[str, Any], label: str) -> str | None:
    val = fb.get("facts.unreproduced_programme_acceptance", Question(
        "facts.unreproduced_programme_acceptance",
        f"the engine does not reproduce every date P6 stored in {label}, so the analysis rests on the Engineer",
        "The engine does not reproduce every date P6 stored in this programme. Proceed on it?",
        "المحرك لا يعيد إنتاج كل التواريخ المخزنة في هذا البرنامج. هل نتابع عليه؟",
        options=[{"value": v} for v in ACCEPT]), kind="enum", choices=ACCEPT, impact="DECISIVE")
    raw = (contract.get("facts") or {}).get("unreproduced_programme_acceptance") or {}
    if val is not None and (raw.get("source") or {}).get("type") != "engineer":
        fb.used.pop()
        fb.missing.append({"field": "facts.unreproduced_programme_acceptance",
                           "reason": "'facts.unreproduced_programme_acceptance' can only be the Engineer's decision",
                           "question": Question("facts.unreproduced_programme_acceptance",
                                                "only the Engineer can accept an unreproduced programme",
                                                "Proceed on a programme the engine does not fully reproduce?",
                                                "هل نتابع على برنامج لا يعيد المحرك إنتاجه بالكامل؟",
                                                [{"value": v} for v in ACCEPT], "DECISIVE").as_dict()})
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
    has_succ = {ln.pred for ln in base.links}
    cands = [{"value": a.code, "source": _doc(xer, f"TASK task_code={a.code} ({a.name})")}
             for a in base.acts.values() if a.is_finish_milestone or (a.task_id not in has_succ and not a.is_level_of_effort)]
    f = _common_facts(fb, contract, cands[:12])
    frags = contract.get("fragnets") or []
    _gate(bool(frags), "at least one fragnet is required for a TIA.")
    probe_net = load_network(xer, proj_id=proj_id, option_overrides=overrides)
    for i, fr in enumerate(frags):
        _apply_fragnet(fb, probe_net, fr, i, read_facts=True)
    if repro["mismatched_values"]:
        acc = _acceptance(fb, contract, xer.name)
    else:
        acc = None
    base_key = _by_code(base).get(f["key"]) if f["key"] else None
    if f["key"]:
        _gate(base_key is not None, f"key_activity_code '{f['key']}' is not in the programme.",
              field="facts.key_activity_code",
              en=f"Activity '{f['key']}' is not in {xer.name}. Which activity is the contractual completion?",
              ar=f"النشاط '{f['key']}' غير موجود في {xer.name}. ما النشاط الذي يمثل الإنجاز التعاقدي؟",
              options=cands[:12])
    day_min = _day_minutes(fb, base_key, xer) if base_key is not None else None
    fb.require_complete()
    if acc == "REJECT":
        return {"status": "PROGRAMME_REJECTED_BY_ENGINEER", "p6_reproduction": repro}, fb
    rnd: Rounding = f["rounding"]
    thr_min = int(f["threshold_h"] * 60)

    def run(name: str, chosen: list[dict[str, Any]]) -> dict[str, Any]:
        net = load_network(xer, proj_id=proj_id, option_overrides=overrides)
        for i, fr in enumerate(chosen):
            _apply_fragnet(fb, net, fr, i, read_facts=False)
        schedule(net)
        k = _by_code(net)[f["key"]]
        wd_min = k.cal.work_between(base_key.ef, k.ef)
        crit = set(critical_path(net, thr_min))
        return {
            "scenario": name, "fragnets": [fr["event_id"] for fr in chosen],
            "key_early_finish": fmt_dt(k.ef), "key_early_finish_dt": k.ef,
            "delay_calendar_days": rnd.q(Decimal(int((k.ef - base_key.ef).total_seconds())) / Decimal(86400)),
            "delay_working_days": rnd.q(Decimal(wd_min) / Decimal(day_min)),
            "delay_working_hours": Decimal(wd_min) / Decimal(60),
            "key_total_float_hr": Decimal(k.total_float_min) / Decimal(60) if k.total_float_min is not None else None,
            "critical_fragnet_activities": [a.code for a in net.acts.values()
                                            if a.task_id.startswith("FRAG::") and a.code in crit],
            "sources": [fr.get("source") for fr in chosen],
        }

    scenarios: list[dict[str, Any]] = []
    if len(frags) > 1:
        for fr in frags:
            scenarios.append(run(f"Individual: {fr.get('event_id')}", [fr]))
    scenarios.append(run("Cumulative: all fragnets", frags))
    return {"method": "TIA_PROSPECTIVE", "data_date": fmt_dt(base.data_date),
            "key_activity": {"code": f["key"], "name": base_key.name, "unimpacted_early_finish": fmt_dt(base_key.ef),
                             "unimpacted_dt": base_key.ef, "calendar": base_key.cal.name},
            "rounding": rnd.as_dict(), "critical_float_threshold_hours": str(f["threshold_h"]),
            "p6_reproduction": repro, "scenarios": scenarios}, fb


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
    first = nets[0][1]
    has_succ = {ln.pred for ln in first.links}
    cands = [{"value": a.code, "source": _doc(nets[0][0], f"TASK task_code={a.code} ({a.name})")}
             for a in first.acts.values() if a.is_finish_milestone or (a.task_id not in has_succ and not a.is_level_of_effort)]
    f = _common_facts(fb, contract, cands[:12])
    same = fb.get("facts.updates_are_same_project", Question(
        "facts.updates_are_same_project", f"the files carry project names {sorted(map(str, names))}",
        "Are these files successive updates of the same project programme?",
        "هل هذه الملفات تحديثات متتالية لبرنامج المشروع نفسه؟"), kind="bool", impact="DECISIVE")
    unrepro = [x.name for x, _, r in nets if r["mismatched_values"]]
    acc = _acceptance(fb, contract, ", ".join(unrepro)) if unrepro else None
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
    fb.require_complete()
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
            "rounding": rnd.as_dict(), "critical_float_threshold_hours": str(f["threshold_h"]),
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
        if not args.contract_json:
            print("[AGENT_SCHEMA_REQUIRED] Run --probe, then write the contract: cited facts (method, key activity, "
                  "critical-float threshold, delay reporting) and cited fragnets; pass --contract-json.", file=sys.stderr)
            sys.exit(4)
        contract = json.loads(Path(args.contract_json).read_text(encoding="utf-8-sig"))
        fb0 = FactBook(contract)
        method = fb0.get("facts.analysis_method", Question(
            "facts.analysis_method", "the method decides what is measured; CharterQS never chooses it",
            "Which delay-analysis method applies (as the contract or the Engineer requires)?",
            "ما طريقة تحليل التأخير المطلوبة (حسب العقد أو المهندس)؟",
            [{"value": m} for m in METHODS]), kind="enum", choices=METHODS, impact="DECISIVE")
        fb0.require_complete()
        if method == "TIA_PROSPECTIVE":
            _gate(len(xers) == 1, "a TIA runs on one update (pass a single --xer).")
            res, fb = run_tia(xers[0], contract)
        else:
            res, fb = run_windows(xers, contract)
        ledger = fb0.ledger() + fb.ledger()
    except NeedsEngineer as err:
        emit_needs_engineer(err, language=contract.get("language"))
        return
    except MissingOptions as err:
        emit_needs_engineer(_options_question(err), language=contract.get("language"))
        return
    except (GateError, ScheduleError) as exc:
        emit_needs_engineer(_stop_as_question(exc), language=contract.get("language"))
        return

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
