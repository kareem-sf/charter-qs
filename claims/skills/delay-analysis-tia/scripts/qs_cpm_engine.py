#!/usr/bin/env python3
"""CharterQS calendar-aware CPM engine for Primavera P6 `.xer` schedules (Claims pack).

Deterministic forward / backward pass in integer working minutes on each activity's own P6 calendar
(weekly work periods + dated exceptions), honouring the project's SCHEDOPTIONS:
- `sched_calendar_on_relationship_lag`: rcal_Predecessor / rcal_Successor / rcal_24Hour / rcal_ProjDefault
- `sched_float_type`: FT_FF (finish float), FT_SF (start float), FT_SmallestFloat
- `sched_use_project_end_date_for_float`: late finish of open ends = project must-finish-by date when set
- `sched_retained_logic`: progressed activities keep logic for the remaining duration (progress override
  is reported, not modelled)

Every scheduling input (data date, calendars, durations, lags, constraints) is read from the file;
nothing is assumed. The engine is verified against the early/late dates and total float that P6 itself
stored in the same XER (see `compare_with_p6`).
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

XER_DT = "%Y-%m-%d %H:%M"
EXCEL_EPOCH = date(1899, 12, 30)


class ScheduleError(ValueError):
    """Raised when the network cannot be scheduled (loops, missing calendars)."""


class EngineerDecision(ScheduleError):
    """A stop that needs a human decision. Carries the one question the agent asks (rendered by the CLI as the
    NEEDS_ENGINEER envelope, never a bare message): field, why, English / Arabic wording, cited options, impact."""

    def __init__(self, msg: str, *, field: str, en: str, ar: str, options: list[dict[str, Any]] | None = None,
                 impact: str = "DECISIVE") -> None:
        super().__init__(msg)
        self.field, self.en, self.ar, self.impact = field, en, ar, impact
        self.options = list(options or [])

    def as_missing(self) -> dict[str, Any]:
        return {"field": self.field, "reason": f"'{self.field}': {self}",
                "question": {"field": self.field, "why": str(self), "question_en": self.en, "question_ar": self.ar,
                             "options": self.options, "impact": self.impact}}


class CalendarUnreadable(EngineerDecision):
    """A calendar an activity (or the lag rule) needs cannot be read from `clndr_data` exactly."""

    def __init__(self, cal_id: str, name: str, problems: list[str], file: str = "") -> None:
        self.cal_id, self.cal_name, self.problems = cal_id, name, problems
        super().__init__(
            f"[CALENDAR_UNREADABLE] Calendar {cal_id} '{name}' cannot be read exactly: {'; '.join(problems)}. "
            "CharterQS does not guess a working pattern (no 'standard' week is substituted).",
            field=f"xer_field_values.CALENDAR:{cal_id}:clndr_data",
            en=(f"The programme's calendar {cal_id} '{name}' cannot be read ({'; '.join(problems)}). "
                "A) Supply a fresh P6 export of this update  B) Confirm the calendar's working pattern from the native "
                "P6 schedule (its clndr_data text)  C) Stop the analysis on this programme"),
            ar=(f"تقويم البرنامج {cal_id} '{name}' غير مقروء ({'; '.join(problems)}). "
                "أ) تزويدنا بتصدير جديد من بريمافيرا  ب) تأكيد نمط العمل للتقويم من البرنامج الأصلي  ج) إيقاف التحليل على هذا البرنامج"),
            options=[{"value": "FRESH_EXPORT"}, {"value": "ENGINEER_CONFIRMED_CLNDR_DATA"}, {"value": "STOP"}],
            impact="DECISIVE")


class MissingOptions(ScheduleError):
    """Scheduling options the XER does not state; each must become a cited Fact (`scheduling_options.<key>`)."""

    def __init__(self, keys: list[str]) -> None:
        self.keys = keys
        super().__init__(f"[ZERO_ASSUMPTION_GATE] The XER does not state the scheduling options {keys}; state each in the "
                         "contract (`scheduling_options`) from the project's scheduling specification or the Engineer.")


# ---------------------------------------------------------------------------------------------
# XER reader
# ---------------------------------------------------------------------------------------------
def read_xer_tables(path: Path) -> dict[str, list[dict[str, str]]]:
    tables: dict[str, list[dict[str, str]]] = {}
    cur: str | None = None
    fields: list[str] = []
    dups: dict[str, list[int]] = {}
    raw = Path(path).read_bytes()
    for enc in ("utf-8", "cp1252", "latin-1"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    for line in text.splitlines():
        if line.startswith("%T"):
            cur = line.split("\t", 1)[1].strip()
            tables[cur] = []
        elif line.startswith("%F") and cur:
            fields = line.split("\t")[1:]
            dups = {f: [i for i, g in enumerate(fields) if g == f] for f in set(fields) if fields.count(f) > 1}
        elif line.startswith("%R") and cur:
            vals = line.split("\t")[1:]
            row = dict(zip(fields, vals))
            for f, idx in dups.items():  # a column header written twice: both cells are kept, never one by position
                stated = [vals[i] if i < len(vals) else "" for i in idx]
                if len(set(stated)) > 1:
                    row.setdefault("__dup__", {})[f] = stated  # type: ignore[index]
            tables[cur].append(row)
    return tables


def parse_dt(s: str | None) -> datetime | None:
    s = (s or "").strip()
    if not s:
        return None
    for fmt in (XER_DT, "%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%dT%H:%M", "%Y-%m-%d"):
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            continue
    raise ScheduleError(f"Unrecognised XER date/time '{s}'.")


def fmt_dt(d: datetime | None) -> str:
    return d.strftime(XER_DT) if d else ""


# ---------------------------------------------------------------------------------------------
# Calendars
# ---------------------------------------------------------------------------------------------
# P6 writes each work period as a pair of tagged times. Exports differ in the ORDER of the pair: most write
# "s|08:00|f|16:00", some (e.g. P6 8.x exports seen on real projects) write "f|16:00|s|08:00". The tags, not the
# position, say which time is the start. Anything else inside a period node is reported, never guessed.
_PERIOD_RE = re.compile(r"([sf])\|(\d{1,2}):(\d{2})(?::\d{2})?\|([sf])\|(\d{1,2}):(\d{2})(?::\d{2})?")
_PERIOD_NODE_RE = re.compile(r"\(0\|\|\d+\(([^()]*)\)")


def _periods(blob: str, problems: list[str] | None = None, where: str = "") -> list[tuple[int, int]]:
    out = []
    for head in _PERIOD_NODE_RE.findall(blob):
        if not head or head.startswith("d|"):
            continue  # a dated exception node, not a work period
        m = _PERIOD_RE.fullmatch(head.strip())
        if m is None or m.group(1) == m.group(4):
            if problems is not None:
                problems.append(f"work period '{head}' {where}is not a start/finish pair")
            continue
        t1, t2 = int(m.group(2)) * 60 + int(m.group(3)), int(m.group(5)) * 60 + int(m.group(6))
        s, e = (t1, t2) if m.group(1) == "s" else (t2, t1)
        if max(s, e) > 24 * 60 or int(m.group(3)) > 59 or int(m.group(6)) > 59:
            if problems is not None:
                problems.append(f"work period '{head}' {where}has an impossible time")
            continue
        if e == 0:
            e = 24 * 60  # "f|00:00" ends at midnight
        if e > s:
            out.append((s, e))
        elif problems is not None:
            problems.append(f"work period '{head}' {where}ends before it starts (overnight periods are not split by P6)")
    return sorted(out)


def calendar_blob_problems(data: str) -> list[str]:
    """Structural defects of a `clndr_data` blob that make an exact reading impossible (truncation, no week)."""
    probs: list[str] = []
    depth = 0
    for ch in data:
        depth += ch == "("
        depth -= ch == ")"
        if depth < 0:
            break
    if depth != 0:
        probs.append(f"clndr_data has unbalanced brackets (depth {depth} at the end: the text is truncated)")
    if data.strip() and "DaysOfWeek()" not in data:
        probs.append("clndr_data has no DaysOfWeek() section")
    return probs


def _split_top(blob: str, start: int) -> list[tuple[str, str]]:
    """Return (head, body) of each '(0||head(body))' node nested directly inside blob[start:]."""
    nodes = []
    i, depth, node_start = start, 0, None
    while i < len(blob):
        ch = blob[i]
        if ch == "(":
            if depth == 0:
                node_start = i
            depth += 1
        elif ch == ")":
            depth -= 1
            if depth == 0 and node_start is not None:
                nodes.append(blob[node_start:i + 1])
            if depth < 0:
                break
        i += 1
    out = []
    for n in nodes:
        m = re.match(r"\(0\|\|([^()]*\([^()]*\))", n)
        if m:
            out.append((m.group(1), n[m.end():]))
    return out


@dataclass
class WorkCalendar:
    """Working periods per ISO weekday (Mon=1..Sun=7) plus dated exceptions (empty list = non-working)."""

    clndr_id: str
    name: str
    week: dict[int, list[tuple[int, int]]]
    exceptions: dict[date, list[tuple[int, int]]] = field(default_factory=dict)
    hours_per_day: float | None = None  # P6 day_hr_cnt; None when the XER does not state it (never assumed)
    problems: list[str] = field(default_factory=list)  # why the blob cannot be read exactly (empty = exact)
    # dates the exception list states more than once with different working time: {date: [periods, periods, ...]}
    exception_conflicts: dict[date, list[list[tuple[int, int]]]] = field(default_factory=dict)

    @classmethod
    def from_xer(cls, row: dict[str, str]) -> "WorkCalendar":
        data = (row.get("clndr_data") or "").replace("\x7f", "")
        week: dict[int, list[tuple[int, int]]] = {d: [] for d in range(1, 8)}
        exceptions: dict[date, list[tuple[int, int]]] = {}
        problems = calendar_blob_problems(data)
        m = data.find("DaysOfWeek()")
        if m >= 0:
            body_start = data.find("(", m + len("DaysOfWeek()"))
            seen_days: set[int] = set()
            for head, body in _split_top(data, body_start + 1):
                dm = re.match(r"(\d)\(\)", head)
                if dm:
                    p6_day = int(dm.group(1))  # P6: 1=Sunday .. 7=Saturday
                    iso = 7 if p6_day == 1 else p6_day - 1
                    seen_days.add(p6_day)
                    week[iso] = _periods(body, problems, f"on P6 weekday {p6_day} ")
            if not problems and len(seen_days) != 7:
                problems.append(f"DaysOfWeek() lists weekdays {sorted(seen_days)} instead of all seven")
        m = data.find("Exceptions()")
        stated: dict[date, list[list[tuple[int, int]]]] = {}
        if m >= 0:
            body_start = data.find("(", m + len("Exceptions()"))
            for head, body in _split_top(data, body_start + 1):
                dm = re.search(r"d\|(\d+)", head)
                if dm:
                    d = EXCEL_EPOCH + timedelta(days=int(dm.group(1)))
                    exceptions[d] = _periods(body, problems, f"on exception {d.isoformat()} ")
                    stated.setdefault(d, []).append(exceptions[d])
                elif head.strip():
                    problems.append(f"exception node '{head}' has no date")
        hpd = float(row["day_hr_cnt"]) if str(row.get("day_hr_cnt") or "").strip() else None
        cal = cls(str(row.get("clndr_id")), str(row.get("clndr_name") or ""), week, exceptions, hpd)
        cal.problems = problems
        cal.exception_conflicts = {d: v for d, v in stated.items() if len({tuple(x) for x in v}) > 1}
        return cal

    @classmethod
    def continuous(cls) -> "WorkCalendar":
        return cls("24H", "24 Hour", {d: [(0, 1440)] for d in range(1, 8)}, {}, 24.0)

    def periods(self, d: date) -> list[tuple[int, int]]:
        if d in self.exceptions:
            return self.exceptions[d]
        return self.week[d.isoweekday()]

    def _has_work(self) -> bool:
        return any(self.week.values()) or any(self.exceptions.values())

    # -- snapping ---------------------------------------------------------------------------
    def next_start(self, t: datetime) -> datetime:
        """Earliest working instant >= t that can start work (a period end rolls to the next period)."""
        if not self._has_work():
            raise ScheduleError(f"Calendar {self.clndr_id} has no working time.")
        d = t.date()
        mins = t.hour * 60 + t.minute
        for _ in range(3660):
            for s, e in self.periods(d):
                if e > mins:
                    return datetime.combine(d, datetime.min.time()) + timedelta(minutes=max(s, mins))
            d += timedelta(days=1)
            mins = 0
        raise ScheduleError(f"No working time within 10 years after {t} on calendar {self.clndr_id}.")

    def prev_end(self, t: datetime) -> datetime:
        """Latest working instant <= t that can end work (a period start rolls back to the previous period)."""
        d = t.date()
        mins = t.hour * 60 + t.minute
        for _ in range(3660):
            for s, e in reversed(self.periods(d)):
                if s < mins:
                    return datetime.combine(d, datetime.min.time()) + timedelta(minutes=min(e, mins))
            d -= timedelta(days=1)
            mins = 24 * 60
        raise ScheduleError(f"No working time within 10 years before {t} on calendar {self.clndr_id}.")

    # -- arithmetic -------------------------------------------------------------------------
    def add(self, t: datetime, minutes: int) -> datetime:
        """Move forward `minutes` of working time from t. Zero returns t unchanged."""
        if minutes < 0:
            return self.sub(t, -minutes)
        if minutes == 0:
            return t
        cur = self.next_start(t)
        left = minutes
        d = cur.date()
        mins = cur.hour * 60 + cur.minute
        for _ in range(400000):
            for s, e in self.periods(d):
                if e <= mins:
                    continue
                a = max(s, mins)
                span = e - a
                if span >= left:
                    return datetime.combine(d, datetime.min.time()) + timedelta(minutes=a + left)
                left -= span
            d += timedelta(days=1)
            mins = 0
        raise ScheduleError("Duration too long to schedule.")

    def sub(self, t: datetime, minutes: int) -> datetime:
        """Move backward `minutes` of working time from t. Zero returns t unchanged."""
        if minutes < 0:
            return self.add(t, -minutes)
        if minutes == 0:
            return t
        cur = self.prev_end(t)
        left = minutes
        d = cur.date()
        mins = cur.hour * 60 + cur.minute
        for _ in range(400000):
            for s, e in reversed(self.periods(d)):
                if s >= mins:
                    continue
                b = min(e, mins)
                span = b - s
                if span >= left:
                    return datetime.combine(d, datetime.min.time()) + timedelta(minutes=b - left)
                left -= span
            d -= timedelta(days=1)
            mins = 24 * 60
        raise ScheduleError("Duration too long to schedule.")

    def work_between(self, a: datetime, b: datetime) -> int:
        """Signed working minutes from a to b."""
        if b < a:
            return -self.work_between(b, a)
        total = 0
        d = a.date()
        while d <= b.date():
            day0 = datetime.combine(d, datetime.min.time())
            lo = (a - day0).total_seconds() / 60 if d == a.date() else 0
            hi = (b - day0).total_seconds() / 60 if d == b.date() else 24 * 60
            for s, e in self.periods(d):
                total += max(0, min(e, hi) - max(s, lo))
            d += timedelta(days=1)
        return int(round(total))


def fmt_periods(periods: list[tuple[int, int]]) -> str:
    """'non-working' or 'HH:MM-HH:MM, ...' (the wording an Engineer ruling on an exception date is given in)."""
    if not periods:
        return "non-working"
    return ", ".join(f"{a // 60:02d}:{a % 60:02d}-{b // 60:02d}:{b % 60:02d}" for a, b in periods)


def parse_periods(text: str) -> list[tuple[int, int]] | None:
    t = str(text).strip().lower()
    if t in ("non-working", "nonworking", "non_working"):
        return []
    out = []
    for part in t.split(","):
        mm = re.fullmatch(r"\s*(\d{1,2}):(\d{2})\s*-\s*(\d{1,2}):(\d{2})\s*", part)
        if not mm:
            return None
        a, b = int(mm.group(1)) * 60 + int(mm.group(2)), int(mm.group(3)) * 60 + int(mm.group(4))
        out.append((a, b if b else 24 * 60))
    return sorted(out)


def build_calendars(tables: dict[str, list[dict[str, str]]],
                    field_facts: dict[str, str] | None = None) -> dict[str, WorkCalendar]:
    """Every calendar of the file. A calendar whose blob cannot be read exactly keeps its `problems`; it is refused
    (CalendarUnreadable) only when an activity or the lag rule needs it. The Engineer may confirm the native text of
    one calendar as `xer_field:CALENDAR:<clndr_id>:clndr_data`; that replaces the unreadable blob, nothing else."""
    cals = {}
    for row in tables.get("CALENDAR", []):
        key = f"{FIELD_FACT_PREFIX}CALENDAR:{row.get('clndr_id')}:clndr_data"
        if field_facts and key in field_facts:
            row = {**row, "clndr_data": field_facts[key]}
        cal = WorkCalendar.from_xer(row)
        for d in list(cal.exception_conflicts):  # an Engineer ruling on a date the calendar states two ways
            ruling = (field_facts or {}).get(f"{FIELD_FACT_PREFIX}CALENDAR:{cal.clndr_id}:exception:{d.isoformat()}")
            per = parse_periods(ruling) if ruling is not None else None
            if per is not None:
                cal.exceptions[d] = per
                del cal.exception_conflicts[d]
        if not cal._has_work() and not cal.problems and row.get("base_clndr_id"):
            continue
        cals[cal.clndr_id] = cal
    # Project/resource calendars with no own data inherit their base calendar
    for row in tables.get("CALENDAR", []):
        cid = str(row.get("clndr_id"))
        if cid not in cals and row.get("base_clndr_id") in cals:
            cals[cid] = cals[str(row["base_clndr_id"])]
    return cals


def require_readable(cal: WorkCalendar, file: str = "") -> WorkCalendar:
    if cal.problems:
        raise CalendarUnreadable(cal.clndr_id, cal.name, cal.problems)
    if cal.exception_conflicts:
        d, stmts = sorted(cal.exception_conflicts.items())[0]
        readings = list(dict.fromkeys(fmt_periods(x) for x in stmts))
        raise EngineerDecision(
            f"[CALENDAR_EXCEPTION_CONFLICT] Calendar {cal.clndr_id} '{cal.name}' states {d.isoformat()} "
            f"{len(stmts)} times with different working time ({'; '.join(readings)}); "
            f"{len(cal.exception_conflicts)} such date(s) in this calendar.",
            field=f"xer_field_values.CALENDAR:{cal.clndr_id}:exception:{d.isoformat()}",
            en=(f"Calendar {cal.clndr_id} '{cal.name}' lists {d.isoformat()} both as "
                + " and as ".join(readings) + ". Which is right in the native P6 calendar?"),
            ar=(f"التقويم {cal.clndr_id} '{cal.name}' يذكر يوم {d.isoformat()} مرة كـ "
                + " ومرة كـ ".join(readings) + ". أيهما الصحيح في تقويم بريمافيرا الأصلي؟"),
            options=[{"value": r, "source": {"type": "document", "file": file,
                                             "locator": f"CALENDAR clndr_id={cal.clndr_id} clndr_data Exceptions "
                                                        f"{d.isoformat()} (statement {k + 1})"}}
                     for k, r in enumerate(readings)],
            impact="DECISIVE")
    if not cal._has_work():
        raise CalendarUnreadable(cal.clndr_id, cal.name, ["it states no working time on any weekday or exception"])
    return cal


# ---------------------------------------------------------------------------------------------
# Network
# ---------------------------------------------------------------------------------------------
@dataclass
class Activity:
    task_id: str
    code: str
    name: str
    cal: WorkCalendar
    task_type: str
    status: str
    remaining_min: int
    original_min: int
    act_start: datetime | None = None
    act_end: datetime | None = None
    cstr_type: str = ""
    cstr_date: datetime | None = None
    es: datetime | None = None
    ef: datetime | None = None
    ls: datetime | None = None
    lf: datetime | None = None
    total_float_min: int | None = None
    p6: dict[str, Any] = field(default_factory=dict)

    @property
    def is_level_of_effort(self) -> bool:
        return self.task_type in ("TT_LOE", "TT_WBS")

    @property
    def is_start_milestone(self) -> bool:
        return self.task_type == "TT_Mile"

    @property
    def is_finish_milestone(self) -> bool:
        return self.task_type == "TT_FinMile"


@dataclass
class Link:
    pred: str
    succ: str
    kind: str  # FS, SS, FF, SF
    lag_min: int


@dataclass
class Network:
    project: dict[str, str]
    options: dict[str, str]
    calendars: dict[str, WorkCalendar]
    acts: dict[str, Activity]
    links: list[Link]
    data_date: datetime
    project_start: datetime | None
    must_finish_by: datetime | None
    driven_complete: set[str] = field(default_factory=set)


def _hours_to_min(v: str | None) -> int:
    return int(round(float(v or 0) * 60))


# Fields the CPM pass reads from each row. A blank or absent field is never filled with a P6-looking value
# (TT_Task, TK_NotStart, 0 h, PR_FS): several real exports omit these columns, and a guessed status or a zero
# remaining duration silently changes the critical path. The agent asks for a full export or the Engineer's answer.
_REQUIRED_TASK_FIELDS = ("task_type", "status_code", "remain_drtn_hr_cnt", "target_drtn_hr_cnt")
_REQUIRED_PRED_FIELDS = ("pred_type", "lag_hr_cnt")


FIELD_FACT_PREFIX = "xer_field:"  # option_overrides key "xer_field:<TABLE>:<row key>:<field>" -> Engineer-confirmed value


def _apply_field_facts(rows: list[dict[str, str]], table: str, key: str, facts: dict[str, str]) -> None:
    """Fill a blank cell only where the Engineer confirmed that exact table / row / field (never a default)."""
    for r in rows:
        for f in list(r.keys()) + [k.split(":", 3)[3] for k in facts if k.startswith(f"{FIELD_FACT_PREFIX}{table}:{r.get(key)}:")]:
            fact = facts.get(f"{FIELD_FACT_PREFIX}{table}:{r.get(key)}:{f}")
            if fact is not None and not str(r.get(f) or "").strip():
                r[f] = str(fact)


def _resolve_duplicate_fields(file: str, table: str, key: str, rows: list[dict[str, Any]], facts: dict[str, str],
                              only: tuple[str, ...] | None) -> None:
    """A field the file states twice with different values is used only after the Engineer's ruling
    (`xer_field:<TABLE>:<row>:<field>`); otherwise one DOCUMENT_CONFLICT question with every cited value."""
    for r in rows:
        for f, vals in list((r.get("__dup__") or {}).items()):
            if only is not None and f not in only:
                continue
            ruling = facts.get(f"{FIELD_FACT_PREFIX}{table}:{r.get(key)}:{f}")
            if ruling is not None:
                r[f] = ruling
                continue
            raise EngineerDecision(
                f"[FIELD_STATED_TWICE] {table} {key}={r.get(key)} states '{f}' {len(vals)} times: {vals}.",
                field=f"xer_field_values.{table}:{r.get(key)}:{f}",
                en=(f"The programme states {table}.{f} for {r.get(key)} {len(vals)} times with different values "
                    f"({', '.join(map(str, vals))}). Which value is in the native P6 schedule?"),
                ar=(f"البرنامج يذكر الحقل {table}.{f} للسجل {r.get(key)} بقيم مختلفة ({', '.join(map(str, vals))}). "
                    "أي قيمة هي الموجودة في برنامج بريمافيرا الأصلي؟"),
                options=[{"value": v, "source": {"type": "document", "file": file,
                                                 "locator": f"{table} {key}={r.get(key)} {f} (statement {k + 1})"}}
                         for k, v in enumerate(vals)],
                impact="DECISIVE")


def _require_fields(table: str, rows: list[dict[str, str]], fields: tuple[str, ...], key: str) -> None:
    gaps: dict[str, list[str]] = {}
    for r in rows:
        for f in fields:
            if not str(r.get(f) or "").strip():
                gaps.setdefault(f, []).append(str(r.get(key) or "?"))
    if gaps:
        detail = "; ".join(f"{f} on {len(ids)} rows (e.g. {', '.join(ids[:5])})" for f, ids in gaps.items())
        f0, ids0 = next(iter(gaps.items()))
        raise EngineerDecision(
            f"[XER_FIELD_MISSING] The {table} table has no value for {detail}. CharterQS does not fill these with "
            "P6 defaults. Ask the Engineer for a complete P6 export of this update, or for each missing value as an "
            f"Engineer-confirmed fact passed in the contract's `xer_field_values` as '{FIELD_FACT_PREFIX}{table}:<row>:<field>'.",
            field=f"xer_field_values.{table}:{ids0[0]}:{f0}",
            en=(f"The programme export leaves {table}.{f0} blank on {len(ids0)} rows (first: {ids0[0]}). "
                "A) Supply a complete P6 export  B) Confirm the value of each blank cell from the native schedule"),
            ar=(f"ملف البرنامج يترك الحقل {table}.{f0} فارغًا في {len(ids0)} صفوف (أولها {ids0[0]}). "
                "أ) تصدير كامل من بريمافيرا  ب) تأكيد قيمة كل خانة فارغة من البرنامج الأصلي"),
            options=[{"value": "FRESH_EXPORT"}, {"value": "ENGINEER_CONFIRMED_VALUES"}])


SCHED_OPTION_KEYS = ("sched_calendar_on_relationship_lag", "sched_float_type", "sched_use_project_end_date_for_float")


# Progress semantics this engine reproduces (verified against P6 stored dates on real updates). Any other value
# of these SCHEDOPTIONS on a progressed schedule is refused rather than approximated.
SUPPORTED_PROGRESS_OPTIONS = {"sched_retained_logic": {"Y"}, "sched_progress_override": {"N"},
                              "sched_lag_early_start_flag": {"Y"}}


def _check_progress_semantics(t: dict[str, list[dict[str, str]]], opts: dict[str, str],
                              acts: dict[str, "Activity"]) -> None:
    progressed = [a for a in acts.values() if a.act_start is not None]
    if not progressed:
        return
    absent = [k for k in SUPPORTED_PROGRESS_OPTIONS if not opts.get(k)]
    if absent:  # progress semantics are never assumed (no silent retained logic)
        raise MissingOptions(absent)
    bad = {k: opts.get(k) for k, ok in SUPPORTED_PROGRESS_OPTIONS.items() if opts.get(k) not in ok}
    if bad:
        k0 = next(iter(bad))
        raise EngineerDecision(
            f"[UNSUPPORTED_PROGRESS_SEMANTICS] The update is progressed and its scheduling options "
            f"{bad} differ from the semantics this engine reproduces "
            f"{ {k: sorted(v) for k, v in SUPPORTED_PROGRESS_OPTIONS.items()} }. No approximation.",
            field=f"scheduling_options.{k0}",
            en=(f"The programme is scheduled with {k0} = {bad[k0]!r}, which CharterQS cannot reproduce exactly. "
                "A) Analyse in P6 itself and supply its stored results  B) Supply an export scheduled with retained logic "
                "C) Stop the analysis on this programme"),
            ar=(f"البرنامج مجدول بالخيار {k0} = {bad[k0]!r} الذي لا يمكن إعادة إنتاجه بدقة. "
                "أ) التحليل في بريمافيرا نفسه  ب) تصدير مجدول بالمنطق المحتفظ به  ج) إيقاف التحليل"),
            options=[{"value": "ANALYSE_IN_P6"}, {"value": "RETAINED_LOGIC_EXPORT"}, {"value": "STOP"}])
    rows = {r["task_id"]: r for r in t.get("TASK", []) if r.get("task_id") in acts}
    if opts.get("sched_use_expect_end_flag") == "Y" and any((r.get("expect_end_date") or "").strip()
                                                            for r in rows.values()):
        raise EngineerDecision("[UNSUPPORTED_PROGRESS_SEMANTICS] Expected-finish dates are in use; not implemented.",
                               field="scheduling_options.sched_use_expect_end_flag",
                               en="The programme uses expected-finish dates, which CharterQS does not reproduce. "
                                  "A) Analyse in P6 itself  B) Supply an export without expected finishes  C) Stop",
                               ar="البرنامج يستخدم تواريخ الإنهاء المتوقعة. أ) التحليل في بريمافيرا  ب) تصدير بدونها  ج) إيقاف",
                               options=[{"value": "ANALYSE_IN_P6"}, {"value": "EXPORT_WITHOUT"}, {"value": "STOP"}])
    if any((r.get("suspend_date") or "").strip() for r in rows.values()):
        raise EngineerDecision("[UNSUPPORTED_PROGRESS_SEMANTICS] Suspend/resume dates are in use; not implemented.",
                               field="TASK.suspend_date",
                               en="The programme uses suspend/resume dates, which CharterQS does not reproduce. "
                                  "A) Analyse in P6 itself  B) Supply an export without suspensions  C) Stop",
                               ar="البرنامج يستخدم تواريخ الإيقاف والاستئناف. أ) التحليل في بريمافيرا  ب) تصدير بدونها  ج) إيقاف",
                               options=[{"value": "ANALYSE_IN_P6"}, {"value": "EXPORT_WITHOUT"}, {"value": "STOP"}])


def load_network(path: Path, proj_id: str | None = None, option_overrides: dict[str, str] | None = None) -> Network:
    """Load one project. Scheduling options come from the XER's SCHEDOPTIONS; if the file has none, the agent
    must state them in `option_overrides` (cited from the scheduling specification or confirmed by the Engineer)."""
    t = read_xer_tables(path)
    projects = t.get("PROJECT", [])
    if not projects:
        raise ScheduleError("XER has no PROJECT table.")
    if proj_id is None and len(projects) > 1:
        raise EngineerDecision(
            f"[PROJECT_SELECTION_REQUIRED] The XER holds {len(projects)} projects "
            f"{[p.get('proj_short_name') for p in projects]}; the contract must name `proj_id`.",
            field="facts.proj_id",
            en="The file holds several projects. Which one is the programme under analysis?",
            ar="الملف يحتوي على عدة مشاريع. أي مشروع هو البرنامج محل التحليل؟",
            options=[{"value": p.get("proj_id"), "label": p.get("proj_short_name"),
                      "source": {"type": "document", "file": Path(path).name,
                                 "locator": f"PROJECT proj_id={p.get('proj_id')}"}} for p in projects])
    proj = next((p for p in projects if proj_id is None or p.get("proj_id") == proj_id), None)
    if proj is None:
        raise ScheduleError(f"proj_id {proj_id} is not in the XER.")
    pid = proj.get("proj_id")
    field_facts = {k: str(v) for k, v in (option_overrides or {}).items() if k.startswith(FIELD_FACT_PREFIX)}
    same = [p for p in projects if p.get("proj_id") == pid]
    if len(same) > 1:  # the same project written twice: every differing field is stated twice
        merged: dict[str, Any] = dict(same[0])
        for p in same[1:]:
            for k, v in p.items():
                if k != "__dup__" and str(merged.get(k, "")) != str(v):
                    merged.setdefault("__dup__", {})[k] = [str(x.get(k, "")) for x in same]
        proj = merged
    _resolve_duplicate_fields(Path(path).name, "PROJECT", "proj_id", [proj], field_facts,
                              ("plan_start_date", "last_recalc_date", "plan_end_date", "clndr_id"))
    opts = dict(next((o for o in t.get("SCHEDOPTIONS", []) if o.get("proj_id") == pid), {}))
    opts.update({k: str(v) for k, v in (option_overrides or {}).items() if not k.startswith(FIELD_FACT_PREFIX)})
    missing = [k for k in SCHED_OPTION_KEYS if not opts.get(k)]
    if missing:
        raise MissingOptions(missing)
    cals = build_calendars(t, field_facts)
    proj_tasks = [r for r in t.get("TASK", []) if r.get("proj_id") == pid]
    _apply_field_facts(proj_tasks, "TASK", "task_code", field_facts)
    _resolve_duplicate_fields(Path(path).name, "TASK", "task_code", proj_tasks, field_facts, None)
    _require_fields("TASK", proj_tasks, _REQUIRED_TASK_FIELDS, "task_code")
    acts: dict[str, Activity] = {}
    for r in t.get("TASK", []):
        if r.get("proj_id") != pid:
            continue
        cal = cals.get(str(r.get("clndr_id")))  # never falls back to another calendar
        if cal is None:
            raise EngineerDecision(
                f"[CALENDAR_MISSING] Activity {r.get('task_code')} references calendar {r.get('clndr_id')}, which is "
                "not in the XER (a global/resource calendar was not exported).",
                field=f"xer_field_values.CALENDAR:{r.get('clndr_id')}:clndr_data",
                en=(f"Activity {r.get('task_code')} uses calendar {r.get('clndr_id')}, which the export does not contain. "
                    "A) Supply a P6 export that includes this calendar  B) Confirm its working pattern from the native "
                    "schedule  C) Stop the analysis on this programme"),
                ar=(f"النشاط {r.get('task_code')} يستخدم التقويم {r.get('clndr_id')} غير الموجود في الملف. "
                    "أ) تصدير يتضمن التقويم  ب) تأكيد نمط العمل من البرنامج الأصلي  ج) إيقاف التحليل"),
                options=[{"value": "FRESH_EXPORT"}, {"value": "ENGINEER_CONFIRMED_CLNDR_DATA"}, {"value": "STOP"}])
        require_readable(cal, Path(path).name)
        a = Activity(
            task_id=r["task_id"], code=r.get("task_code", ""), name=r.get("task_name", ""), cal=cal,
            task_type=r["task_type"], status=r["status_code"],
            remaining_min=_hours_to_min(r.get("remain_drtn_hr_cnt")),
            original_min=_hours_to_min(r.get("target_drtn_hr_cnt")),
            act_start=parse_dt(r.get("act_start_date")), act_end=parse_dt(r.get("act_end_date")),
            cstr_type=r.get("cstr_type", ""), cstr_date=parse_dt(r.get("cstr_date")),
        )
        a.p6 = {k: r.get(k, "") for k in ("early_start_date", "early_end_date", "late_start_date", "late_end_date",
                                           "total_float_hr_cnt", "free_float_hr_cnt", "driving_path_flag")}
        acts[a.task_id] = a
    links = []
    proj_preds = [p for p in t.get("TASKPRED", []) if p.get("task_id") in acts and p.get("pred_task_id") in acts]
    _apply_field_facts(proj_preds, "TASKPRED", "task_pred_id", field_facts)
    _resolve_duplicate_fields(Path(path).name, "TASKPRED", "task_pred_id", proj_preds, field_facts, None)
    _require_fields("TASKPRED", proj_preds, _REQUIRED_PRED_FIELDS, "task_pred_id")
    for p in t.get("TASKPRED", []):
        if p.get("task_id") in acts and p.get("pred_task_id") in acts:
            links.append(Link(p["pred_task_id"], p["task_id"], p["pred_type"].replace("PR_", ""),
                              _hours_to_min(p.get("lag_hr_cnt"))))
    dd = parse_dt(proj.get("last_recalc_date"))
    if dd is None:
        raise EngineerDecision("[DATA_DATE_REQUIRED] The XER PROJECT row has no data date (last_recalc_date); the "
                               "planned start is not a data date. State the data date from the update's report.",
                               field="facts.data_date",
                               en="The programme states no data date. What is the data date of this update (from its "
                                  "progress report)?",
                               ar="البرنامج لا يذكر تاريخ البيانات. ما تاريخ البيانات لهذا التحديث (من تقرير التقدم)؟")
    _check_progress_semantics(t, opts, acts)
    return Network(proj, opts, cals, acts, links, dd, parse_dt(proj.get("plan_start_date")),
                   parse_dt(proj.get("plan_end_date")) if opts["sched_use_project_end_date_for_float"] == "Y" else None)


def _lag_cal(net: Network, pred: Activity, succ: Activity) -> WorkCalendar:
    mode = net.options["sched_calendar_on_relationship_lag"]
    if mode == "rcal_Successor":
        return succ.cal
    if mode == "rcal_24Hour":
        return WorkCalendar.continuous()
    if mode == "rcal_ProjDefault":
        cal = net.calendars.get(str(net.project.get("clndr_id")))
        if cal is None:
            raise ScheduleError("rcal_ProjDefault lag calendar: the project default calendar is not in the XER.")
        return require_readable(cal)
    if mode == "rcal_Predecessor":
        return pred.cal
    raise ScheduleError(f"Unknown lag-calendar option {mode!r}.")


def _ss_from(net: Network, p: Activity, lc: WorkCalendar, lag_min: int) -> datetime:
    """Start-to-start requirement from predecessor p (retained logic)."""
    if p.act_start is None:
        return lc.add(p.es, lag_min)
    if p.status == "TK_Complete":
        req = lc.add(p.act_start, lag_min)
        return max(req, p.es) if p.task_id in net.driven_complete else req
    # Started predecessor: the lag counts from its actual start; its remaining work still precedes ours.
    return max(p.es, lc.add(p.act_start, lag_min))


def _fin_from(net: Network, p: Activity, lc: WorkCalendar, lag_min: int) -> datetime:
    """Finish-based requirement (FS / FF) from predecessor p."""
    if p.status == "TK_Complete" and p.act_end is not None:
        req = lc.add(p.act_end, lag_min)
        return max(req, p.ef) if p.task_id in net.driven_complete else req
    return lc.add(p.ef, lag_min)


def _loe_start(net: Network, a: Activity, start_floor: datetime) -> datetime:
    """Early start of a level-of-effort activity: the earliest start its start-side predecessors allow."""
    floor = a.cal.next_start(start_floor)
    if a.act_start is not None:  # in progress: P6 reports the remaining early start
        return floor
    starts = []
    for ln in net.links:
        if ln.succ != a.task_id or ln.kind not in ("FS", "SS"):
            continue
        p = net.acts[ln.pred]
        if p.es is None:
            continue
        starts.append(p.ef if ln.kind == "FS" else p.es)
    return max(floor, a.cal.next_start(min(starts))) if starts else floor


def driving_links(net: Network) -> list[Link]:
    """Links that drive dates: none touching level-of-effort / WBS-summary activities (their dates are
    derived afterwards), none between two completed activities (history, not logic)."""
    out = []
    for ln in net.links:
        p, s = net.acts[ln.pred], net.acts[ln.succ]
        if p.is_level_of_effort or s.is_level_of_effort:
            continue
        out.append(ln)
    return out


def topo_order(net: Network, links: list[Link] | None = None) -> list[str]:
    links = driving_links(net) if links is None else links
    succs: dict[str, list[str]] = {k: [] for k in net.acts}
    indeg = {k: 0 for k in net.acts}
    for ln in links:
        succs[ln.pred].append(ln.succ)
        indeg[ln.succ] += 1
    queue = [k for k, v in indeg.items() if v == 0]
    order = []
    while queue:
        k = queue.pop()
        order.append(k)
        for s in succs[k]:
            indeg[s] -= 1
            if indeg[s] == 0:
                queue.append(s)
    if len(order) != len(net.acts):
        loop = [net.acts[k].code for k, v in indeg.items() if v > 0]
        raise EngineerDecision(
            f"[LOGIC_LOOP] Logic loop detected involving: {loop[:10]}" + (f" (+{len(loop) - 10} more)" if len(loop) > 10 else ""),
            field="programme.logic_loop",
            en=(f"The programme logic loops through {len(loop)} activities (first: {', '.join(loop[:5])}); it cannot be "
                "scheduled. A) Supply a corrected export  B) Name the relationship the planner confirms is wrong  C) Stop"),
            ar=(f"منطق البرنامج يدور في حلقة عبر {len(loop)} نشاطًا (أولها {', '.join(loop[:5])}). "
                "أ) تصدير مصحح  ب) تحديد العلاقة الخاطئة بتأكيد المخطط  ج) إيقاف"),
            options=[{"value": "FRESH_EXPORT"}, {"value": "NAME_WRONG_RELATIONSHIP"}, {"value": "STOP"}])
    return order


def schedule(net: Network) -> dict[str, Any]:
    """Run the forward and backward pass in place. Returns a summary."""
    dlinks = driving_links(net)
    full_order = topo_order(net, dlinks)
    order = [k for k in full_order if not net.acts[k].is_level_of_effort]
    preds: dict[str, list[Link]] = {k: [] for k in net.acts}
    succs: dict[str, list[Link]] = {k: [] for k in net.acts}
    for ln in dlinks:
        preds[ln.succ].append(ln)
        succs[ln.pred].append(ln)
    start_floor = max(d for d in (net.data_date, net.project_start) if d is not None)

    # ---- forward pass -------------------------------------------------------------------
    for k in full_order:
        a = net.acts[k]
        cal = a.cal
        if a.is_level_of_effort:
            continue  # derived after the passes from its relationships
        if a.status == "TK_Complete" and a.act_start and a.act_end:
            # Retained logic: completed work has no remaining duration; its early dates sit at the data date
            # unless a still-open predecessor drives them later (out-of-sequence progress).
            t0 = net.data_date
            for ln in preds[k]:
                p = net.acts[ln.pred]
                if p.status == "TK_Complete":
                    # history between completed activities is not logic; a driven one passes its date on
                    if ln.pred in net.driven_complete:
                        t0 = max(t0, p.ef)
                    continue
                lc = _lag_cal(net, p, a)
                if ln.kind in ("FS", "FF"):
                    t0 = max(t0, _fin_from(net, p, lc, ln.lag_min))
                else:
                    t0 = max(t0, _ss_from(net, p, lc, ln.lag_min))
            a.es = a.ef = t0
            if t0 > net.data_date:
                net.driven_complete.add(k)
            continue
        dur = 0 if a.is_start_milestone or a.is_finish_milestone else a.remaining_min
        if a.status == "TK_Active" and a.act_start:
            # P6 reports the remaining early start (not the actual start) as early_start for in-progress work.
            rs = cal.next_start(net.data_date)
            ef_floor_a: datetime | None = None
            for ln in preds[k]:  # retained logic on the remaining work
                p = net.acts[ln.pred]
                lc = _lag_cal(net, p, a)
                if ln.kind == "FS":
                    rs = max(rs, cal.next_start(_fin_from(net, p, lc, ln.lag_min)))
                elif ln.kind == "SS":
                    rs = max(rs, cal.next_start(_ss_from(net, p, lc, ln.lag_min)))
                elif ln.kind == "FF":
                    req = _fin_from(net, p, lc, ln.lag_min)
                    ef_floor_a = req if ef_floor_a is None else max(ef_floor_a, req)
            if ef_floor_a is not None and dur:
                rs = max(rs, cal.next_start(cal.sub(ef_floor_a, dur)))
            a.es = rs
            a.ef = cal.add(rs, dur) if dur else rs
            if ef_floor_a is not None:
                a.ef = max(a.ef, ef_floor_a)
            continue
        es = cal.next_start(start_floor)
        ef_floor: datetime | None = None
        for ln in preds[k]:
            p = net.acts[ln.pred]
            lc = _lag_cal(net, p, a)
            if ln.kind == "FS":
                es = max(es, cal.next_start(_fin_from(net, p, lc, ln.lag_min)))
            elif ln.kind == "SS":
                es = max(es, cal.next_start(_ss_from(net, p, lc, ln.lag_min)))
            elif ln.kind == "FF":
                req = _fin_from(net, p, lc, ln.lag_min)
                ef_floor = req if ef_floor is None else max(ef_floor, req)
            elif ln.kind == "SF":
                req = lc.add(p.es, ln.lag_min)
                ef_floor = req if ef_floor is None else max(ef_floor, req)
        if a.cstr_type in ("CS_MSOA", "CS_MSO", "CS_MANDSTART") and a.cstr_date:
            es = cal.next_start(a.cstr_date) if a.cstr_type == "CS_MANDSTART" else max(es, cal.next_start(a.cstr_date))
        if ef_floor is not None and dur:
            es = max(es, cal.next_start(cal.sub(ef_floor, dur)))
        if a.is_finish_milestone:
            # A finish milestone sits at the finish of its driving predecessor (no roll to next start).
            drivers = [lc_ef for lc_ef in (
                _fin_from(net, net.acts[ln.pred], _lag_cal(net, net.acts[ln.pred], a), ln.lag_min)
                for ln in preds[k] if ln.kind in ("FS", "FF")) ]
            fin = max([*drivers, cal.prev_end(es)])
            if ef_floor is not None:
                fin = max(fin, ef_floor)
            if a.cstr_type in ("CS_MEOA", "CS_MSOA") and a.cstr_date:
                fin = max(fin, a.cstr_date)
            elif a.cstr_type in ("CS_MEO", "CS_MANDFIN", "CS_MSO", "CS_MANDSTART") and a.cstr_date:
                fin = a.cstr_date if a.cstr_type in ("CS_MANDFIN", "CS_MANDSTART") else max(fin, a.cstr_date)
            a.es = a.ef = fin
            continue
        a.es = es
        a.ef = cal.add(es, dur) if dur else es
        if ef_floor is not None and not dur:
            a.ef = max(a.ef, ef_floor)
        if a.cstr_type in ("CS_MEOA", "CS_MEO", "CS_MANDFIN") and a.cstr_date:
            if a.ef < a.cstr_date or a.cstr_type == "CS_MANDFIN":
                a.ef = cal.prev_end(a.cstr_date) if dur else a.cstr_date
                a.es = cal.sub(a.ef, dur) if dur else a.ef

    project_ef = max(a.ef for a in net.acts.values() if a.ef is not None)
    proj_lf = net.must_finish_by if net.must_finish_by is not None else project_ef

    # ---- backward pass ------------------------------------------------------------------
    for k in reversed(order):
        a = net.acts[k]
        cal = a.cal
        dur = 0 if a.is_start_milestone or a.is_finish_milestone else (
            a.remaining_min if a.status != "TK_Complete" else 0)
        lf = cal.prev_end(proj_lf)
        ls_cap: datetime | None = None
        for ln in succs[k]:
            s = net.acts[ln.succ]
            lc = _lag_cal(net, a, s)
            if ln.kind == "FS":
                lf = min(lf, cal.prev_end(lc.sub(s.ls, ln.lag_min)))
            elif ln.kind == "FF":
                lf = min(lf, cal.prev_end(lc.sub(s.lf, ln.lag_min)))
            elif ln.kind == "SS":
                # a started predecessor's lag ran from its actual start; only its remaining start binds
                req = s.ls if a.act_start is not None else lc.sub(s.ls, ln.lag_min)
                ls_cap = req if ls_cap is None else min(ls_cap, req)
            elif ln.kind == "SF":
                req = lc.sub(s.lf, ln.lag_min)
                ls_cap = req if ls_cap is None else min(ls_cap, req)
        if a.cstr_type in ("CS_MEOB", "CS_MEO", "CS_MANDFIN") and a.cstr_date:
            lf = min(lf, cal.prev_end(a.cstr_date))
        if ls_cap is not None and dur:
            lf = min(lf, cal.prev_end(cal.add(ls_cap, dur)))
        if a.is_start_milestone:
            ls = cal.next_start(lf) if not ls_cap else min(cal.next_start(lf), cal.next_start(ls_cap))
            # a start milestone is late-scheduled at the late start of what it drives
            starts = [(_lag_cal(net, a, net.acts[ln.succ]).sub(net.acts[ln.succ].ls, ln.lag_min)) for ln in succs[k] if ln.kind in ("FS", "SS")]
            if starts:
                ls = min(starts)
            a.ls = a.lf = ls
        else:
            if ls_cap is not None and not dur:
                lf = min(lf, ls_cap)
            a.lf = lf
            a.ls = cal.sub(lf, dur) if dur else lf
        if a.cstr_type in ("CS_MSOB", "CS_MSO", "CS_MANDSTART") and a.cstr_date and dur:
            if a.ls > a.cstr_date:
                a.ls = cal.next_start(a.cstr_date)
                a.lf = cal.add(a.ls, dur)

    # ---- as-late-as-possible: consume free float only (successors' early dates are not moved) -----
    for k in reversed(order):
        a = net.acts[k]
        if a.cstr_type != "CS_ALAP" or a.status == "TK_Complete" or a.act_start is not None:
            continue
        cal = a.cal
        dur = 0 if a.is_start_milestone or a.is_finish_milestone else a.remaining_min
        ef_max = a.lf
        for ln in succs[k]:
            s = net.acts[ln.succ]
            lc = _lag_cal(net, a, s)
            if ln.kind == "FS":
                ef_max = min(ef_max, lc.sub(s.es, ln.lag_min))
            elif ln.kind == "FF":
                ef_max = min(ef_max, lc.sub(s.ef, ln.lag_min))
            elif ln.kind == "SS":
                ef_max = min(ef_max, cal.add(lc.sub(s.es, ln.lag_min), dur) if dur else lc.sub(s.es, ln.lag_min))
            elif ln.kind == "SF":
                ef_max = min(ef_max, cal.add(lc.sub(s.ef, ln.lag_min), dur) if dur else lc.sub(s.ef, ln.lag_min))
        if ef_max > a.ef:
            a.ef = cal.prev_end(ef_max) if dur else ef_max
            a.es = cal.sub(a.ef, dur) if dur else a.ef

    # ---- level of effort: start from its start-side relationships, finish from its finish-side ones -----
    loe_ids = [k for k in net.acts if net.acts[k].is_level_of_effort]
    loe_set = set(loe_ids)
    loe_links = [ln for ln in net.links if ln.pred in loe_set and ln.succ in loe_set]
    loe_order = [k for k in topo_order(Network(net.project, net.options, net.calendars,
                                                {k: net.acts[k] for k in loe_ids}, loe_links, net.data_date,
                                                net.project_start, net.must_finish_by), loe_links)]
    for k in loe_order:
        a = net.acts[k]
        if a.status == "TK_Complete" and a.act_start and a.act_end:
            a.es = a.ef = a.ls = a.lf = net.data_date
            continue
        starts, ends, lstarts, lends = [], [], [], []
        for ln in net.links:
            if ln.succ == a.task_id and (not net.acts[ln.pred].is_level_of_effort or net.acts[ln.pred].es is not None):
                p = net.acts[ln.pred]
                if ln.kind == "FS":
                    starts.append(p.ef)
                    lstarts.append(p.lf)
                elif ln.kind == "SS":
                    starts.append(p.es)
                    lstarts.append(p.ls)
                elif ln.kind == "FF":
                    ends.append(p.ef)
                    lends.append(p.lf)
            if ln.pred == a.task_id and not net.acts[ln.succ].is_level_of_effort:
                q = net.acts[ln.succ]
                if ln.kind == "FS":
                    ends.append(q.es)
                    lends.append(q.ls)
                elif ln.kind == "FF":
                    ends.append(q.ef)
                    lends.append(q.lf)
                elif ln.kind == "SS":
                    starts.append(q.es)
                    lstarts.append(q.ls)
        a.es = _loe_start(net, a, start_floor)
        a.ef = a.cal.prev_end(max(ends)) if ends else a.es
        a.ef = max(a.ef, a.es)
        if a.act_start is not None:
            a.ls = a.cal.next_start(a.act_start)  # P6 keeps an in-progress LOE's late start at its actual start
        else:
            a.ls = a.cal.next_start(min(lstarts)) if lstarts else a.es
        a.lf = a.cal.prev_end(max(lends)) if lends else a.ef
        if a.act_start is None:
            # an LOE never starts later than it must finish, nor later than a start-to-start successor's late start
            ss_succ = [net.acts[ln.succ].ls for ln in net.links if ln.pred == a.task_id and ln.kind == "SS"
                       and net.acts[ln.succ].ls is not None]
            a.ls = min([a.ls, a.lf, *ss_succ])

    ftype = net.options["sched_float_type"]
    for a in net.acts.values():
        if a.status == "TK_Complete":
            a.total_float_min = None
            continue
        ff = a.cal.work_between(a.ef, a.lf)
        sf = a.cal.work_between(a.es, a.ls)
        a.total_float_min = ff if ftype == "FT_FF" else sf if ftype == "FT_SF" else min(ff, sf)
    return {"project_early_finish": fmt_dt(project_ef), "late_finish_basis": fmt_dt(proj_lf),
            "activities": len(net.acts), "relationships": len(net.links),
            "float_type": ftype, "lag_calendar": net.options["sched_calendar_on_relationship_lag"],
            "data_date": fmt_dt(net.data_date)}


def compare_with_p6(net: Network) -> dict[str, Any]:
    """Compare engine dates/float against the values P6 stored in the XER (independent oracle)."""
    fields = (("es", "early_start_date"), ("ef", "early_end_date"), ("ls", "late_start_date"), ("lf", "late_end_date"))
    checked = 0
    mism: list[dict[str, Any]] = []
    per_field = {f: 0 for f, _ in fields}
    per_field["total_float"] = 0
    equivalent = 0
    for a in net.acts.values():
        if a.status == "TK_Complete":
            continue
        row_bad = {}
        for f, col in fields:
            p6v = a.p6.get(col, "")
            if not p6v:
                continue
            checked += 1
            if getattr(a, f) != parse_dt(p6v):
                gap = a.cal.work_between(getattr(a, f), parse_dt(p6v))
                if gap == 0:
                    # same working instant shown differently (e.g. 17:00 vs next day 07:00)
                    equivalent += 1
                    continue
                per_field[f] += 1
                row_bad[f] = {"engine": fmt_dt(getattr(a, f)), "p6": p6v, "working_minutes_apart": gap}
        tf = a.p6.get("total_float_hr_cnt", "")
        if tf != "" and a.total_float_min is not None:
            checked += 1
            if abs(float(tf) * 60 - a.total_float_min) > 0.5:
                per_field["total_float"] += 1
                row_bad["total_float_hr"] = {"engine": a.total_float_min / 60, "p6": float(tf)}
        if row_bad:
            mism.append({"code": a.code, "name": a.name[:60], **row_bad})
    return {"values_checked": checked, "mismatched_values": sum(per_field.values()), "mismatch_by_field": per_field,
            "same_working_instant_different_clock_label": equivalent,
            "activities_with_mismatch": len(mism), "sample_mismatches": mism[:25]}


def critical_path(net: Network, float_threshold_min: int) -> list[str]:
    acts = [a for a in net.acts.values() if a.total_float_min is not None and a.total_float_min <= float_threshold_min]
    return [a.code for a in sorted(acts, key=lambda x: (x.es, x.ef))]
