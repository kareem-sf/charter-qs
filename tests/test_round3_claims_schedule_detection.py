"""Round-03 (C2) regressions: claims engines and schedule probes detect, stop and ask by themselves.

Each test locks a behaviour first proven on a real file (see evals/agentic/rounds/round-03/C2.md):
- P6 calendars whose work periods are stored finish-first ("f|16:00|s|08:00", harbour.xer) read exactly; an
  unreadable calendar an activity uses (dackar.xer) is one question naming the calendar;
- every claims-engine stop that needs a decision is a NEEDS_ENGINEER envelope with an impact tag;
- a notice period written "three (5)" (KESRA standard tender p. 92) is a DOCUMENT_CONFLICT asked first;
- MS Project resources, data date before start, calendars vs MinutesPerDay / MinutesPerWeek and summary-task links;
- two updates of one programme: changed actuals, logic and calendars, and the later file's self-consistency.
"""

from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent
TIA = "claims/skills/delay-analysis-tia/scripts/run_delay_analysis.py"
QUANTUM = "claims/skills/delay-quantum/scripts/compute_delay_quantum.py"
NOTICE = "claims/skills/notice-time-bar-tracker/scripts/track_notice_time_bars.py"
HEALTH = "contractor/skills/tender-brief/scripts/audit_schedule_health.py"

sys.path.insert(0, str(REPO_ROOT / "claims" / "skills" / "delay-analysis-tia" / "scripts"))
import qs_cpm_engine as cpm  # noqa: E402
import qs_schedule_engine as se  # noqa: E402

sys.path.insert(0, str(REPO_ROOT / "claims" / "skills" / "notice-time-bar-tracker" / "scripts"))
import track_notice_time_bars as ntb  # noqa: E402


def _cli(rel: str, args: list[str], expect_code: int = 0) -> subprocess.CompletedProcess[str]:
    proc = subprocess.run([sys.executable, str(REPO_ROOT / rel), *args], capture_output=True, text=True,
                          encoding="utf-8", errors="replace")
    assert proc.returncode == expect_code, f"{rel} exited {proc.returncode}\nSTDOUT: {proc.stdout}\nSTDERR: {proc.stderr}"
    return proc


def _json(tmp: Path, name: str, data: object) -> Path:
    p = tmp / name
    p.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    return p


def _eng(v: object, q: str = "confirmed?") -> dict:
    return {"value": v, "source": {"type": "engineer", "question": q, "answer": str(v), "confirmed_at": "2026-12-06T10:00:00Z"}}


def _doc(v: object, loc: str, file: str = "Contract.pdf", quote: str | None = None) -> dict:
    src = {"type": "document", "file": file, "locator": loc}
    if quote:
        src["quote"] = quote
    return {"value": v, "source": src}


# ------------------------------------------------------------------------------------------------------------------
# A small P6-shaped XER whose calendar order is a parameter
# ------------------------------------------------------------------------------------------------------------------
def _cal(order: str, truncated: bool = False) -> str:
    def per(a: str, b: str) -> str:
        return f"s|{a}|f|{b}" if order == "sf" else f"f|{b}|s|{a}"
    day = lambda n, w: f"(0||{n}()(" + (f"(0||0({per('08:00', '12:00')})())(0||1({per('13:00', '17:00')})())" if w else "") + "))"
    blob = "(0||CalendarData()((0||DaysOfWeek()(" + "".join(day(n, 2 <= n <= 6) for n in range(1, 8)) + \
           "))(0||Exceptions()((0||0(d|46031)())))))"
    return blob[:60] if truncated else blob


def _xer(path: Path, order: str = "sf", truncated: bool = False, data_date: str = "2026-01-05 08:00",
         act_start: str = "", act_end: str = "", status: str = "TK_NotStart", extra_link: bool = False,
         lag2: int = 0) -> Path:
    lines = ["ERMHDR\t8.0",
             "%T\tPROJECT", "%F\tproj_id\tproj_short_name\tclndr_id\tlast_recalc_date\tplan_start_date\tplan_end_date",
             f"%R\t1\tFIX\t9\t{data_date}\t2026-01-05 08:00\t",
             "%T\tCALENDAR", "%F\tclndr_id\tclndr_name\tday_hr_cnt\tweek_hr_cnt\tclndr_data",
             f"%R\t9\tMon-Fri 8h\t8\t40\t{_cal(order, truncated)}",
             "%T\tSCHEDOPTIONS",
             "%F\tproj_id\tsched_calendar_on_relationship_lag\tsched_float_type\tsched_use_project_end_date_for_float"
             "\tsched_retained_logic\tsched_progress_override\tsched_lag_early_start_flag",
             "%R\t1\trcal_Predecessor\tFT_FF\tN\tY\tN\tY",
             "%T\tTASK",
             "%F\ttask_id\tproj_id\tclndr_id\ttask_code\ttask_name\ttask_type\tstatus_code\tremain_drtn_hr_cnt"
             "\ttarget_drtn_hr_cnt\tact_start_date\tact_end_date\tearly_start_date\tearly_end_date\tlate_start_date"
             "\tlate_end_date\ttotal_float_hr_cnt\trestart_date\treend_date",
             f"%R\t1\t1\t9\tA\tStart\tTT_Mile\t{status}\t0\t0\t{act_start}\t{act_end}\t2026-01-05 08:00\t2026-01-05 08:00"
             "\t2026-01-05 08:00\t2026-01-05 08:00\t0\t2026-01-05 08:00\t2026-01-05 08:00",
             "%R\t2\t1\t9\tB\tWork\tTT_Task\tTK_NotStart\t16\t16\t\t\t2026-01-05 08:00\t2026-01-06 17:00"
             "\t2026-01-05 08:00\t2026-01-06 17:00\t0\t2026-01-05 08:00\t2026-01-06 17:00",
             "%R\t3\t1\t9\tC\tFinish\tTT_FinMile\tTK_NotStart\t0\t0\t\t\t2026-01-06 17:00\t2026-01-06 17:00"
             "\t2026-01-06 17:00\t2026-01-06 17:00\t0\t2026-01-06 17:00\t2026-01-06 17:00",
             "%T\tTASKPRED", "%F\ttask_pred_id\ttask_id\tpred_task_id\tproj_id\tpred_proj_id\tpred_type\tlag_hr_cnt",
             f"%R\t1\t2\t1\t1\t1\tPR_FS\t0", f"%R\t2\t3\t2\t1\t1\tPR_FS\t{lag2}"]
    if extra_link:
        lines.append("%R\t3\t3\t1\t1\t1\tPR_FS\t0")
    lines.append("%E")
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return path


def test_finish_first_calendar_pairs_read_like_start_first(tmp_path: Path) -> None:
    a = cpm.load_network(_xer(tmp_path / "sf.xer", "sf"))
    b = cpm.load_network(_xer(tmp_path / "fs.xer", "fs"))
    assert a.calendars["9"].week == b.calendars["9"].week
    assert b.calendars["9"].week[1] == [(480, 720), (780, 1020)] and not b.calendars["9"].problems
    cpm.schedule(b)
    assert cpm.compare_with_p6(b)["mismatched_values"] == 0


def test_unreadable_calendar_in_use_is_one_question_naming_it(tmp_path: Path) -> None:
    xer = _xer(tmp_path / "bad.xer", truncated=True)
    env = json.loads(_cli(TIA, ["--xer", str(xer), "--probe"], 3).stdout)
    q = env["ask_now"]
    assert q["field"] == "xer_field_values.CALENDAR:9:clndr_data" and q["impact"] == "DECISIVE"
    assert "Mon-Fri 8h" in q["question_en"] and "truncated" in q["question_en"]
    # The Engineer confirms the native calendar text for that calendar only: the programme then reproduces P6.
    net = cpm.load_network(xer, option_overrides={"xer_field:CALENDAR:9:clndr_data": _cal("sf")})
    cpm.schedule(net)
    assert cpm.compare_with_p6(net)["mismatched_values"] == 0


def test_tia_stops_are_envelopes_never_bare_messages(tmp_path: Path) -> None:
    xer = _xer(tmp_path / "p.xer")
    contract = {"facts": {"analysis_method": _eng("TIA_PROSPECTIVE"), "key_activity_code": _doc("ZZZ", "TASK"),
                          "critical_float_threshold_hours": _eng(0), "delay_reporting": {
                              "decimals": _eng(2), "rounding_mode": _eng("ROUND_HALF_UP")}},
                "fragnets": [{"event_id": "E1", "source": _doc("x", "Letter 1")["source"],
                              "activities": [{"code": "F1", "calendar_id": _eng("9"), "duration_hours": _eng(8)}],
                              "links": [{"pred": "B", "succ": "F1", "type": _eng("FS"), "lag_hours": _eng(0)}]}]}
    env = json.loads(_cli(TIA, ["--xer", str(xer), "--contract-json", str(_json(tmp_path, "c.json", contract)),
                                "--out-xlsx", str(tmp_path / "o.xlsx")], 3).stdout)
    assert env["status"] == "NEEDS_ENGINEER" and env["ask_now"]["field"] == "facts.key_activity_code"
    assert {o["value"] for o in env["ask_now"]["options"]} == {"C"}  # the open finish, cited to the file
    contract["facts"].pop("analysis_method")
    env = json.loads(_cli(TIA, ["--xer", str(xer), "--contract-json", str(_json(tmp_path, "c2.json", contract))], 3).stdout)
    assert env["ask_now"]["field"] == "facts.analysis_method" and env["ask_now"]["impact"] == "DECISIVE"


def _quantum(round_value: object) -> dict:
    inp = lambda v: _doc(v, "Page 6", "overhead.pdf")
    return {"currency": inp("USD"), "currency_decimals": _eng(2),
            "methods": [{"method": "M", "formula_source": inp("M"), "result_step": inp("r"),
                         "inputs": {"a": inp("10"), "b": inp("4")},
                         "steps": [{"name": "r", "op": "div", "args": ["a", "b"], "round": round_value}]}]}


def test_quantum_rounding_is_presentation_and_result_step_is_decisive(tmp_path: Path) -> None:
    cfg = _quantum(None)
    cfg["methods"][0]["steps"][0].pop("round")
    cfg["methods"][0].pop("result_step")
    env = json.loads(_cli(QUANTUM, ["--config-json", str(_json(tmp_path, "q.json", cfg)), "--out", str(tmp_path / "q.xlsx")], 3).stdout)
    impacts = {m["field"]: m["question"]["impact"] for m in env["missing"]}
    assert impacts == {"methods[M].steps.r.round": "PRESENTATION", "methods[M].result_step": "DECISIVE"}
    assert env["ask_now"]["field"] == "methods[M].result_step"  # the decisive question first, rounding last
    bad = _quantum(_eng({"decimals": 2}))  # malformed rounding: an envelope, not a bare gate message
    env = json.loads(_cli(QUANTUM, ["--config-json", str(_json(tmp_path, "b.json", bad)), "--out", str(tmp_path / "b.xlsx")], 3).stdout)
    assert env["status"] == "NEEDS_ENGINEER" and env["ask_now"]["impact"] == "PRESENTATION"


# ------------------------------------------------------------------------------------------------------------------
# Notice periods stated two ways
# ------------------------------------------------------------------------------------------------------------------
def test_number_words_and_figures() -> None:
    assert ntb.words_to_int("Three Hundred and Thirty-Five".split()) == 335
    assert ntb.words_to_int("ثمانية وعشرين".split()) == 28
    r = ntb.word_figure_readings("must be made within three (5) Business Days; tender valid Three Hundred and "
                                 "Thirty-Five (335) days; within twenty-eight (28) days")
    assert [(x["words_value"], x["figure"], x["agree"]) for x in r] == [(3, 5, False), (335, 335, True), (28, 28, True)]


def _ncfg(period: dict, statements: list | None = None, drop_unit: bool = False) -> dict:
    rule = {"rule_id": "20.1", "trigger": "awareness_date", "period": period,
            "unit": _doc("CALENDAR_DAYS", "Page 40, 20.1"), "condition_precedent": _doc(True, "Page 40, 20.1"),
            "day_count": _eng("TRIGGER_DAY_EXCLUDED"), "rollover": _eng("NO_ROLLOVER"), "applies_to_events": _eng("ALL")}
    if statements:
        rule["period_statements"] = statements
    if drop_unit:
        rule.pop("unit")
    return {"as_of_date": _eng("2026-02-01"), "rules": [rule],
            "events": [{"event_id": "E1", "dates": {"awareness_date": _eng("2026-01-08")}}],
            "submissions": [{"event_id": "E1", "rule_id": "20.1", "date": _eng("NOT_SUBMITTED")}]}


def test_word_figure_disagreement_is_a_document_conflict_asked_first(tmp_path: Path) -> None:
    period = _doc(5, "Page 40, 20.1", quote="the Contractor shall give notice within five (10) days after")
    env = json.loads(_cli(NOTICE, ["--config-json", str(_json(tmp_path, "n.json", _ncfg(period, drop_unit=True))),
                                   "--out", str(tmp_path / "n.xlsx")], 3).stdout)
    q = env["ask_now"]
    assert q["field"] == "rules[20.1].period" and env["missing_count"] == 2
    assert sorted(o["value"] for o in q["options"]) == [5, 10]
    assert all(o["source"]["type"] == "document" for o in q["options"])
    # The Engineer's decision (e.g. the precedence clause or a formal correction) resolves it; the run proceeds.
    cfg = _ncfg(_eng(10, "Which period governs clause 20.1?"),
                statements=[_doc(5, "Page 40, 20.1", quote="within five (10) days")])
    res = json.loads(_cli(NOTICE, ["--config-json", str(_json(tmp_path, "r.json", cfg)), "--out", str(tmp_path / "r.xlsx")]).stdout)
    assert res["rows"][0]["deadline"] == "2026-01-18"


def test_same_clause_stated_twice_with_different_periods(tmp_path: Path) -> None:
    cfg = _ncfg(_doc(28, "Page 40, GC 20.1"), statements=[_doc(14, "Page 3, PC 20.1", "Particular_Conditions.pdf")])
    env = json.loads(_cli(NOTICE, ["--config-json", str(_json(tmp_path, "n.json", cfg)), "--out", str(tmp_path / "n.xlsx")], 3).stdout)
    assert env["ask_now"]["field"] == "rules[20.1].period"
    assert sorted(o["value"] for o in env["ask_now"]["options"]) == [14, 28]


def test_scan_text_lists_mismatches_and_clauses_with_two_periods(tmp_path: Path) -> None:
    txt = tmp_path / "c.txt"
    txt.write_text("20.1 Notice\nwithin twenty-eight (28) days of awareness.\f20.1 Notice (as amended)\nwithin fourteen "
                   "(14) days.\n21.3 Debriefing\nb) a request within three (5) Business Days.", encoding="utf-8")
    res = json.loads(_cli(NOTICE, ["--scan-text", str(txt), "--clause-pattern", r"^\d+\.\d+"]).stdout)[0]
    assert [(m["words_value"], m["figure"], m["clause"]) for m in res["word_figure_mismatches"]] == [(3, 5, "21.3")]
    assert res["clauses_stating_several_periods"] == {"20.1": [14, 28]}


# ------------------------------------------------------------------------------------------------------------------
# MS Project probe
# ------------------------------------------------------------------------------------------------------------------
_NS = "http://schemas.microsoft.com/project"


def _msp(path: Path, status_date: str = "2026-01-02T17:00:00", sat_working: bool = False, assigned: str = "1") -> Path:
    day = lambda n, w: (f"<WeekDay><DayType>{n}</DayType><DayWorking>{1 if w else 0}</DayWorking>"
                        + ("<WorkingTimes><WorkingTime><FromTime>08:00:00</FromTime><ToTime>12:00:00</ToTime></WorkingTime>"
                           "<WorkingTime><FromTime>13:00:00</FromTime><ToTime>17:00:00</ToTime></WorkingTime></WorkingTimes>"
                           if w else "") + "</WeekDay>")
    days = "".join(day(n, 2 <= n <= 6 or (n == 7 and sat_working)) for n in range(1, 8))
    task = lambda uid, name, summ, preds="": (
        f"<Task><UID>{uid}</UID><ID>{uid}</ID><Name>{name}</Name><Summary>{summ}</Summary><Milestone>0</Milestone>"
        "<Duration>PT16H0M0S</Duration><Start>2026-01-05T08:00:00</Start><Finish>2026-01-06T17:00:00</Finish>"
        f"<PercentComplete>0</PercentComplete><TotalSlack>0</TotalSlack>{preds}</Task>")
    link = lambda p: f"<PredecessorLink><PredecessorUID>{p}</PredecessorUID><Type>1</Type><LinkLag>0</LinkLag></PredecessorLink>"
    xml = (f'<?xml version="1.0"?><Project xmlns="{_NS}"><Name>P</Name><StartDate>2026-01-05T08:00:00</StartDate>'
           f"<StatusDate>{status_date}</StatusDate><CalendarUID>1</CalendarUID><MinutesPerDay>480</MinutesPerDay>"
           f"<MinutesPerWeek>2400</MinutesPerWeek><Calendars><Calendar><UID>1</UID><Name>Std</Name>"
           f"<IsBaseCalendar>1</IsBaseCalendar><WeekDays>{days}</WeekDays></Calendar></Calendars><Tasks>"
           + task(1, "Phase", 1) + task(2, "Dig", 0) + task(3, "Pour", 0, link(1) + link(2)) + task(4, "Cure", 0, link(3))
           + "</Tasks><Resources><Resource><UID>0</UID></Resource><Resource><UID>1</UID><Name>Crew</Name></Resource></Resources>"
           f"<Assignments><Assignment><TaskUID>2</TaskUID><ResourceUID>{assigned}</ResourceUID></Assignment>"
           "<Assignment><TaskUID>3</TaskUID><ResourceUID>-65535</ResourceUID></Assignment></Assignments></Project>")
    path.write_text(xml, encoding="utf-8")
    return path


def test_msp_probe_counts_resources_and_flags_dates_calendars_and_summary_links(tmp_path: Path) -> None:
    p = se.parse_msp_xml_file(_msp(tmp_path / "a.xml", sat_working=True))
    m = p["dcma_14_health"]
    assert m["missing_resources_count"] == 2 and p["missing_resource_activities"] == ["A-3", "A-4"]
    assert m["data_date_before_project_start"]["project_start"] == "2026-01-05 08:00"
    assert m["calendar_conflicts_count"] == 1
    wk = p["work_calendars"][0]["conversion_conflicts"][0]
    assert wk["kind"] == "WEEK_LENGTH" and wk["pattern_minutes"] == 2880 and wk["stated_minutes"] == "2400"
    assert p["summary_task_links"] == [{"pred": "A-1", "succ": "A-3", "type": "PR_FS", "summary_end": "predecessor"}]


def test_xer_day_length_conflict_is_asked_with_both_cited_values(tmp_path: Path) -> None:
    xer = _xer(tmp_path / "c.xer")
    xer.write_text(xer.read_text(encoding="utf-8").replace("Mon-Fri 8h\t8\t40", "Mon-Fri 8h\t10\t40"), encoding="utf-8")
    parsed = se.parse_xer_file(xer)
    cal = parsed["calendars"][0]
    assert cal["hours_per_day"] is None and cal["conversion_conflicts"][0]["kind"] == "DAY_LENGTH"
    from qs_eitl import NeedsEngineer
    cfg = {"assessment_standard": _eng("DCMA")}
    with pytest.raises(NeedsEngineer) as ei:
        se.assess_schedule_quality(parsed, cfg)
    q = next(x for x in ei.value.missing if x["field"] == "calendar_hours_per_day.9")["question"]
    assert sorted(o["value"] for o in q["options"]) == ["10", "8"]
    import qs_eitl
    assert qs_eitl._ask_order(ei.value.missing)[0]["field"] == "calendar_hours_per_day.9"  # conflict first


# ------------------------------------------------------------------------------------------------------------------
# Two updates of one programme
# ------------------------------------------------------------------------------------------------------------------
def test_compare_updates_reports_rewritten_actuals_logic_and_self_consistency(tmp_path: Path) -> None:
    a = _xer(tmp_path / "u1.xer", act_start="2026-01-05 08:00", act_end="2026-01-05 08:00", status="TK_Complete",
             data_date="2026-01-05 08:00")
    b = _xer(tmp_path / "u2.xer", act_start="2026-01-02 08:00", act_end="2026-01-05 08:00", status="TK_Complete",
             data_date="2026-01-12 08:00", extra_link=True, lag2=8)
    d = se.compare_schedule_updates(a, b)
    assert d["data_dates_in_order"] is True
    assert d["recorded_actuals_changed"] == [{"activity": "A", "field": "actual_start", "kind": "RECORDED_ACTUAL_REWRITTEN",
                                              "earlier": "2026-01-05 08:00", "later": "2026-01-02 08:00"}]
    assert d["logic_changes"]["added"] == [{"pred": "A", "succ": "C", "type": "PR_FS", "lag_hours": "0"}]
    assert d["logic_changes"]["lag_changed"] == [{"pred": "B", "succ": "C", "type": "PR_FS", "earlier": "0", "later": "8"}]
    # The later file's stored dates were not rescheduled after the lag was added: C starts before B finishes + lag
    # is not visible to a necessary-condition check, but the CPM comparison in the claims runner reports it.
    out = json.loads(_cli(TIA, ["--compare-updates", "--xer", str(b), "--xer", str(a)]).stdout)
    w = out["windows"][0]
    assert w["earlier"]["file"] == "u1.xer" and w["earlier"]["cpm_reproduction"]["reproduces_own_stored_dates"]
    assert not w["later"]["cpm_reproduction"]["reproduces_own_stored_dates"]
    assert any("does not reproduce" in f for f in out["flags"])
    hb = json.loads(_cli(HEALTH, ["--schedule", str(b), "--compare-with", str(a)]).stdout)
    assert hb["summary"]["relationships_added"] == 1
