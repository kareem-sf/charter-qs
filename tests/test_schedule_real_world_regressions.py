"""Schedule-engine regressions distilled from real P6 / MS Project files (agentic round 01, A2).

Every fixture below is synthetic and tiny, but each one reproduces a defect that was found by grading the
engine against an independent oracle (own XER/MSPDI reader + MPXJ CPM recompute) on public schedules:
  * secondary / SNLT / FNLT constraints were not counted as hard constraints,
  * completed activities polluted the DCMA population (missing logic, high float, critical count),
  * calendars without ``day_hr_cnt`` silently fell back to 8 h/day,
  * invalid dates, missing resources and out-of-sequence progress were not measured,
  * dangling orphans were exempted as "the" project start / finish,
  * parallel FS+FF links between the same pair were collapsed in the graph,
  * MS Project TotalSlack / SNLT / percentage lags were ignored and non-MSPDI XML crashed.
"""
from __future__ import annotations

from pathlib import Path

import pytest

from qs_eitl import NeedsEngineer
from qs_schedule_engine import (
    ASSESSMENT_THRESHOLDS,
    assess_schedule_quality,
    parse_msp_xml_file,
    parse_xer_file,
    schedule_to_graph_entities,
)

# Assessment facts are cited from a (fixture) standard document: the engine itself holds no threshold.
_STD = {"type": "document", "file": "Fixture_Schedule_Standard.pdf", "locator": "Table 1"}
_THRESHOLD_VALUES = {
    "high_float_working_days": "44", "high_duration_working_days": "44", "missing_logic_max_pct": "5",
    "leads_max_count": 0, "lags_max_pct": "5", "fs_relationships_min_pct": "90", "hard_constraints_max_pct": "5",
    "high_float_max_pct": "5", "negative_float_max_count": 0, "high_duration_max_pct": "5",
    "invalid_dates_max_count": 0, "missing_resources_max_pct": "0",
}


def _facts(**overrides: object) -> dict:
    cfg = {
        "assessment_standard": {"value": "Fixture schedule standard, edition 1", "source": _STD},
        "definitions": {
            "hard_constraint_types": {"value": ["CS_MSO", "CS_MEO", "CS_MSOB", "CS_MEOB", "CS_MANDSTART", "CS_MANDFIN"],
                                      "source": _STD},
            "zero_duration_task_is_milestone": {"value": False, "source": _STD},
            "exempt_one_open_start_and_one_open_finish": {"value": True, "source": _STD},
        },
        "thresholds": {k: {"value": v, "source": _STD} for k, v in _THRESHOLD_VALUES.items()},
    }
    for path, val in overrides.items():
        head, _, leaf = path.partition("__")
        cfg.setdefault(head, {})[leaf] = val
    return cfg

# 10 h/day Mon-Fri written in the P6 "f|..|s|.." order and no day_hr_cnt column at all.
_TEN_HOUR_CLNDR = (
    "(0||CalendarData()((0||DaysOfWeek()((0||1()())"
    + "".join(f"(0||{d}()((0||0(f|18:00|s|08:00)())))" for d in range(2, 7))
    + "(0||7()())))(0||Exceptions()()))"
)


def _write_xer(path: Path, tasks: list[str], preds: list[str], *, rsrc: list[str] | None = None,
               project_extra: tuple[str, str] = ("", "")) -> Path:
    head_extra, row_extra = project_extra
    rows = [
        "ERMHDR\t19.12\t2026-01-01\tProject\tadmin\tadmin\tdbx\tProject Management\tUSD",
        "%T\tCALENDAR", "%F\tclndr_id\tclndr_name\tclndr_data",
        f"%R\tC10\tTen hour\t{_TEN_HOUR_CLNDR}",
        "%T\tPROJECT", f"%F\tproj_id\tproj_short_name\tlast_recalc_date\tcritical_drtn_hr_cnt{head_extra}",
        f"%R\tP1\tTWR-01\t2026-02-02 08:00\t0{row_extra}",
        "%T\tTASK",
        "%F\ttask_id\tproj_id\twbs_id\tclndr_id\ttask_code\ttask_name\ttask_type\tstatus_code\ttarget_drtn_hr_cnt"
        "\tremain_drtn_hr_cnt\ttotal_float_hr_cnt\trestart_date\treend_date\tact_start_date\tact_end_date"
        "\tcstr_type\tcstr_type2",
        *tasks,
        "%T\tTASKPRED", "%F\ttask_pred_id\ttask_id\tpred_task_id\tpred_type\tlag_hr_cnt",
        *preds,
    ]
    if rsrc is not None:
        rows += ["%T\tTASKRSRC", "%F\ttaskrsrc_id\ttask_id\trsrc_id", *rsrc]
    rows.append("%E")
    path.write_bytes("\r\n".join(rows).encode("utf-8"))
    return path


def _t(tid: str, code: str, ttype: str, status: str, dur_h: int, rem_h: int, tf_h: int, es: str, ef: str,
       as_: str = "", af: str = "", c1: str = "", c2: str = "") -> str:
    return "\t".join(["%R", tid, "P1", "", "C10", code, f"Task {code}", ttype, status, str(dur_h), str(rem_h),
                      str(tf_h), es, ef, as_, af, c1, c2])


def _progressed_schedule(tmp_path: Path, rsrc: list[str] | None = None) -> Path:
    tasks = [
        # Completed work: actual finish AFTER the data date (2026-02-02 08:00) -> invalid actual date.
        _t("T1", "A100", "TT_Mile", "TK_Complete", 0, 0, 0, "2026-01-05 08:00", "2026-01-05 08:00",
           "2026-01-05 08:00", "2026-01-05 08:00"),
        _t("T2", "A110", "TT_Task", "TK_Complete", 50, 0, 900, "2026-01-05 08:00", "2026-01-09 18:00",
           "2026-01-05 08:00", "2026-02-02 17:00"),
        # In progress while its FS predecessor A130 has not finished -> out-of-sequence.
        _t("T3", "A120", "TT_Task", "TK_Active", 500, 460, 0, "2026-02-02 08:00", "2026-03-31 18:00",
           "2026-01-20 08:00"),
        # Not started, with a secondary FNLT and an early start BEFORE the data date -> invalid forecast.
        _t("T4", "A130", "TT_Task", "TK_NotStart", 100, 100, 400, "2026-01-26 08:00", "2026-02-13 18:00",
           c1="CS_MSOA", c2="CS_MEOB"),
        # 50 days of float on a 10 h calendar (500 h): high float. Primary SNLT -> hard constraint.
        _t("T5", "A140", "TT_Task", "TK_NotStart", 40, 40, 500, "2026-02-16 08:00", "2026-02-19 18:00",
           c1="CS_MSOB"),
        _t("T6", "A900", "TT_FinMile", "TK_NotStart", 0, 0, 0, "2026-03-31 18:00", "2026-03-31 18:00"),
        # Dangling orphan: no predecessor, no successor. Must never be exempted as the project start/finish.
        _t("T7", "A999", "TT_Task", "TK_NotStart", 20, 20, 0, "2026-02-03 08:00", "2026-02-04 18:00"),
    ]
    preds = [
        "%R\tL1\tT2\tT1\tPR_FS\t0",
        "%R\tL2\tT3\tT2\tPR_FS\t0",
        "%R\tL3\tT3\tT4\tPR_FS\t0",
        "%R\tL4\tT4\tT2\tPR_SS\t20",
        "%R\tL5\tT5\tT4\tPR_FF\t-10",
        "%R\tL6\tT6\tT3\tPR_FS\t0",
        "%R\tL7\tT6\tT5\tPR_FS\t0",
    ]
    return _write_xer(tmp_path / "progressed.xer", tasks, preds, rsrc=rsrc)


def test_calendar_hours_come_from_clndr_data_when_day_hr_cnt_is_absent(tmp_path: Path) -> None:
    res = parse_xer_file(_progressed_schedule(tmp_path))
    cal = {c["clndr_id"]: c for c in res["calendars"]}["C10"]
    assert cal["hours_per_day"] == "10" and cal["source"].startswith("CALENDAR.clndr_data")
    acts = {a["activity_code"]: a for a in res["activities"]}
    assert acts["A110"]["orig_duration_days"] == "5"      # 50 h / 10 h, not 6.25 on a guessed 8 h day
    assert acts["A140"]["total_float_days"] == "50"


def test_dcma_population_excludes_completed_work_and_counts_p6_hard_constraints(tmp_path: Path) -> None:
    res = parse_xer_file(_progressed_schedule(tmp_path))
    h = res["dcma_14_health"]
    assert h["evaluated_activities"] == 5 and h["completed_activities_excluded"] == 2
    a = {c["check"]: c for c in assess_schedule_quality(res, _facts())["checks"]}
    # A110 (complete, 90 d float) is not high float; A140 (50 d) is.
    assert a["high_float"]["count"] == 1 and a["high_float"]["activities"] == ["A140"]
    # SNLT primary on A140 + FNLT secondary on A130; CS_MSOA (start-on-or-after) is soft under the cited standard.
    assert a["hard_constraints"]["count"] == 2
    assert sorted(a["hard_constraints"]["activities"]) == ["A130", "A140"]
    assert h["constraint_type_counts"] == {"CS_MEOB": 1, "CS_MSOA": 1, "CS_MSOB": 1}
    # A completed activity is never critical even with zero float.
    crit = {a["activity_code"] for a in res["activities"] if a["is_critical"]}
    assert "A100" not in crit and {"A120", "A900", "A999"} <= crit
    # Relationship metrics count only links whose successor is still incomplete (L1 is excluded).
    assert h["evaluated_relationships"] == 6
    assert h["leads_negative_lag_count"] == 1 and h["positive_lags_count"] == 1


def test_orphan_is_missing_logic_but_true_start_and_finish_are_exempt(tmp_path: Path) -> None:
    res = parse_xer_file(_progressed_schedule(tmp_path))
    assert res["orphan_activities"] == ["A999"] and res["open_finish_candidates"] == ["A900"]
    ml = {c["check"]: c for c in assess_schedule_quality(res, _facts())["checks"]}["missing_logic"]
    assert ml["count"] == 1 and ml["activities"] == ["A999"] and ml["exempted_as_project_start_or_finish"] == ["A900"]


def test_invalid_dates_and_out_of_sequence_progress_are_measured(tmp_path: Path) -> None:
    res = parse_xer_file(_progressed_schedule(tmp_path))
    h = res["dcma_14_health"]
    assert h["data_date"] == "2026-02-02"
    # A110 actual finish 17:00 is after the 08:00 data date of the same day; A130 early start before the data date while not started.
    assert sorted(res["invalid_date_activities"]) == ["A110", "A130"]
    assert h["invalid_dates_count"] == 2
    assert assess_schedule_quality(res, _facts())["overall"] in ("FAIL", "NOT_ASSESSABLE")
    oos = res["out_of_sequence_links"]
    # A130 (open FS predecessor) and A110 (complete, but finished 2026-02-02 17:00 after A120 started 2026-01-20).
    kinds = {(o["pred"], o["succ"]): o["kind"] for o in oos}
    assert kinds == {("A130", "A120"): "SUCCESSOR_STARTED_PREDECESSOR_NOT_COMPLETE",
                     ("A110", "A120"): "SUCCESSOR_STARTED_BEFORE_PREDECESSOR_FINISHED"}
    assert h["out_of_sequence_count"] == 2


def test_missing_resources_is_none_without_taskrsrc_and_counted_with_it(tmp_path: Path) -> None:
    assert parse_xer_file(_progressed_schedule(tmp_path))["dcma_14_health"]["missing_resources_count"] is None
    res = parse_xer_file(_progressed_schedule(tmp_path, rsrc=["%R\tR1\tT3\tLAB1", "%R\tR2\tT4\tLAB1"]))
    # Incomplete normal activities with duration > 0: A120, A130, A140, A999 -> A140 and A999 lack resources.
    assert res["dcma_14_health"]["missing_resources_count"] == 2


def test_loops_and_dangling_links_are_detected(tmp_path: Path) -> None:
    tasks = [
        _t("T1", "B100", "TT_Task", "TK_NotStart", 10, 10, 0, "2026-03-02 08:00", "2026-03-02 18:00"),
        _t("T2", "B200", "TT_Task", "TK_NotStart", 10, 10, 0, "2026-03-03 08:00", "2026-03-03 18:00"),
        _t("T3", "B300", "TT_Task", "TK_NotStart", 10, 10, 0, "2026-03-04 08:00", "2026-03-04 18:00"),
    ]
    preds = ["%R\tL1\tT2\tT1\tPR_FS\t0", "%R\tL2\tT3\tT2\tPR_FS\t0", "%R\tL3\tT1\tT3\tPR_FS\t-10",
             "%R\tL4\tT3\tT404\tPR_FS\t0"]
    res = parse_xer_file(_write_xer(tmp_path / "loop.xer", tasks, preds))
    h = res["dcma_14_health"]
    assert h["cycle_count"] == 1 and sorted(h["cyclic_activity_ids"]) == ["B100", "B200", "B300"]
    assert h["broken_links_count"] == 1 and h["leads_negative_lag_count"] == 1
    out = assess_schedule_quality(res, _facts())
    assert out["overall"] == "NOT_ASSESSABLE" and {"logic_loops", "dangling_links"} <= set(out["integrity_issues"])


def test_parallel_links_between_one_pair_survive_as_one_merged_graph_edge(tmp_path: Path) -> None:
    tasks = [
        _t("T1", "C100", "TT_Task", "TK_NotStart", 50, 50, 0, "2026-03-02 08:00", "2026-03-06 18:00"),
        _t("T2", "C200", "TT_Task", "TK_NotStart", 50, 50, 0, "2026-03-03 08:00", "2026-03-09 18:00"),
    ]
    preds = ["%R\tL1\tT2\tT1\tPR_SS\t10", "%R\tL2\tT2\tT1\tPR_FF\t10"]
    path = _write_xer(tmp_path / "ssff.xer", tasks, preds)
    assert len(parse_xer_file(path)["relationships"]) == 2
    _, _, edges = schedule_to_graph_entities(path, rev_code="REV-00")
    pair = [e for e in edges if e.edge_type == "PRECEDES_ACTIVITY"]
    assert len(pair) == 1
    assert "SS" in pair[0].reason and "FF" in pair[0].reason


def _mspdi(path: Path, body: str) -> Path:
    path.write_text(
        '<?xml version="1.0" encoding="UTF-8"?><Project xmlns="http://schemas.microsoft.com/project">'
        "<MinutesPerDay>480</MinutesPerDay><StatusDate>2026-03-02T08:00:00</StatusDate><Tasks>" + body
        + "</Tasks></Project>",
        encoding="utf-8",
    )
    return path


def test_msproject_total_slack_snlt_and_percentage_lags(tmp_path: Path) -> None:
    body = (
        "<Task><UID>1</UID><Name>Start</Name><Duration>PT0H0M0S</Duration><Milestone>1</Milestone><Critical>1</Critical>"
        "<PercentComplete>100</PercentComplete><TotalSlack>0</TotalSlack></Task>"
        # 45 days of slack = 45 * 4800 tenths of minutes; FNLT (7) is a hard constraint.
        "<Task><UID>2</UID><Name>Frame</Name><Duration>PT80H0M0S</Duration><TotalSlack>216000</TotalSlack>"
        "<ConstraintType>7</ConstraintType><Start>2026-03-02T08:00:00</Start><Finish>2026-03-13T17:00:00</Finish>"
        "<PredecessorLink><PredecessorUID>1</PredecessorUID><Type>1</Type><LinkLag>0</LinkLag></PredecessorLink></Task>"
        # 50 % FS lag (LagFormat 19) is a positive lag, not 0.5 minutes.
        "<Task><UID>3</UID><Name>Roof</Name><Duration>PT40H0M0S</Duration><TotalSlack>0</TotalSlack><Critical>1</Critical>"
        "<ConstraintType>4</ConstraintType><Start>2026-03-16T08:00:00</Start><Finish>2026-03-20T17:00:00</Finish>"
        "<PredecessorLink><PredecessorUID>2</PredecessorUID><Type>1</Type><LinkLag>5000</LinkLag>"
        "<LagFormat>19</LagFormat></PredecessorLink></Task>"
    )
    res = parse_msp_xml_file(_mspdi(tmp_path / "p.xml", body))
    h = res["dcma_14_health"]
    acts = {a["activity_name"]: a for a in res["activities"]}
    assert acts["Frame"]["total_float_days"] == "45"
    assert h["evaluated_activities"] == 2  # the completed start milestone is outside the assessment population
    a = {c["check"]: c for c in assess_schedule_quality(res, _facts())["checks"]}
    assert a["high_float"]["count"] == 1 and a["hard_constraints"]["count"] == 1
    assert h["positive_lags_count"] == 1 and h["percent_lag_links_count"] == 1
    # MS Project flags the completed start milestone critical; a completed activity is never critical here.
    assert acts["Start"]["is_critical"] is False and acts["Roof"]["is_critical"] is True


def test_non_mspdi_xml_is_rejected_instead_of_parsed_as_an_empty_schedule(tmp_path: Path) -> None:
    ifcxml = tmp_path / "model.xml"
    ifcxml.write_text('<?xml version="1.0"?><ifcXML xmlns="http://www.buildingsmart-tech.org/ifcXML"><x/></ifcXML>',
                      encoding="utf-8")
    with pytest.raises(ValueError):
        parse_msp_xml_file(ifcxml)


# ---------------------------------------------------------------------------------------------------------------
# Strict EITL rule: every threshold, definition and unstated calendar day length is a Fact.
# ---------------------------------------------------------------------------------------------------------------
_ALL_FACT_KEYS = [
    "assessment_standard",
    "definitions.hard_constraint_types",
    "definitions.zero_duration_task_is_milestone",
    "definitions.exempt_one_open_start_and_one_open_finish",
    *[k for k, *_ in ASSESSMENT_THRESHOLDS],
]


@pytest.mark.parametrize("key", _ALL_FACT_KEYS)
def test_removing_any_assessment_fact_stops_and_asks_for_exactly_it(tmp_path: Path, key: str) -> None:
    cfg = _facts()
    head, _, leaf = key.partition(".")
    if leaf:
        del cfg[head][leaf]
    else:
        del cfg[head]
    with pytest.raises(NeedsEngineer) as exc:
        assess_schedule_quality(parse_xer_file(_progressed_schedule(tmp_path)), cfg)
    assert [m["field"] for m in exc.value.missing] == [key]


def test_bare_threshold_without_provenance_is_refused(tmp_path: Path) -> None:
    cfg = _facts()
    cfg["thresholds"]["high_float_working_days"] = 44
    with pytest.raises(NeedsEngineer) as exc:
        assess_schedule_quality(parse_xer_file(_progressed_schedule(tmp_path)), cfg)
    assert "bare value" in exc.value.missing[0]["reason"]


def test_unequal_work_week_has_no_day_length_and_the_engineer_is_asked_per_calendar(tmp_path: Path) -> None:
    # Mon-Thu 9 h, Fri 4 h and no day_hr_cnt: there is no single day length in the file.
    uneven = (
        "(0||CalendarData()((0||DaysOfWeek()((0||1()())"
        + "".join(f"(0||{d}()((0||0(s|07:00|f|16:00)())))" for d in range(2, 6))
        + "(0||6()((0||0(s|07:00|f|11:00)())))(0||7()())))(0||Exceptions()()))"
    )
    path = _progressed_schedule(tmp_path)
    path.write_bytes(path.read_bytes().replace(_TEN_HOUR_CLNDR.encode(), uneven.encode()))
    res = parse_xer_file(path)
    cal = res["calendars"][0]
    assert cal["hours_per_day"] is None and cal["working_day_hours"] == {"2": "9", "3": "9", "4": "9", "5": "9", "6": "4"}
    assert {a["activity_code"]: a["total_float_days"] for a in res["activities"]}["A140"] is None
    assert res["dcma_14_health"]["calendars_without_stated_day_length"] == ["C10"]
    with pytest.raises(NeedsEngineer) as exc:
        assess_schedule_quality(res, _facts())
    q = exc.value.missing[0]
    assert q["field"] == "calendar_hours_per_day.C10" and "'6': '4'" in q["question"]["question_en"]
    eng = {"type": "engineer", "question": q["question"]["question_en"], "answer": "8 hours",
           "confirmed_at": "2026-12-06T10:00:00Z"}
    out = assess_schedule_quality(res, _facts(calendar_hours_per_day__C10={"value": "8", "source": eng}))
    assert {c["check"]: c for c in out["checks"]}["high_float"]["activities"] == ["A130", "A140"]  # 400 h / 8 h = 50 d, 500 h / 8 h = 62.5 d (at 10 h: 40 d, 50 d)


def test_zero_duration_task_is_classified_by_the_confirmed_standard_not_by_code(tmp_path: Path) -> None:
    tasks = [
        _t("T1", "Z100", "TT_Task", "TK_NotStart", 0, 0, 900, "2026-03-02 08:00", "2026-03-02 08:00"),
        _t("T2", "Z200", "TT_Task", "TK_NotStart", 10, 10, 0, "2026-03-02 08:00", "2026-03-02 18:00"),
        _t("T3", "Z300", "TT_FinMile", "TK_NotStart", 0, 0, 0, "2026-03-02 18:00", "2026-03-02 18:00"),
    ]
    preds = ["%R\tL1\tT2\tT1\tPR_FS\t0", "%R\tL2\tT3\tT2\tPR_FS\t0"]
    res = parse_xer_file(_write_xer(tmp_path / "zd.xer", tasks, preds))
    assert res["zero_duration_tasks"] == ["Z100"]
    as_task = {c["check"]: c for c in assess_schedule_quality(res, _facts())["checks"]}
    assert as_task["high_float"]["activities"] == ["Z100"]
    mile = _facts(definitions__zero_duration_task_is_milestone={"value": True, "source": _STD})
    as_mile = {c["check"]: c for c in assess_schedule_quality(res, mile)["checks"]}
    assert as_mile["high_float"]["activities"] == []


def test_several_open_starts_make_the_engineer_name_the_project_start(tmp_path: Path) -> None:
    tasks = [
        _t("T1", "S100", "TT_Mile", "TK_NotStart", 0, 0, 0, "2026-03-02 08:00", "2026-03-02 08:00"),
        _t("T2", "S110", "TT_Task", "TK_NotStart", 10, 10, 0, "2026-03-02 08:00", "2026-03-02 18:00"),
        _t("T3", "S200", "TT_Task", "TK_NotStart", 10, 10, 0, "2026-03-03 08:00", "2026-03-03 18:00"),
    ]
    preds = ["%R\tL1\tT3\tT1\tPR_FS\t0", "%R\tL2\tT3\tT2\tPR_FS\t0"]
    res = parse_xer_file(_write_xer(tmp_path / "two_starts.xer", tasks, preds))
    with pytest.raises(NeedsEngineer) as exc:
        assess_schedule_quality(res, _facts())
    q = exc.value.missing[0]
    assert q["field"] == "definitions.start_activity"
    assert [o["value"] for o in q["question"]["options"]] == ["S100", "S110"]


def test_stored_dates_that_contradict_zero_lag_logic_flag_an_unscheduled_export(tmp_path: Path) -> None:
    tasks = [
        _t("T1", "U100", "TT_Task", "TK_NotStart", 10, 10, 0, "2026-03-02 08:00", "2026-03-05 18:00"),
        # Successor starts before its FS predecessor finishes: the file was edited but not rescheduled.
        _t("T2", "U200", "TT_Task", "TK_NotStart", 10, 10, 0, "2026-03-03 08:00", "2026-03-03 18:00"),
    ]
    res = parse_xer_file(_write_xer(tmp_path / "stale.xer", tasks, ["%R\tL1\tT2\tT1\tPR_FS\t0"]))
    assert res["dcma_14_health"]["stored_dates_contradict_logic_count"] == 1
    out = assess_schedule_quality(res, _facts())
    assert out["overall"] == "NOT_ASSESSABLE" and "stored_dates_contradict_logic" in out["integrity_issues"]


def test_msproject_without_minutes_per_day_reports_hours_not_assumed_days(tmp_path: Path) -> None:
    xml = tmp_path / "nompd.xml"
    xml.write_text(
        '<?xml version="1.0" encoding="UTF-8"?><Project xmlns="http://schemas.microsoft.com/project"><Tasks>'
        "<Task><UID>1</UID><Name>Pour</Name><Duration>PT80H0M0S</Duration><TotalSlack>4800</TotalSlack></Task>"
        "</Tasks></Project>", encoding="utf-8")
    act = parse_msp_xml_file(xml)["activities"][0]
    assert act["orig_duration_hours"] == "80" and act["orig_duration_days"] is None
    assert act["total_float_hours"] == "8" and act["total_float_days"] is None


def test_msproject_current_date_is_never_used_as_the_data_date(tmp_path: Path) -> None:
    # Real case (A2 cogito_rst.xml): no StatusDate, CurrentDate = the day the file was saved. Using CurrentDate as
    # the data date flagged all 33 activities as invalid dates; MPXJ reports no status date for that file.
    xml = tmp_path / "current_only.xml"
    xml.write_text(
        '<?xml version="1.0" encoding="UTF-8"?><Project xmlns="http://schemas.microsoft.com/project">'
        "<MinutesPerDay>480</MinutesPerDay><CurrentDate>2030-01-01T08:00:00</CurrentDate><Tasks>"
        "<Task><UID>1</UID><Name>Pour</Name><Duration>PT80H0M0S</Duration><Start>2026-03-02T08:00:00</Start>"
        "<Finish>2026-03-13T17:00:00</Finish><TotalSlack>0</TotalSlack></Task></Tasks></Project>", encoding="utf-8")
    h = parse_msp_xml_file(xml)["dcma_14_health"]
    assert h["data_date"] == "" and h["invalid_dates_count"] is None


def test_blank_xer_cells_are_never_filled_with_p6_defaults(tmp_path: Path) -> None:
    # Real-world pattern (lead scan of public XERs): blank lag_hr_cnt cells, blank status_code / task_type.
    tasks = [
        _t("T1", "S100", "TT_Mile", "TK_NotStart", 0, 0, 0, "2026-03-02 08:00", "2026-03-02 08:00"),
        _t("T2", "S110", "", "", 10, 10, 0, "2026-03-02 08:00", "2026-03-02 18:00"),
        _t("T3", "S900", "TT_FinMile", "TK_NotStart", 0, 0, 0, "2026-03-03 08:00", "2026-03-03 08:00"),
    ]
    preds = ["%R\tL1\tT2\tT1\tPR_FS\t", "%R\tL2\tT3\tT2\tPR_FS\t0"]
    res = parse_xer_file(_write_xer(tmp_path / "blank.xer", tasks, preds))
    ns = res["dcma_14_health"]["fields_not_stated"]
    assert ns["TASKPRED.lag_hr_cnt"] == ["task_pred_id=L1 (T1->T2)"]
    assert ns["TASK.status_code"] == ["S110"] and ns["TASK.task_type"] == ["S110"]
    out = assess_schedule_quality(res, _facts())
    assert out["overall"] == "NOT_ASSESSABLE" and "fields_not_stated" in out["integrity_issues"]
    assert out["fields_not_stated"]["TASKPRED.lag_hr_cnt"]


def test_msproject_missing_link_lag_is_not_read_as_zero(tmp_path: Path) -> None:
    body = (
        "<Task><UID>1</UID><Name>A</Name><Duration>PT8H0M0S</Duration><Start>2026-03-02T08:00:00</Start>"
        "<Finish>2026-03-02T17:00:00</Finish><TotalSlack>0</TotalSlack></Task>"
        "<Task><UID>2</UID><Name>B</Name><Duration>PT8H0M0S</Duration><Start>2026-03-03T08:00:00</Start>"
        "<Finish>2026-03-03T17:00:00</Finish><TotalSlack>0</TotalSlack>"
        "<PredecessorLink><PredecessorUID>1</PredecessorUID><Type>1</Type></PredecessorLink></Task>"
    )
    res = parse_msp_xml_file(_mspdi(tmp_path / "nolag.xml", body))
    assert res["dcma_14_health"]["fields_not_stated"] == {"PredecessorLink.LinkLag": ["1->2"]}
    assert assess_schedule_quality(res, _facts())["overall"] == "NOT_ASSESSABLE"
