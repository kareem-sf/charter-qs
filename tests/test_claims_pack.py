"""Claims pack regression tests (round-01, A4).

The CPM fixture's stored P6 dates were computed by hand for a Sunday-to-Thursday, 8 h/day calendar
(Friday and Saturday off) and are written into the XER exactly as P6 stores them. The quantum test uses the
figures printed in the CMAA paper "Calculation and Recovery of Home Office Overhead" (pages 6-11).
"""

from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

import openpyxl
import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent
TIA = "claims/skills/delay-analysis-tia/scripts/run_delay_analysis.py"
QUANTUM = "claims/skills/delay-quantum/scripts/compute_delay_quantum.py"
NOTICE = "claims/skills/notice-time-bar-tracker/scripts/track_notice_time_bars.py"

sys.path.insert(0, str(REPO_ROOT / "claims" / "skills" / "delay-analysis-tia" / "scripts"))
import qs_cpm_engine as cpm  # noqa: E402


def _cli(rel: str, args: list[str], expect_code: int = 0) -> subprocess.CompletedProcess[str]:
    proc = subprocess.run([sys.executable, str(REPO_ROOT / rel), *args], capture_output=True, text=True,
                          encoding="utf-8", errors="replace")
    assert proc.returncode == expect_code, f"{rel} exited {proc.returncode}\nSTDOUT: {proc.stdout}\nSTDERR: {proc.stderr}"
    return proc


def _json(tmp: Path, name: str, data: object) -> Path:
    p = tmp / name
    p.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    return p


# --------------------------------------------------------------------------------------------
# Synthetic but P6-shaped XER
# --------------------------------------------------------------------------------------------
def _day(n: int, working: bool) -> str:
    body = "(0||0(s|08:00|f|12:00)())(0||1(s|13:00|f|17:00)())" if working else ""
    return f"(0||{n}()({body}))"


CAL = ("(0||CalendarData()((0||DaysOfWeek()(" + "".join(_day(n, n <= 5) for n in range(1, 8))
       + "))(0||Exceptions()())))")

#        id   code   type          dur  ES                  EF                  LS                  LF                  TF
TASKS = [
    ("1", "A", "TT_Mile", 0, "2026-01-04 08:00", "2026-01-04 08:00", "2026-01-04 08:00", "2026-01-04 08:00", 0),
    ("2", "B", "TT_Task", 16, "2026-01-04 08:00", "2026-01-05 17:00", "2026-01-04 08:00", "2026-01-05 17:00", 0),
    ("3", "C", "TT_Task", 40, "2026-01-05 08:00", "2026-01-11 17:00", "2026-01-05 08:00", "2026-01-11 17:00", 0),
    ("4", "D", "TT_Task", 8, "2026-01-11 08:00", "2026-01-11 17:00", "2026-01-11 08:00", "2026-01-11 17:00", 0),
    ("5", "E", "TT_FinMile", 0, "2026-01-11 17:00", "2026-01-11 17:00", "2026-01-11 17:00", "2026-01-11 17:00", 0),
    ("6", "F", "TT_Task", 8, "2026-01-04 08:00", "2026-01-04 17:00", "2026-01-11 08:00", "2026-01-11 17:00", 40),
]
LINKS = [("1", "2", "PR_FS", 0), ("2", "3", "PR_SS", 8), ("2", "4", "PR_FS", 0), ("3", "4", "PR_FF", 0),
         ("3", "5", "PR_FS", 0), ("4", "5", "PR_FS", 0), ("1", "6", "PR_FS", 0), ("6", "5", "PR_FS", 0)]


def _xer(path: Path, with_options: bool = True, links: list[tuple[str, str, str, int]] | None = None) -> Path:
    lines = ["ERMHDR\t8.0",
             "%T\tPROJECT", "%F\tproj_id\tproj_short_name\tclndr_id\tlast_recalc_date\tplan_start_date\tplan_end_date",
             "%R\t1\tFIXTURE\t9\t2026-01-04 08:00\t2026-01-04 08:00\t",
             "%T\tCALENDAR", "%F\tclndr_id\tclndr_name\tday_hr_cnt\tclndr_data",
             f"%R\t9\tSun-Thu 8h\t8\t{CAL}"]
    if with_options:
        lines += ["%T\tSCHEDOPTIONS",
                  "%F\tproj_id\tsched_calendar_on_relationship_lag\tsched_float_type\tsched_use_project_end_date_for_float",
                  "%R\t1\trcal_Predecessor\tFT_FF\tN"]
    lines += ["%T\tTASK", "%F\ttask_id\tproj_id\tclndr_id\ttask_code\ttask_name\ttask_type\tstatus_code\tremain_drtn_hr_cnt"
              "\ttarget_drtn_hr_cnt\tearly_start_date\tearly_end_date\tlate_start_date\tlate_end_date\ttotal_float_hr_cnt"]
    for tid, code, typ, dur, es, ef, ls, lf, tf in TASKS:
        lines.append(f"%R\t{tid}\t1\t9\t{code}\tActivity {code}\t{typ}\tTK_NotStart\t{dur}\t{dur}\t{es}\t{ef}\t{ls}\t{lf}\t{tf}")
    lines += ["%T\tTASKPRED", "%F\ttask_pred_id\ttask_id\tpred_task_id\tproj_id\tpred_proj_id\tpred_type\tlag_hr_cnt"]
    for i, (p, s, t, lag) in enumerate(links if links is not None else LINKS, start=1):
        lines.append(f"%R\t{i}\t{s}\t{p}\t1\t1\t{t}\t{lag}")
    lines.append("%E")
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return path


def test_cpm_engine_reproduces_stored_dates_across_friday_saturday_weekend(tmp_path: Path) -> None:
    net = cpm.load_network(_xer(tmp_path / "p.xer"))
    summ = cpm.schedule(net)
    assert summ["project_early_finish"] == "2026-01-11 17:00"
    res = cpm.compare_with_p6(net)
    assert res["values_checked"] == 30
    assert res["mismatched_values"] == 0, res["sample_mismatches"]
    assert cpm.critical_path(net, 0) == ["A", "B", "C", "D", "E"]


def test_cpm_engine_never_fills_blank_xer_cells_with_p6_defaults(tmp_path: Path) -> None:
    # Real exports omit status_code / task_type / remain_drtn_hr_cnt columns or leave a lag blank. A guessed
    # TK_NotStart or a zero duration silently moves the critical path, so the engine stops and names the cells.
    src = _xer(tmp_path / "full.xer")
    blank_lag = tmp_path / "blank_lag.xer"
    blank_lag.write_text(src.read_text(encoding="utf-8").replace("%R\t2\t3\t2\t1\t1\tPR_SS\t8", "%R\t2\t3\t2\t1\t1\tPR_SS\t"),
                         encoding="utf-8")
    with pytest.raises(cpm.ScheduleError, match=r"XER_FIELD_MISSING.*lag_hr_cnt on 1 rows \(e\.g\. 2\)"):
        cpm.load_network(blank_lag)
    # Only an Engineer-confirmed value for that exact row lets the run continue, and it reproduces P6 again.
    net = cpm.load_network(blank_lag, option_overrides={"xer_field:TASKPRED:2:lag_hr_cnt": "8"})
    cpm.schedule(net)
    assert cpm.compare_with_p6(net)["mismatched_values"] == 0
    no_status = tmp_path / "no_status.xer"
    no_status.write_text(src.read_text(encoding="utf-8").replace("\tTK_NotStart\t", "\t\t"), encoding="utf-8")
    with pytest.raises(cpm.ScheduleError, match="XER_FIELD_MISSING.*status_code on 6 rows"):
        cpm.load_network(no_status)


def test_cpm_engine_refuses_missing_scheduling_options_and_loops(tmp_path: Path) -> None:
    with pytest.raises(cpm.ScheduleError, match="ZERO_ASSUMPTION_GATE"):
        cpm.load_network(_xer(tmp_path / "noopt.xer", with_options=False))
    net = cpm.load_network(_xer(tmp_path / "noopt.xer", with_options=False), option_overrides={
        "sched_calendar_on_relationship_lag": "rcal_Predecessor", "sched_float_type": "FT_FF",
        "sched_use_project_end_date_for_float": "N"})
    cpm.schedule(net)
    assert cpm.compare_with_p6(net)["mismatched_values"] == 0
    loop = cpm.load_network(_xer(tmp_path / "loop.xer", links=[*LINKS, ("5", "2", "PR_FS", 0)]))
    with pytest.raises(cpm.ScheduleError, match="loop"):
        cpm.schedule(loop)


def _dfact(v: object, locator: str, file: str = "Particular_Conditions.pdf") -> dict:
    return {"value": v, "source": {"type": "document", "file": file, "locator": locator}}


def _efact(v: object, question: str) -> dict:
    return {"value": v, "source": {"type": "engineer", "question": question, "answer": str(v),
                                   "confirmed_at": "2026-12-06T10:00:00Z"}}


def _tia_contract() -> dict:
    def act(code: str, name: str, hours: int, rec: str) -> dict:
        return {"code": code, "name": name, "calendar_id": _dfact("9", f"{rec} - programme calendar"),
                "duration_hours": _dfact(hours, f"{rec} - stated duration")}

    def link(p: str, s: str) -> dict:
        return {"pred": p, "succ": s, "type": _dfact("FS", "Fragnet sketch"), "lag_hours": _dfact(0, "Fragnet sketch")}

    return {"language": "en", "facts": {
        "analysis_method": _dfact("TIA_PROSPECTIVE", "Page 12, Clause 8.5 (EOT substantiation)"),
        "key_activity_code": _dfact("E", "Page 3, Appendix to Tender - Time for Completion"),
        "critical_float_threshold_hours": _efact("0", "At or below how many hours of total float is an activity critical?"),
        "delay_reporting": {"decimals": _efact(2, "To how many decimals is delay stated?"),
                            "rounding_mode": _efact("ROUND_HALF_UP", "How is a part-day rounded?")}},
        "fragnets": [
            {"event_id": "EV1", "source": {"type": "document", "file": "SI-07.pdf", "locator": "Page 1"},
             "activities": [act("X1", "Late drawings", 16, "SI-07.pdf")], "links": [link("B", "X1"), link("X1", "C")]},
            {"event_id": "EV2", "source": {"type": "document", "file": "Letter-12.pdf", "locator": "Page 1"},
             "activities": [act("X2", "Late sample approval", 24, "Letter-12.pdf")], "links": [link("F", "X2"), link("X2", "E")]},
        ]}


def test_tia_fragnet_delay_and_float_absorption(tmp_path: Path, recalc_status: str) -> None:
    xer = _xer(tmp_path / "p.xer")
    probe = json.loads(_cli(TIA, ["--xer", str(xer), "--probe"]).stdout)[0]
    assert probe["p6_reproduction"]["mismatched_values"] == 0
    assert probe["data_date"]["source"]["locator"] == "PROJECT last_recalc_date"
    contract = _tia_contract()
    out = tmp_path / "tia.xlsx"
    res = json.loads(_cli(TIA, ["--xer", str(xer), "--contract-json", str(_json(tmp_path, "c.json", contract)),
                                "--out-xlsx", str(out)]).stdout)
    by = {s["scenario"]: s for s in res["scenarios"]}
    # X1 pushes C (40 h) from Mon 5 Jan to Thu 8 Jan; over the Fri/Sat weekend it ends Wed 14 Jan 17:00.
    assert by["Individual: EV1"]["key_early_finish"] == "2026-01-14 17:00"
    assert (by["Individual: EV1"]["delay_calendar_days"], by["Individual: EV1"]["delay_working_days"]) == ("3.00", "3.00")
    # X2 (24 h) sits on F's 40 h of float: absorbed.
    assert by["Individual: EV2"]["delay_working_days"] == "0.00"
    assert by["Cumulative: all fragnets"]["key_early_finish"] == "2026-01-14 17:00"
    assert res["formula_verification"]["status"] == recalc_status
    fields = {e["field"] for e in res["provenance"]}
    assert {"facts.analysis_method", "facts.key_activity_code", "key_calendar.hours_per_day",
            "fragnets[EV1].activities[X1].duration_hours"} <= fields
    wb = openpyxl.load_workbook(out)
    assert "Provenance" in wb.sheetnames


TIA_FACTS = ["analysis_method", "key_activity_code", "critical_float_threshold_hours",
             "delay_reporting.decimals", "delay_reporting.rounding_mode",
             "fragnets.0.activities.0.duration_hours", "fragnets.0.activities.0.calendar_id",
             "fragnets.0.links.0.lag_hours", "fragnets.0.links.0.type", "fragnets.1.source"]


@pytest.mark.parametrize("fact", TIA_FACTS)
def test_tia_missing_fact_asks_one_question(tmp_path: Path, fact: str) -> None:
    contract = _tia_contract()
    parts = fact.split(".")
    cur: object = contract if parts[0] == "fragnets" else contract["facts"]
    for p in parts[:-1]:
        cur = cur[int(p)] if isinstance(cur, list) else cur[p]
    cur.pop(parts[-1])
    xer = _xer(tmp_path / "p.xer")
    proc = _cli(TIA, ["--xer", str(xer), "--contract-json", str(_json(tmp_path, "c.json", contract)),
                      "--out-xlsx", str(tmp_path / "t.xlsx")], 3)
    env = json.loads(proc.stdout)
    assert env["status"] == "NEEDS_ENGINEER"
    leaf = parts[-1]
    assert env["missing_count"] == 1 and env["ask_now"]["field"].endswith(leaf), env["ask_now"]


def test_tia_bare_value_without_source_is_refused(tmp_path: Path) -> None:
    contract = _tia_contract()
    contract["facts"]["critical_float_threshold_hours"] = "0"
    env = json.loads(_cli(TIA, ["--xer", str(_xer(tmp_path / "p.xer")), "--contract-json",
                                str(_json(tmp_path, "c.json", contract))], 3).stdout)
    assert env["ask_now"]["field"] == "facts.critical_float_threshold_hours"


def test_tia_unreproduced_programme_needs_engineer_acceptance(tmp_path: Path, recalc_status: str) -> None:
    xer = _xer(tmp_path / "p.xer")
    txt = xer.read_text(encoding="utf-8").replace("2026-01-11 17:00\t2026-01-11 17:00\t0", "2026-01-12 17:00\t2026-01-12 17:00\t0")
    xer.write_text(txt, encoding="utf-8")
    contract = _tia_contract()
    env = json.loads(_cli(TIA, ["--xer", str(xer), "--contract-json", str(_json(tmp_path, "c.json", contract)),
                                "--out-xlsx", str(tmp_path / "t.xlsx")], 3).stdout)
    assert env["ask_now"]["field"] == "facts.unreproduced_programme_acceptance"
    # a document cannot accept it: only the Engineer can
    contract["facts"]["unreproduced_programme_acceptance"] = _dfact("ACCEPT_UNREPRODUCED_PROGRAMME", "Page 1")
    env = json.loads(_cli(TIA, ["--xer", str(xer), "--contract-json", str(_json(tmp_path, "c.json", contract)),
                                "--out-xlsx", str(tmp_path / "t.xlsx")], 3).stdout)
    assert env["ask_now"]["field"] == "facts.unreproduced_programme_acceptance"
    contract["facts"]["unreproduced_programme_acceptance"] = _efact("REJECT", "Proceed on it?")
    proc = _cli(TIA, ["--xer", str(xer), "--contract-json", str(_json(tmp_path, "c.json", contract)),
                      "--out-xlsx", str(tmp_path / "t.xlsx")], 5)
    assert "PROGRAMME_REJECTED_BY_ENGINEER" in proc.stdout
    contract["facts"]["unreproduced_programme_acceptance"] = _efact("ACCEPT_UNREPRODUCED_PROGRAMME", "Proceed on it?")
    res = json.loads(_cli(TIA, ["--xer", str(xer), "--contract-json", str(_json(tmp_path, "c.json", contract)),
                                "--out-xlsx", str(tmp_path / "t.xlsx")]).stdout)
    assert res["p6_reproduction"]["mismatched_values"] > 0 and res["formula_verification"]["status"] == recalc_status


# Update 2 of the fixture project, data date Mon 5 Jan 08:00: A done, B started 4 Jan 08:00 with 8 h left, C
# re-estimated to 48 h. Dates computed by hand under retained logic on the Sun-Thu 8 h calendar:
# B 5 Jan 08:00-17:00; C SS from started B -> 5 Jan 08:00, 48 h -> Mon 12 Jan 17:00; D FF to C -> 12 Jan 08:00-17:00;
# E 12 Jan 17:00; F not started -> 5 Jan 08:00-17:00, late 12 Jan, 40 h float.
UPD2 = [
    ("1", "A", "TT_Mile", "TK_Complete", 0, "2026-01-04 08:00", "2026-01-04 08:00", "", "", "", "", ""),
    ("2", "B", "TT_Task", "TK_Active", 8, "2026-01-04 08:00", "", "2026-01-05 08:00", "2026-01-05 17:00", "2026-01-05 08:00", "2026-01-05 17:00", 0),
    ("3", "C", "TT_Task", "TK_NotStart", 48, "", "", "2026-01-05 08:00", "2026-01-12 17:00", "2026-01-05 08:00", "2026-01-12 17:00", 0),
    ("4", "D", "TT_Task", "TK_NotStart", 8, "", "", "2026-01-12 08:00", "2026-01-12 17:00", "2026-01-12 08:00", "2026-01-12 17:00", 0),
    ("5", "E", "TT_FinMile", "TK_NotStart", 0, "", "", "2026-01-12 17:00", "2026-01-12 17:00", "2026-01-12 17:00", "2026-01-12 17:00", 0),
    ("6", "F", "TT_Task", "TK_NotStart", 8, "", "", "2026-01-05 08:00", "2026-01-05 17:00", "2026-01-12 08:00", "2026-01-12 17:00", 40),
]


def _xer_update2(path: Path) -> Path:
    lines = ["ERMHDR\t8.0",
             "%T\tPROJECT", "%F\tproj_id\tproj_short_name\tclndr_id\tlast_recalc_date\tplan_start_date\tplan_end_date",
             "%R\t1\tFIXTURE\t9\t2026-01-05 08:00\t2026-01-04 08:00\t",
             "%T\tCALENDAR", "%F\tclndr_id\tclndr_name\tday_hr_cnt\tclndr_data", f"%R\t9\tSun-Thu 8h\t8\t{CAL}",
             "%T\tSCHEDOPTIONS",
             "%F\tproj_id\tsched_calendar_on_relationship_lag\tsched_float_type\tsched_use_project_end_date_for_float"
             "\tsched_retained_logic\tsched_progress_override\tsched_lag_early_start_flag",
             "%R\t1\trcal_Predecessor\tFT_FF\tN\tY\tN\tY",
             "%T\tTASK", "%F\ttask_id\tproj_id\tclndr_id\ttask_code\ttask_name\ttask_type\tstatus_code\tremain_drtn_hr_cnt"
             "\ttarget_drtn_hr_cnt\tact_start_date\tact_end_date\tearly_start_date\tearly_end_date\tlate_start_date"
             "\tlate_end_date\ttotal_float_hr_cnt"]
    for tid, code, typ, st, rem, a_s, a_e, es, ef, ls, lf, tf in UPD2:
        lines.append(f"%R\t{tid}\t1\t9\t{code}\tActivity {code}\t{typ}\t{st}\t{rem}\t{rem}\t{a_s}\t{a_e}\t{es}\t{ef}\t{ls}\t{lf}\t{tf}")
    lines += ["%T\tTASKPRED", "%F\ttask_pred_id\ttask_id\tpred_task_id\tproj_id\tpred_proj_id\tpred_type\tlag_hr_cnt"]
    for i, (p, s, t, lag) in enumerate(LINKS, start=1):
        lines.append(f"%R\t{i}\t{s}\t{p}\t1\t1\t{t}\t{lag}")
    lines.append("%E")
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return path


def test_windows_analysis_measures_key_slip_and_critical_path_slippers(tmp_path: Path, recalc_status: str) -> None:
    u1, u2 = _xer(tmp_path / "u1.xer"), _xer_update2(tmp_path / "u2.xer")
    probe = json.loads(_cli(TIA, ["--xer", str(u2), "--xer", str(u1), "--probe"]).stdout)
    assert [p["p6_reproduction"]["mismatched_values"] for p in probe] == [0, 0]
    contract = _tia_contract()
    contract.pop("fragnets")
    contract["facts"]["analysis_method"] = _efact("WINDOWS_CONTEMPORANEOUS", "Which delay-analysis method applies?")
    env = json.loads(_cli(TIA, ["--xer", str(u2), "--xer", str(u1), "--contract-json",
                                str(_json(tmp_path, "w.json", contract))], 3).stdout)
    assert env["ask_now"]["field"] == "facts.updates_are_same_project"
    contract["facts"]["updates_are_same_project"] = _efact(True, "Are these successive updates of the same project?")
    res = json.loads(_cli(TIA, ["--xer", str(u2), "--xer", str(u1), "--contract-json",
                                str(_json(tmp_path, "w.json", contract)), "--out-xlsx", str(tmp_path / "w.xlsx")]).stdout)
    assert [u["file"] for u in res["updates"]] == ["u1.xer", "u2.xer"]  # ordered by data date, not argument order
    w = res["windows"][0]
    assert (w["key_finish_opening"], w["key_finish_closing"]) == ("2026-01-11 17:00", "2026-01-12 17:00")
    assert (w["delay_calendar_days"], w["delay_working_days"]) == ("1.00", "1.00")
    assert [m["code"] for m in w["critical_path_slippers"]] == ["C", "D", "E"]
    assert res["causation"].startswith("NOT_ASSIGNED")
    assert res["formula_verification"]["status"] == recalc_status


def test_engine_refuses_progress_semantics_it_does_not_reproduce(tmp_path: Path) -> None:
    u2 = _xer_update2(tmp_path / "u2.xer")
    u2.write_text(u2.read_text(encoding="utf-8").replace("rcal_Predecessor\tFT_FF\tN\tY\tN\tY",
                                                        "rcal_Predecessor\tFT_FF\tN\tN\tY\tY"), encoding="utf-8")
    with pytest.raises(cpm.ScheduleError, match="UNSUPPORTED_PROGRESS_SEMANTICS"):
        cpm.load_network(u2)


def test_progressed_xer_without_retained_logic_option_asks_for_it(tmp_path: Path) -> None:
    # RT-L05: an absent progress option on a progressed schedule is a question, never "retained logic" by default.
    u2 = _xer_update2(tmp_path / "u2.xer")
    u2.write_text(u2.read_text(encoding="utf-8")
                  .replace("\tsched_retained_logic\tsched_progress_override", "\tsched_progress_override")
                  .replace("rcal_Predecessor\tFT_FF\tN\tY\tN\tY", "rcal_Predecessor\tFT_FF\tN\tN\tY"), encoding="utf-8")
    with pytest.raises(cpm.MissingOptions):
        cpm.load_network(u2)
    env = json.loads(_cli(TIA, ["--xer", str(u2), "--probe"], 3).stdout)
    assert env["missing_count"] == 1 and env["ask_now"]["field"] == "scheduling_options.sched_retained_logic"
    opts = {"sched_retained_logic": _efact("Y", "Does the P6 schedule use Retained Logic?")}
    probe = json.loads(_cli(TIA, ["--xer", str(u2), "--probe", "--options-json",
                                  str(_json(tmp_path, "o.json", opts))]).stdout)
    assert probe[0]["p6_reproduction"]["mismatched_values"] == 0


def test_engine_has_no_data_date_or_hours_per_day_fallback(tmp_path: Path) -> None:
    xer = _xer(tmp_path / "p.xer")
    xer.write_text(xer.read_text(encoding="utf-8").replace("%R\t1\tFIXTURE\t9\t2026-01-04 08:00\t", "%R\t1\tFIXTURE\t9\t\t"),
                   encoding="utf-8")
    with pytest.raises(cpm.ScheduleError, match="DATA_DATE_REQUIRED"):
        cpm.load_network(xer)
    xer2 = _xer(tmp_path / "p2.xer")
    xer2.write_text(xer2.read_text(encoding="utf-8").replace("Sun-Thu 8h\t8\t", "Sun-Thu 8h\t\t"), encoding="utf-8")
    assert cpm.load_network(xer2).calendars["9"].hours_per_day is None


# --------------------------------------------------------------------------------------------
# Quantum: CMAA printed figures
# --------------------------------------------------------------------------------------------
def _inp(v: str, page: str = "Page 6") -> dict:
    return {"value": v, "source": {"type": "document", "file": "home_office_overhead.pdf", "locator": page}}


def _rnd(dp: int | None, page: str = "Page 6") -> dict:
    val = "NONE" if dp is None else {"decimals": dp, "mode": "ROUND_HALF_UP"}
    return {"value": val, "source": {"type": "document", "file": "home_office_overhead.pdf",
                                     "locator": f"{page} (printed figure)"}}


def _qcfg() -> dict:
    return {"currency": _inp("USD"), "currency_decimals": _efact(2, "Decimal places of the contract currency?"),
            "methods": [
        {"method": "Eichleay", "formula_source": _inp("Eichleay"), "result_step": _inp("hooh"),
         "inputs": {"cb": _inp("76866128"), "tb": _inp("381095333"), "oh": _inp("28918417"),
                    "days": _inp("655"), "delay": _inp("235")},
         "steps": [{"name": "ratio", "op": "div", "args": ["cb", "tb"], "round": _rnd(6)},
                   {"name": "alloc", "op": "mul", "args": ["ratio", "oh"], "round": _rnd(0)},
                   {"name": "daily", "op": "div", "args": ["alloc", "days"], "round": _rnd(0)},
                   {"name": "hooh", "op": "mul", "args": ["daily", "delay"], "round": _rnd(0)}]},
        {"method": "Hudson", "formula_source": _inp("Hudson", "Page 7"), "result_step": _inp("hooh", "Page 7"),
         "inputs": {"pct": _inp("0.07", "Page 7"), "sum": _inp("68500000", "Page 7"), "days": _inp("365", "Page 7"),
                    "delay": _inp("235", "Page 7")},
         "steps": [{"name": "annual", "op": "mul", "args": ["pct", "sum"], "round": _rnd(None, "Page 7")},
                   {"name": "daily", "op": "div", "args": ["annual", "days"], "round": _rnd(0, "Page 7")},
                   {"name": "hooh", "op": "mul", "args": ["daily", "delay"], "round": _rnd(0, "Page 7")}]},
    ]}


def test_quantum_reproduces_cmaa_printed_eichleay_and_hudson(tmp_path: Path, recalc_status: str) -> None:
    res = json.loads(_cli(QUANTUM, ["--config-json", str(_json(tmp_path, "q.json", _qcfg())),
                                    "--out", str(tmp_path / "q.xlsx")]).stdout)
    by = {m["method"]: m for m in res["methods"]}
    assert (by["Eichleay"]["steps"]["alloc"], by["Eichleay"]["steps"]["daily"], by["Eichleay"]["result"]) == ("5832787", "8905", "2092675")
    assert (by["Hudson"]["steps"]["daily"], by["Hudson"]["result"]) == ("13137", "3087195")
    assert res["formula_verification"]["status"] == recalc_status
    assert res["method_relied_on"].startswith("NOT_CHOSEN")
    assert "Provenance" in openpyxl.load_workbook(tmp_path / "q.xlsx").sheetnames


@pytest.mark.parametrize("path,field", [
    ("currency", "currency"), ("currency_decimals", "currency_decimals"),
    ("methods/0/formula_source", "methods[Eichleay].formula_source"),
    ("methods/0/inputs/oh", "methods[Eichleay].inputs.oh"),
    ("methods/0/steps/0/round", "methods[Eichleay].steps.ratio.round"),
    ("methods/1/result_step", "methods[Hudson].result_step"),
])
def test_quantum_missing_fact_asks_one_question(tmp_path: Path, path: str, field: str) -> None:
    cfg = _qcfg()
    cur: object = cfg
    parts = path.split("/")
    for p in parts[:-1]:
        cur = cur[int(p)] if isinstance(cur, list) else cur[p]
    cur.pop(parts[-1])
    env = json.loads(_cli(QUANTUM, ["--config-json", str(_json(tmp_path, "q.json", cfg)),
                                    "--out", str(tmp_path / "q.xlsx")], 3).stdout)
    assert env["status"] == "NEEDS_ENGINEER" and env["ask_now"]["field"] == field and env["missing_count"] == 1


@pytest.mark.parametrize("mutate", ["uncited", "later_ref", "div_zero", "bad_mode"])
def test_quantum_gates(tmp_path: Path, mutate: str) -> None:
    m = {"method": "M", "formula_source": _inp("M"), "result_step": _inp("r"),
         "inputs": {"a": _inp("10"), "b": _inp("0" if mutate == "div_zero" else "2")},
         "steps": [{"name": "r", "op": "div", "args": ["a", "r2" if mutate == "later_ref" else "b"], "round": _rnd(2)},
                   {"name": "r2", "op": "add", "args": ["a", "b"], "round": _rnd(2)}]}
    if mutate == "uncited":
        m["inputs"]["a"] = {"value": "10"}
    if mutate == "bad_mode":
        m["steps"][0]["round"]["value"]["mode"] = "ROUND_HALF_EVEN"
    cfg = {"currency": _inp("USD"), "currency_decimals": _efact(2, "Decimals?"), "methods": [m]}
    _cli(QUANTUM, ["--config-json", str(_json(tmp_path, "q.json", cfg)), "--out", str(tmp_path / "q.xlsx")], 3)


# --------------------------------------------------------------------------------------------
# Notices and time bars
# --------------------------------------------------------------------------------------------
def _pc(v: object, loc: str) -> dict:
    return _dfact(v, loc, "Particular_Conditions.pdf")


def _ncfg() -> dict:
    sent = "Was the notice sent? Date and reference?"
    return {
        "as_of_date": _efact("2026-02-01", "At which date is the register stated?"),
        "calendars": {"SUN_THU": {"weekend_isoweekdays": _pc([5, 6], "Page 2, Clause 1.1 working days"),
                                  "holidays": _pc(["2026-01-20"], "Page 2, Clause 1.1 public holidays")}},
        "rules": [
            {"rule_id": "N1", "trigger": "awareness_date", "period": _pc(28, "Page 40, GC 20.2.1"),
             "unit": _pc("CALENDAR_DAYS", "Page 1, Clause 1.1.3.9"), "condition_precedent": _pc(True, "Page 40, GC 20.2.1"),
             "day_count": _efact("TRIGGER_DAY_EXCLUDED", "Is the trigger day day 1?"),
             "rollover": _efact("NO_ROLLOVER", "Does a deadline on a non-working day move?"),
             "applies_to_events": _pc("ALL", "Page 40, GC 20.2.1")},
            {"rule_id": "N2", "trigger": "awareness_date", "period": _pc(10, "Page 41, PC 20.2.4"),
             "unit": _pc("WORKING_DAYS", "Page 41, PC 20.2.4"), "calendar": _pc("SUN_THU", "Page 2, Clause 1.1"),
             "condition_precedent": _pc(False, "Page 41, PC 20.2.4"),
             "day_count": _efact("TRIGGER_DAY_EXCLUDED", "Is the trigger day day 1?"),
             "applies_to_events": _pc("ALL", "Page 41, PC 20.2.4")},
        ],
        "events": [{"event_id": "E1", "dates": {"awareness_date": _dfact("2026-01-08", "Entry 8 Jan", "Site_Diary.pdf")}},
                   {"event_id": "E2", "dates": {"awareness_date": _dfact("2026-01-25", "Entry 25 Jan", "Site_Diary.pdf")}}],
        "submissions": [{"event_id": "E1", "rule_id": "N1", "date": _dfact("2026-02-06", "Page 1", "Letter_L-1.pdf")},
                        {"event_id": "E1", "rule_id": "N2", "date": _efact("NOT_SUBMITTED", sent)},
                        {"event_id": "E2", "rule_id": "N1", "date": _efact("NOT_SUBMITTED", sent)},
                        {"event_id": "E2", "rule_id": "N2", "date": _efact("NOT_SUBMITTED", sent)}],
    }


def test_notice_register_calendar_and_working_day_deadlines(tmp_path: Path, recalc_status: str) -> None:
    cfg = _ncfg()
    res = json.loads(_cli(NOTICE, ["--config-json", str(_json(tmp_path, "n.json", cfg)), "--out", str(tmp_path / "n.xlsx")]).stdout)
    rows = {(r["event_id"], r["rule_id"]): r for r in res["rows"]}
    # 8 Jan + 28 days = 5 Feb; notice on 6 Feb is one day late under a condition precedent.
    assert (rows[("E1", "N1")]["deadline"], rows[("E1", "N1")]["status"]) == ("2026-02-05", "TIME_BARRED")
    # 10 working days after Thu 8 Jan, Fri/Sat weekend and 20 Jan holiday: 11,12,13,14,15,18,19,21,22,25 Jan.
    assert rows[("E1", "N2")]["deadline"] == "2026-01-25" and rows[("E1", "N2")]["status"] == "OVERDUE"
    assert (rows[("E2", "N1")]["deadline"], rows[("E2", "N1")]["days_remaining"]) == ("2026-02-22", 21)
    assert res["time_barred"] == ["E1 / N1"]
    assert res["formula_verification"]["status"] == recalc_status
    # Day-count and rollover are facts: trigger day counted as day 1, and a Friday deadline moves to Sunday.
    cfg["rules"][0]["day_count"] = _efact("TRIGGER_DAY_INCLUDED", "Is the trigger day day 1?")
    cfg["rules"][0]["rollover"] = _efact("NEXT_WORKING_DAY", "Does a deadline on a non-working day move?")
    cfg["rules"][0]["calendar"] = _pc("SUN_THU", "Page 2, Clause 1.1")
    res = json.loads(_cli(NOTICE, ["--config-json", str(_json(tmp_path, "n2.json", cfg)), "--out", str(tmp_path / "n2.xlsx")]).stdout)
    rows = {(r["event_id"], r["rule_id"]): r for r in res["rows"]}
    # 8 Jan is day 1 -> day 28 is Wed 4 Feb (a working day, no rollover); 25 Jan day 1 -> Sat 21 Feb -> Sun 22 Feb.
    assert rows[("E1", "N1")]["deadline"] == "2026-02-04"
    assert rows[("E2", "N1")]["deadline"] == "2026-02-22"
    assert res["formula_verification"]["status"] == recalc_status


@pytest.mark.parametrize("path,field", [
    ("as_of_date", "as_of_date"), ("rules/0/period", "rules[N1].period"), ("rules/0/day_count", "rules[N1].day_count"),
    ("rules/0/rollover", "rules[N1].rollover"), ("rules/1/calendar", "rules[N2].calendar"),
    ("rules/0/condition_precedent", "rules[N1].condition_precedent"),
    ("events/1/dates/awareness_date", "events[E2].dates.awareness_date"),
    ("submissions/2/date", "submissions[E2|N1].date"),
    ("calendars/SUN_THU/holidays", "calendars.SUN_THU.holidays"),
])
def test_notice_missing_fact_asks_one_question(tmp_path: Path, path: str, field: str) -> None:
    cfg = _ncfg()
    cur: object = cfg
    parts = path.split("/")
    for p in parts[:-1]:
        cur = cur[int(p)] if isinstance(cur, list) else cur[p]
    cur.pop(parts[-1])
    env = json.loads(_cli(NOTICE, ["--config-json", str(_json(tmp_path, "n.json", cfg)), "--out", str(tmp_path / "n.xlsx")], 3).stdout)
    assert env["status"] == "NEEDS_ENGINEER" and env["ask_now"]["field"] == field and env["missing_count"] == 1
