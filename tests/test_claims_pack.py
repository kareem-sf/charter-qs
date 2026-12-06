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
    assert cpm.critical_path(net) == ["A", "B", "C", "D", "E"]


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


def test_tia_fragnet_delay_and_float_absorption(tmp_path: Path, recalc_status: str) -> None:
    xer = _xer(tmp_path / "p.xer")
    probe = json.loads(_cli(TIA, ["--xer", str(xer), "--probe"]).stdout)
    assert probe["p6_reproduction"]["mismatched_values"] == 0
    contract = {"key_activity_code": "E", "fragnets": [
        {"event_id": "EV1", "citation": "[SI-07]", "activities": [{"code": "X1", "name": "Late drawings", "calendar_id": "9", "duration_hours": 16}],
         "links": [{"pred": "B", "succ": "X1", "type": "FS", "lag_hours": 0}, {"pred": "X1", "succ": "C", "type": "FS", "lag_hours": 0}]},
        {"event_id": "EV2", "citation": "[Letter 12]", "activities": [{"code": "X2", "name": "Late sample approval", "calendar_id": "9", "duration_hours": 24}],
         "links": [{"pred": "F", "succ": "X2", "type": "FS", "lag_hours": 0}, {"pred": "X2", "succ": "E", "type": "FS", "lag_hours": 0}]},
    ]}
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
    bad = dict(contract, fragnets=[dict(contract["fragnets"][0], citation="")])
    _cli(TIA, ["--xer", str(xer), "--contract-json", str(_json(tmp_path, "bad.json", bad))], 3)


def test_tia_refuses_programme_it_cannot_reproduce(tmp_path: Path) -> None:
    xer = _xer(tmp_path / "p.xer")
    txt = xer.read_text(encoding="utf-8").replace("2026-01-11 17:00\t2026-01-11 17:00\t0", "2026-01-12 17:00\t2026-01-12 17:00\t0")
    xer.write_text(txt, encoding="utf-8")
    contract = {"key_activity_code": "E", "fragnets": [{"event_id": "EV1", "citation": "[SI-07]", "activities": [], "links": []}]}
    proc = _cli(TIA, ["--xer", str(xer), "--contract-json", str(_json(tmp_path, "c.json", contract)),
                      "--out-xlsx", str(tmp_path / "t.xlsx")], 5)
    assert "UNIMPACTED_BASELINE_NOT_REPRODUCED" in proc.stdout


# --------------------------------------------------------------------------------------------
# Quantum: CMAA printed figures
# --------------------------------------------------------------------------------------------
def _inp(v: str) -> dict:
    return {"value": v, "citation": "[home_office_overhead.pdf - Page 6]"}


def test_quantum_reproduces_cmaa_printed_eichleay_and_hudson(tmp_path: Path, recalc_status: str) -> None:
    cfg = {"currency": "USD", "methods": [
        {"method": "Eichleay", "inputs": {"cb": _inp("76866128"), "tb": _inp("381095333"), "oh": _inp("28918417"),
                                          "days": _inp("655"), "delay": _inp("235")},
         "steps": [{"name": "ratio", "op": "div", "args": ["cb", "tb"], "round_dp": 6},
                   {"name": "alloc", "op": "mul", "args": ["ratio", "oh"], "round_dp": 0},
                   {"name": "daily", "op": "div", "args": ["alloc", "days"], "round_dp": 0},
                   {"name": "hooh", "op": "mul", "args": ["daily", "delay"], "round_dp": 0}]},
        {"method": "Hudson", "inputs": {"pct": _inp("0.07"), "sum": _inp("68500000"), "days": _inp("365"), "delay": _inp("235")},
         "steps": [{"name": "annual", "op": "mul", "args": ["pct", "sum"]},
                   {"name": "daily", "op": "div", "args": ["annual", "days"], "round_dp": 0},
                   {"name": "hooh", "op": "mul", "args": ["daily", "delay"], "round_dp": 0}]},
    ]}
    res = json.loads(_cli(QUANTUM, ["--config-json", str(_json(tmp_path, "q.json", cfg)), "--out", str(tmp_path / "q.xlsx")]).stdout)
    by = {m["method"]: m for m in res["methods"]}
    assert (by["Eichleay"]["steps"]["alloc"], by["Eichleay"]["steps"]["daily"], by["Eichleay"]["result"]) == ("5832787", "8905", "2092675")
    assert (by["Hudson"]["steps"]["daily"], by["Hudson"]["result"]) == ("13137", "3087195")
    assert res["formula_verification"]["status"] == recalc_status


@pytest.mark.parametrize("mutate", ["uncited", "unknown_ref", "div_zero"])
def test_quantum_gates(tmp_path: Path, mutate: str) -> None:
    m = {"method": "M", "inputs": {"a": _inp("10"), "b": _inp("0" if mutate == "div_zero" else "2")},
         "steps": [{"name": "r", "op": "div", "args": ["a", "zz" if mutate == "unknown_ref" else "b"], "round_dp": 2}]}
    if mutate == "uncited":
        m["inputs"]["a"] = {"value": "10"}
    _cli(QUANTUM, ["--config-json", str(_json(tmp_path, "q.json", {"currency": "USD", "methods": [m]})),
                   "--out", str(tmp_path / "q.xlsx")], 3)


# --------------------------------------------------------------------------------------------
# Notices and time bars
# --------------------------------------------------------------------------------------------
def test_notice_register_calendar_and_working_day_deadlines(tmp_path: Path, recalc_status: str) -> None:
    cfg = {
        "as_of_date": "2026-02-01",
        "calendars": {"SUN_THU": {"weekend_isoweekdays": [5, 6], "holidays": ["2026-01-20"], "citation": "[Particular Conditions 1.1]"}},
        "rules": [
            {"rule_id": "N1", "trigger": "awareness_date", "period": 28, "unit": "CALENDAR_DAYS", "condition_precedent": True, "citation": "[GC 20.2.1]"},
            {"rule_id": "N2", "trigger": "awareness_date", "period": 10, "unit": "WORKING_DAYS", "calendar": "SUN_THU",
             "condition_precedent": False, "citation": "[PC 20.2.4]"},
        ],
        "events": [{"event_id": "E1", "dates": {"awareness_date": "2026-01-08"}, "citation": "[Diary]"},
                   {"event_id": "E2", "dates": {"awareness_date": "2026-01-25"}, "citation": "[Diary]"}],
        "submissions": [{"event_id": "E1", "rule_id": "N1", "date": "2026-02-06", "citation": "[L-1]"}],
    }
    res = json.loads(_cli(NOTICE, ["--config-json", str(_json(tmp_path, "n.json", cfg)), "--out", str(tmp_path / "n.xlsx")]).stdout)
    rows = {(r["event_id"], r["rule_id"]): r for r in res["rows"]}
    # 8 Jan + 28 days = 5 Feb; notice on 6 Feb is one day late under a condition precedent.
    assert (rows[("E1", "N1")]["deadline"], rows[("E1", "N1")]["status"]) == ("2026-02-05", "TIME_BARRED")
    # 10 working days after Thu 8 Jan, Fri/Sat weekend and 20 Jan holiday: 11,12,13,14,15,18,19,21,22,25 Jan.
    assert rows[("E1", "N2")]["deadline"] == "2026-01-25" and rows[("E1", "N2")]["status"] == "OVERDUE"
    assert (rows[("E2", "N1")]["deadline"], rows[("E2", "N1")]["days_remaining"]) == ("2026-02-22", 21)
    assert res["time_barred"] == ["E1 / N1"]
    assert res["formula_verification"]["status"] == recalc_status
    nodays = json.loads(json.dumps(cfg))
    nodays["rules"][0].pop("period")
    _cli(NOTICE, ["--config-json", str(_json(tmp_path, "bad.json", nodays)), "--out", str(tmp_path / "b.xlsx")], 3)
