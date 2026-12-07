"""Round-04 (D2) regressions. Each behaviour was first shown on real documents not used to develop it
(evals/agentic/rounds/round-04/D2.md); these small synthetic files only lock it in:
- schedules: out-of-sequence progress against completed predecessors, actuals after the data date, remaining =
  original on started work, percent / remaining contradictions, a field or a project start stated twice, calendar
  dates both working and non-working; the schedule audit is non-blocking (PROVISIONAL, findings with the questions);
- claims: the critical-float threshold a programme states is read and cited (never asked), event dates are compared
  with the data date, a fragnet without ties is flagged, the unreproduced-programme question comes first, rounding
  never blocks a delay figure, CPM refuses a calendar date stated two ways until the Engineer rules;
- notices: a period restated in figures only with another value, and a quote whose figure disagrees with its value;
- IFC unit: no built-in bound; evidence is reported and the unit is asked on the agent's request or a cited envelope;
- DXF: a hatch boundary path holding several loops is measured loop by loop, the hatch style decides holes, open
  outlines are listed with their actual gap; IFC: conflicted quantities stay in the inventory with both totals, and
  the unit check offers only definitional or documented units.
"""

from __future__ import annotations

import importlib.util
import json
import subprocess
import sys
from decimal import Decimal
from pathlib import Path

import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "_shared"))
import qs_schedule_engine as se  # noqa: E402
from qs_eitl import NeedsEngineer  # noqa: E402
from qs_qto_engine import (  # noqa: E402
    extract_ifc_qto,
    ifc_length_unit_check,
    ifc_unit_evidence,
    measure_dxf_layers,
    summarize_ifc_qto,
)

AUDIT = REPO_ROOT / "contractor" / "skills" / "tender-brief" / "scripts" / "audit_schedule_health.py"
TIA = REPO_ROOT / "claims" / "skills" / "delay-analysis-tia" / "scripts" / "run_delay_analysis.py"
NOTICE = REPO_ROOT / "claims" / "skills" / "notice-time-bar-tracker" / "scripts" / "track_notice_time_bars.py"
QUANTUM = REPO_ROOT / "claims" / "skills" / "delay-quantum" / "scripts" / "compute_delay_quantum.py"
RECONCILE = REPO_ROOT / "contractor" / "skills" / "qto-takeoff-verifier" / "scripts" / "reconcile_qto_vs_boq.py"


def _load(name: str, path: Path):  # noqa: ANN202
    spec = importlib.util.spec_from_file_location(name, path)
    mod = importlib.util.module_from_spec(spec)
    sys.path.insert(0, str(path.parent))
    spec.loader.exec_module(mod)
    return mod


claims_pack = _load("claims_pack_fixture", REPO_ROOT / "tests" / "test_claims_pack.py")
cpm = claims_pack.cpm


def _cli(script: Path, args: list[str], code: int) -> dict:
    r = subprocess.run([sys.executable, str(script), *args], capture_output=True, text=True, encoding="utf-8")
    assert r.returncode == code, r.stdout[-2000:] + r.stderr[-2000:]
    return json.loads(r.stdout)


def _eng(v: object, q: str = "Confirmed?") -> dict:
    return {"value": v, "source": {"type": "engineer", "question": q, "answer": str(v), "confirmed_at": "2026-12-07T10:00:00Z"}}


# ------------------------------------------------------------------------------------------------------------------
# Schedules
# ------------------------------------------------------------------------------------------------------------------
_CAL = "(0||CalendarData()((0||DaysOfWeek()(" + "".join(
    f"(0||{n}()(" + ("(0||0(s|08:00|f|16:00)())" if 2 <= n <= 6 else "") + "))" for n in range(1, 8)) + \
    "))(0||Exceptions()((0||0(d|46037)())(0||1(d|46037)((0||0(s|08:00|f|16:00)()))))))"


def _xer(path: Path, dup_start: bool = False) -> Path:
    proj_f = "proj_id\tproj_short_name\tlast_recalc_date\tplan_start_date" + ("\tplan_start_date" if dup_start else "")
    proj_r = "P1\tT\t2026-02-02 08:00\t2026-01-05 08:00" + ("\t2026-01-12 08:00" if dup_start else "")
    rows = ["ERMHDR\t19.12", "%T\tCALENDAR", "%F\tclndr_id\tclndr_name\tday_hr_cnt\tclndr_data", f"%R\tC1\tMon-Fri\t8\t{_CAL}",
            "%T\tPROJECT", f"%F\t{proj_f}", f"%R\t{proj_r}",
            "%T\tTASK", "%F\ttask_id\tproj_id\tclndr_id\ttask_code\ttask_type\tstatus_code\ttarget_drtn_hr_cnt"
            "\tremain_drtn_hr_cnt\ttotal_float_hr_cnt\trestart_date\treend_date\tact_start_date\tact_end_date",
            # A finished on 20 Jan; B started on 15 Jan (before A finished): historic out-of-sequence progress.
            "%R\tT1\tP1\tC1\tA\tTT_Task\tTK_Complete\t40\t0\t0\t\t\t2026-01-05 08:00\t2026-01-20 16:00",
            "%R\tT2\tP1\tC1\tB\tTT_Task\tTK_Active\t40\t40\t0\t\t2026-02-09 16:00\t2026-01-15 08:00\t",
            # C: actual start after the data date; D: not started with reduced remaining duration.
            "%R\tT3\tP1\tC1\tC\tTT_Task\tTK_Active\t16\t8\t0\t\t2026-02-10 16:00\t2026-02-05 08:00\t",
            "%R\tT4\tP1\tC1\tD\tTT_Task\tTK_NotStart\t16\t8\t0\t2026-02-11 08:00\t2026-02-11 16:00\t\t",
            "%T\tTASKPRED", "%F\ttask_pred_id\ttask_id\tpred_task_id\tpred_type\tlag_hr_cnt",
            "%R\tL1\tT2\tT1\tPR_FS\t0", "%R\tL2\tT3\tT2\tPR_SS\t0", "%R\tL3\tT4\tT3\tPR_FS\t0", "%E"]
    path.write_text("\r\n".join(rows), encoding="utf-8")
    return path


def test_progress_integrity_flags_on_xer(tmp_path: Path) -> None:
    r = se.parse_xer_file(_xer(tmp_path / "p.xer"))
    kinds = {(o["pred"], o["succ"]): o["kind"] for o in r["out_of_sequence_links"]}
    assert kinds[("A", "B")] == "SUCCESSOR_STARTED_BEFORE_PREDECESSOR_FINISHED"
    assert [a["activity"] for a in r["actuals_after_data_date"]] == ["C"]
    assert [a["activity"] for a in r["remaining_equals_original_on_started"]] == ["B"]
    assert any("remaining 8 h < original 16 h" in x for c in r["progress_contradictions"] for x in c["reasons"])
    m = r["dcma_14_health"]
    exc = m["calendar_exception_conflicts"]
    assert len(exc) == 1 and exc[0]["date"] == "2026-01-15" and exc[0]["working_and_non_working"]
    assert {s["value"] for s in exc[0]["statements"]} == {"non-working", "08:00-16:00"}
    pi = se.probe_schedule_structure(tmp_path / "p.xer")["progress_integrity"]
    assert {"OUT_OF_SEQUENCE_PROGRESS", "ACTUAL_DATE_AFTER_DATA_DATE", "REMAINING_EQUALS_ORIGINAL_ON_STARTED_WORK",
            "PROGRESS_FIELDS_CONTRADICT", "CALENDAR_DATE_WORKING_AND_NON_WORKING"} <= set(pi["flags"])


def test_a_field_stated_twice_is_a_document_conflict_resolved_only_by_a_ruling(tmp_path: Path) -> None:
    p = _xer(tmp_path / "d.xer", dup_start=True)
    m = se.parse_xer_file(p)["dcma_14_health"]
    assert m["project_start_conflict"] and [s["value"] for s in m["project_start_statements"]] == [
        "2026-01-05 08:00", "2026-01-12 08:00"]
    with pytest.raises(NeedsEngineer) as ei:
        se.assess_schedule_quality(se.parse_xer_file(p), {})
    q = next(x["question"] for x in ei.value.missing if x["field"].startswith("file_conflicts."))
    assert [o["value"] for o in q["options"]] == ["2026-01-05 08:00", "2026-01-12 08:00"]
    prov = ei.value.provisional  # non-blocking: every check is still measured
    assert prov["overall"] == "PROVISIONAL" and {c["check"] for c in prov["checks"]} >= {"leads", "lags", "invalid_dates"}
    ruled = se.parse_xer_file(p, field_rulings={"PROJECT|proj_id=P1|plan_start_date": "2026-01-05 08:00"})
    assert not ruled["dcma_14_health"]["duplicate_field_conflicts"]


def test_msp_percent_complete_contradicting_remaining_and_exception_conflict(tmp_path: Path) -> None:
    ns = "http://schemas.microsoft.com/project"
    xml = f"""<Project xmlns="{ns}"><Name>T</Name><StartDate>2026-01-05T08:00:00</StartDate>
<StatusDate>2026-02-02T08:00:00</StatusDate><MinutesPerDay>480</MinutesPerDay><CalendarUID>1</CalendarUID>
<Calendars><Calendar><UID>1</UID><Name>Std</Name><WeekDays>
<WeekDay><DayType>0</DayType><DayWorking>0</DayWorking><TimePeriod><FromDate>2026-01-19T00:00:00</FromDate><ToDate>2026-01-19T23:59:00</ToDate></TimePeriod></WeekDay>
<WeekDay><DayType>0</DayType><DayWorking>1</DayWorking><TimePeriod><FromDate>2026-01-19T00:00:00</FromDate><ToDate>2026-01-19T23:59:00</ToDate></TimePeriod>
<WorkingTimes><WorkingTime><FromTime>08:00:00</FromTime><ToTime>16:00:00</ToTime></WorkingTime></WorkingTimes></WeekDay>
</WeekDays></Calendar></Calendars><Tasks>
<Task><UID>1</UID><Name>A</Name><Duration>PT80H0M0S</Duration><RemainingDuration>PT40H0M0S</RemainingDuration>
<PercentComplete>20</PercentComplete><ActualStart>2026-01-05T08:00:00</ActualStart><Start>2026-01-05T08:00:00</Start>
<Finish>2026-01-16T16:00:00</Finish></Task></Tasks></Project>"""
    p = tmp_path / "m.xml"
    p.write_text(xml, encoding="utf-8")
    r = se.parse_msp_xml_file(p)
    assert any("percent complete 20 %" in x for c in r["progress_contradictions"] for x in c["reasons"])
    assert r["dcma_14_health"]["calendar_exception_conflicts"][0]["date"] == "2026-01-19"


def test_schedule_audit_without_config_asks_with_findings_and_a_provisional_result(tmp_path: Path) -> None:
    env = _cli(AUDIT, ["--schedule", str(_xer(tmp_path / "p.xer"))], 3)
    flags = {f["flag"] for f in env["findings_so_far"]}
    assert {"OUT_OF_SEQUENCE_PROGRESS", "PROVISIONAL_RESULT", "CALENDAR_DATE_WORKING_AND_NON_WORKING"} <= flags
    prov = next(f["result"] for f in env["findings_so_far"] if f["flag"] == "PROVISIONAL_RESULT")
    assert prov["overall"] == "PROVISIONAL" and prov["checks"]


# ------------------------------------------------------------------------------------------------------------------
# Claims: CPM and delay analysis
# ------------------------------------------------------------------------------------------------------------------
def test_cpm_refuses_a_calendar_date_stated_two_ways_until_the_engineer_rules(tmp_path: Path) -> None:
    x = claims_pack._xer(tmp_path / "p.xer")
    t = x.read_text(encoding="utf-8").replace(
        "(0||Exceptions()())", "(0||Exceptions()((0||0(d|46030)())(0||1(d|46030)((0||0(s|08:00|f|12:00)())))))")
    x.write_text(t, encoding="utf-8")
    with pytest.raises(cpm.EngineerDecision) as ei:
        cpm.load_network(x)
    opts = ei.value.options
    assert {o["value"] for o in opts} == {"non-working", "08:00-12:00"} and all(o["source"]["file"] for o in opts)
    net = cpm.load_network(x, option_overrides={"xer_field:CALENDAR:9:exception:2026-01-08": "non-working"})
    assert net is not None


def _tia(tmp: Path, contract: dict, code: int, xer: Path | None = None) -> dict:
    c = tmp / "c.json"
    c.write_text(json.dumps(contract), encoding="utf-8")
    return _cli(TIA, ["--xer", str(xer or claims_pack._xer(tmp / "p.xer")), "--contract-json", str(c),
                      "--out-xlsx", str(tmp / "t.xlsx")], code)


def test_threshold_stated_in_the_programme_is_read_and_cited_not_asked(tmp_path: Path) -> None:
    x = claims_pack._xer(tmp_path / "p.xer")
    t = x.read_text(encoding="utf-8").replace("plan_start_date\tplan_end_date", "plan_start_date\tplan_end_date\tcritical_drtn_hr_cnt")
    t = t.replace("2026-01-04 08:00\t2026-01-04 08:00\t\n", "2026-01-04 08:00\t2026-01-04 08:00\t\t0\n")
    x.write_text(t, encoding="utf-8")
    contract = claims_pack._tia_contract()
    contract["facts"].pop("critical_float_threshold_hours")
    res = _tia(tmp_path, contract, 0, x)
    led = [e for e in res["provenance"] if e["field"] == "facts.critical_float_threshold_hours"]
    assert led and led[0]["source"]["locator"].startswith("PROJECT proj_id=1 critical_drtn_hr_cnt")
    contract["facts"]["critical_float_threshold_hours"] = {"value": "8", "source": {
        "type": "document", "file": "Spec.pdf", "locator": "Clause 3.2: critical = float <= 8 h"}}
    env = _tia(tmp_path, contract, 3, x)
    assert env["ask_now"]["field"] == "facts.critical_float_threshold_hours"
    assert [o["value"] for o in env["ask_now"]["options"]] == ["0", "8"]


def test_event_dates_fragnet_ties_and_rounding_never_block_the_figures(tmp_path: Path) -> None:
    contract = claims_pack._tia_contract()
    contract["fragnets"][0]["event_date"] = _eng("2026-01-01", "When did EV1 occur?")  # before the 4 Jan data date
    contract["fragnets"][1]["links"] = []
    contract["facts"]["delay_reporting"].pop("rounding_mode")
    env = _tia(tmp_path, contract, 3)
    fields = [m["field"] for m in env["missing"]]
    assert {"fragnets[EV1].update_selection", "fragnets[EV2].logic_ties_confirmed"} <= set(fields)
    assert env["ask_now"]["impact"] == "DECISIVE"
    flags = {f["flag"] for f in env["findings_so_far"]}
    assert {"EVENT_BEFORE_DATA_DATE", "FRAGNET_HAS_NO_LOGIC", "PROVISIONAL_RESULT"} <= flags
    prov = next(f["result"] for f in env["findings_so_far"] if f["flag"] == "PROVISIONAL_RESULT")
    ev1 = next(s for s in prov["scenarios"] if s["scenario"] == "Individual: EV1")
    assert Decimal(ev1["delay_working_hours"]) == 24  # 3 working days of 8 h, unrounded while the mode is pending


def test_unreproduced_programme_is_asked_first_even_without_a_contract(tmp_path: Path) -> None:
    x = claims_pack._xer(tmp_path / "p.xer")
    x.write_text(x.read_text(encoding="utf-8").replace(
        "2026-01-11 17:00\t2026-01-11 17:00\t0", "2026-01-12 17:00\t2026-01-12 17:00\t0"), encoding="utf-8")
    env = _cli(TIA, ["--xer", str(x)], 3)
    assert env["ask_now"]["field"] == "facts.unreproduced_programme_acceptance"
    assert {o["value"] for o in env["ask_now"]["options"]} == {"ACCEPT_UNREPRODUCED_PROGRAMME", "REJECT"}
    assert any(f["flag"] == "P6_REPRODUCTION" and f["mismatched_values"] for f in env["findings_so_far"])


# ------------------------------------------------------------------------------------------------------------------
# Notices and quantum
# ------------------------------------------------------------------------------------------------------------------
def test_notice_scan_finds_figures_only_periods_stated_twice(tmp_path: Path) -> None:
    txt = ("20.1 Claims\nThe Contractor shall give notice not later than 28 days after he became aware of the event. "
           "Within 42 days he shall send the detailed claim.\n8.4 Extension\nNotice under Sub-Clause 20.1 shall be given "
           "within 30 days of the delay.\f9.9 Amendments\nThe Contractor shall give notice not later than 21 days after "
           "he became aware of the event. Payment within 7 days or 14 days.\n")
    p = tmp_path / "c.txt"
    p.write_text(txt, encoding="utf-8")
    r = subprocess.run([sys.executable, str(NOTICE), "--scan-text", str(p), "--clause-pattern", r"^\d+\.\d+ [A-Z]"],
                       capture_output=True, text=True, encoding="utf-8")
    d = json.loads(r.stdout)[0]
    kinds = {(c["kind"], tuple(c["values"])) for c in d["periods_stated_differently"]}
    assert ("RESTATED_SENTENCE", (21, 28)) in kinds and ("CROSS_REFERENCE", (28, 30, 42)) in kinds
    assert not any(c["values"] == [7, 14] for c in d["periods_stated_differently"])  # one sentence, two periods


def test_notice_quote_whose_figure_disagrees_with_its_value_is_a_conflict(tmp_path: Path) -> None:
    cfg = claims_pack._ncfg()
    cfg["rules"][0]["period"]["source"]["quote"] = "shall give notice not later than 30 days after becoming aware"
    p = tmp_path / "n.json"
    p.write_text(json.dumps(cfg), encoding="utf-8")
    env = _cli(NOTICE, ["--config-json", str(p), "--out", str(tmp_path / "n.xlsx")], 3)
    assert env["ask_now"]["field"] == "rules[N1].period"
    assert sorted(str(o["value"]) for o in env["ask_now"]["options"]) == ["28", "30"]
    rows = next(f["result"]["rows"] for f in env["findings_so_far"] if f["flag"] == "PROVISIONAL_RESULT")
    assert {(r["event_id"], r["rule_id"]) for r in rows} == {("E1", "N2"), ("E2", "N2")}


def test_engines_without_config_ask_instead_of_a_bare_exit(tmp_path: Path) -> None:
    assert _cli(NOTICE, [], 3)["ask_now"]["field"] == "rules"
    assert _cli(QUANTUM, ["--out", str(tmp_path / "q.xlsx")], 3)["ask_now"]["field"] == "methods"


# ------------------------------------------------------------------------------------------------------------------
# DXF and IFC
# ------------------------------------------------------------------------------------------------------------------
ezdxf = pytest.importorskip("ezdxf")


def test_hatch_loops_one_by_one_style_and_open_outline_gap(tmp_path: Path) -> None:
    doc = ezdxf.new("R2010")
    doc.header["$INSUNITS"] = 6
    ms = doc.modelspace()
    h = ms.add_hatch(dxfattribs={"layer": "H"})
    ep = h.paths.add_edge_path()  # two separate 2 x 2 squares stored in ONE boundary path (as some exporters do)
    for x0 in (0, 10):
        pts = [(x0, 0), (x0 + 2, 0), (x0 + 2, 2), (x0, 2)]
        for i in range(4):
            ep.add_line(pts[i], pts[(i + 1) % 4])
    h2 = ms.add_hatch(dxfattribs={"layer": "I"})
    h2.paths.add_polyline_path([(0, 0), (10, 0), (10, 10), (0, 10)], is_closed=True)
    h2.paths.add_polyline_path([(4, 4), (6, 4), (6, 6), (4, 6)], is_closed=True)
    h2.dxf.hatch_style = 2  # ignore islands: the inner loop is not a hole
    ms.add_lwpolyline([(0, 0), (4, 0), (4, 3), (0, 3)], close=True, dxfattribs={"layer": "ROOM"})
    ms.add_lwpolyline([(10, 0), (14, 0), (14, 3), (10, 3), (10, 0.05)], close=False, dxfattribs={"layer": "ROOM"})
    path = tmp_path / "h.dxf"
    doc.saveas(path)
    m = measure_dxf_layers(path)
    s = m["layer_qto_summary"]
    assert Decimal(s["H"]["raw_hatch_area"]) == 8 and Decimal(s["I"]["raw_hatch_area"]) == 100
    ch = m["drawing_checks"]
    assert not ch["hatches_with_open_boundary"]
    op = ch["unclosed_outlines"][0]
    assert op["ends_meet"] is False and op["end_gap"] == pytest.approx(0.05)
    cfg = {"tolerance_pct": _eng("0"), "dxf_files": [str(path)],
           "mappings": [{"master_boq_id": "R1", "source_type": "CAD_LAYER", "layer": "ROOM", "metric": "closed_area",
                         "unit": "m2", "boq_quantity": _eng("12"), "mapping_source": _eng("yes")}]}
    c = tmp_path / "r.json"
    c.write_text(json.dumps(cfg), encoding="utf-8")
    env = _cli(RECONCILE, ["--config-json", str(c), "--out", str(tmp_path / "o.xlsx")], 3)
    opts = {o["value"] for o in env["ask_now"]["options"]}
    assert opts == {"AS_MEASURED", "CLOSE_OUTLINES_WITH_GAP_UP_TO:0.05"} or any(v.startswith("CLOSE_OUTLINES_WITH_GAP_UP_TO:")
                                                                                 for v in opts)
    assert any(f["flag"] == "PROVISIONAL_RESULT" for f in env["findings_so_far"])
    cfg["outline_closing_tolerance"] = _eng("0.1", "Up to what gap is an outline closed?")
    c.write_text(json.dumps(cfg), encoding="utf-8")
    env = _cli(RECONCILE, ["--config-json", str(c), "--out", str(tmp_path / "o.xlsx")], 3)
    assert {o["value"] for o in env["ask_now"]["options"]} == {"AS_MEASURED", "CLOSE_OUTLINES_WITHIN_TOLERANCE"}


def _ifc(path: Path, prefix: str = "$", type_width: str | None = None) -> Path:
    rows = [f"#1=IFCSIUNIT(*,.LENGTHUNIT.,{prefix},.METRE.);", "#3=IFCUNITASSIGNMENT((#1));",
            "#5=IFCBUILDINGSTOREY('s0',$,'EG',$,$,$,$,$,.ELEMENT.,0.);",
            "#6=IFCBUILDINGSTOREY('s1',$,'OG',$,$,$,$,$,.ELEMENT.,2.7);",
            "#7=IFCEXTRUDEDAREASOLID($,$,$,2.7);", "#10=IFCWALL('w1',$,'W1',$,$,$,$,$);",
            "#11=IFCWALL('w2',$,'W2',$,$,$,$,$);", "#20=IFCQUANTITYLENGTH('Width',$,$,0.24);",
            "#22=IFCELEMENTQUANTITY('q1',$,'BaseQuantities',$,$,(#20));",
            "#23=IFCRELDEFINESBYPROPERTIES('r1',$,$,$,(#10,#11),#22);"]
    if type_width:
        rows += [f"#30=IFCQUANTITYLENGTH('Width',$,$,{type_width});",
                 "#31=IFCELEMENTQUANTITY('q2',$,'BaseQuantities',$,$,(#30));",
                 "#32=IFCWALLTYPE('t1',$,'WT',$,$,(#31),$,$,$,.STANDARD.);",
                 "#33=IFCRELDEFINESBYTYPE('r2',$,$,$,(#10),#32);"]
    path.write_text("ISO-10303-21;\nHEADER;\nFILE_SCHEMA(('IFC4'));\nENDSEC;\nDATA;\n" + "\n".join(rows)
                    + "\nENDSEC;\nEND-ISO-10303-21;\n", encoding="utf-8")
    return path


def test_conflicted_quantity_stays_in_the_inventory_with_both_totals(tmp_path: Path) -> None:
    s = summarize_ifc_qto(_ifc(tmp_path / "t.ifc", type_width="0.30"))
    inv = s["conflicted_quantities"][0]
    assert {r["value"]: Decimal(r["total"]) for r in inv["readings"]} == {"OCCURRENCE": Decimal("0.48"),
                                                                           "TYPE": Decimal("0.54")}
    assert any("CONFLICT" in x for x in s["quantity_sets_by_class"]["IFCWALL"]["BaseQuantities"])


def test_unit_check_offers_only_definitional_or_documented_units(tmp_path: Path) -> None:
    q = extract_ifc_qto(_ifc(tmp_path / "mm.ifc", ".MILLI."))
    ev = ifc_unit_evidence(q)  # always reported, never judged by a built-in bound
    assert ev["signals"]["storey_height"]["median"] == "2.7" and ev["readings"][0]["value"] == "DECLARED"
    assert ifc_length_unit_check(q) is None
    chk = ifc_length_unit_check(q, requested=True)
    allowed = {"1", "0.1", "0.01", "0.3048", "0.0254"}
    assert chk["candidates"] and all(c["value"] in allowed and c["basis"] == "DEFINITIONAL" for c in chk["candidates"])
    env = ifc_length_unit_check(q, envelopes={"storey_height": (Decimal("2.4"), Decimal("6"))})
    assert env is not None and "outside the cited envelope" in env["reasons"][0]
    doc = ifc_length_unit_check(extract_ifc_qto(_ifc(tmp_path / "mm2.ifc", ".MILLI.")), requested=True, documented_units=[
        {"name": "survey unit", "value": "0.5", "source": {"type": "document", "file": "BEP.pdf", "locator": "p. 4"}}])
    assert any(c["basis"] == "DOCUMENT" and c["value"] == "0.5" for c in doc["candidates"])
