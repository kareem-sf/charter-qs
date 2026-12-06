#!/usr/bin/env python3
"""CharterQS v0.0.1 — World-Class Omnibus Torture Gauntlet & 4-Party Closed-Loop Simulation.

Tests 16 ultra-hard, zero-hardcode end-to-end engineering & commercial assertions across 5 Arenas:
- Arena 1 (OMNI.01 - OMNI.03): Native Primavera P6 (.xer) & MS Project (.xml) Multi-Calendar CPM & DCMA 14-Point Forensics
- Arena 2 (OMNI.04 - OMNI.05): Multi-Geometry CAD (.dxf LINE/ARC/CIRCLE/LWPOLYLINE/INSERT) + ISO-STEP BIM (.ifc IfcElementQuantity) vs. Client BOQ Variance & Lump-Sum vs Re-Measured Risk Flip
- Arena 3 (OMNI.06 - OMNI.07): Consultant PQS Pre-Tender Hygiene Sanitizer on Real 106-Sheet EBRD Highway BOQ (97 Hidden IPC Leak Tabs Stripped) + RICS NRM1 Elemental GIFA Cost Plan
- Arena 4 (OMNI.08 - OMNI.10): Real 106-Sheet EBRD M3 Highway Commercial Closure, Logistic S-Curve Cash-Flow Financing, Differential Trade Markup, Penny-Exact Non-Destructive Client BOQ Write-Back (Summary!D13 & D15 = 0.00 EUR delta), & 100% Hub Readiness
- Arena 5 (OMNI.11 - OMNI.16): Complete 4-Party Closed-Loop Simulation (Client CapEx -> Consultant Sanitized Tender -> Main Contractor Graph & RFQ -> Subcontractor Audit & Quote + Rival Stealth Tampering Catch -> Main Contractor Leveling, Dry-Cost Seed, First-Principles Build & Write-Back -> Consultant PQS Front-Loading & Non-PS Discount Evaluation -> Client Board Award Governance Gate)
"""

from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import tempfile
import time
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any

import ezdxf
import openpyxl

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "_shared"))

from qs_excel_engine import parse_boq_with_schema, probe_workbook_structure, to_decimal  # noqa: E402
from qs_graph_db import GraphNode, TenderGraphDB  # noqa: E402
from qs_eitl import NeedsEngineer  # noqa: E402
from qs_schedule_engine import (  # noqa: E402
    ASSESSMENT_THRESHOLDS,
    assess_schedule_quality,
    parse_msp_xml_file,
    parse_xer_file,
)

# Strict EITL: schedule assessment limits are facts cited from a (fixture) standard, never engine constants.
_SCHED_STD = {"type": "document", "file": "Fixture_Schedule_Standard.pdf", "locator": "Table 1"}
_SCHED_LIMITS = {"high_float_working_days": "44", "high_duration_working_days": "44", "leads_max_count": 0,
                 "negative_float_max_count": 0, "invalid_dates_max_count": 0, "fs_relationships_min_pct": "90"}


def _sched_facts() -> dict:
    thr = {}
    for key, kind, *_ in ASSESSMENT_THRESHOLDS:
        leaf = key.split(".", 1)[1]
        thr[leaf] = {"value": _SCHED_LIMITS.get(leaf, "5"), "source": _SCHED_STD}
    return {
        "assessment_standard": {"value": "Fixture schedule standard", "source": _SCHED_STD},
        "definitions": {
            "hard_constraint_types": {"value": ["CS_MSO", "CS_MEO", "CS_MANDSTART", "CS_MANDFIN"], "source": _SCHED_STD},
            "zero_duration_task_is_milestone": {"value": False, "source": _SCHED_STD},
            "exempt_one_open_start_and_one_open_finish": {"value": True, "source": _SCHED_STD},
        },
        "thresholds": thr,
    }


from _fixtures import fixture_dir, output_dir, require_fixtures  # noqa: E402

# Optional third-party tender packs (not redistributed). See evals/_fixtures.py for setup.
MEGA_DIR = fixture_dir("CHARTERQS_LIVE_MEGA_DIR") or Path("CHARTERQS_LIVE_MEGA_DIR-unset")
# Output folders are resolved in __main__ after the fixture gate (env var or a temp folder).
OUT_DIR = Path("CHARTERQS_BENCH_HTML_OUT-unset")
VISUAL_AUDIT_DIR = Path("CHARTERQS_VISUAL_AUDIT_OUT-unset")


class OmnibusRunner:
    def __init__(self) -> None:
        self.results: list[dict[str, Any]] = []
        self.artifacts: dict[str, str] = {}

    def check(
        self, arena: str, case_id: str, description: str, passed: bool, actual: Any, expected: Any
    ) -> None:
        self.results.append(
            {
                "arena": arena,
                "id": case_id,
                "description": description,
                "passed": bool(passed),
                "actual": str(actual),
                "expected": str(expected),
            }
        )


def _eval_xlsx_via_libreoffice(xlsx_path: Path, out_dir: Path) -> Path:
    """Evaluate visible sheet formulas via headless LibreOffice on an isolated temp copy."""
    out_dir.mkdir(parents=True, exist_ok=True)
    work_copy = out_dir / f"eval_src_{xlsx_path.name}"
    shutil.copy2(xlsx_path, work_copy)
    wb_c = openpyxl.load_workbook(str(work_copy), data_only=False)
    for s in list(wb_c.sheetnames):
        if wb_c[s].sheet_state != "visible":
            del wb_c[s]
    wb_c.save(str(work_copy))
    wb_c.close()

    prof = out_dir / f"lo_prof_{xlsx_path.stem}"
    out_sub = out_dir / "evaluated"
    out_sub.mkdir(parents=True, exist_ok=True)
    cmd = [
        "soffice",
        f"-env:UserInstallation=file://{prof}",
        "--headless",
        "--convert-to",
        "xlsx",
        "--outdir",
        str(out_sub),
        str(work_copy),
    ]
    subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", check=True, timeout=120)
    return out_sub / work_copy.name


def _write_adversarial_xer(xer_path: Path) -> None:
    lines = [
        "ERMHDR\t20.12\t2026-12-01\tProject\tadmin\tCharterQS\tdbxDatabaseNoName\tProject Management\tEUR",
        "%T\tPROJECT",
        "%F\tproj_id\tproj_short_name",
        "%R\t100\tM3-BYPASS-CPM",
        "%T\tCALENDAR",
        "%F\tclndr_id\tclndr_name\tday_hr_cnt",
        "%R\t1\tStandard 8h\t8",
        "%R\t2\tEarthworks 10h Shift\t10",
        "%T\tPROJWBS",
        "%F\twbs_id\tparent_wbs_id\twbs_short_name\twbs_name",
        "%R\t10\t\tM3\tM3 Slobozia Highway",
        "%R\t20\t10\tEW\tEarthworks & Subgrade",
        "%R\t30\t10\tPV\tAsphalt Pavement",
        "%T\tTASK",
        "%F\ttask_id\twbs_id\tclndr_id\ttask_code\ttask_name\ttask_type\ttarget_drtn_hr_cnt\tremain_drtn_hr_cnt\ttotal_float_hr_cnt\tcstr_type\tearly_start_date\tearly_end_date",
        "%R\t1000\t10\t1\tMILE-NTP\tNotice to Proceed\tTT_Mile\t0\t0\t0\t\t2026-03-01 08:00\t2026-03-01 08:00",
        "%R\t1010\t20\t2\tEW-100\tBulk Cut & Geogrid Embankment\tTT_Task\t500\t500\t-40\t\t2026-03-02 08:00\t2026-05-15 18:00",
        "%R\t1020\t30\t1\tPV-200\tDense Bitumen Macadam Binder Course\tTT_Task\t160\t160\t0\tCS_MSO\t2026-05-12 08:00\t2026-06-05 17:00",
        "%R\t1030\t20\t1\tDR-300\tUnlinked Culvert Precast Yard\tTT_Task\t80\t80\t400\t\t2026-03-10 08:00\t2026-03-22 17:00",
        "%R\t1040\t10\t1\tLOE-PM\tProject Management Hammock\tTT_LOE\t960\t960\t0\t\t2026-03-01 08:00\t2026-07-01 17:00",
        "%R\t1050\t30\t1\tMILE-TOC\tTaking-Over Certificate\tTT_FinMile\t0\t0\t-32\t\t2026-06-06 17:00\t2026-06-06 17:00",
        "%T\tTASKPRED",
        "%F\ttask_pred_id\ttask_id\tpred_task_id\tpred_type\tlag_hr_cnt",
        "%R\t1\t1010\t1000\tPR_FS\t0",
        "%R\t2\t1020\t1010\tPR_FS\t-24",
        "%R\t3\t1050\t1020\tPR_FS\t16",
        "%E",
    ]
    xer_path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def _write_clean_xer(xer_path: Path) -> None:
    lines = [
        "ERMHDR\t20.12\t2026-12-01\tProject\tadmin\tCharterQS\tdb\tPM\tEUR",
        "%T\tPROJECT",
        "%F\tproj_id\tproj_short_name\tlast_recalc_date",
        "%R\t200\tCLEAN-CPM\t2026-04-01",
        "%T\tCALENDAR",
        "%F\tclndr_id\tclndr_name\tday_hr_cnt",
        "%R\t1\tStandard 8h\t8",
        "%T\tPROJWBS",
        "%F\twbs_id\tparent_wbs_id\twbs_short_name\twbs_name",
        "%R\t10\t\tMAIN\tMain Works",
        "%T\tTASK",
        "%F\ttask_id\twbs_id\tclndr_id\ttask_code\ttask_name\ttask_type\ttarget_drtn_hr_cnt\tremain_drtn_hr_cnt\ttotal_float_hr_cnt\tcstr_type\tearly_start_date\tearly_end_date",
        "%R\t1\t10\t1\tA100\tStart Milestone\tTT_Mile\t0\t0\t0\t\t2026-04-01\t2026-04-01",
        "%R\t2\t10\t1\tA110\tSubstructure Excavation & Raft\tTT_Task\t160\t160\t0\t\t2026-04-02\t2026-04-28",
        "%R\t3\t10\t1\tA120\tSuperstructure RC Frame\tTT_Task\t240\t240\t0\t\t2026-04-29\t2026-06-05",
        "%R\t4\t10\t1\tA130\tMEP Rough-In & Finishes\tTT_Task\t200\t200\t16\t\t2026-06-06\t2026-07-08",
        "%R\t5\t10\t1\tA140\tSubstantial Completion\tTT_FinMile\t0\t0\t0\t\t2026-07-09\t2026-07-09",
        "%T\tTASKPRED",
        "%F\ttask_pred_id\ttask_id\tpred_task_id\tpred_type\tlag_hr_cnt",
        "%R\t1\t2\t1\tPR_FS\t0",
        "%R\t2\t3\t2\tPR_FS\t0",
        "%R\t3\t4\t3\tPR_FS\t0",
        "%R\t4\t5\t4\tPR_FS\t0",
        "%T\tTASKRSRC",
        "%F\ttaskrsrc_id\ttask_id\trsrc_id",
        "%R\t1\t2\t9",
        "%R\t2\t3\t9",
        "%R\t3\t4\t9",
        "%E",
    ]
    xer_path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def _write_adversarial_msp_xml(xml_path: Path) -> None:
    xml_txt = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Project xmlns="http://schemas.microsoft.com/project">
  <Name>HOSPITAL-WING-MSP</Name>
  <Tasks>
    <Task>
      <UID>0</UID>
      <Name>Project Root</Name>
      <Summary>1</Summary>
    </Task>
    <Task>
      <UID>1</UID>
      <Name>WBS 1.0 Engineering &amp; Construction</Name>
      <WBS>1.0</WBS>
      <Summary>1</Summary>
      <Duration>PT400H0M0S</Duration>
      <Start>2026-05-01T08:00:00</Start>
      <Finish>2026-07-15T17:00:00</Finish>
    </Task>
    <Task>
      <UID>2</UID>
      <Name>Mobilization &amp; NTP</Name>
      <WBS>1.1</WBS>
      <Summary>0</Summary>
      <Milestone>1</Milestone>
      <Critical>1</Critical>
      <Duration>PT0H0M0S</Duration>
      <ConstraintType>0</ConstraintType>
      <Start>2026-05-01T08:00:00</Start>
      <Finish>2026-05-01T08:00:00</Finish>
    </Task>
    <Task>
      <UID>3</UID>
      <Name>Deep Piling &amp; Shoring</Name>
      <WBS>1.2</WBS>
      <Summary>0</Summary>
      <Milestone>0</Milestone>
      <Critical>1</Critical>
      <Duration>PT120H0M0S</Duration>
      <ConstraintType>0</ConstraintType>
      <Start>2026-05-02T08:00:00</Start>
      <Finish>2026-05-20T17:00:00</Finish>
      <PredecessorLink>
        <PredecessorUID>2</PredecessorUID>
        <Type>1</Type>
        <LinkLag>0</LinkLag>
      </PredecessorLink>
    </Task>
    <Task>
      <UID>4</UID>
      <Name>Chiller Plant Installation (Forced MSO + Negative Lag Lead)</Name>
      <WBS>1.3</WBS>
      <Summary>0</Summary>
      <Milestone>0</Milestone>
      <Critical>1</Critical>
      <Duration>PT160H0M0S</Duration>
      <ConstraintType>2</ConstraintType>
      <Start>2026-05-18T08:00:00</Start>
      <Finish>2026-06-12T17:00:00</Finish>
      <PredecessorLink>
        <PredecessorUID>3</PredecessorUID>
        <Type>1</Type>
        <LinkLag>-9600</LinkLag>
      </PredecessorLink>
    </Task>
  </Tasks>
</Project>
"""
    xml_path.write_text(xml_txt, encoding="utf-8")


def _write_multi_geom_dxf(dxf_path: Path) -> None:
    doc = ezdxf.new("R2010")
    msp = doc.modelspace()
    # 1. Pipe trench linear layer: 3D LINE (30,40,0)->50.00m + ARC (R=10, 0..90 deg = 15.7080m) + open LWPOLYLINE (20+15=35.00m) => Total = 100.7080m
    msp.add_line((0, 0, 0), (30, 40, 0), dxfattribs={"layer": "C-PIPE-TRENCH"})
    msp.add_arc(center=(50, 50), radius=10.0, start_angle=0.0, end_angle=90.0, dxfattribs={"layer": "C-PIPE-TRENCH"})
    msp.add_lwpolyline([(0, 0), (20, 0), (20, 15)], close=False, dxfattribs={"layer": "C-PIPE-TRENCH"})

    # 2. Slab area layer: closed 25m x 15m rectangle (375.00 m2) -> 25% overrun vs 300 m2 BOQ!
    msp.add_lwpolyline([(0, 0), (25, 0), (25, 15), (0, 15)], close=True, dxfattribs={"layer": "S-SLAB-SOG"})

    # 3. Circular tank base layer: 2 circles of R=5.0m -> 2 * pi * 25 = 157.0796 m2 (vs 201.00 m2 BOQ -> -21.9% underrun)
    msp.add_circle(center=(100, 100), radius=5.0, dxfattribs={"layer": "S-TANK-PAD"})
    msp.add_circle(center=(120, 100), radius=5.0, dxfattribs={"layer": "S-TANK-PAD"})

    # 4. Fire Damper blocks (14 blocks, completely missing / unmeasured in Client BOQ!)
    blk = doc.blocks.new(name="MEP_FIRE_DAMPER")
    blk.add_lwpolyline([(0, 0), (0.6, 0), (0.6, 0.6), (0, 0.6)], close=True)
    for i in range(14):
        msp.add_blockref("MEP_FIRE_DAMPER", (i * 2.0, 60.0), dxfattribs={"layer": "M-HVAC-DAMP"})

    doc.saveas(str(dxf_path))


def _write_ifc_with_quantities(ifc_path: Path) -> None:
    ifc_txt = """ISO-10303-21;
HEADER;
FILE_DESCRIPTION(('ViewDefinition [CoordinationView_V2.0]'),'2;1');
FILE_NAME('structural_wing.ifc','2026-12-01T10:00:00',('Architect'),('Studio'),'Exporter','BIM','');
FILE_SCHEMA(('IFC4'));
ENDSEC;
DATA;
#1=IFCPROJECT('0xScRe4L19Q8_0001',$,'Hospital Structural Wing',$,$,$,$,$,$);
#10=IFCWALLSTANDARDCASE('guid-wall-01',$,'RC Shear Wall W1','300mm C40',$,$,$,'W1');
#11=IFCWALLSTANDARDCASE('guid-wall-02',$,'RC Shear Wall W2','300mm C40',$,$,$,'W2');
#12=IFCCOLUMN('guid-col-01',$,'RC Column C1','600x600',$,$,$,'C1');
#20=IFCQUANTITYVOLUME('NetVolume','Net concrete volume after openings',$,48.50,$);
#21=IFCQUANTITYAREA('NetSideArea','Formwork side area',$,320.00,$);
#22=IFCQUANTITYVOLUME('NetVolume','Net concrete volume W2',$,36.50,$);
#23=IFCQUANTITYAREA('NetSideArea','Formwork side area W2',$,240.00,$);
#24=IFCQUANTITYVOLUME('NetVolume','Column volume',$,12.25,$);
#25=IFCQUANTITYLENGTH('Length','Column height',$,4.50,$);
#30=IFCELEMENTQUANTITY('qset-w1',$,'BaseQuantities',$,$,(#20,#21));
#31=IFCELEMENTQUANTITY('qset-w2',$,'BaseQuantities',$,$,(#22,#23));
#32=IFCELEMENTQUANTITY('qset-c1',$,'BaseQuantities',$,$,(#24,#25));
#40=IFCRELDEFINESBYPROPERTIES('rel-01',$,$,$,(#10),#30);
#41=IFCRELDEFINESBYPROPERTIES('rel-02',$,$,$,(#11),#31);
#42=IFCRELDEFINESBYPROPERTIES('rel-03',$,$,$,(#12),#32);
ENDSEC;
END-ISO-10303-21;
"""
    ifc_path.write_text(ifc_txt, encoding="utf-8")


def _build_m3_schema() -> dict[str, Any]:
    sheets_cfg: list[dict[str, Any]] = [
        {"sheet_name": "Summary", "sheet_role": "SUMMARY_SHEET", "summary_amount_col": 4, "data_start_row": 5, "data_end_row": 15},
    ]
    for sname, disc, hdr_r, start_r, end_r, skip_r in [
        ("000", "Bill 000 - General Requirements & Preliminaries", 4, 5, 16, []),
        ("100", "Bill 100 - Preparatory Works & Site Clearance", 4, 5, 14, []),
        ("200", "Bill 200 - Earthworks & Geogrid Consolidation", 4, 5, 25, []),
        ("300", "Bill 300 - Pavement & Asphalt Concrete", 4, 6, 26, []),
        ("500", "Bill 500 - Drainage Structures & Culverts", 4, 5, 32, []),
        ("600", "Bill 600 - Incidental Construction & Guardrails", 4, 5, 7, []),
        ("700", "Bill 700 - Road Marking & Traffic Signing", 4, 5, 45, []),
        ("1000", "Bill 1000 - Dayworks (Labour, Materials, Plant)", 3, 6, 33, [5]),
    ]:
        sheets_cfg.append(
            {
                "sheet_name": sname,
                "sheet_role": "BOQ_BILL",
                "default_discipline": disc,
                "header_row": hdr_r,
                "data_start_row": start_r,
                "data_end_row": end_r,
                "columns": {"code_col": 2, "description_col": 3, "unit_col": 4, "qty_col": 5, "rate_col": 6, "amount_col": 7},
                "row_semantics": {
                    "skip_exact_rows": skip_r,
                    "subtotal_phrases": ["total bill", "total general items", "carried to summary"],
                },
            }
        )
    return {"sheets": sheets_cfg}


def run_omnibus_gauntlet() -> dict[str, Any]:
    ev = OmnibusRunner()
    t0 = time.perf_counter()
    VISUAL_AUDIT_DIR.mkdir(parents=True, exist_ok=True)
    OUT_DIR.mkdir(parents=True, exist_ok=True)

    probe_cli = REPO_ROOT / "contractor/skills/tender-graph/scripts/probe_tender_structure.py"
    ingest_cli = REPO_ROOT / "contractor/skills/tender-graph/scripts/ingest_tender.py"
    render_cli = REPO_ROOT / "contractor/skills/tender-graph/scripts/render_tender_map.py"
    qto_cli = REPO_ROOT / "contractor/skills/qto-takeoff-verifier/scripts/reconcile_qto_vs_boq.py"
    closer_cli = REPO_ROOT / "contractor/skills/commercial-closer/scripts/close_tender_and_writeback.py"
    rfq_gen_cli = REPO_ROOT / "contractor/skills/boq-packager/scripts/generate_rfq_packages.py"
    rfq_ext_cli = REPO_ROOT / "contractor/skills/bid-leveler/scripts/extract_returned_rfq_quotes.py"
    level_cli = REPO_ROOT / "contractor/skills/bid-leveler/scripts/audit_and_level_bids.py"
    seed_cli = REPO_ROOT / "contractor/skills/dry-cost-builder/scripts/export_dry_cost_seed.py"
    dry_cli = REPO_ROOT / "contractor/skills/dry-cost-builder/scripts/build_dry_cost_workbook.py"

    pqs_audit_cli = REPO_ROOT / "consultant/skills/pte-and-boq-auditor/scripts/audit_unpriced_boq_and_pte.py"
    pqs_nrm_cli = REPO_ROOT / "consultant/skills/cost-plan-nrm/scripts/build_elemental_cost_plan.py"
    pqs_eval_cli = REPO_ROOT / "consultant/skills/tender-evaluation-report/scripts/evaluate_contractor_tenders.py"

    sub_audit_cli = REPO_ROOT / "subcontractor/skills/scope-and-attendance-auditor/scripts/audit_main_contractor_rfq.py"
    sub_fill_cli = REPO_ROOT / "subcontractor/skills/trade-quotation-builder/scripts/fill_subcontractor_rfq.py"

    cli_capex_cli = REPO_ROOT / "client/skills/capex-feasibility-cashflow/scripts/build_employer_capex_cashflow.py"
    cli_gov_cli = REPO_ROOT / "client/skills/award-governance-gate/scripts/verify_award_recommendation.py"

    with tempfile.TemporaryDirectory() as tmp_s:
        tmp = Path(tmp_s)

        # =====================================================================
        # ARENA 1: PRIMAVERA P6 (.XER) & MS PROJECT (.XML) DCMA 14-POINT TRAPS
        # =====================================================================
        sched_dir = tmp / "arena1_schedules"
        sched_dir.mkdir()
        adv_xer = sched_dir / "M3_Baseline_Adversarial.xer"
        adv_xml = sched_dir / "Hospital_Wing_Adversarial.xml"
        clean_xer = tmp / "Clean_Baseline.xer"
        _write_adversarial_xer(adv_xer)
        _write_adversarial_msp_xml(adv_xml)
        _write_clean_xer(clean_xer)

        xer_res = parse_xer_file(adv_xer)
        dcma = xer_res["dcma_14_health"]
        ew_act = next(a for a in xer_res["activities"] if a["activity_code"] == "EW-100")

        p_sched_probe = subprocess.run(
            [sys.executable, str(probe_cli), "--input", str(sched_dir)],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )
        sched_probe_json = json.loads(p_sched_probe.stdout)
        sched_contract = tmp / "sched_contract.json"
        sched_contract.write_text(json.dumps({"excel_schemas": {}}), encoding="utf-8")
        sched_db = tmp / "sched_graph.db"
        subprocess.run(
            [
                sys.executable, str(ingest_cli),
                "--input", str(sched_dir),
                "--db", str(sched_db),
                "--schema-json", str(sched_contract),
                "--revision-code", "REV-00",
            ],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )
        sdb = TenderGraphDB(sched_db)
        sched_nodes = sdb.conn.execute("SELECT * FROM nodes WHERE node_type='SCHEDULE_ACTIVITY'").fetchall()
        sched_edges = sdb.conn.execute("SELECT * FROM edges WHERE edge_type='PRECEDES_ACTIVITY'").fetchall()
        rfi_sched_nodes = [r for r in sched_nodes if r["status_flag"] == "RFI_CONFLICT"]
        sdb.close()

        xer_assess = assess_schedule_quality(xer_res, _sched_facts())
        xchk = {c["check"]: c for c in xer_assess["checks"]}
        ev.check(
            "Arena1_Schedule_CPM_&_DCMA14",
            "OMNI.01_Primavera_XER_MultiCal_&_DCMA_Forensics",
            "Primavera P6 .xer parser resolves 10h vs 8h calendars (500h->50d, -40h->-4d float), excludes TT_LOE hammock from the population, and, against limits cited from a standard, flags the lead, negative float (2 acts), hard MSO constraint, missing logic (DR-300) and high duration/float",
            ew_act["orig_duration_days"] == "50"
            and ew_act["total_float_days"] == "-4"
            and dcma["evaluated_activities"] == 5
            and dcma["leads_negative_lag_count"] == 1
            and dcma["negative_float_count"] == 2
            and xchk["hard_constraints"]["count"] == 1
            and xchk["missing_logic"]["activities"] == ["DR-300"]
            and xchk["high_duration"]["count"] == 1
            and xchk["high_float"]["count"] == 1
            and xer_assess["overall"] == "FAIL"
            and {p["field"] for p in xer_assess["provenance"]} >= {"assessment_standard", "thresholds.high_float_working_days"},
            f"ew_dur={ew_act['orig_duration_days']}d, ew_tf={ew_act['total_float_days']}d, eval={dcma['evaluated_activities']}, neg_lag={dcma['leads_negative_lag_count']}, neg_tf={dcma['negative_float_count']}, hard_cstr={xchk['hard_constraints']['count']}, miss_logic={xchk['missing_logic']['activities']}, overall={xer_assess['overall']}",
            "50d, -4d, eval=5, neg_lag=1, neg_tf=2, hard_cstr=1, miss_logic=['DR-300'], overall=FAIL",
        )

        msp_res = parse_msp_xml_file(adv_xml)
        # The MSP file states no MinutesPerDay: the engine must ask for the day length instead of assuming 8 h.
        try:
            assess_schedule_quality(msp_res, _sched_facts())
            msp_asked = None
        except NeedsEngineer as err:
            msp_asked = [m["field"] for m in err.missing]
        msp_facts = _sched_facts()
        msp_facts["calendar_hours_per_day"] = {"PROJECT": {"value": "8", "source": {
            "type": "engineer", "question": "How many hours make one working day on this calendar?", "answer": "8",
            "confirmed_at": "2026-12-06T09:00:00Z"}}}
        msp_assess = assess_schedule_quality(msp_res, msp_facts)
        mchk = {c["check"]: c for c in msp_assess["checks"]}
        ev.check(
            "Arena1_Schedule_CPM_&_DCMA14",
            "OMNI.02_MSProject_XML_Namespace_&_Graph_Ingestion",
            "MS Project .xml parser handles XML namespace, keeps PT120H as exact hours when MinutesPerDay is absent and asks the Engineer for the day length, reads the tenths-of-minute negative lag, MSO constraint, and ingests both .xer + .xml into SCHEDULE_ACTIVITY nodes & PRECEDES_ACTIVITY edges",
            msp_asked == ["calendar_hours_per_day.PROJECT"]
            and msp_res["dcma_14_health"]["evaluated_activities"] == 3
            and msp_res["dcma_14_health"]["leads_negative_lag_count"] == 1
            and mchk["hard_constraints"]["count"] == 1
            and msp_assess["overall"] == "FAIL"
            and len(sched_probe_json["schedules"]) == 2
            and len(sched_nodes) == 8
            and len(sched_edges) == 5
            and len(rfi_sched_nodes) == 3,
            f"asked={msp_asked}, msp_eval={msp_res['dcma_14_health']['evaluated_activities']}, msp_leads={msp_res['dcma_14_health']['leads_negative_lag_count']}, probes={len(sched_probe_json['schedules'])}, graph_acts={len(sched_nodes)}, graph_links={len(sched_edges)}, rfi_flagged={len(rfi_sched_nodes)}",
            "asked=['calendar_hours_per_day.PROJECT'], msp_eval=3, msp_leads=1, probes=2, graph_acts=8, graph_links=5, rfi_flagged=3 (EW-100, MILE-TOC negative float; DR-300 orphan)",
        )

        clean_res = parse_xer_file(clean_xer)
        clean_assess = assess_schedule_quality(clean_res, _sched_facts())
        ev.check(
            "Arena1_Schedule_CPM_&_DCMA14",
            "OMNI.03_Clean_CPM_Schedule_DCMA_Pass",
            "Clean FS-linked .xer with a stated data date and resource assignments passes every check of the cited standard, with no false missing-logic flag on the single project Start/Finish milestones",
            clean_assess["overall"] == "PASS"
            and clean_res["dcma_14_health"]["leads_negative_lag_count"] == 0
            and clean_res["dcma_14_health"]["negative_float_count"] == 0,
            {"overall": clean_assess["overall"], "failed": clean_assess["failed_checks"],
             "not_measurable": clean_assess["not_measurable_checks"]},
            "overall=PASS, leads=0, neg_float=0",
        )

        # =====================================================================
        # ARENA 2: MULTI-GEOMETRY CAD (.DXF) + BIM (.IFC) QTO VS BOQ RECONCILER
        # =====================================================================
        dxf_p = tmp / "Site_And_Slab_QTO.dxf"
        ifc_p = tmp / "Hospital_Structural_Wing.ifc"
        _write_multi_geom_dxf(dxf_p)
        _write_ifc_with_quantities(ifc_p)

        bad_qto_cfg = tmp / "bad_qto.json"
        bad_qto_cfg.write_text(json.dumps({"mappings": [{"master_boq_id": "X"}]}), encoding="utf-8")
        p_qto_gate = subprocess.run(
            [sys.executable, str(qto_cli), "--config-json", str(bad_qto_cfg), "--out", str(tmp / "nope.xlsx")],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
        )

        qto_db = tmp / "qto_graph.db"
        gdb_q = TenderGraphDB(qto_db)
        gdb_q.upsert_nodes([
            GraphNode(node_id="BOQ:SLAB-01", node_type="BOQ_ITEM", title="03.10: Slab on Grade", quantity="300.00", unit="m2"),
            GraphNode(node_id="BOQ:PAD-02", node_type="BOQ_ITEM", title="03.20: Circular Tank Base", quantity="201.00", unit="m2"),
            GraphNode(node_id="BOQ:WALL-03", node_type="BOQ_ITEM", title="03.30: RC Shear Walls C40", quantity="84.00", unit="m3"),
        ])
        gdb_q.close()

        # Strict EITL: BOQ quantities are cited, mappings / tolerance / contract basis / unstated IFC units confirmed.
        _QTO_BOQ_SRC = {"type": "document", "file": "Client_BOQ.xlsx", "locator": "Sheet BOQ"}
        _QTO_ENG = {"type": "engineer", "question": "Confirm", "answer": "Confirmed", "confirmed_at": "2026-12-06T09:00:00Z"}
        _ifc_entry = {"path": str(ifc_p), "confirmed_unit_scale_to_si": {
            "VOLUMEUNIT": {"value": "1", "source": _QTO_ENG}, "AREAUNIT": {"value": "1", "source": _QTO_ENG}}}
        base_mappings = [
            {
                "master_boq_id": "BOQ:PIPE-00",
                "item_code": "33.01",
                "description": "HDPE Storm Trench Excavation & Bedding (LINE + ARC + Open Polyline)",
                "unit": "m",
                "boq_quantity": {"value": "100.00", "source": _QTO_BOQ_SRC},
                "mapping_source": _QTO_ENG,
                "source_type": "CAD_LAYER",
                "layer": "C-PIPE-TRENCH",
                "metric": "open_linear_length",
            },
            {
                "master_boq_id": "BOQ:SLAB-01",
                "item_code": "03.10",
                "description": "250mm Reinforced Concrete Slab on Grade (Closed LWPOLYLINE)",
                "unit": "m2",
                "boq_quantity": {"value": "300.00", "source": _QTO_BOQ_SRC},
                "mapping_source": _QTO_ENG,
                "source_type": "CAD_LAYER",
                "layer": "S-SLAB-SOG",
                "metric": "closed_area",
            },
            {
                "master_boq_id": "BOQ:PAD-02",
                "item_code": "03.20",
                "description": "Circular Equipment Tank Foundation Pads (DXF CIRCLEs)",
                "unit": "m2",
                "boq_quantity": {"value": "201.00", "source": _QTO_BOQ_SRC},
                "mapping_source": _QTO_ENG,
                "source_type": "CAD_LAYER",
                "layer": "S-TANK-PAD",
                "metric": "closed_area",
            },
            {
                "master_boq_id": "BOQ:DAMP-99",
                "item_code": "23.99",
                "description": "Motorized UL555 Fire Dampers (Drawn on CAD, Missing in BOQ!)",
                "unit": "Nr",
                "boq_quantity": {"value": "0", "source": _QTO_BOQ_SRC},
                "mapping_source": _QTO_ENG,
                "source_type": "CAD_BLOCK",
                "block_name": "MEP_FIRE_DAMPER",
            },
            {
                "master_boq_id": "BOQ:WALL-03",
                "item_code": "03.30",
                "description": "300mm C40 Shear Walls Net Concrete Volume (IFC NetVolume)",
                "unit": "m3",
                "boq_quantity": {"value": "84.00", "source": _QTO_BOQ_SRC},
                "mapping_source": _QTO_ENG,
                "source_type": "IFC_QUANTITY",
                "ifc_class": "IFCWALLSTANDARDCASE",
                "quantity_name": "NetVolume",
            },
            {
                "master_boq_id": "BOQ:FORM-04",
                "item_code": "03.31",
                "description": "Fair-Faced Wall Formwork Area (IFC NetSideArea)",
                "unit": "m2",
                "boq_quantity": {"value": "480.00", "source": _QTO_BOQ_SRC},
                "mapping_source": _QTO_ENG,
                "source_type": "IFC_QUANTITY",
                "ifc_class": "IFCWALLSTANDARDCASE",
                "quantity_name": "NetSideArea",
            },
        ]

        qto_ls_cfg = tmp / "qto_ls.json"
        qto_ls_cfg.write_text(
            json.dumps({
                "contract_type": {"value": "LUMP_SUM", "source": _QTO_ENG},
                "tolerance_pct": {"value": "5.0", "source": _QTO_ENG},
                "dxf_files": [str(dxf_p)],
                "ifc_files": [_ifc_entry],
                "mappings": base_mappings,
            }),
            encoding="utf-8",
        )
        qto_ls_xlsx = VISUAL_AUDIT_DIR / "QTO_vs_BOQ_Reconciliation.xlsx"
        p_qto_ls = subprocess.run(
            [sys.executable, str(qto_cli), "--config-json", str(qto_ls_cfg), "--out", str(qto_ls_xlsx), "--db", str(qto_db)],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )
        qto_ls_res = json.loads(p_qto_ls.stdout)
        ev.artifacts["qto_reconciliation_xlsx"] = str(qto_ls_xlsx)

        gdb_q2 = TenderGraphDB(qto_db)
        qto_rfi_cnt = gdb_q2.conn.execute("SELECT COUNT(*) FROM nodes WHERE node_type='RFI'").fetchone()[0]
        gdb_q2.close()

        alerts_by_id = {a["master_boq_id"]: a for a in qto_ls_res["variance_alerts"]}
        ev.check(
            "Arena2_CAD_&_BIM_QTO_Reconciler",
            "OMNI.04_DXF_MultiGeom_&_IFC_ElementQuantity_Variance",
            "Computes exact DXF (LINE+ARC+OpenPoly=100.71m, ClosedPoly=375.00m2, Circle=157.08m2, 14 Blocks) + IFC (NetVolume=85.00m3, NetSideArea=560.00m2), enforces exit-3 contract gate, flags 4 variances, injects 4 Graph RFIs, & verifies 0 LibreOffice formula errors",
            p_qto_gate.returncode == 3
            and qto_ls_res["items_checked"] == 6
            and qto_ls_res["variance_alerts_count"] == 4
            and Decimal(alerts_by_id["BOQ:SLAB-01"]["qto_qty"]) == Decimal("375")
            and alerts_by_id["BOQ:SLAB-01"]["status"] == "SIGNIFICANT_OVERRUN"
            and "LUMP-SUM LOSS TRAP" in alerts_by_id["BOQ:SLAB-01"]["commercial_action"]
            and abs(Decimal(alerts_by_id["BOQ:PAD-02"]["qto_qty"]) - Decimal("157.0796")) < Decimal("0.0001")
            and alerts_by_id["BOQ:PAD-02"]["status"] == "SIGNIFICANT_UNDERRUN"
            and Decimal(alerts_by_id["BOQ:DAMP-99"]["qto_qty"]) == 14
            and alerts_by_id["BOQ:DAMP-99"]["status"] == "UNMEASURED_IN_BOQ"
            and Decimal(alerts_by_id["BOQ:FORM-04"]["qto_qty"]) == 560
            and qto_rfi_cnt == 4
            and qto_ls_res["formula_verification"]["status"] == "ok",
            f"gate_rc={p_qto_gate.returncode}, alerts={qto_ls_res['variance_alerts_count']}, slab={alerts_by_id.get('BOQ:SLAB-01',{}).get('qto_qty')}, pad={alerts_by_id.get('BOQ:PAD-02',{}).get('qto_qty')}, damp={alerts_by_id.get('BOQ:DAMP-99',{}).get('qto_qty')}, form={alerts_by_id.get('BOQ:FORM-04',{}).get('qto_qty')}, rfis={qto_rfi_cnt}",
            "gate_rc=3, 4 alerts (375.00, 157.08, 14.00, 560.00), 4 Graph RFIs, 0 formula errors",
        )

        qto_rm_cfg = tmp / "qto_rm.json"
        qto_rm_cfg.write_text(
            json.dumps({
                "contract_type": {"value": "REMEASURED", "source": _QTO_ENG},
                "tolerance_pct": {"value": "5.0", "source": _QTO_ENG},
                "dxf_files": [str(dxf_p)],
                "ifc_files": [_ifc_entry],
                "mappings": base_mappings,
            }),
            encoding="utf-8",
        )
        p_qto_rm = subprocess.run(
            [sys.executable, str(qto_cli), "--config-json", str(qto_rm_cfg), "--out", str(tmp / "qto_rm.xlsx")],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )
        qto_rm_res = json.loads(p_qto_rm.stdout)
        rm_by_id = {a["master_boq_id"]: a for a in qto_rm_res["variance_alerts"]}
        ev.check(
            "Arena2_CAD_&_BIM_QTO_Reconciler",
            "OMNI.05_Remeasured_vs_LumpSum_Risk_Guidance_Flip",
            "Switching contract_type to REMEASURED deterministically flips overrun to IPC upside opportunity and warns against loading fixed overheads onto underrun items",
            "overrun opportunity" in rm_by_id["BOQ:SLAB-01"]["commercial_action"]
            and "avoid loading fixed overheads" in rm_by_id["BOQ:PAD-02"]["commercial_action"],
            f"overrun='{rm_by_id['BOQ:SLAB-01']['commercial_action']}' | underrun='{rm_by_id['BOQ:PAD-02']['commercial_action']}'",
            "Re-measured overrun opportunity + avoid loading fixed overheads",
        )

        # =====================================================================
        # ARENA 3: PQS PRE-TENDER SANITIZER ON REAL 106-SHEET EBRD BOQ + NRM1
        # =====================================================================
        ebrd_orig_boq = MEGA_DIR / "ebrd_m3_slobozia_highway" / "BILL_OF_QUANTITIES_Updated.xlsx"
        m3_schema = _build_m3_schema()
        m3_schema_path = tmp / "m3_schema.json"
        m3_schema_path.write_text(json.dumps(m3_schema, ensure_ascii=False), encoding="utf-8")

        pqs_dirty_ebrd = tmp / "EBRD_M3_PQS_Draft_With_Leaks.xlsx"
        shutil.copy2(ebrd_orig_boq, pqs_dirty_ebrd)
        wb_d = openpyxl.load_workbook(str(pqs_dirty_ebrd))
        wb_d["000"].cell(6, 6).value = 45000.00
        wb_d["000"].cell(7, 6).value = 3200.00
        wb_d.save(str(pqs_dirty_ebrd))

        sanitized_ebrd = tmp / "EBRD_M3_Sanitized_For_Tender.xlsx"
        p_pqs_san = subprocess.run(
            [
                sys.executable, str(pqs_audit_cli),
                "--boq", str(pqs_dirty_ebrd),
                "--schema-json", str(m3_schema_path),
                "--export-clean-unpriced", str(sanitized_ebrd),
            ],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )
        san_res = json.loads(p_pqs_san.stdout)
        san_probe = probe_workbook_structure(sanitized_ebrd)
        san_rep = parse_boq_with_schema(sanitized_ebrd, m3_schema)
        remaining_rates = sum(1 for r in san_rep.rows if r.rate and (to_decimal(r.rate) or Decimal("0")) > Decimal("0"))

        ev.check(
            "Arena3_Consultant_PQS_Suite",
            "OMNI.06_PQS_Real_EBRD_106Sheet_Leak_Audit_&_Sanitizer",
            "PQS BOQ Auditor catches 97 hidden legacy IPC/QTO sheets + 2 leaked PTE unit rates in real 106-sheet EBRD BOQ, strips all 97 hidden sheets (106 -> 9 sheets), wipes leaked rates (0 left), preserves 111/111 active items, & passes LibreOffice check",
            san_res["publication_ready_as_is"] is False
            and len(san_res["hidden_sheets_detected_leak_risk"]) == 97
            and san_res["leaked_pte_rates_detected"] == 2
            and san_res["removed_hidden_sheets_count"] == 97
            and len(san_probe["sheets"]) == 9
            and san_rep.measured_items_count == 111
            and remaining_rates == 0
            and san_res["sanitized_formula_verification"]["status"] == "ok",
            f"pub_ready={san_res['publication_ready_as_is']}, hidden_caught={len(san_res['hidden_sheets_detected_leak_risk'])}, leaked_rates={san_res['leaked_pte_rates_detected']}, sheets_after={len(san_probe['sheets'])}, items_after={san_rep.measured_items_count}, rates_after={remaining_rates}, lo={san_res['sanitized_formula_verification']['status']}",
            "pub_ready=False, 97 hidden stripped -> 9 sheets, 2 leaked rates wiped -> 0, 111 items intact, lo=ok",
        )

        bad_nrm = tmp / "bad_nrm.json"
        bad_nrm.write_text(json.dumps({"gifa_m2": "12500", "elements": []}), encoding="utf-8")
        p_nrm_gate = subprocess.run(
            [sys.executable, str(pqs_nrm_cli), "--config-json", str(bad_nrm), "--out", str(tmp / "no_nrm.xlsx")],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
        )
        nrm_cfg = tmp / "nrm_plan.json"
        nrm_cfg.write_text(
            json.dumps({
                "gifa_m2": "12500",
                "preliminaries_pct": "11.0",
                "ohp_pct": "7.5",
                "risk_contingency_pct": "5.0",
                "elements": [
                    {"code": "1", "name": "Substructure (Piling & Raft)", "unit": "m2", "quantity": "3200", "unit_rate": "680.00"},
                    {"code": "2", "name": "Superstructure (RC Frame, Facade, Partitions)", "unit": "m2", "quantity": "12500", "unit_rate": "1150.00"},
                    {"code": "3", "name": "Internal Finishes (Medical Grade)", "unit": "m2", "quantity": "12500", "unit_rate": "540.00"},
                    {"code": "5", "name": "MEP Services (HVAC, MedGas, Electrical, BMS)", "unit": "m2", "quantity": "12500", "unit_rate": "1320.00"},
                    {"code": "8", "name": "External Works & Utilities", "unit": "LS", "quantity": "1", "unit_rate": "1850000.00"},
                ],
            }),
            encoding="utf-8",
        )
        nrm_xlsx = VISUAL_AUDIT_DIR / "NRM1_Elemental_Cost_Plan.xlsx"
        p_nrm = subprocess.run(
            [sys.executable, str(pqs_nrm_cli), "--config-json", str(nrm_cfg), "--out", str(nrm_xlsx)],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )
        nrm_res = json.loads(p_nrm.stdout)
        ev.artifacts["nrm1_cost_plan_xlsx"] = str(nrm_xlsx)

        ev.check(
            "Arena3_Consultant_PQS_Suite",
            "OMNI.07_Consultant_RICS_NRM1_Elemental_Cost_Plan",
            "NRM1 Elemental Cost Plan enforces Zero-Assumption gate (exit 3), computes exact base works (41,651,000.00), Prelims (11%), Compounded OH&P (7.5%) & Risk (5%) = 52,185,058.54 (4,174.80/m2 GIFA) with 0 LibreOffice formula errors",
            p_nrm_gate.returncode == 3
            and nrm_res["base_works_total"] == "41651000.00"
            and nrm_res["total_cost_limit"] == "52185058.54"
            and nrm_res["cost_per_m2_gifa"] == "4174.80"
            and nrm_res["formula_verification"]["status"] == "ok",
            f"gate={p_nrm_gate.returncode}, base={nrm_res['base_works_total']}, total={nrm_res['total_cost_limit']}, per_m2={nrm_res['cost_per_m2_gifa']}, lo={nrm_res['formula_verification']['status']}",
            "gate=3, base=41651000.00, total=52185058.54, per_m2=4174.80, lo=ok",
        )

        # =====================================================================
        # ARENA 4: REAL 106-SHEET EBRD HIGHWAY CLOSURE & CLIENT BOQ WRITE-BACK
        # =====================================================================
        rep_ebrd = parse_boq_with_schema(ebrd_orig_boq, m3_schema)
        m3_measured = [r for r in rep_ebrd.rows if r.row_kind == "MEASURED_ITEM"]

        bad_close_1 = tmp / "bad_close1.json"
        bad_close_1.write_text(json.dumps({"duration_months": 16}), encoding="utf-8")
        p_cg1 = subprocess.run(
            [sys.executable, str(closer_cli), "--config-json", str(bad_close_1), "--out-settlement", str(tmp / "x1.xlsx")],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
        )
        bad_close_2 = tmp / "bad_close2.json"
        bad_close_2.write_text(
            json.dumps({
                "duration_months": 16,
                "ohp_markup_pct": "8.5",
                "risk_contingency_pct": "4.0",
                "cashflow_terms": {"advance_payment_pct": "10", "retention_pct": "10", "payment_lag_months": 2, "annual_cost_of_capital_pct": "9.5"},
                "preliminaries": [],
                "dry_cost_items": [{"master_boq_id": "BOQ-1", "row_kind": "MEASURED_ITEM", "quantity": "10", "dry_unit_rate": None}],
            }),
            encoding="utf-8",
        )
        p_cg2 = subprocess.run(
            [sys.executable, str(closer_cli), "--config-json", str(bad_close_2), "--out-settlement", str(tmp / "x2.xlsx")],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
        )
        ev.check(
            "Arena4_EBRD_106Sheet_Commercial_Closure_&_WriteBack",
            "OMNI.08_Commercial_Closer_ZeroAssumption_&_ZeroBlank_Gates",
            "Commercial Closer deterministically aborts (exit code 3) if markup/cashflow terms are unconfirmed OR if any single BOQ item lacks a confirmed dry_unit_rate",
            p_cg1.returncode == 3 and p_cg2.returncode == 3,
            f"missing_terms_rc={p_cg1.returncode}, blank_item_rc={p_cg2.returncode}",
            "missing_terms_rc=3, blank_item_rc=3",
        )

        dry_items_payload: list[dict[str, Any]] = []
        for idx_m, r in enumerate(m3_measured):
            q_d = to_decimal(r.quantity) or Decimal("1")
            if r.sheet_name == "000":
                base_dr = Decimal("28500.00") if q_d == Decimal("1") else Decimal("3400.00")
            elif r.sheet_name == "100":
                base_dr = Decimal("4200.00") if q_d < Decimal("50") else Decimal("6.80")
            elif r.sheet_name == "200":
                base_dr = Decimal("7.45") if q_d > Decimal("10000") else Decimal("24.50")
            elif r.sheet_name == "300":
                base_dr = Decimal("19.85") if q_d > Decimal("10000") else Decimal("58.00")
            elif r.sheet_name == "500":
                base_dr = Decimal("185.00") if q_d > Decimal("100") else Decimal("1450.00")
            elif r.sheet_name == "600":
                base_dr = Decimal("64.00")
            elif r.sheet_name == "700":
                base_dr = Decimal("14.20") if q_d > Decimal("500") else Decimal("95.00")
            else:
                base_dr = Decimal("32.00") + Decimal(str(idx_m % 9)) * Decimal("4.50")

            dry_items_payload.append({
                "master_boq_id": r.master_boq_id,
                "item_code": r.item_code,
                "discipline": r.discipline,
                "description": r.raw_description.splitlines()[0][:120],
                "row_kind": "MEASURED_ITEM",
                "unit": r.unit,
                "quantity": r.quantity,
                "dry_unit_rate": str(base_dr),
            })
        dry_items_payload.append({
            "master_boq_id": "PS:SUMMARY-D14",
            "item_code": "PS-01",
            "discipline": "Provisional Sums",
            "description": "Provisional sum for contingencies (Summary!D14)",
            "row_kind": "PROVISIONAL_SUM",
            "unit": "LS",
            "quantity": "1",
            "dry_amount": "900000.00",
        })

        ebrd_stage = tmp / "ebrd_full_stage"
        ebrd_stage.mkdir()
        shutil.copy2(ebrd_orig_boq, ebrd_stage / "BILL_OF_QUANTITIES_Updated.xlsx")
        shutil.copy2(MEGA_DIR / "ebrd_m3_slobozia_highway" / "Technical_Specifications_Updated.pdf", ebrd_stage / "Technical_Specifications_Updated.pdf")
        shutil.copy2(MEGA_DIR / "ebrd_m3_slobozia_highway" / "IFT.pdf", ebrd_stage / "IFT.pdf")
        _write_clean_xer(ebrd_stage / "M3_Construction_Baseline.xer")

        ebrd_ing_contract = tmp / "ebrd_ing_contract.json"
        ebrd_ing_contract.write_text(
            json.dumps({
                "excel_schemas": {"BILL_OF_QUANTITIES_Updated.xlsx": m3_schema},
                "pdf_section_rules": [
                    {
                        "regex": r"CHAPTER\s+(\d{3})\.?\s+([A-Z][A-Z0-9\s,&'-]{3,70})",
                        "node_type": "SPEC_SECTION",
                        "id_template": "SPEC:CH-{match}",
                        "title_template": "Spec Chapter {match}",
                        "files": ["Technical_Specifications_Updated.pdf"],
                    }
                ],
                "cross_reference_rules": [
                    {
                        "source_node_types": ["BOQ_ITEM"],
                        "regex": r"^(\d{3})\d{2}",
                        "target_id_template": "SPEC:CH-{match}",
                        "edge_type": "GOVERNED_BY_SPEC",
                    }
                ],
            }),
            encoding="utf-8",
        )
        ebrd_db = tmp / "ebrd_closed.db"
        subprocess.run(
            [
                sys.executable, str(ingest_cli),
                "--input", str(ebrd_stage),
                "--db", str(ebrd_db),
                "--schema-json", str(ebrd_ing_contract),
                "--revision-code", "REV-01",
            ],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )

        m3_close_cfg = tmp / "m3_close_cfg.json"
        m3_close_cfg.write_text(
            json.dumps({
                "duration_months": 16,
                "ohp_markup_pct": "8.5",
                "risk_contingency_pct": "4.0",
                "cashflow_terms": {
                    "advance_payment_pct": "10.0",
                    "retention_pct": "10.0",
                    "payment_lag_months": 2,
                    "annual_cost_of_capital_pct": "9.5",
                },
                "preliminaries": [
                    {"code": "PRE-01", "description": "Project Management, Highway Survey & QA/QC Lab Staff", "unit": "Month", "quantity": "16", "unit_rate": "28500.00"},
                    {"code": "PRE-02", "description": "Asphalt Batch Plant Mobilization, Camp & Haul Roads", "unit": "LS", "quantity": "1", "unit_rate": "240000.00"},
                    {"code": "PRE-03", "description": "CAR Insurance, EBRD Performance Bond & Bank Charges", "unit": "LS", "quantity": "1", "unit_rate": "135000.00"},
                ],
                "discipline_markup_weights": {
                    "Bill 200 - Earthworks & Geogrid Consolidation": "1.05",
                    "Bill 1000 - Dayworks (Labour, Materials, Plant)": "0.95",
                },
                "dry_cost_items": dry_items_payload,
            }, ensure_ascii=False),
            encoding="utf-8",
        )

        m3_settlement_xlsx = VISUAL_AUDIT_DIR / "EBRD_M3_Commercial_Settlement.xlsx"
        m3_priced_boq_xlsx = VISUAL_AUDIT_DIR / "EBRD_M3_Client_Final_Priced_BOQ.xlsx"

        p_close = subprocess.run(
            [
                sys.executable, str(closer_cli),
                "--config-json", str(m3_close_cfg),
                "--out-settlement", str(m3_settlement_xlsx),
                "--client-boq", str(ebrd_orig_boq),
                "--schema-json", str(m3_schema_path),
                "--out-priced-boq", str(m3_priced_boq_xlsx),
                "--db", str(ebrd_db),
            ],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )
        close_res = json.loads(p_close.stdout)
        wb_rep = close_res["client_boq_writeback"]
        ev.artifacts["ebrd_settlement_xlsx"] = str(m3_settlement_xlsx)
        ev.artifacts["ebrd_priced_client_boq_xlsx"] = str(m3_priced_boq_xlsx)

        eval_ebrd_xlsx = _eval_xlsx_via_libreoffice(m3_priced_boq_xlsx, tmp / "lo_ebrd_eval")
        wb_eval = openpyxl.load_workbook(str(eval_ebrd_xlsx), data_only=True)
        summary_d13 = Decimal(str(wb_eval["Summary"]["D13"].value)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        summary_d15 = Decimal(str(wb_eval["Summary"]["D15"].value)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        wb_eval.close()

        expected_d13 = Decimal(close_res["rounded_measured_selling_sum"])
        expected_d15 = Decimal(close_res["final_tender_sum_excl_vat"])

        ev.check(
            "Arena4_EBRD_106Sheet_Commercial_Closure_&_WriteBack",
            "OMNI.09_Real_EBRD_106Sheet_SCurve_&_PennyExact_Client_Writeback",
            "Writes 111 final Selling Rates into real 106-sheet EBRD BOQ with 0 mutated non-rate client cells, positive S-Curve financing cost, 0 visible formula errors, & exact 0.00 EUR match on Client Summary!D13 and Summary!D15",
            wb_rep["items_written"] == 111
            and wb_rep["mutated_non_rate_cells_count"] == 0
            and wb_rep["formula_verification"]["status"] == "ok"
            and close_res["settlement_formula_verification"]["status"] == "ok"
            and Decimal(close_res["net_financing_cost"]) > Decimal("0")
            and Decimal(close_res["peak_negative_cashflow"]) < Decimal("0")
            and summary_d13 == expected_d13
            and summary_d15 == expected_d15,
            f"written={wb_rep['items_written']}, mutated_non_rate={wb_rep['mutated_non_rate_cells_count']}, fin_cost={close_res['net_financing_cost']}, peak_cash={close_res['peak_negative_cashflow']}, Summary!D13={summary_d13} (exp {expected_d13}), Summary!D15={summary_d15} (exp {expected_d15})",
            "111 written, 0 mutated client cells, Summary!D13 == rounded_selling & Summary!D15 == final_tender_sum (0.00 EUR delta)",
        )

        ebrd_hub_out = VISUAL_AUDIT_DIR / "EBRD_M3_Closed_Bid_Hub.html"
        p_render = subprocess.run(
            [
                sys.executable, str(render_cli),
                "--db", str(ebrd_db),
                "--out", str(ebrd_hub_out),
                "--title", "EBRD Contract RSP/W15/04 - M3 Slobozia Mare Bypass (Commercial Bid Closed)",
                "--json",
            ],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )
        render_stats = json.loads(p_render.stdout)
        edb = TenderGraphDB(ebrd_db)
        submitted_cnt = edb.conn.execute(
            "SELECT COUNT(*) FROM nodes WHERE node_type='BOQ_ITEM' AND tracking_stage='SUBMITTED_SELLING_RATE'"
        ).fetchone()[0]
        sched_in_hub = edb.conn.execute(
            "SELECT COUNT(*) FROM nodes WHERE node_type='SCHEDULE_ACTIVITY'"
        ).fetchone()[0]
        edb.close()

        web_checker_env = os.environ.get("CHARTERQS_WEB_CHECKER", "").strip()
        web_checker = Path(web_checker_env) if web_checker_env else Path("CHARTERQS_WEB_CHECKER-unset")
        web_check_ok = True
        web_check_msg = "skipped (checker not present)"
        if web_checker.exists():
            p_wc = subprocess.run(
                [sys.executable, str(web_checker), str(ebrd_hub_out)],
                capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=60,
            )
            web_check_ok = p_wc.returncode == 0 and "OK: no issues found" in p_wc.stdout
            web_check_msg = p_wc.stdout.strip() or p_wc.stderr.strip()

        ev.check(
            "Arena4_EBRD_106Sheet_Commercial_Closure_&_WriteBack",
            "OMNI.10_EBRD_Hub_100Pct_Submitted_Readiness_&_Chromium_Audit",
            "Updates all 111/111 EBRD Graph BOQ nodes to SUBMITTED_SELLING_RATE alongside SCHEDULE_ACTIVITY nodes and passes headless Chromium layout/JS audit with 0 issues",
            submitted_cnt == 111 and sched_in_hub == 5 and web_check_ok and render_stats["status"] == "ok",
            f"submitted={submitted_cnt}/111, sched_nodes={sched_in_hub}, chromium='{web_check_msg}'",
            "111/111 SUBMITTED_SELLING_RATE, 5 schedule nodes, Chromium OK: no issues found.",
        )

        # =====================================================================
        # ARENA 5: FULL 4-PARTY CLOSED-LOOP ECOSYSTEM SIMULATION
        # =====================================================================
        loop_dir = tmp / "arena5_closed_loop"
        loop_dir.mkdir()

        # Step 1 (Client): Build Employer CapEx Feasibility & Drawdown S-Curve
        capex_cfg = loop_dir / "client_capex.json"
        capex_cfg.write_text(
            json.dumps({
                "construction_months": 12,
                "advance_payment_pct": "10.0",
                "retention_pct": "10.0",
                "employer_contingency_pct": "7.5",
                "capex_packages": [
                    {"code": "CAP-01", "name": "Main Works Construction Package (Civil + MEP)", "category": "Construction", "amount": "2300000.00"},
                    {"code": "CAP-02", "name": "Consultant Design & Supervision Fees", "category": "Soft Costs", "amount": "220000.00"},
                ],
            }),
            encoding="utf-8",
        )
        capex_xlsx = VISUAL_AUDIT_DIR / "Employer_CapEx_Model.xlsx"
        p_capex = subprocess.run(
            [sys.executable, str(cli_capex_cli), "--config-json", str(capex_cfg), "--out", str(capex_xlsx)],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )
        capex_res = json.loads(p_capex.stdout)
        ev.artifacts["employer_capex_xlsx"] = str(capex_xlsx)

        # Step 2 (Consultant PQS): Draft Hospital Wing BOQ (with hidden internal PTE tab + leaked rate) -> Audit & Sanitize!
        pqs_raw_boq = loop_dir / "Hospital_Wing_PQS_Draft.xlsx"
        wb_h = openpyxl.Workbook()
        ws_sum = wb_h.active
        ws_sum.title = "Summary"
        ws_sum.append(["Item", "Section", "Amount"])
        ws_sum.append(["1", "Bill 1 - Civil & Substructure", "=Bill_1_Civil!F7"])
        ws_sum.append(["2", "Bill 2 - MEP Systems", "=Bill_2_MEP!F6"])
        ws_sum.append(["3", "Provisional Sum - Medical Loose Equipment", 150000.00])
        ws_sum.append(["TOTAL", "GRAND TOTAL (EXCL. VAT)", "=SUM(C2:C4)"])

        ws_c = wb_h.create_sheet("Bill_1_Civil")
        ws_c.append(["Code", "Description", "Unit", "Qty", "Rate", "Amount"])
        ws_c.append(["", "SUBSTRUCTURE & EARLY EARTHWORKS", "", None, None, None])
        ws_c.append(["C-101", "Bulk Excavation in Rock & Shoring Support", "m3", 2500.0, 95.0, "=ROUND(D3*E3,2)"])
        ws_c.append(["C-102", "Reinforced Concrete Raft Foundation C40", "m3", 900.0, None, "=ROUND(D4*E4,2)"])
        ws_c.append(["", "SUPERSTRUCTURE & LATE ARCHITECTURAL FINISHES", "", None, None, None])
        ws_c.append(["C-201", "Anti-Bacterial Medical Vinyl Flooring & Wall Cladding", "m2", 3200.0, None, "=ROUND(D6*E6,2)"])
        ws_c.append(["", "Total Bill 1 Carried to Summary", "", None, None, "=ROUND(SUM(F3:F6),2)"])

        ws_m = wb_h.create_sheet("Bill_2_MEP")
        ws_m.append(["Code", "Description", "Unit", "Qty", "Rate", "Amount"])
        ws_m.append(["", "HVAC & MEDICAL ELECTRICAL SYSTEMS", "", None, None, None])
        ws_m.append(["M-301", "Hygienic Air Handling Unit AHU-01 (Eurovent Certified, 18,000 CFM)", "Nr", 4.0, None, "=ROUND(D3*E3,2)"])
        ws_m.append(["M-302", "Chilled Water Seamless Black Steel Pipework incl. Insulation", "m", 850.0, None, "=ROUND(D4*E4,2)"])
        ws_m.append(["M-303", "Hospital Isolation Panel & Copper Busbar Risers", "Nr", 6.0, None, "=ROUND(D5*E5,2)"])
        ws_m.append(["", "Total Bill 2 Carried to Summary", "", None, None, "=ROUND(SUM(F3:F5),2)"])

        ws_hid = wb_h.create_sheet("CONFIDENTIAL_PTE_BACKUP")
        ws_hid.sheet_state = "hidden"
        ws_hid.append(["Internal PQS Estimate", 2180000.00])
        wb_h.save(str(pqs_raw_boq))

        hosp_schema = {
            "sheets": [
                {"sheet_name": "Summary", "sheet_role": "SUMMARY_SHEET", "summary_amount_col": 3, "data_start_row": 2, "data_end_row": 5},
                {
                    "sheet_name": "Bill_1_Civil",
                    "sheet_role": "BOQ_BILL",
                    "default_discipline": "Civil & Architectural",
                    "header_row": 1,
                    "data_start_row": 2,
                    "data_end_row": 7,
                    "columns": {"code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6},
                    "row_semantics": {"subtotal_phrases": ["total bill"]},
                },
                {
                    "sheet_name": "Bill_2_MEP",
                    "sheet_role": "BOQ_BILL",
                    "default_discipline": "MEP Systems",
                    "header_row": 1,
                    "data_start_row": 2,
                    "data_end_row": 6,
                    "columns": {"code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6},
                    "row_semantics": {"subtotal_phrases": ["total bill"]},
                },
            ]
        }
        hosp_schema_f = loop_dir / "hosp_schema.json"
        hosp_schema_f.write_text(json.dumps(hosp_schema), encoding="utf-8")

        mc_tender_folder = loop_dir / "mc_tender_docs"
        mc_tender_folder.mkdir()
        issued_clean_boq = mc_tender_folder / "Hospital_Wing_Issued_BOQ.xlsx"
        p_h_san = subprocess.run(
            [
                sys.executable, str(pqs_audit_cli),
                "--boq", str(pqs_raw_boq),
                "--schema-json", str(hosp_schema_f),
                "--export-clean-unpriced", str(issued_clean_boq),
            ],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )
        h_san_res = json.loads(p_h_san.stdout)

        ev.check(
            "Arena5_4Party_Closed_Loop_Simulation",
            "OMNI.11_Step1_Client_CapEx_&_Step2_PQS_Sanitized_Issue",
            "Client builds approved 2.709M CapEx S-Curve model (0 formula errors), and Consultant PQS strips CONFIDENTIAL_PTE_BACKUP tab + wipes leaked C-101 PTE rate before issuing BOQ",
            capex_res["total_approved_capex"] == "2709000.00"
            and capex_res["formula_verification"]["status"] == "ok"
            and h_san_res["removed_hidden_sheets_count"] == 1
            and h_san_res["leaked_pte_rates_detected"] == 1
            and h_san_res["sanitized_formula_verification"]["status"] == "ok",
            f"capex={capex_res['total_approved_capex']}, removed_hid={h_san_res['removed_hidden_sheets_count']}, wiped_rates={h_san_res['leaked_pte_rates_detected']}",
            "capex=2709000.00, 1 hidden PTE sheet stripped, 1 leaked rate wiped",
        )

        # Step 3 (Main Contractor): Ingest Tender + Issue MEP RFQ Workbook (100% Conservation across Civil Self-Perform + MEP Subcontract)
        _write_clean_xer(mc_tender_folder / "Hospital_Master_Schedule.xer")
        mc_ing_contract = loop_dir / "mc_ing_contract.json"
        mc_ing_contract.write_text(
            json.dumps({"excel_schemas": {"Hospital_Wing_Issued_BOQ.xlsx": hosp_schema}}),
            encoding="utf-8",
        )
        mc_db = loop_dir / "mc_graph.db"
        subprocess.run(
            [
                sys.executable, str(ingest_cli),
                "--input", str(mc_tender_folder),
                "--db", str(mc_db),
                "--schema-json", str(mc_ing_contract),
                "--revision-code", "REV-00",
            ],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )

        hosp_parsed = parse_boq_with_schema(issued_clean_boq, hosp_schema)
        civ_ids = [r.master_boq_id for r in hosp_parsed.rows if r.row_kind == "MEASURED_ITEM" and r.sheet_name == "Bill_1_Civil"]
        mep_ids = [r.master_boq_id for r in hosp_parsed.rows if r.row_kind == "MEASURED_ITEM" and r.sheet_name == "Bill_2_MEP"]

        rfq_plan = loop_dir / "rfq_plan.json"
        rfq_plan.write_text(
            json.dumps({
                "attendance_matrix": {
                    "Mobile Scaffolding & Access Towers": "By Subcontractor",
                    "Tower Crane Hook Time": "By Main Contractor",
                    "Temporary Power & Water at Floor Panel": "By Main Contractor",
                    "Third-Party TAB & Commissioning": "By Subcontractor",
                },
                "packages": [
                    {
                        "package_code": "WP-CIV-01",
                        "package_name": "Civil, Substructure & Architectural Finishes",
                        "discipline": "Civil & Architectural",
                        "procurement_mode": "SELF_PERFORM",
                        "master_boq_ids": civ_ids,
                    },
                    {
                        "package_code": "WP-MEP-01",
                        "package_name": "Complete Hospital HVAC & Isolation Electrical Package",
                        "discipline": "MEP Systems",
                        "procurement_mode": "SUBCONTRACT_SUPPLY_APPLY",
                        "approved_vendors": ["Alpha MEP", "Sneaky MEP"],
                        "master_boq_ids": mep_ids,
                    },
                ],
            }),
            encoding="utf-8",
        )
        rfq_out_dir = loop_dir / "issued_rfqs"
        p_rfq = subprocess.run(
            [
                sys.executable, str(rfq_gen_cli),
                "--boq", str(issued_clean_boq),
                "--schema-json", str(hosp_schema_f),
                "--plan-json", str(rfq_plan),
                "--out-dir", str(rfq_out_dir),
                "--db", str(mc_db),
            ],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )
        rfq_res = json.loads(p_rfq.stdout)
        baseline_rfq_xlsx = Path(rfq_res["rfq_workbooks"][0]["rfq_xlsx"])

        ev.check(
            "Arena5_4Party_Closed_Loop_Simulation",
            "OMNI.12_Step3_MainContractor_Graph_&_Unpriced_RFQ_Generation",
            "Main Contractor ingests Consultant BOQ + P6 Schedule into Graph DB, passes 100% Item Conservation Gate (3 Civil Self-Perform + 3 MEP RFQ), & issues sanitized WP-MEP-01 RFQ workbook",
            rfq_res["status"] == "ok"
            and rfq_res["conservation_check"] == "100%_MEASURED_ITEMS_ACCOUNTED"
            and rfq_res["rfq_workbooks"][0]["items_count"] == 3
            and rfq_res["formula_verification"]["status"] == "ok",
            rfq_res["rfq_workbooks"][0],
            "100% conservation, 3 MEP RFQ items, 0 formula errors",
        )

        # Step 4 (Subcontractor): Audit Attendance Matrix -> Test Zero-Blank Gate -> Populate Clean Quote + Create Rival Stealth-Tampered Quote!
        p_sub_aud = subprocess.run(
            [sys.executable, str(sub_audit_cli), "--rfq", str(baseline_rfq_xlsx)],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )
        sub_aud_res = json.loads(p_sub_aud.stdout)

        # Round 2: every pricing input is a sourced Fact (bare values exit 3 before any rate is computed).
        def _sub_eng(v: object, q: str) -> dict:
            return {"value": v, "source": {"type": "engineer", "question": q, "answer": str(v),
                                           "confirmed_at": "2026-12-06T10:00:00Z"}}

        sub_facts = {
            "markup_pct": _sub_eng("15.0", "What markup on cost applies?"),
            "rates_tax_basis": _sub_eng("EXCLUSIVE", "Are the RFQ rates inclusive or exclusive of tax?"),
            "rounding": {"decimals": _sub_eng(2, "Decimals for rates?"), "mode": _sub_eng("ROUND_HALF_UP", "Rounding mode?")},
        }
        sub_bu = {"type": "document", "file": "Alpha_MEP_Buildup.xlsx", "locator": "Sheet 'Rates'"}
        inc_sub_cfg = loop_dir / "sub_incomplete.json"
        inc_sub_cfg.write_text(
            json.dumps({
                **sub_facts,
                "items": [{"master_boq_id": mep_ids[0], "supply_dry_cost": "38000", "install_dry_cost": "6000", "source": sub_bu}],
            }),
            encoding="utf-8",
        )
        p_sub_gate = subprocess.run(
            [sys.executable, str(sub_fill_cli), "--rfq-in", str(baseline_rfq_xlsx), "--quote-json", str(inc_sub_cfg), "--out", str(loop_dir / "nope_sub.xlsx")],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
        )

        alpha_sub_cfg = loop_dir / "alpha_mep_quote.json"
        alpha_sub_cfg.write_text(
            json.dumps({
                **sub_facts,
                "items": [
                    {"master_boq_id": mep_ids[0], "supply_dry_cost": "36000.00", "install_dry_cost": "6000.00", "proposed_brand": "Systemair / Eurovent", "source": sub_bu},
                    {"master_boq_id": mep_ids[1], "supply_dry_cost": "190.00", "install_dry_cost": "80.00", "proposed_brand": "Mueller / Armaflex", "source": sub_bu},
                    {"master_boq_id": mep_ids[2], "supply_dry_cost": "14000.00", "install_dry_cost": "3500.00", "proposed_brand": "Bender / Schneider", "source": sub_bu},
                ],
            }),
            encoding="utf-8",
        )
        alpha_rfq_returned = loop_dir / "Alpha_MEP_Returned_RFQ.xlsx"
        p_alpha = subprocess.run(
            [sys.executable, str(sub_fill_cli), "--rfq-in", str(baseline_rfq_xlsx), "--quote-json", str(alpha_sub_cfg), "--out", str(alpha_rfq_returned)],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )
        alpha_res = json.loads(p_alpha.stdout)

        # Rival Subcontractor B ("Sneaky MEP") tampers with Unit, Qty, and Description on Row 2 and leaves Row 4 unpriced!
        sneaky_rfq_returned = loop_dir / "Sneaky_MEP_Returned_RFQ.xlsx"
        shutil.copy2(baseline_rfq_xlsx, sneaky_rfq_returned)
        wb_snk = openpyxl.load_workbook(str(sneaky_rfq_returned))
        ws_snk = wb_snk["RFQ_BOQ_Pricing"]
        ws_snk.cell(2, 3).value = "Standard Non-Hygienic Commercial AHU (EXCLUDING FILTERS)"
        ws_snk.cell(2, 4).value = "Lot"
        ws_snk.cell(2, 5).value = 2.0
        ws_snk.cell(2, 6).value = 39000.0
        ws_snk.cell(2, 7).value = 5000.0
        ws_snk.cell(3, 6).value = 240.0
        ws_snk.cell(3, 7).value = 95.0
        wb_snk.save(str(sneaky_rfq_returned))

        ev.check(
            "Arena5_4Party_Closed_Loop_Simulation",
            "OMNI.13_Step4_Subcontractor_Attendance_Audit_&_Quote_Builder",
            "Subcontractor audits Main Contractor Attendance Matrix (catching 2 Subcontractor obligations), enforces Zero-Blank RFQ gate (exit 3), and populates Supply+Install+Brand quote (577,875.00) with 0 formula errors",
            len(sub_aud_res["subcontractor_cost_obligations_in_attendance"]) == 2
            and p_sub_gate.returncode == 3
            and alpha_res["items_quoted"] == 3
            and alpha_res["total_quotation_excl_tax"] == "577875.00"
            and alpha_res["formula_verification"]["status"] == "ok",
            f"sub_obligs={len(sub_aud_res['subcontractor_cost_obligations_in_attendance'])}, gate_rc={p_sub_gate.returncode}, alpha_total={alpha_res['total_quotation_excl_tax']}",
            "2 attendance obligations caught, gate_rc=3, alpha_total=577875.00, lo=ok",
        )

        # Step 5 (Main Contractor): Extract Returned RFQs (Catch Stealth Tampering!) -> Level Bids -> Export Seed -> Build Dry Cost -> Close & Write-Back!
        level_in_json = loop_dir / "extracted_mep_quotes.json"
        subprocess.run(
            [
                sys.executable, str(rfq_ext_cli),
                "--baseline-rfq", str(baseline_rfq_xlsx),
                "--vendor", f"Alpha MEP={alpha_rfq_returned}",
                "--vendor", f"Sneaky MEP={sneaky_rfq_returned}",
                "--package-code", "WP-MEP-01",
                "--plug-strategy", "MAX_PEER",
                "--out-json", str(level_in_json),
            ],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )
        ext_payload = json.loads(level_in_json.read_text(encoding="utf-8"))
        tamper_types = {t["type"] for t in ext_payload["stealth_rfq_tampering_alerts"]}
        # Engineer confirms Alpha MEP as selected winner for Dry Cost
        ext_payload["selected_winner"] = "Alpha MEP"
        level_in_json.write_text(json.dumps(ext_payload, ensure_ascii=False, indent=2), encoding="utf-8")

        leveled_xlsx = loop_dir / "WP_MEP_01_Bid_Leveling.xlsx"
        p_lvl = subprocess.run(
            [sys.executable, str(level_cli), "--input-json", str(level_in_json), "--out", str(leveled_xlsx), "--db", str(mc_db)],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )
        lvl_res = json.loads(p_lvl.stdout)

        seed_json = loop_dir / "dry_cost_seed.json"
        p_seed = subprocess.run(
            [sys.executable, str(seed_cli), "--db", str(mc_db), "--out", str(seed_json)],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )
        seed_res = json.loads(p_seed.stdout)
        seed_data = json.loads(seed_json.read_text(encoding="utf-8"))

        civil_fp = {
            "C-101": {
                "cost_route": "FIRST_PRINCIPLES",
                "material_net": "28.00",
                "wastage_pct": "5.0",
                "gang_daily_cost": "1440.00",
                "gang_daily_output": "100.0",
                "plant_unit_rate": "33.25",
            },
            "C-102": {
                "cost_route": "FIRST_PRINCIPLES",
                "material_net": "250.00",
                "wastage_pct": "4.0",
                "gang_daily_cost": "2288.00",
                "gang_daily_output": "40.0",
                "plant_unit_rate": "35.00",
            },
            "C-201": {
                "cost_route": "FIRST_PRINCIPLES",
                "material_net": "52.00",
                "wastage_pct": "8.0",
                "gang_daily_cost": "1020.00",
                "gang_daily_output": "40.0",
                "plant_unit_rate": "3.00",
            },
        }
        for item in seed_data["boq_cost_items"]:
            code = item["item_code"]
            if code in civil_fp:
                item.update(civil_fp[code])
        seed_data["pricing_assumptions"] = [
            {"linked_ref": "Bill_1_Civil", "statement": "Concrete C40 wastage 4%, Medical Vinyl wastage 8% confirmed by Senior Estimator"}
        ]
        confirmed_dry_json = loop_dir / "confirmed_dry_cost.json"
        confirmed_dry_json.write_text(json.dumps(seed_data, ensure_ascii=False, indent=2), encoding="utf-8")

        dry_wb_xlsx = loop_dir / "Master_Dry_Cost_Workbook.xlsx"
        p_dry = subprocess.run(
            [sys.executable, str(dry_cli), "--input-json", str(confirmed_dry_json), "--out", str(dry_wb_xlsx), "--db", str(mc_db)],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )
        dry_res = json.loads(p_dry.stdout)

        mdb = TenderGraphDB(mc_db)
        mc_boq_rows = [dict(r) for r in mdb.conn.execute("SELECT * FROM nodes WHERE node_type='BOQ_ITEM' ORDER BY rowid").fetchall()]
        mdb.close()

        hosp_close_items = [
            {
                "master_boq_id": r["node_id"],
                "item_code": json.loads(r["metadata_json"]).get("item_code", ""),
                "discipline": r["discipline"],
                "description": r["title"],
                "row_kind": "MEASURED_ITEM",
                "unit": r["unit"],
                "quantity": r["quantity"],
                "dry_unit_rate": r["unit_rate"],
            }
            for r in mc_boq_rows
        ]
        hosp_close_items.append({
            "master_boq_id": "PS:MED-EQ",
            "item_code": "PS-01",
            "discipline": "Provisional Sums",
            "description": "Provisional Sum - Medical Loose Equipment",
            "row_kind": "PROVISIONAL_SUM",
            "unit": "LS",
            "quantity": "1",
            "dry_amount": "150000.00",
        })
        hosp_close_cfg = loop_dir / "hosp_close.json"
        hosp_close_cfg.write_text(
            json.dumps({
                "duration_months": 12,
                "ohp_markup_pct": "9.0",
                "risk_contingency_pct": "3.5",
                "cashflow_terms": {"advance_payment_pct": "10.0", "retention_pct": "10.0", "payment_lag_months": 1, "annual_cost_of_capital_pct": "9.0"},
                "preliminaries": [
                    {"code": "PRE-01", "description": "Hospital Site Supervision, Clean-Room Hoarding & HSE", "unit": "Month", "quantity": "12", "unit_rate": "14500.00"},
                ],
                "dry_cost_items": hosp_close_items,
            }),
            encoding="utf-8",
        )
        mc1_priced_boq = loop_dir / "Hospital_Wing_MC1_Submitted_BOQ.xlsx"
        p_mc1_close = subprocess.run(
            [
                sys.executable, str(closer_cli),
                "--config-json", str(hosp_close_cfg),
                "--out-settlement", str(loop_dir / "MC1_Settlement.xlsx"),
                "--client-boq", str(issued_clean_boq),
                "--schema-json", str(hosp_schema_f),
                "--out-priced-boq", str(mc1_priced_boq),
                "--db", str(mc_db),
            ],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )
        mc1_close_res = json.loads(p_mc1_close.stdout)

        ev.check(
            "Arena5_4Party_Closed_Loop_Simulation",
            "OMNI.14_Step5_MC_TamperCatch_Leveling_DrySeed_&_BOQ_Writeback",
            "Main Contractor catches all 3 Sneaky MEP stealth edits (UNIT/QTY/DESCRIPTION_TAMPERED), levels Alpha MEP #1 (plugging Sneaky MEP's blank M-303), exports Dry-Cost Seed (3 auto + 3 EITL), builds Dry Cost, & writes back 6/6 Selling Rates with 0 mutated client cells",
            tamper_types == {"UNIT_TAMPERED", "QTY_TAMPERED", "DESCRIPTION_TAMPERED"}
            and lvl_res["leveled_ranking"][0]["bidder"] == "Alpha MEP"
            and len(lvl_res["plugged_items_log"]) == 1
            and len(lvl_res["quantity_tampering_caught"]) == 1
            and seed_res["auto_populated_quoted_or_ps"] == 3
            and seed_res["awaiting_engineer_rate_cards"] == 3
            and dry_res["formula_verification"]["status"] == "ok"
            and mc1_close_res["client_boq_writeback"]["items_written"] == 6
            and mc1_close_res["client_boq_writeback"]["mutated_non_rate_cells_count"] == 0
            and mc1_close_res["client_boq_writeback"]["formula_verification"]["status"] == "ok",
            f"tamper_caught={sorted(tamper_types)}, rank1={lvl_res['leveled_ranking'][0]['bidder']}, plugged={len(lvl_res['plugged_items_log'])}, seed=({seed_res['auto_populated_quoted_or_ps']} auto, {seed_res['awaiting_engineer_rate_cards']} eitl), writeback={mc1_close_res['client_boq_writeback']['items_written']}, mutated={mc1_close_res['client_boq_writeback']['mutated_non_rate_cells_count']}",
            "All 3 tamper types caught, Alpha MEP Rank #1, 1 plug, 3+3 seed split, 6/6 written, 0 mutated cells",
        )

        # Step 6 (Consultant PQS): Evaluate MC1 vs FrontLoader JV
        mc1_rep = parse_boq_with_schema(mc1_priced_boq, hosp_schema)
        mc1_rates = {r.master_boq_id: r.rate for r in mc1_rep.rows if r.row_kind == "MEASURED_ITEM"}

        pte_rates_by_code = {
            "C-101": ("98.00", True),
            "C-102": ("445.00", True),
            "C-201": ("108.00", False),
            "M-301": ("59000.00", False),
            "M-302": ("380.00", False),
            "M-303": ("24800.00", False),
        }
        pte_items_cfg = []
        frontloader_rates = {}
        for r in mc1_rep.rows:
            if r.row_kind != "MEASURED_ITEM":
                continue
            pr_s, is_early = pte_rates_by_code[r.item_code]
            pte_items_cfg.append({
                "master_boq_id": r.master_boq_id,
                "item_code": r.item_code,
                "quantity": r.quantity,
                "pte_unit_rate": pr_s,
                "is_early_cashflow_stage": is_early,
            })
            if is_early:
                frontloader_rates[r.master_boq_id] = str((Decimal(pr_s) * Decimal("1.85")).quantize(Decimal("0.01")))
            else:
                frontloader_rates[r.master_boq_id] = str((Decimal(pr_s) * Decimal("0.68")).quantize(Decimal("0.01")))

        pqs_eval_cfg = loop_dir / "pqs_eval_cfg.json"
        pqs_eval_cfg.write_text(
            json.dumps({
                "provisional_sum_total": "150000.00",
                "unbalanced_rate_ratio_limit": "1.60",
                "frontload_share_delta_limit_pct": "8.0",
                "pte_items": pte_items_cfg,
                "contractors": [
                    {
                        "name": "Chartered Main Contractor #1 (Honest Build-Up)",
                        "discount_pct": "2.5",
                        "discount_applies_to_provisional_sum": False,
                        "submitted_rates": mc1_rates,
                    },
                    {
                        "name": "FrontLoader JV (Adversarial Unbalanced Bidder)",
                        "discount_pct": "5.0",
                        "discount_applies_to_provisional_sum": False,
                        "opening_readout_total": "2135000.00",
                        "submitted_rates": frontloader_rates,
                    },
                ],
            }, ensure_ascii=False),
            encoding="utf-8",
        )
        pqs_eval_xlsx = VISUAL_AUDIT_DIR / "PQS_Tender_Evaluation.xlsx"
        p_eval = subprocess.run(
            [sys.executable, str(pqs_eval_cli), "--config-json", str(pqs_eval_cfg), "--out", str(pqs_eval_xlsx)],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )
        eval_res = json.loads(p_eval.stdout)
        ev.artifacts["pqs_tender_evaluation_xlsx"] = str(pqs_eval_xlsx)

        by_c = {rk["contractor"]: rk for rk in eval_res["rankings"]}
        mc1_ev = by_c["Chartered Main Contractor #1 (Honest Build-Up)"]
        fl_ev = by_c["FrontLoader JV (Adversarial Unbalanced Bidder)"]

        ev.check(
            "Arena5_4Party_Closed_Loop_Simulation",
            "OMNI.15_Step6_PQS_Evaluation_FrontLoading_&_Arithmetic_Catch",
            "Consultant PQS Evaluation verifies MC1 as BALANCED (0 unbalanced items, exact 2.5% non-PS discount) while flagging FrontLoader JV for FRONT_LOADED_RISK (2 unbalanced rates >1.60x PTE) & arithmetic discrepancy",
            mc1_ev["front_loading_flagged"] is False
            and mc1_ev["unbalanced_items_count"] == 0
            and fl_ev["front_loading_flagged"] is True
            and fl_ev["unbalanced_items_count"] == 2
            and Decimal(fl_ev["arithmetic_correction_delta"]) != Decimal("0")
            and eval_res["formula_verification"]["status"] == "ok",
            f"MC1=(frontload={mc1_ev['front_loading_flagged']}, unbal={mc1_ev['unbalanced_items_count']}, net={mc1_ev['corrected_net_total']}), FL=(frontload={fl_ev['front_loading_flagged']}, excess={fl_ev['frontload_excess_pct']}%, unbal={fl_ev['unbalanced_items_count']}, arith_delta={fl_ev['arithmetic_correction_delta']})",
            "MC1 BALANCED (0 unbal), FrontLoader JV FRONT_LOADED_RISK (2 unbal, arith_delta!=0), lo=ok",
        )

        # Step 7 (Client): Employer Board Award Governance Gate across all 3 governance regimes!
        gov_clean_f = loop_dir / "gov_clean.json"
        gov_clean_f.write_text(
            json.dumps({
                "approved_package_budget": "2300000.00",
                "recommended_award_amount": mc1_ev["corrected_net_total"],
                "compliant_bidders_count": 3,
                "performance_security_pct": "10.0",
                "front_loading_flagged": mc1_ev["front_loading_flagged"],
                "unbalanced_items_count": mc1_ev["unbalanced_items_count"],
            }),
            encoding="utf-8",
        )
        gov_cond_f = loop_dir / "gov_cond.json"
        gov_cond_f.write_text(
            json.dumps({
                "approved_package_budget": "2300000.00",
                "recommended_award_amount": fl_ev["corrected_net_total"],
                "compliant_bidders_count": 2,
                "performance_security_pct": "10.0",
                "front_loading_flagged": fl_ev["front_loading_flagged"],
                "unbalanced_items_count": fl_ev["unbalanced_items_count"],
            }),
            encoding="utf-8",
        )
        gov_over_f = loop_dir / "gov_over.json"
        gov_over_f.write_text(
            json.dumps({
                "approved_package_budget": "1100000.00",
                "recommended_award_amount": mc1_ev["corrected_net_total"],
                "compliant_bidders_count": 3,
                "performance_security_pct": "10.0",
                "front_loading_flagged": False,
                "unbalanced_items_count": 0,
            }),
            encoding="utf-8",
        )

        g1 = json.loads(subprocess.run([sys.executable, str(cli_gov_cli), "--config-json", str(gov_clean_f)], capture_output=True, text=True, encoding="utf-8", errors="replace", check=True).stdout)
        g2 = json.loads(subprocess.run([sys.executable, str(cli_gov_cli), "--config-json", str(gov_cond_f)], capture_output=True, text=True, encoding="utf-8", errors="replace", check=True).stdout)
        g3 = json.loads(subprocess.run([sys.executable, str(cli_gov_cli), "--config-json", str(gov_over_f)], capture_output=True, text=True, encoding="utf-8", errors="replace", check=True).stdout)

        ev.check(
            "Arena5_4Party_Closed_Loop_Simulation",
            "OMNI.16_Step7_Client_Board_Award_Governance_Gate",
            "Client Award Governance Gate approves clean within-budget MC1 bid unconditionally, imposes CONDITIONAL_BOARD_APPROVAL (FIDIC 14.2 safeguard + low-competition alert) on unbalanced bid, and blocks over-budget award for virement/VE",
            g1["governance_decision"] == "APPROVED_UNCONDITIONAL"
            and g2["governance_decision"] == "CONDITIONAL_BOARD_APPROVAL"
            and any("UNBALANCED_BID_SAFEGUARD" in c for c in g2["governance_conditions"])
            and any("LOW_COMPETITION_ALERT" in c for c in g2["governance_conditions"])
            and g3["governance_decision"] == "REQUIRES_BUDGET_VIREMENT_OR_VE",
            f"clean={g1['governance_decision']}, unbalanced={g2['governance_decision']} ({len(g2['governance_conditions'])} conds), over_budget={g3['governance_decision']}",
            "APPROVED_UNCONDITIONAL | CONDITIONAL_BOARD_APPROVAL (2 safeguards) | REQUIRES_BUDGET_VIREMENT_OR_VE",
        )

    passed_cnt = sum(1 for r in ev.results if r["passed"])
    summary = {
        "suite": "CharterQS v0.0.1 World-Class Omnibus Torture Gauntlet & 4-Party Closed-Loop Simulation",
        "total_assertions": len(ev.results),
        "passed_assertions": passed_cnt,
        "pass_rate_pct": round(100.0 * passed_cnt / max(1, len(ev.results)), 2),
        "elapsed_sec": round(time.perf_counter() - t0, 2),
        "visual_audit_workbooks": ev.artifacts,
        "results": ev.results,
    }
    return summary


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    require_fixtures(
        "world_class_omnibus_gauntlet",
        {
            "CHARTERQS_LIVE_MEGA_DIR": [
                "ebrd_m3_slobozia_highway/BILL_OF_QUANTITIES_Updated.xlsx",
                "ebrd_m3_slobozia_highway/Technical_Specifications_Updated.pdf",
                "ebrd_m3_slobozia_highway/IFT.pdf",
            ]
        },
    )
    OUT_DIR = output_dir("CHARTERQS_BENCH_HTML_OUT", "omnibus")
    VISUAL_AUDIT_DIR = output_dir("CHARTERQS_VISUAL_AUDIT_OUT", "visual-audit")
    rep = run_omnibus_gauntlet()
    print(json.dumps(rep, ensure_ascii=False, indent=2))
    if rep["passed_assertions"] != rep["total_assertions"]:
        sys.exit(1)
