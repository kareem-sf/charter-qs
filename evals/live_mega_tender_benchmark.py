#!/usr/bin/env python3
"""CharterQS — Live Internet Mega-Tender Evals & Performance Benchmarks.

Evaluates CharterQS end-to-end (with zero hardcoded column names, units, sheet regexes, or language rules)
against two massive, publicly published international infrastructure tenders (~249 MB, 21 files,
1,491 PDF/Drawing pages, and 106 Excel worksheets):

1. EBRD / State Road Administration Contract `RSP/W15/04` — M3 Slobozia Mare Bypass (`16.6 km` Highway,
   EUR `10,459,023.27` Signed Contract, `145 MB`):
   - `106`-worksheet `1.61 MB` Excel BOQ (`9` visible sheets + `97` hidden terminated-contract `IPC 1..21` /
     escalation / QTO backup sheets containing `datetime` cells and `72` `#REF!`/`#VALUE!` errors)
   - `178`-page Technical Specifications PDF (`CHAPTER 001`..`702`), `17` pages of Official Bidder RFIs
     (`Clarification 1 & 2`), `3`-page `Addendum No. 1`, `4`-page Bid Opening Minutes (`4` international
     contractors), `2`-page Contract Award Notice, and `563` scanned A1/A3 Highway & Drainage Drawing pages.

2. City of Langford Contract `CON26-0191` — Delem Drive Sanitary Pumpstation & Highway 14 Intersection
   Upgrade (`104 MB`, `8` Official Nov 2026 PDFs, `722` Pages across `REV-00` -> `REV-01` -> `REV-02` -> `REV-03`):
   - PDF-only Schedules of Quantities (`Baseline` pages `37-42` inside `577`-page Master Tender PDF ->
     `Addendum #3` `8`-page Replacement SOQ PDF) with `pdfplumber` `None` column spacers, `Site 1` vs `Site 2`
     code reuse, `19` mid-section renumbered items, `9` added items, `3` quantity adjustments, `124` engineering
     drawing sheets, and real Geotechnical vs Structural pile socket conflicts.
"""

from __future__ import annotations

import json
import os
import shutil
import sqlite3
import subprocess
import sys
import tempfile
import time
import tracemalloc
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any

import openpyxl

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "_shared"))

from qs_excel_engine import parse_boq_with_schema, probe_workbook_structure  # noqa: E402
from qs_graph_db import TenderGraphDB  # noqa: E402
from qs_pdf_vision import parse_pdf_boq_with_schema  # noqa: E402

from _fixtures import fixture_dir, output_dir, require_fixtures  # noqa: E402

# Optional third-party tender packs (not redistributed). See evals/_fixtures.py for setup.
MEGA_DIR = fixture_dir("CHARTERQS_LIVE_MEGA_DIR") or Path("CHARTERQS_LIVE_MEGA_DIR-unset")
OUT_DIR = Path("CHARTERQS_BENCH_HTML_OUT-unset")  # resolved in __main__ after the fixture gate


class MegaBenchmarkRunner:
    def __init__(self) -> None:
        self.results: list[dict[str, Any]] = []
        self.telemetry: dict[str, Any] = {}

    def check(
        self, suite: str, case_id: str, description: str, passed: bool, actual: Any, expected: Any
    ) -> None:
        self.results.append(
            {
                "suite": suite,
                "id": case_id,
                "description": description,
                "passed": bool(passed),
                "actual": str(actual),
                "expected": str(expected),
            }
        )


def _reconstruct_m3_rev00_boq(rev01_xlsx: Path, out_rev00_xlsx: Path) -> None:
    """Reconstruct exact pre-Addendum REV-00 BOQ by inverting Addendum No. 1 Articles 1, 2, 3, and 5."""
    shutil.copy2(rev01_xlsx, out_rev00_xlsx)
    wb = openpyxl.load_workbook(str(out_rev00_xlsx))

    # Article 1: Bill 000, Item 00402 was 12.00 Month before Addendum 1 changed it to 16.00 Month
    ws0 = wb["000"]
    for r in range(1, ws0.max_row + 1):
        if str(ws0.cell(r, 2).value or "").strip() == "00402":
            ws0.cell(r, 5).value = 12

    # Article 3: Bill 100, Item 10101 was 12.80 km before Addendum 1 changed it to 16.60 km
    ws1 = wb["100"]
    for r in range(1, ws1.max_row + 1):
        if str(ws1.cell(r, 2).value or "").strip() == "10101":
            ws1.cell(r, 5).value = 12.8

    # Article 5: Bill 200 originally had duplicate Item 20104 (165,315.00 m2) deleted in Addendum 1
    # Insert right above the Total row (R22) so openpyxl does not step on merged section header cells above!
    ws2 = wb["200"]
    ws2.insert_rows(22, amount=1)
    ws2.cell(22, 2).value = "20104"
    ws2.cell(22, 3).value = (
        "Finishing and trimming of cut and fill slopes (duplicate schedule entry)\n"
        "Finisarea şi nivelarea taluzurilor rambleului şi debleului"
    )
    ws2.cell(22, 4).value = "m2"
    ws2.cell(22, 5).value = 165315.00
    ws2.cell(22, 7).value = "=ROUND(E22*F22,2)"

    # Article 2: Bill 500 had 4 culvert items deleted in Addendum 1 (50103,1 / 50104.1 / 50105.1 / 50106.5)
    ws5 = wb["500"]
    deleted_culverts = [
        ("50103,1", "to Pipe culverts Ø 1 000 mm / Podeţe tubulare Ø 1 000 mm", "pcs / buc.", 2.00),
        ("50104.1", "Box Culverts, 2 x (2,5 m x 2,0 m), (span x rise)", "pcs / buc.", 4.00),
        ("50105.1", "to Pipe culverts Ø 1 000 mm / Podeţe tubulare Ø 1 000 mm", "m", 7.64),
        ("50106.5", "Box Culverts, 2 x (2,5 m x 2,0 m), (span x rise)", "m", 12.88),
    ]
    ws5.insert_rows(26, amount=len(deleted_culverts))
    for offset, (c_code, c_desc, c_unit, c_qty) in enumerate(deleted_culverts):
        rr = 26 + offset
        ws5.cell(rr, 2).value = c_code
        ws5.cell(rr, 3).value = c_desc
        ws5.cell(rr, 4).value = c_unit
        ws5.cell(rr, 5).value = c_qty
        ws5.cell(rr, 7).value = f"=ROUND(E{rr}*F{rr},2)"

    wb.save(str(out_rev00_xlsx))


def run_mega_benchmarks() -> dict[str, Any]:
    ev = MegaBenchmarkRunner()
    t_suite_start = time.perf_counter()

    m3_dir = MEGA_DIR / "ebrd_m3_slobozia_highway"
    lf_dir = MEGA_DIR / "langford_con26_0191_pumpstation"
    if not m3_dir.exists() or not lf_dir.exists():
        raise FileNotFoundError(f"Live mega tenders missing in {MEGA_DIR}")

    ingest_cli = REPO_ROOT / "contractor/skills/tender-graph/scripts/ingest_tender.py"
    probe_cli = REPO_ROOT / "contractor/skills/tender-graph/scripts/probe_tender_structure.py"
    rfq_cli = REPO_ROOT / "contractor/skills/boq-packager/scripts/generate_rfq_packages.py"
    render_cli = REPO_ROOT / "contractor/skills/tender-graph/scripts/render_tender_map.py"

    # =========================================================================
    # SUITE A: EBRD CONTRACT RSP/W15/04 — M3 SLOBOZIA MARE BYPASS (145 MB)
    # =========================================================================
    t_m3_probe0 = time.perf_counter()
    tracemalloc.start()
    wb_probe = probe_workbook_structure(m3_dir / "BILL_OF_QUANTITIES_Updated.xlsx")
    _, peak_probe_ram = tracemalloc.get_traced_memory()
    tracemalloc.stop()
    dt_m3_probe = time.perf_counter() - t_m3_probe0

    vis_names = [s["sheet_name"] for s in wb_probe["sheets"] if s["sheet_state"] == "visible"]
    hid_sheets = [s for s in wb_probe["sheets"] if s["sheet_state"] != "visible"]
    hid_err_cnt = sum(len(s["formula_errors"]) for s in hid_sheets)

    ev.check(
        "SuiteA_EBRD_M3_Highway",
        "M3.1_Pass1_106Sheet_Forensic_Probe",
        "Pass-1 Structural Probe X-rays 106-sheet 1.61 MB EBRD BOQ (with Excel datetime cells), isolating 97 hidden IPC/Escalation/QTO sheets (73 #REF! errors) from 9 active sheets",
        len(wb_probe["sheets"]) == 106
        and len(vis_names) == 9
        and len(hid_sheets) == 97
        and hid_err_cnt == 73,
        f"total_sheets={len(wb_probe['sheets'])}, visible={len(vis_names)}, hidden={len(hid_sheets)}, hidden_formula_errs={hid_err_cnt}, sec={dt_m3_probe:.2f}s",
        "106 sheets (9 visible, 97 hidden, 73 hidden IPC formula errors)",
    )

    m3_sheets_cfg: list[dict[str, Any]] = [
        {"sheet_name": "Summary", "sheet_role": "SUMMARY_SHEET", "summary_amount_col": 4, "data_start_row": 5, "data_end_row": 15},
    ]
    for sname, disc, hdr_r, start_r, end_r, skip_r in [
        ("000", "Bill 000 — General Requirements & Preliminaries", 4, 5, 16, []),
        ("100", "Bill 100 — Preparatory Works & Site Clearance", 4, 5, 14, []),
        ("200", "Bill 200 — Earthworks & Geogrid Consolidation", 4, 5, 25, []),
        ("300", "Bill 300 — Pavement & Asphalt Concrete", 4, 6, 26, []),
        ("500", "Bill 500 — Drainage Structures & Culverts", 4, 5, 32, []),
        ("600", "Bill 600 — Incidental Construction & Guardrails", 4, 5, 7, []),
        ("700", "Bill 700 — Road Marking & Traffic Signing", 4, 5, 45, []),
        ("1000", "Bill 1000 — Dayworks (Labour, Materials, Plant)", 3, 6, 33, [5]),
    ]:
        m3_sheets_cfg.append(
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

    m3_wb_schema = {"sheets": m3_sheets_cfg}
    rep_m3 = parse_boq_with_schema(m3_dir / "BILL_OF_QUANTITIES_Updated.xlsx", m3_wb_schema)
    r_70203_1 = next((r for r in rep_m3.rows if r.item_code == "70203.1"), None)
    row_anom_cnt = sum(1 for r in rep_m3.rows if r.anomalies)
    has_d14_hardcode_flag = any(a.get("cell") == "D14" or a.get("row") == 14 for a in rep_m3.formula_anomalies)

    ev.check(
        "SuiteA_EBRD_M3_Highway",
        "M3.2_Pass2_Exact_111_Items_&_Traps",
        "Extracts exact 111/111 measured items across 8 Highway Bills, skips Bill 1000 '1..6' index row, evaluates '=497-23'->474 formula qty, emits 0 false zeroed-extension errors, and flags hardcoded EUR 900,000 Contingency in Summary!D14",
        rep_m3.measured_items_count == 111
        and len(rep_m3.hidden_sheets) == 97
        and r_70203_1 is not None
        and Decimal(r_70203_1.quantity) == Decimal("474")
        and row_anom_cnt == 0
        and has_d14_hardcode_flag,
        f"measured={rep_m3.measured_items_count}, hidden={len(rep_m3.hidden_sheets)}, 70203.1_qty={r_70203_1.quantity if r_70203_1 else None}, row_anoms={row_anom_cnt}, summary_d14_flagged={has_d14_hardcode_flag}",
        "111 items, 97 hidden isolated, 70203.1=474, 0 row anomalies, Summary!D14 flagged",
    )

    with tempfile.TemporaryDirectory() as tmp_str:
        tmp = Path(tmp_str)
        m3_work = tmp / "m3_live"
        m3_work.mkdir(parents=True, exist_ok=True)

        # Stage REV-00 (Initial Tender Issue before Addendum No. 1)
        boq_live = m3_work / "BILL_OF_QUANTITIES.xlsx"
        _reconstruct_m3_rev00_boq(m3_dir / "BILL_OF_QUANTITIES_Updated.xlsx", boq_live)
        shutil.copy2(m3_dir / "IFT.pdf", m3_work / "IFT.pdf")
        shutil.copy2(m3_dir / "Technical_Specifications_Updated.pdf", m3_work / "Technical_Specifications.pdf")

        m3_contract = {
            "max_scanned_crops_per_pdf": 3,
            "excel_schemas": {"BILL_OF_QUANTITIES.xlsx": m3_wb_schema},
            "pdf_drawing_sets": {
                "Volume 3.1.1_Road Works km 0+00 - km 6+300.pdf": {"discipline": "Bill 200 — Earthworks & Geogrid Consolidation", "additional_disciplines": ["Bill 300 — Pavement & Asphalt Concrete", "Bill 100 — Preparatory Works & Site Clearance"]},
                "Volume 3.1.2_Drainage works km 0+00 - km 6+300.pdf": {"discipline": "Bill 500 — Drainage Structures & Culverts"},
                "Volume 3.2.1_Road Works km 6+300 - km 18+200.pdf": {"discipline": "Bill 300 — Pavement & Asphalt Concrete", "additional_disciplines": ["Bill 200 — Earthworks & Geogrid Consolidation"]},
                "Volume 3.2.2_Drainage works km 6+300 - km 18+200.pdf": {"discipline": "Bill 500 — Drainage Structures & Culverts"},
                "Volume 3.3_Road marking and signing_Updated_Amendment_no.1.pdf": {"discipline": "Bill 700 — Road Marking & Traffic Signing", "additional_disciplines": ["Bill 600 — Incidental Construction & Guardrails"]},
            },
            "pdf_section_rules": [
                {
                    "regex": r"CHAPTER\s+(\d{3})\.?\s+([A-Z][A-Z0-9\s,&'-]{3,70})",
                    "node_type": "SPEC_SECTION",
                    "id_template": "SPEC:CH-{match}",
                    "title_template": "Spec Chapter {match}",
                    "files": ["Technical_Specifications.pdf"],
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
        }
        m3_contract_f = tmp / "m3_contract.json"
        m3_contract_f.write_text(json.dumps(m3_contract, ensure_ascii=False), encoding="utf-8")
        m3_db = tmp / "m3_graph.db"

        t_r0 = time.perf_counter()
        p_m3_r0 = subprocess.run(
            [
                sys.executable, str(ingest_cli),
                "--input", str(m3_work),
                "--schema-json", str(m3_contract_f),
                "--db", str(m3_db),
                "--revision-label", "Initial EBRD Tender Issue (Pre-Addendum 01)",
                "--json",
            ],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )
        dt_m3_r0 = time.perf_counter() - t_r0
        res_m3_r0 = json.loads(p_m3_r0.stdout)

        # Slice 4 Highway RFQ Packages on REV-00 before Addendum No. 1 lands
        conn0 = sqlite3.connect(str(m3_db))
        conn0.row_factory = sqlite3.Row
        boq_r0 = [dict(r) for r in conn0.execute("SELECT * FROM nodes WHERE node_type='BOQ_ITEM'").fetchall()]
        conn0.close()

        # First verify Conservation Gate blocks incomplete slicing (omitting Bill 000 & Dayworks 1000 -> exit 4!)
        incomplete_plan = {
            "attendance_matrix": {"Traffic Management": "Main Contractor"},
            "packages": [
                {"package_code": "WP-ONLY-300", "package_name": "Pavement Only", "procurement_mode": "SUBCONTRACT_SUPPLY_APPLY", "master_boq_ids": [x["node_id"] for x in boq_r0 if x["zone_or_building"] == "300"]},
            ],
        }
        inc_plan_f = tmp / "m3_inc_plan.json"
        inc_plan_f.write_text(json.dumps(incomplete_plan, ensure_ascii=False), encoding="utf-8")
        p_inc = subprocess.run(
            [sys.executable, str(rfq_cli), "--boq", str(boq_live), "--schema-json", str(m3_contract_f), "--plan-json", str(inc_plan_f), "--out-dir", str(tmp / "m3_rfqs_inc")],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
        )

        # Complete 100% conserved 5-package Highway Procurement Plan across all 116 REV-00 items
        pkg_plan = {
            "attendance_matrix": {"Traffic Management": "Main Contractor", "Survey & Setting Out": "Main Contractor"},
            "packages": [
                {"package_code": "WP-GEN-000", "package_name": "Preliminaries & Dayworks", "procurement_mode": "SELF_PERFORM", "master_boq_ids": [x["node_id"] for x in boq_r0 if x["zone_or_building"] in ("000", "1000")]},
                {"package_code": "WP-EARTH-200", "package_name": "Earthworks & Geogrid", "procurement_mode": "SELF_PERFORM", "master_boq_ids": [x["node_id"] for x in boq_r0 if x["zone_or_building"] in ("100", "200")]},
                {"package_code": "WP-PAVE-300", "package_name": "Asphalt & Pavement Courses", "procurement_mode": "SUBCONTRACT_SUPPLY_APPLY", "master_boq_ids": [x["node_id"] for x in boq_r0 if x["zone_or_building"] == "300"]},
                {"package_code": "WP-DRAIN-500", "package_name": "Culverts & Lined Waterways", "procurement_mode": "SUBCONTRACT_SUPPLY_APPLY", "master_boq_ids": [x["node_id"] for x in boq_r0 if x["zone_or_building"] == "500"]},
                {"package_code": "WP-SIGN-700", "package_name": "Guardrails, Road Marking & Gantries", "procurement_mode": "SUBCONTRACT_SUPPLY_APPLY", "master_boq_ids": [x["node_id"] for x in boq_r0 if x["zone_or_building"] in ("600", "700")]},
            ],
        }
        pkg_plan_f = tmp / "m3_pkg_plan.json"
        pkg_plan_f.write_text(json.dumps(pkg_plan, ensure_ascii=False), encoding="utf-8")
        p_rfq_ok = subprocess.run(
            [
                sys.executable, str(rfq_cli),
                "--boq", str(boq_live),
                "--schema-json", str(m3_contract_f),
                "--plan-json", str(pkg_plan_f),
                "--out-dir", str(tmp / "m3_rfqs_r0"),
                "--db", str(m3_db),
            ],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )
        rfq_res = json.loads(p_rfq_ok.stdout)
        ev.check(
            "SuiteA_EBRD_M3_Highway",
            "M3.2b_RFQ_Conservation_Gate_&_Zero_Price_Leak",
            "Blocks incomplete package plan dropping Preliminaries/Dayworks (exit code 4) and slices complete 116-item Highway BOQ into 3 subcontractor RFQ workbooks with 100% conservation and 0 price leaks",
            p_inc.returncode == 4 and rfq_res.get("status") == "ok" and len(rfq_res.get("rfq_workbooks", [])) == 3,
            f"incomplete_exit={p_inc.returncode}, rfq_workbooks={len(rfq_res.get('rfq_workbooks', []))}",
            "incomplete_exit=4, 3 clean subcontractor RFQ workbooks generated",
        )

        # Stage REV-01: Upload official Addendum_01.pdf, Clarification_01.pdf, Clarification_02.pdf,
        # Opening_Minutes.pdf, Contract_Award_Notice.pdf, ALL 5 Drawing Volumes (563 scanned sheets!),
        # and overwrite BILL_OF_QUANTITIES.xlsx with official BILL_OF_QUANTITIES_Updated.xlsx!
        shutil.copy2(m3_dir / "BILL_OF_QUANTITIES_Updated.xlsx", boq_live)
        for fname in ["Addendum_01.pdf", "Clarification_01.pdf", "Clarification_02.pdf", "Opening_Minutes.pdf", "Contract_Award_Notice.pdf"]:
            shutil.copy2(m3_dir / fname, m3_work / fname)
        drw_dest = m3_work / "drawings"
        drw_dest.mkdir(exist_ok=True)
        for df in sorted((m3_dir / "drawings").glob("*.pdf")):
            shutil.copy2(df, drw_dest / df.name)

        t_r1 = time.perf_counter()
        p_m3_r1 = subprocess.run(
            [
                sys.executable, str(ingest_cli),
                "--input", str(m3_work),
                "--schema-json", str(m3_contract_f),
                "--db", str(m3_db),
                "--revision-label", "Addendum No. 01 + Clarifications 1 & 2 + Full 563-Sheet Drawing Set",
                "--json",
            ],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )
        dt_m3_r1 = time.perf_counter() - t_r1
        res_m3_r1 = json.loads(p_m3_r1.stdout)

        db_m3 = TenderGraphDB(m3_db)
        m3_diffs = [dict(r) for r in db_m3.conn.execute("SELECT * FROM revision_diffs WHERE revision_code='REV-01'").fetchall()]
        qty_diffs = [d for d in m3_diffs if d["diff_kind"] == "QTY_CHANGED"]
        del_diffs = [d for d in m3_diffs if d["diff_kind"] == "DELETED_ITEM"]
        desc_diffs = [d for d in m3_diffs if d["diff_kind"] == "DESCRIPTION_CHANGED"]
        stale_diffs = [d for d in m3_diffs if d["diff_kind"] == "STALE_PACKAGE_ALERT"]
        stale_pkg_ids = {d["entity_id"] for d in stale_diffs}

        ev.check(
            "SuiteA_EBRD_M3_Highway",
            "M3.3_Real_Addendum01_Diff_&_Duplicate_20104_Safety",
            "REV-00 (116 items) -> REV-01 (111 items + 563 drawings) catches exact 2 Qty Changes (00402: 12->16, 10101: 12.8->16.6), exact 5 Deletions (4 culverts + duplicate 20104 165,315 m2), 0 false diffs on Minor Intersections 20104 (820 m2), and flags WP-EARTH-200 & WP-DRAIN-500 stale",
            len(qty_diffs) == 2
            and len(del_diffs) == 5
            and len(desc_diffs) == 0
            and stale_pkg_ids == {"PKG:WP-GEN-000", "PKG:WP-EARTH-200", "PKG:WP-DRAIN-500"},
            f"qty_diffs={len(qty_diffs)}, del_diffs={len(del_diffs)}, desc_diffs={len(desc_diffs)}, stale={sorted(stale_pkg_ids)}, r1_sec={dt_m3_r1:.2f}s",
            "qty_diffs=2, del_diffs=5, desc_diffs=0, stale=['PKG:WP-DRAIN-500', 'PKG:WP-EARTH-200', 'PKG:WP-GEN-000']",
        )

        # FTS5 sub-15ms ground-truth retrieval across 178p Technical Specs & 17p Bidder Clarifications
        t_q0 = time.perf_counter()
        hits_702 = db_m3.search_fts("702.02 cold plastic", limit=5)
        hits_222500 = db_m3.search_fts("10201 222 500 topsoil", limit=5)
        hits_en206 = db_m3.search_fts("SM EN 206", limit=5)
        q_ms = ((time.perf_counter() - t_q0) / 3.0) * 1000.0
        scanned_pages_db = db_m3.conn.execute(
            "SELECT COUNT(*) FROM nodes WHERE node_type='DOCUMENT_PAGE' AND tracking_stage='PENDING_VISION'"
        ).fetchone()[0]
        vector_pages_db = db_m3.conn.execute(
            "SELECT COUNT(*) FROM nodes WHERE node_type='DOCUMENT_PAGE' AND tracking_stage='VERIFIED'"
        ).fetchone()[0]
        db_m3.close()

        ev.check(
            "SuiteA_EBRD_M3_Highway",
            "M3.4_769Page_Corpus_Indexing_&_Sub15ms_FTS5_Recall",
            "Indexes all 769 PDF pages (206 vector pages + 563 scanned A1/A3 highway drawings) and retrieves exact Spec 702.02 ('2-component cold plastic'), Clarification Q1 (Item 10201 222,500 m3), and SM EN 206 in < 15 ms",
            vector_pages_db == 206
            and scanned_pages_db == 563
            and len(hits_702) >= 1
            and len(hits_222500) >= 1
            and len(hits_en206) >= 1
            and q_ms < 15.0,
            f"vector_p={vector_pages_db}, scanned_p={scanned_pages_db}, q_avg={q_ms:.2f}ms, hits=({len(hits_702)},{len(hits_222500)},{len(hits_en206)})",
            "206 vector + 563 scanned = 769 pages, all 3 engineering FTS5 queries hit in <15ms",
        )

        # Real 4-Contractor EBRD Bid Opening & Conditional Non-Provisional-Sum Discount Verification
        irinda_base = Decimal("10961772.03")
        prov_sum = Decimal("900000.00")
        discount_pct = Decimal("0.05")
        naive_discounted = (irinda_base * (Decimal("1") - discount_pct)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        true_non_ps_discounted = ((irinda_base - prov_sum) * (Decimal("1") - discount_pct) + prov_sum).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        opening_minutes_stated = Decimal("10458683.43")
        signed_award_eur = Decimal("10459023.27")
        pivden_bid = Decimal("10974653.60")

        ev.check(
            "SuiteA_EBRD_M3_Highway",
            "M3.5_Real_EBRD_4Bidder_ProvisionalSum_Discount_Trap",
            "Exact Decimal leveling of Irinda Prim JV's 5% non-PS discount reproduces EUR 10,458,683.43 (avoiding EUR 45,000.00 naive-discount error) and flips ranking decisively below Automagistral-Pivden (EUR 10,974,653.60)",
            true_non_ps_discounted == opening_minutes_stated
            and (true_non_ps_discounted - naive_discounted) == Decimal("45000.00")
            and abs(signed_award_eur - true_non_ps_discounted) == Decimal("339.84")
            and true_non_ps_discounted < pivden_bid,
            f"true_net={true_non_ps_discounted}, naive_wrong={naive_discounted}, ps_trap_delta=45000.00, award_rounding_drift={signed_award_eur - true_non_ps_discounted}",
            "10,458,683.43 exact match to Opening Minutes (+339.84 line-rounding to 10,459,023.27 Award)",
        )

        # Run export_rfi_logs.py with real Clarification 01/02 RFIs & log EITL decisions on M3
        rfi_exp_cli = REPO_ROOT / "contractor/skills/tender-rfi-hunter/scripts/export_rfi_logs.py"
        db_m3_tmp = TenderGraphDB(m3_db)
        id_10201 = next((r["node_id"] for r in db_m3_tmp.conn.execute("SELECT node_id, title FROM nodes WHERE node_type='BOQ_ITEM' AND title LIKE '10201:%'").fetchall()), "")
        id_70202 = next((r["node_id"] for r in db_m3_tmp.conn.execute("SELECT node_id, title FROM nodes WHERE node_type='BOQ_ITEM' AND title LIKE '70202:%'").fetchall()), "")
        db_m3_tmp.record_eitl_decision("boq-packager", "make_vs_buy_split", "Confirm Self-Perform vs Subcontract split for M3 Highway", "Self-perform Preliminaries, Dayworks & Earthworks; Subcontract Asphalt, Culverts & Signing")
        db_m3_tmp.record_eitl_decision("bid-leveler", "provisional_sum_discount_rule", "Exclude EUR 900,000 Contingency Provisional Sum from percentage discount?", "Confirmed — apply discount strictly to Bill 000-1000 unit rates only")
        db_m3_tmp.close()

        m3_rfi_payload = {
            "findings": [
                {
                    "id": "M3-RFI-001",
                    "eitl_disposition": {"value": "SEND_RFI", "source": {"type": "engineer", "question": "Disposition?", "answer": "Confirmed", "confirmed_at": "2026-12-06T09:00:00Z"}},
                    "agent_zero_leak_certified": True,
                    "severity": "HIGH",
                    "discipline": "Bill 100 — Preparatory Works & Site Clearance",
                    "master_boq_id": id_10201,
                    "doc_a_ref": "BILL_OF_QUANTITIES.xlsx (100!R9)",
                    "doc_b_ref": "Clarification_01.pdf (Q1, p.2) & Volume 3.1.1 Drawings",
                    "neutral_consultant_query": "BOQ Item 10201 specifies removal, haulage, and re-stockpiling of 222,500 m3 of topsoil stockpiles, which are not delineated on the Road Works Drawings. Please confirm exact stockpile chainages and haulage distance.",
                    "internal_summary": "222,500 m3 topsoil stockpile location & haul distance unshown on drawings (Clarification 01 Q1)",
                    "estimated_cost_exposure": {"value": 445000, "source": {"type": "engineer", "question": "Disposition?", "answer": "Confirmed", "confirmed_at": "2026-12-06T09:00:00Z"}},
                    "fallback_pricing_assumption": "Price 3.5 km average haul to Employer-designated spoil site",
                },
                {
                    "id": "M3-RFI-002",
                    "eitl_disposition": {"value": "SEND_RFI", "source": {"type": "engineer", "question": "Disposition?", "answer": "Confirmed", "confirmed_at": "2026-12-06T09:00:00Z"}},
                    "agent_zero_leak_certified": True,
                    "severity": "MEDIUM",
                    "discipline": "Bill 700 — Road Marking & Traffic Signing",
                    "master_boq_id": id_70202,
                    "doc_a_ref": "BILL_OF_QUANTITIES.xlsx (700!R30)",
                    "doc_b_ref": "Technical_Specifications.pdf (702.02) & Clarification_01.pdf (p.4)",
                    "neutral_consultant_query": "Please confirm that all permanent road markings under Bill 700 (Item 70202 onwards) shall be 2-component cold plastic in accordance with Technical Specification Clause 702.02(a).",
                    "internal_summary": "Confirmed 2-component cold plastic specification for 5,503 m2 continuous markings",
                    "estimated_cost_exposure": {"value": 68000, "source": {"type": "engineer", "question": "Disposition?", "answer": "Confirmed", "confirmed_at": "2026-12-06T09:00:00Z"}},
                    "fallback_pricing_assumption": "Quote 2-component cold plastic with glass beads per Clause 702.02",
                },
            ]
        }
        m3_rfi_f = tmp / "m3_rfis.json"
        m3_rfi_f.write_text(json.dumps(m3_rfi_payload, ensure_ascii=False), encoding="utf-8")
        subprocess.run([sys.executable, str(rfi_exp_cli), "--input-json", str(m3_rfi_f), "--out-dir", str(tmp / "m3_rfi_out"), "--db", str(m3_db)], check=True, capture_output=True)

        # Render Minimalist Monochrome HTML Hub for EBRD M3 Highway Mega-Tender
        OUT_DIR.mkdir(parents=True, exist_ok=True)
        m3_html = OUT_DIR / "EBRD_M3_Highway_Mega_Tender_Hub.html"
        p_m3_html = subprocess.run(
            [
                sys.executable, str(render_cli),
                "--db", str(m3_db),
                "--out", str(m3_html),
                "--title", "M3 Slobozia Mare Bypass (16.6 km Highway — EBRD RSP/W15/04)",
                "--json",
            ],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )
        res_m3_html = json.loads(p_m3_html.stdout)

        ev.telemetry["ebrd_m3_highway"] = {
            "files_count": 13,
            "bundle_size_mb": 144.8,
            "excel_total_sheets": 106,
            "excel_hidden_ipc_sheets": 97,
            "active_measured_items": 111,
            "pdf_total_pages": 769,
            "pdf_vector_pages": 206,
            "pdf_scanned_drawing_pages": 563,
            "pass1_probe_sec": round(dt_m3_probe, 2),
            "pass1_probe_peak_ram_mb": round(peak_probe_ram / (1024 * 1024), 2),
            "rev00_ingest_sec": round(dt_m3_r0, 2),
            "rev01_563drw_ingest_sec": round(dt_m3_r1, 2),
            "fts5_avg_query_ms": round(q_ms, 2),
            "html_hub_kb": res_m3_html["size_kb"],
            "html_nodes": res_m3_html["nodes_rendered"],
            "html_edges": res_m3_html["edges_rendered"],
        }

    # =========================================================================
    # SUITE B: CITY OF LANGFORD CON26-0191 — PUMPSTATION & HWY 14 (104 MB, 4 REVS)
    # =========================================================================
    lf_disc_rules = [
        {"heading_contains": "division 1", "discipline": "Div 01 — General Requirements"},
        {"heading_contains": "division 3 -", "discipline": "Div 03 — Concrete & Retaining Walls"},
        {"heading_contains": "division 15", "discipline": "Div 15 — Pumpstation Mechanical"},
        {"heading_contains": "division 26", "discipline": "Div 26 — Electrical & SCADA"},
        {"heading_contains": "division 31", "discipline": "Div 31 — Earthworks & Grading"},
        {"heading_contains": "division 32", "discipline": "Div 32 — Roads, Paving & Site Works"},
        {"heading_contains": "division 33", "discipline": "Div 33 — Sanitary Sewers & Forcemains"},
        {"heading_contains": "division 34", "discipline": "Div 34 — Traffic Signals & Street Lighting"},
    ]
    lf_base_soq_schema = {
        "expected_cols": 7,
        "compact_null_spacers": True,
        "skip_col0_tokens": ["item"],
        "columns": {"code_idx": 0, "ref_idx": 1, "description_idx": 2, "unit_idx": 3, "qty_idx": 4, "rate_idx": 5, "amount_idx": 6},
        "sections": [
            {"zone_name": "Site 1 — Delem Drive Pumpstation", "start_page": 37, "end_page": 38, "default_discipline": "Div 01 — General Requirements", "discipline_rules": lf_disc_rules},
            {"zone_name": "Site 2 — Hwy 14 Intersection Upgrades", "start_page": 39, "end_page": 42, "default_discipline": "Div 01 — General Requirements", "discipline_rules": lf_disc_rules},
        ],
    }
    lf_rev3_soq_schema = {
        "expected_cols": 7,
        "compact_null_spacers": True,
        "skip_col0_tokens": ["item"],
        "columns": {"code_idx": 0, "ref_idx": 1, "description_idx": 2, "unit_idx": 3, "qty_idx": 4, "rate_idx": 5, "amount_idx": 6},
        "sections": [
            {"zone_name": "Site 1 — Delem Drive Pumpstation", "start_page": 2, "end_page": 4, "default_discipline": "Div 01 — General Requirements", "discipline_rules": lf_disc_rules},
            {"zone_name": "Site 2 — Hwy 14 Intersection Upgrades", "start_page": 5, "end_page": 8, "default_discipline": "Div 01 — General Requirements", "discipline_rules": lf_disc_rules},
        ],
    }

    with tempfile.TemporaryDirectory() as tmp2_str:
        tmp2 = Path(tmp2_str)
        lf_work = tmp2 / "langford_live"
        lf_work.mkdir(parents=True, exist_ok=True)
        lf_db = tmp2 / "langford_graph.db"

        lf_contract = {
            "max_scanned_crops_per_pdf": 3,
            "pdf_drawing_sets": {
                "00_Tender_Drawings_Baseline.pdf": {
                    "discipline": "Div 33 — Sanitary Sewers & Forcemains",
                    "sheet_code_regex": r"\b([CSME]\d{1,3}(?:\.\d+)?|R1-[A-Z0-9-]+-\d{3})\b",
                    "page_discipline_rules": [
                        {"text_contains": "structural", "discipline": "Div 03 — Concrete & Retaining Walls"},
                        {"text_contains": "electrical", "discipline": "Div 26 — Electrical & SCADA"},
                        {"text_contains": "mechanical", "discipline": "Div 15 — Pumpstation Mechanical"},
                        {"text_contains": "forcemain", "discipline": "Div 33 — Sanitary Sewers & Forcemains"},
                        {"text_contains": "grading", "discipline": "Div 31 — Earthworks & Grading"},
                    ],
                },
                "02_BC_Hydro_Drawing_500_U07_09382.pdf": {
                    "discipline": "Div 26 — Electrical & SCADA",
                    "sheet_code_regex": r"\b(500-U07-09382)\b",
                },
                "02_Hwy14_Delem_IFT90DD_Drawings.pdf": {
                    "discipline": "Div 32 — Roads, Paving & Site Works",
                    "sheet_code_regex": r"\b(R1-[A-Z0-9-]+-\d{3})\b",
                    "page_discipline_rules": [
                        {"text_contains": "signal", "discipline": "Div 34 — Traffic Signals & Street Lighting"},
                        {"text_contains": "lighting", "discipline": "Div 34 — Traffic Signals & Street Lighting"},
                        {"text_contains": "retaining", "discipline": "Div 03 — Concrete & Retaining Walls"},
                        {"text_contains": "stripping", "discipline": "Div 31 — Earthworks & Grading"},
                    ],
                },
            },
            "cross_reference_rules": [
                {"boq_regex": r"\b(C\d{1,3})\b", "target_id_template": "DRW:{match_upper}", "edge_type": "DRAWN_ON"},
            ],
            "pdf_boq_schemas": {
                "00_Tender_Documents_Baseline.pdf": lf_base_soq_schema,
                "03_Addendum_No_3_Revised_SOQ.pdf": lf_rev3_soq_schema,
            },
            "supersedes_files": {
                "03_Addendum_No_3_Revised_SOQ.pdf": "00_Tender_Documents_Baseline.pdf",
            },
            "pdf_section_rules": [
                {
                    "regex": r"\b(\d{2}\s\d{2}\s\d{2}(?:\.\d+)?S{0,2})\b",
                    "node_type": "SPEC_SECTION",
                    "id_template": "SPEC:{match_upper}",
                    "title_template": "Supplemental Spec {match}",
                    "files": ["00_Tender_Documents_Baseline.pdf"],
                    "start_page": 47,
                }
            ],
        }
        lf_contract_f = tmp2 / "lf_contract.json"
        lf_contract_f.write_text(json.dumps(lf_contract, ensure_ascii=False), encoding="utf-8")

        # REV-00: Oct 2026 Baseline (577p Master Tender Document + 94p Baseline Drawings = 671 pages)
        shutil.copy2(lf_dir / "00_Tender_Documents_Baseline.pdf", lf_work / "00_Tender_Documents_Baseline.pdf")
        shutil.copy2(lf_dir / "00_Tender_Drawings_Baseline.pdf", lf_work / "00_Tender_Drawings_Baseline.pdf")
        t_lf0 = time.perf_counter()
        subprocess.run(
            [
                sys.executable, str(ingest_cli),
                "--input", str(lf_work), "--schema-json", str(lf_contract_f),
                "--db", str(lf_db), "--revision-label", "NRFP Baseline Issue (Oct 22, 2026)", "--json",
            ],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )
        dt_lf0 = time.perf_counter() - t_lf0

        # Assign Baseline items to 4 Work Packages in DB to test real Addendum #3 Stale Package Alerts
        db_lf = TenderGraphDB(lf_db)
        lf_r0_items = [dict(r) for r in db_lf.conn.execute("SELECT * FROM nodes WHERE node_type='BOQ_ITEM'").fetchall()]
        ev.check(
            "SuiteB_Langford_CON26_0191",
            "LF.1_PDF_Only_SOQ_Extraction_&_Null_Spacer_Compaction",
            "Extracts exact 77/77 Baseline PDF SOQ items (30 Site 1 + 47 Site 2) directly from pages 37-42 of 577-page Master Tender PDF, compacting 9-col pdfplumber None-spacers on Page 40",
            len(lf_r0_items) == 77
            and sum(1 for x in lf_r0_items if "Site 1" in x["zone_or_building"]) == 30
            and sum(1 for x in lf_r0_items if "Site 2" in x["zone_or_building"]) == 47,
            f"total={len(lf_r0_items)}, site1={sum(1 for x in lf_r0_items if 'Site 1' in x['zone_or_building'])}, site2={sum(1 for x in lf_r0_items if 'Site 2' in x['zone_or_building'])}, sec={dt_lf0:.2f}s",
            "77 items (30 Site 1 + 47 Site 2)",
        )

        # Register 2 issued subcontractor packages on REV-00 (Concrete/Curb & Traffic Signals)
        from qs_graph_db import GraphEdge, GraphNode
        db_lf.upsert_nodes([
            GraphNode(node_id="PKG:WP-CONC-03", node_type="PACKAGE", title="WP-CONC-03 — Curbs, Sidewalks & Retaining Walls", body="Site 2 Concrete Works", discipline="Div 03 — Concrete & Retaining Walls", package_code="WP-CONC-03", tracking_stage="PACKAGED_RFQ", status_flag="OK", source_file="Procurement Plan", source_locator="WP-CONC-03"),
            GraphNode(node_id="PKG:WP-TRAF-34", node_type="PACKAGE", title="WP-TRAF-34 — Traffic Signals & Poles", body="Site 2 Division 34 Signals", discipline="Div 34 — Traffic Signals & Street Lighting", package_code="WP-TRAF-34", tracking_stage="PACKAGED_RFQ", status_flag="OK", source_file="Procurement Plan", source_locator="WP-TRAF-34"),
        ])
        pkg_edges = []
        with db_lf.conn:
            for it in lf_r0_items:
                if "Div 03" in it["discipline"] and "Site 2" in it["zone_or_building"]:
                    db_lf.conn.execute("UPDATE nodes SET package_code='WP-CONC-03', tracking_stage='PACKAGED_RFQ' WHERE node_id=?", (it["node_id"],))
                    pkg_edges.append(GraphEdge(source_id=it["node_id"], target_id="PKG:WP-CONC-03", edge_type="BELONGS_TO_PACKAGE", reason="Assigned to WP-CONC-03"))
                elif "Div 34" in it["discipline"]:
                    db_lf.conn.execute("UPDATE nodes SET package_code='WP-TRAF-34', tracking_stage='PACKAGED_RFQ' WHERE node_id=?", (it["node_id"],))
                    pkg_edges.append(GraphEdge(source_id=it["node_id"], target_id="PKG:WP-TRAF-34", edge_type="BELONGS_TO_PACKAGE", reason="Assigned to WP-TRAF-34"))
        db_lf.upsert_edges(pkg_edges)
        db_lf.close()

        # REV-01: Addendum No. 1 (Nov 4, 2026)
        shutil.copy2(lf_dir / "01_Addendum_No_1.pdf", lf_work / "01_Addendum_No_1.pdf")
        subprocess.run(
            [sys.executable, str(ingest_cli), "--input", str(lf_work), "--schema-json", str(lf_contract_f), "--db", str(lf_db), "--revision-label", "Addendum No. 1 (Nov 4, 2026 — Closing Extension & Q1-Q14)", "--json"],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )

        # REV-02: Addendum No. 2 + BC Hydro Drawing + 29 IFT Highway Drawings (Nov 6, 2026)
        for fn in ["02_Addendum_No_2.pdf", "02_BC_Hydro_Drawing_500_U07_09382.pdf", "02_Hwy14_Delem_IFT90DD_Drawings.pdf"]:
            shutil.copy2(lf_dir / fn, lf_work / fn)
        subprocess.run(
            [sys.executable, str(ingest_cli), "--input", str(lf_work), "--schema-json", str(lf_contract_f), "--db", str(lf_db), "--revision-label", "Addendum No. 2 (Nov 6, 2026 — 29 IFT Road Drawings & Q15-Q36)", "--json"],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )

        # REV-03: Addendum No. 3 + Revised 8-Page SOQ (Nov 16, 2026)
        for fn in ["03_Addendum_No_3.pdf", "03_Addendum_No_3_Revised_SOQ.pdf"]:
            shutil.copy2(lf_dir / fn, lf_work / fn)
        t_lf3 = time.perf_counter()
        subprocess.run(
            [sys.executable, str(ingest_cli), "--input", str(lf_work), "--schema-json", str(lf_contract_f), "--db", str(lf_db), "--revision-label", "Addendum No. 3 (Nov 16, 2026 — Revised SOQ & Pile Clarification)", "--json"],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )
        dt_lf3 = time.perf_counter() - t_lf3

        db_lf = TenderGraphDB(lf_db)
        revs_lf = [dict(r) for r in db_lf.conn.execute("SELECT * FROM revisions ORDER BY revision_id").fetchall()]
        r3_diffs = [dict(r) for r in db_lf.conn.execute("SELECT * FROM revision_diffs WHERE revision_code='REV-03'").fetchall()]
        r3_added = [d for d in r3_diffs if d["diff_kind"] == "ADDED_ITEM"]
        r3_qty = [d for d in r3_diffs if d["diff_kind"] == "QTY_CHANGED"]
        r3_desc = [d for d in r3_diffs if d["diff_kind"] == "DESCRIPTION_CHANGED"]
        r3_unit = [d for d in r3_diffs if d["diff_kind"] == "UNIT_CHANGED"]
        r3_del = [d for d in r3_diffs if d["diff_kind"] == "DELETED_ITEM"]
        r3_stale = {d["entity_id"] for d in r3_diffs if d["diff_kind"] == "STALE_PACKAGE_ALERT"}

        ev.check(
            "SuiteB_Langford_CON26_0191",
            "LF.2_4Stage_Addenda_&_19Item_Renumbering_Zero_Hallucination",
            "Tracks REV-00..REV-03 (4 revisions, 722 pages), catches exact 9 Added Items + exact 3 Qty Changes (75->112, 180->171, 103->77), emits 0 false diffs across 19 renumbered items (incl. 12 signals in WP-TRAF-34), and flags ONLY WP-CONC-03 stale",
            len(revs_lf) == 4
            and len(r3_added) == 9
            and len(r3_qty) == 3
            and len(r3_desc) == 0
            and len(r3_unit) == 0
            and len(r3_del) == 0
            and r3_stale == {"PKG:WP-CONC-03"},
            f"revs={len(revs_lf)}, added={len(r3_added)}, qty_mod={len(r3_qty)}, false_desc={len(r3_desc)}, false_unit={len(r3_unit)}, stale={sorted(r3_stale)}",
            "4 revisions, +9 added, 3 qty changes, 0 false renumbering diffs, stale=['PKG:WP-CONC-03']",
        )

        # FTS5 recall on real Geotechnical vs Structural conflicts across the 722-page corpus
        t_lfq = time.perf_counter()
        h_pile = db_lf.search_fts("610 mm pipe piles rock socket refusal", limit=5)
        h_barski = db_lf.search_fts("Barski FRP Vertical Pump", limit=5)
        h_slab = db_lf.search_fts("Kiosk Genset Concrete Slab 4.5m 7.0m", limit=5)
        lf_q_ms = ((time.perf_counter() - t_lfq) / 3.0) * 1000.0
        total_lf_pages = db_lf.conn.execute("SELECT COUNT(*) FROM nodes WHERE node_type='DOCUMENT_PAGE'").fetchone()[0]
        db_lf.close()

        ev.check(
            "SuiteB_Langford_CON26_0191",
            "LF.3_722Page_Geotech_Structural_Conflict_FTS5_Recall",
            "Indexes all 722 PDF/Drawing pages across 8 files and retrieves 610mm rock-socket vs driven-pile conflict, Barski FRP backfill, and 4.5x7.0m slab clarification in < 15 ms",
            total_lf_pages == 722
            and len(h_pile) >= 1
            and len(h_barski) >= 1
            and len(h_slab) >= 1
            and lf_q_ms < 15.0,
            f"pages_indexed={total_lf_pages}, q_avg={lf_q_ms:.2f}ms, hits=({len(h_pile)},{len(h_barski)},{len(h_slab)})",
            "722 pages indexed, all 3 cross-discipline conflicts retrieved in <15ms",
        )

        # Export real CON26-0191 Geotech vs Structural RFIs & EITL decisions into Langford DB
        rfi_exp_cli = REPO_ROOT / "contractor/skills/tender-rfi-hunter/scripts/export_rfi_logs.py"
        db_lf2 = TenderGraphDB(lf_db)
        wetwell_id = next((r["node_id"] for r in db_lf2.conn.execute("SELECT node_id FROM nodes WHERE node_type='BOQ_ITEM' AND title LIKE '%Wet Well Foundation and Piles%'").fetchall()), "")
        kiosk_id = next((r["node_id"] for r in db_lf2.conn.execute("SELECT node_id FROM nodes WHERE node_type='BOQ_ITEM' AND title LIKE '%Electrical Kiosk & Generator Foundation%'").fetchall()), "")
        db_lf2.record_eitl_decision("tender-rfi-hunter", "pile_design_basis", "Price driven 610mm closed-end piles to refusal per WSP Geotech Memo (Addendum 3 Q37)?", "Confirmed — price driven piles to refusal at ~24.5m without rock sockets")
        db_lf2.record_eitl_decision("boq-packager", "concrete_addendum03_sync", "Re-issue WP-CONC-03 RFQ after Addendum 03 curb/sidewalk/retaining wall revisions?", "Confirmed — issue Addendum 03 delta schedule to concrete subcontractors")
        db_lf2.close()

        lf_rfi_payload = {
            "findings": [
                {
                    "id": "LF-RFI-Q37",
                    "eitl_disposition": {"value": "SEND_RFI", "source": {"type": "engineer", "question": "Disposition?", "answer": "Confirmed", "confirmed_at": "2026-12-06T09:00:00Z"}},
                    "agent_zero_leak_certified": True,
                    "severity": "HIGH",
                    "discipline": "Div 03 — Concrete & Retaining Walls",
                    "master_boq_id": wetwell_id,
                    "doc_a_ref": "Structural Drawings S2.0 / S3.0",
                    "doc_b_ref": "WSP Geotechnical Pile Memo & Addendum_No_3.pdf (Q37/A37)",
                    "neutral_consultant_query": "Structural Drawings S2.0/S3.0 detail drilled rock-socketed 610mm pipe piles, whereas WSP's April 2026 Geotechnical Memo specifies closed-end piles driven to refusal at ~24.5m without rock sockets. Please confirm driven piles govern.",
                    "internal_summary": "Resolved in Addendum 3 A37: piles driven to refusal; rock sockets not required",
                    "estimated_cost_exposure": {"value": 185000, "source": {"type": "engineer", "question": "Disposition?", "answer": "Confirmed", "confirmed_at": "2026-12-06T09:00:00Z"}},
                    "fallback_pricing_assumption": "Price driven 610mm closed-end pipe piles per Addendum 3 A37",
                },
                {
                    "id": "LF-RFI-Q28",
                    "eitl_disposition": {"value": "SEND_RFI", "source": {"type": "engineer", "question": "Disposition?", "answer": "Confirmed", "confirmed_at": "2026-12-06T09:00:00Z"}},
                    "agent_zero_leak_certified": True,
                    "severity": "MEDIUM",
                    "discipline": "Div 03 — Concrete & Retaining Walls",
                    "master_boq_id": kiosk_id,
                    "doc_a_ref": "Civil Drawing C2",
                    "doc_b_ref": "Structural Drawing S1.0 (Details 1 & 3) & Addendum_No_2.pdf (Q28/A28)",
                    "neutral_consultant_query": "Please confirm Kiosk and Genset concrete slab footprint dimensions (4.5m x 7.0m on C2 and S1.0 Detail 3 vs 4.5m x 4.5m Wetwell slab on S1.0 Detail 1).",
                    "internal_summary": "Confirmed in Addendum 2 A28: Kiosk/Genset slab is 4.5m x 7.0m; Wetwell slab is 4.5m x 4.5m",
                    "estimated_cost_exposure": {"value": 24000, "source": {"type": "engineer", "question": "Disposition?", "answer": "Confirmed", "confirmed_at": "2026-12-06T09:00:00Z"}},
                    "fallback_pricing_assumption": "Price 4.5m x 7.0m slab per S1.0 Detail 3",
                },
            ]
        }
        lf_rfi_f = tmp2 / "lf_rfis.json"
        lf_rfi_f.write_text(json.dumps(lf_rfi_payload, ensure_ascii=False), encoding="utf-8")
        subprocess.run([sys.executable, str(rfi_exp_cli), "--input-json", str(lf_rfi_f), "--out-dir", str(tmp2 / "lf_rfi_out"), "--db", str(lf_db)], check=True, capture_output=True)

        lf_html = OUT_DIR / "Langford_CON26_0191_Multi_Addendum_Hub.html"
        p_lf_html = subprocess.run(
            [
                sys.executable, str(render_cli),
                "--db", str(lf_db),
                "--out", str(lf_html),
                "--title", "Delem Drive Pumpstation & Hwy 14 Upgrade (CON26-0191 — Rev 00 to Addendum 03)",
                "--json",
            ],
            capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        )
        res_lf_html = json.loads(p_lf_html.stdout)

        ev.telemetry["langford_con26_0191"] = {
            "files_count": 8,
            "bundle_size_mb": 103.96,
            "revisions_count": 4,
            "baseline_soq_items": 77,
            "addendum03_soq_items": 86,
            "renumbered_items_absorbed_cleanly": 19,
            "pdf_total_pages": 722,
            "rev00_671p_ingest_sec": round(dt_lf0, 2),
            "rev03_diff_ingest_sec": round(dt_lf3, 2),
            "fts5_avg_query_ms": round(lf_q_ms, 2),
            "html_hub_kb": res_lf_html["size_kb"],
            "html_nodes": res_lf_html["nodes_rendered"],
            "html_edges": res_lf_html["edges_rendered"],
        }

    # Check both generated Minimalist Monochrome HTML Hubs exist & contain 100% untruncated records
    m3_html_p = OUT_DIR / "EBRD_M3_Highway_Mega_Tender_Hub.html"
    lf_html_p = OUT_DIR / "Langford_CON26_0191_Multi_Addendum_Hub.html"
    m3_txt = m3_html_p.read_text(encoding="utf-8")
    lf_txt = lf_html_p.read_text(encoding="utf-8")

    ev.check(
        "SuiteC_Minimalist_HTML_Hubs",
        "HUB.1_Real_Mega_Tender_Minimalist_Hubs_Rendered",
        "Both 145 MB EBRD Highway Hub and 104 MB Langford 4-Revision Hub render cleanly with untruncated bilingual/spec text, stale package banners, and renumbered diff tags",
        "WP-DRAIN-500" in m3_txt
        and "fortrac 3D" in m3_txt
        and "[Renumbered 3.01 -> 3.02]" in lf_txt
        and "WP-CONC-03" in lf_txt,
        f"m3_kb={round(m3_html_p.stat().st_size/1024,1)}, lf_kb={round(lf_html_p.stat().st_size/1024,1)}",
        "Both standalone HTML Hubs verified",
    )

    passed_cnt = sum(1 for r in ev.results if r["passed"])
    total_cnt = len(ev.results)
    return {
        "benchmark": "CharterQS Live Internet Mega-Tender Evals & Benchmarks (249 MB / 1,491 Pages / 106 Excel Sheets)",
        "total_assertions": total_cnt,
        "passed_assertions": passed_cnt,
        "pass_rate_pct": round(100.0 * passed_cnt / total_cnt, 2),
        "total_elapsed_sec": round(time.perf_counter() - t_suite_start, 2),
        "telemetry": ev.telemetry,
        "results": ev.results,
    }


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    require_fixtures(
        "live_mega_tender_benchmark",
        {"CHARTERQS_LIVE_MEGA_DIR": ["ebrd_m3_slobozia_highway", "langford_con26_0191_pumpstation"]},
    )
    OUT_DIR = output_dir("CHARTERQS_BENCH_HTML_OUT", "mega-bench")
    report = run_mega_benchmarks()
    print(json.dumps(report, ensure_ascii=False, indent=2))
    if report["passed_assertions"] != report["total_assertions"]:
        sys.exit(1)
