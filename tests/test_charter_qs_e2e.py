"""End-to-End Pytest Suite for CharterQS v2.0 Zero-Hardcode Two-Pass Agentic Engines & All 12 Skills."""

from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

import docx
import ezdxf
import openpyxl
import pymupdf as fitz
import pytest
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas

REPO_ROOT = Path(__file__).resolve().parent.parent
SKILLS_DIR = REPO_ROOT / "contractor" / "skills"


@pytest.fixture(scope="session")
def sample_tender_dir(tmp_path_factory: pytest.TempPathFactory) -> Path:
    """Build a realistic multi-format tender package with intentional real-world traps."""
    tdir = tmp_path_factory.mktemp("riyadh_clinic_tender")

    wb = openpyxl.Workbook()
    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_sum.append(["Main Summary", "Amount"])

    ws_arch = wb.create_sheet("Bill_01_Architectural")
    ws_arch.append(["Item", "Description", "Unit", "Qty", "Rate", "Amount"])
    ws_arch.append(
        [
            "",
            "PREAMBLES: All works measured net in position per POMI. Reinforcing steel and ceiling suspension accessories deemed included.",
            "",
            None,
            None,
            None,
        ]
    )
    ws_arch.append(["A", "Suspended Ceilings & Partitions", "", None, None, None])
    ws_arch.append(
        [
            "01.01",
            "Supply and install 600x600mm mineral fiber acoustic ceiling tiles per Spec 09 51 00 and Drawing A-101",
            "m2",
            120,
            None,
            None,
        ]
    )
    ws_arch.append(["01.02", "Ditto, moisture resistant in wet areas", "m2", 45, None, None])
    ws_arch.append(["01.03", "Provisional Sum for Main Reception Feature Signage", "PS", 1, 50000, 50000])
    ws_arch.append(["01.04", "Fire-rated gypsum partition wall 150mm per Drawing A-101", "m2", 200, 180, 39000])
    ws_arch.append(["01.99", "INTERNAL CONSULTANT SECRET RESERVE ROW", "m2", 10, 999, 9990])
    ws_arch.row_dimensions[8].hidden = True

    ws_mep = wb.create_sheet("Bill_02_MEP")
    ws_mep.append(["Item", "Description", "Unit", "Qty", "Rate", "Amount"])
    ws_mep.append(["M", "HVAC Chilled Water & Ductwork", "", None, None, None])
    ws_mep.append(["02.01", "Chilled water fan coil unit FCU-01 3.5 TR per Spec 23 00 00", "Nr", 8, None, None])
    ws_mep.append(["02.02", "Galvanized steel ductwork insulated", "kg", 1500, None, None])

    ws_hid = wb.create_sheet("Hidden_Engineer_Estimate")
    ws_hid.sheet_state = "hidden"
    ws_hid.append(["Secret Budget", 2500000])
    wb.save(str(tdir / "01_Client_BOQ.xlsx"))

    vec_pdf_path = tdir / "_tmp_vec.pdf"
    c = canvas.Canvas(str(vec_pdf_path), pagesize=A4)
    c.setFont("Helvetica-Bold", 13)
    c.drawString(50, 790, "INSTRUCTIONS TO TENDERERS (ITT) - RIYADH MEDICAL FIT-OUT")
    c.setFont("Helvetica", 10)
    c.drawString(50, 765, "Contract Type: Lump Sum Fixed Price. Bid Bond: 2% valid for 120 days.")
    c.drawString(50, 748, "Advance Payment: 0%. Interim Payment Cycle: 60 days. Liquidated Damages: 10% cap.")
    c.drawString(50, 731, "Refer to Appendix C Geotechnical Soil Report and Particular Conditions for subsurface risks.")
    c.drawString(50, 714, "Technical Specifications included: Section 09 51 00 Acoustical Ceilings and Section 23 00 00 HVAC.")
    c.showPage()
    c.save()

    doc_pdf = fitz.open(str(vec_pdf_path))
    img_doc = fitz.open()
    p_tmp = img_doc.new_page(width=595, height=842)
    p_tmp.insert_text((60, 100), "SCANNED ADDENDUM STAMPED PAGE - SUPPLIER QUOTE TABLE", fontsize=14)
    p_tmp.insert_text((60, 140), "Item 01.01: 120 m2 x 95.00 SAR = 11,400.00 SAR", fontsize=12)
    pix = p_tmp.get_pixmap(dpi=150)
    scanned_page = doc_pdf.new_page(width=595, height=842)
    scanned_page.insert_image(scanned_page.rect, pixmap=pix)
    doc_pdf.save(str(tdir / "02_ITT_and_Specs.pdf"))
    doc_pdf.close()
    img_doc.close()
    vec_pdf_path.unlink()

    dxf_doc = ezdxf.new("R2010")
    msp = dxf_doc.modelspace()
    dxf_doc.layers.add("A-WALL")
    dxf_doc.layers.add("A-CLNG")
    blk = dxf_doc.blocks.new(name="DOOR_SINGLE")
    blk.add_line((0, 0), (0.9, 0))
    msp.add_lwpolyline([(0, 0), (12, 0), (12, 10), (0, 10)], close=True, dxfattribs={"layer": "A-CLNG"})
    msp.add_blockref("DOOR_SINGLE", (3, 0), dxfattribs={"layer": "A-WALL"})
    msp.add_mtext("Main Clinic Zone - Acoustic Ceiling Spec 09 51 00 (120 m2)", dxfattribs={"layer": "A-CLNG"})
    dxf_doc.saveas(str(tdir / "A-101.dxf"))

    ifc_content = """ISO-10303-21;
HEADER;
FILE_DESCRIPTION(('ViewDefinition [CoordinationView]'),'2;1');
FILE_NAME('04_Clinic_Model.ifc','2026-12-03T12:00:00',('Architect'),('Studio'),'','','');
FILE_SCHEMA(('IFC4'));
ENDSEC;
DATA;
#10=IFCWALL('2O2Fr$t4X7Zf8NOew3FLOH',$,'Partition-FR150','Fire Rated 150mm Gypsum',$,$,$,$,.STANDARD.);
#11=IFCCOVERING('3P9Gs$u5Y8Ag9OPfx4GMPI',$,'Ceiling-ACT-60x60','Mineral Fiber 09 51 00',$,$,$,$,.CEILING.);
#12=IFCDOOR('1K8Hq$r3W6Ye7MNdv2EKNG',$,'D-01','Acoustic Timber Door',$,$,$,$,2100.,900.,$,$,$);
#20=IFCQUANTITYAREA('NetArea',$,$,120.0,$);
ENDSEC;
END-ISO-10303-21;
"""
    (tdir / "04_Clinic_Model.ifc").write_text(ifc_content, encoding="utf-8")

    wdoc = docx.Document()
    wdoc.add_heading("General & Particular Conditions Summary", level=1)
    wdoc.add_paragraph("Order of Precedence: 1. Agreement 2. Particular Conditions 3. Drawings 4. Specifications 5. BOQ.")
    wdoc.save(str(tdir / "05_Contract_Summary.docx"))

    return tdir


@pytest.fixture(scope="session")
def sample_schema_file(tmp_path_factory: pytest.TempPathFactory) -> Path:
    """Agent-synthesized TenderIngestionContract produced from Pass-1 probe."""
    sdir = tmp_path_factory.mktemp("schemas")
    sfile = sdir / "riyadh_clinic_schema.json"
    common_cols = {
        "code_col": 1,
        "description_col": 2,
        "unit_col": 3,
        "qty_col": 4,
        "rate_col": 5,
        "amount_col": 6,
    }
    common_sem = {
        "provisional_unit_tokens": ["PS"],
        "provisional_phrases": ["provisional sum"],
        "preamble_phrases": ["preambles:"],
        "ditto_phrases": ["ditto"],
        "subtotal_phrases": ["total"],
    }
    contract = {
        "excel_schemas": {
            "01_Client_BOQ.xlsx": {
                "sheets": [
                    {"sheet_name": "Summary", "sheet_role": "SUMMARY_SHEET"},
                    {
                        "sheet_name": "Bill_01_Architectural",
                        "sheet_role": "BOQ_BILL",
                        "default_discipline": "Architectural",
                        "data_start_row": 2,
                        "columns": common_cols,
                        "row_semantics": common_sem,
                    },
                    {
                        "sheet_name": "Bill_02_MEP",
                        "sheet_role": "BOQ_BILL",
                        "default_discipline": "MEP",
                        "data_start_row": 2,
                        "columns": common_cols,
                        "row_semantics": common_sem,
                    },
                ]
            }
        },
        "dxf_metadata": {"A-101.dxf": {"discipline": "Architectural", "drawing_code": "A-101"}},
        "ifc_metadata": {
            "04_Clinic_Model.ifc": {
                "discipline": "Architectural",
                "include_ifc_classes": ["IFCWALL", "IFCCOVERING", "IFCDOOR"],
            }
        },
        "pdf_section_rules": [
            {
                "node_type": "SPEC_SECTION",
                "regex": r"Section\s+((?:0[1-9]|[1-4][0-9])\s\d{2}\s\d{2})",
                "id_template": "SPEC:{match_upper}",
                "title_template": "Spec Section {match}",
            }
        ],
        "cross_reference_rules": [
            {
                "edge_type": "SPECIFIES",
                "boq_regex": r"\b((?:0[1-9]|[1-4][0-9])\s\d{2}\s\d{2})\b",
                "target_id_template": "SPEC:{match_upper}",
            },
            {
                "edge_type": "DRAWN_ON",
                "boq_regex": r"\b(A-\d{3})\b",
                "target_id_template": "DRW:{match_upper}",
            },
        ],
        "referenced_documents_to_verify": [
            {"document_name": "Appendix C Geotechnical Soil Report", "file_match_tokens": ["geotech", "soil"]},
            {"document_name": "Particular Conditions", "file_match_tokens": ["particular_conditions"]},
        ],
    }
    sfile.write_text(json.dumps(contract, indent=2), encoding="utf-8")
    return sfile


def run_cli(script_path: Path, args: list[str], expect_code: int = 0) -> subprocess.CompletedProcess[str]:
    proc = subprocess.run(
        [sys.executable, str(script_path), *args],
        capture_output=True,
        text=True, encoding="utf-8", errors="replace",
    )
    assert proc.returncode == expect_code, (
        f"Script {script_path.name} exited {proc.returncode} (expected {expect_code}).\n"
        f"STDOUT: {proc.stdout}\nSTDERR: {proc.stderr}"
    )
    return proc


def test_repo_validation_and_sync_clean() -> None:
    run_cli(REPO_ROOT / "scripts" / "sync_skills.py", ["--verify"])
    proc = run_cli(REPO_ROOT / "scripts" / "validate_repo.py", [])
    res = json.loads(proc.stdout)
    assert res["status"] == "ok"
    assert res["version"] == "0.0.1"
    on_disk = len(list(REPO_ROOT.glob("*/skills/*/SKILL.md")))
    assert on_disk >= 24
    assert res["skills_validated"] == on_disk


def test_tender_graph_two_pass_probe_ingest_cache_and_html_map(
    sample_tender_dir: Path, sample_schema_file: Path, tmp_path: Path
) -> None:
    # Pass 1: Zero-Hardcode Structural Probe
    probe_script = SKILLS_DIR / "tender-graph" / "scripts" / "probe_tender_structure.py"
    p_probe = run_cli(probe_script, ["--input", str(sample_tender_dir)])
    r_probe = json.loads(p_probe.stdout)
    assert r_probe["files_count"] == 5
    assert "01_Client_BOQ.xlsx" in r_probe["workbooks"]
    assert "02_ITT_and_Specs.pdf" in r_probe["pdfs"]

    db_file = tmp_path / ".tender" / "tender_graph.db"
    ingest_script = SKILLS_DIR / "tender-graph" / "scripts" / "ingest_tender.py"

    # Must refuse to run without --schema-json
    run_cli(ingest_script, ["--input", str(sample_tender_dir), "--db", str(db_file)], expect_code=2)

    # Pass 2: Schema-Bound Ingestion
    p1 = run_cli(
        ingest_script,
        ["--input", str(sample_tender_dir), "--schema-json", str(sample_schema_file), "--db", str(db_file), "--json"],
    )
    r1 = json.loads(p1.stdout)
    assert r1["status"] == "ok"
    assert len(r1["processed_files"]) == 5
    assert r1["skipped_unchanged_cached_files"] == 0
    assert r1["graph_summary"]["nodes_by_type"]["BIM_ELEMENT"] == 3
    assert r1["graph_summary"]["nodes_by_type"]["DRAWING"] == 1
    assert r1["graph_summary"]["nodes_by_type"]["DOCUMENT_PAGE"] == 2

    # Second run hits SHA-256 + contract_hash incremental cache
    p2 = run_cli(
        ingest_script,
        ["--input", str(sample_tender_dir), "--schema-json", str(sample_schema_file), "--db", str(db_file), "--json"],
    )
    r2 = json.loads(p2.stdout)
    assert r2["skipped_unchanged_cached_files"] == 5

    # Query BM25 FTS5
    q_script = SKILLS_DIR / "tender-graph" / "scripts" / "query_graph.py"
    pq = run_cli(q_script, ["--db", str(db_file), "--search", "acoustic 09 51 00"])
    qr = json.loads(pq.stdout)
    assert len(qr["search_results"]) >= 1

    # Render interactive offline tender-map.html
    html_out = tmp_path / "tender-map.html"
    r_script = SKILLS_DIR / "tender-graph" / "scripts" / "render_tender_map.py"
    pr = run_cli(r_script, ["--db", str(db_file), "--out", str(html_out), "--title", "Riyadh Clinic Fit-Out", "--json"])
    rr = json.loads(pr.stdout)
    assert html_out.exists()
    assert rr["nodes_rendered"] >= 10
    html_txt = html_out.read_text(encoding="utf-8")
    assert "Riyadh Clinic Fit-Out" in html_txt
    assert "__TENDER_GRAPH_PAYLOAD_SCRIPT__" not in html_txt


def test_tender_brief_audit_and_zero_assumption_gonogo(
    sample_tender_dir: Path, sample_schema_file: Path, tmp_path: Path
) -> None:
    audit_script = SKILLS_DIR / "tender-brief" / "scripts" / "audit_tender_docs.py"
    pa = run_cli(audit_script, ["--input", str(sample_tender_dir), "--schema-json", str(sample_schema_file)])
    ra = json.loads(pa.stdout)
    assert ra["files_inventoried"] == 5
    assert any("soil report" in d.lower() for d in ra["potentially_missing_referenced_documents"])
    assert len(ra["scanned_pages_requiring_llm_vision"]) == 1

    # Strict EITL: the scorecard and thresholds are company bid-policy facts (cited), answers are Engineer facts.
    pol = {"type": "document", "file": "Fixture_Bid_Policy.pdf", "locator": "Section 3, Table 2"}
    eng = {"type": "engineer", "question": "Scorecard answer", "answer": "confirmed", "confirmed_at": "2026-12-06T09:00:00Z"}
    criteria = [
        {"key": "eligibility_fit", "options": {"PASS": {"points": 25}, "FAIL": {"points": 0, "hard_blocker": "Not eligible"}}},
        {"key": "bonding_and_cashflow", "options": {"HEALTHY": {"points": 25},
                                                    "TIGHT_FINANCING_COST": {"points": 15, "condition": "Price financing cost"}}},
        {"key": "bidding_time_capacity", "options": {"ADEQUATE": {"points": 25},
                                                     "EXTENSION_NEEDED": {"points": 15, "condition": "Request extension"}}},
        {"key": "execution_and_client", "options": {"FAVORABLE": {"points": 25}, "ADVERSE": {"points": 0}}},
    ]
    policy = {"scorecard": {"value": {"criteria": criteria}, "source": pol},
              "verdict_thresholds": {"value": {"go_min_score": 85, "conditional_go_min_score": 60,
                                               "go_requires_no_conditions": True}, "source": pol}}
    score_script = SKILLS_DIR / "tender-brief" / "scripts" / "score_gonogo.py"

    # No policy at all -> exit 3 asking for the scorecard first.
    bad_json = tmp_path / "incomplete_eitl.json"
    bad_json.write_text(json.dumps({"answers": {"eligibility_fit": {"value": "PASS", "source": eng}}}), encoding="utf-8")
    env = json.loads(run_cli(score_script, ["--input-json", str(bad_json)], expect_code=3).stdout)
    assert env["ask_now"]["field"] == "bid_policy.scorecard"

    answers = {"eligibility_fit": "PASS", "bonding_and_cashflow": "TIGHT_FINANCING_COST",
               "bidding_time_capacity": "EXTENSION_NEEDED", "execution_and_client": "FAVORABLE"}
    # Policy present but one answer missing -> exit 3 naming exactly that answer.
    partial = tmp_path / "partial_eitl.json"
    partial.write_text(json.dumps({"bid_policy": policy, "answers": {
        k: {"value": v, "source": eng} for k, v in answers.items() if k != "execution_and_client"}}), encoding="utf-8")
    env = json.loads(run_cli(score_script, ["--input-json", str(partial)], expect_code=3).stdout)
    assert env["ask_now"]["field"] == "answers.execution_and_client"

    ok_json = tmp_path / "confirmed_eitl.json"
    ok_json.write_text(json.dumps({"bid_policy": policy,
                                   "answers": {k: {"value": v, "source": eng} for k, v in answers.items()}}),
                       encoding="utf-8")
    rs = json.loads(run_cli(score_script, ["--input-json", str(ok_json)]).stdout)
    assert rs["verdict"] == "CONDITIONAL GO"
    assert rs["total_score"] == "80"
    assert {p["field"] for p in rs["provenance"]} >= {"bid_policy.scorecard", "bid_policy.verdict_thresholds"}


def test_rfi_price_leak_guard_and_dual_logs(tmp_path: Path, recalc_status: str) -> None:
    rfi_script = SKILLS_DIR / "tender-rfi-hunter" / "scripts" / "export_rfi_logs.py"
    eng = {"type": "engineer", "question": "Disposition?", "answer": "As triaged", "confirmed_at": "2026-12-06T09:00:00Z"}
    est = {"type": "document", "file": "Internal_Estimate.xlsx", "locator": "Risk!C12"}

    # 1. Must block a Consultant RFI that carries a blocked commercial term (exit 4)
    leaky = tmp_path / "leaky_rfi.json"
    leaky.write_text(json.dumps({
        "confidential_terms_to_block": ["profit margin"],
        "findings": [{"id": "F-01", "eitl_disposition": {"value": "SEND_RFI", "source": eng},
                      "agent_zero_leak_certified": True, "discipline": "Arch",
                      "neutral_consultant_query": "Please confirm mineral fiber because it gives us higher profit margin."}],
    }), encoding="utf-8")
    run_cli(rfi_script, ["--input-json", str(leaky), "--out-dir", str(tmp_path / "out1")], expect_code=4)

    findings = [
        {"id": "F-01", "eitl_disposition": {"value": "SEND_RFI", "source": eng}, "agent_zero_leak_certified": True,
         "discipline": "Architectural", "doc_a_ref": "BOQ Item 01.01", "doc_b_ref": "Finish Schedule A-801",
         "neutral_consultant_query": "Please confirm whether ceiling tile thickness is 15mm or 19mm per Section 09 51 00.",
         "estimated_cost_exposure": {"value": 18500, "source": est},
         "fallback_pricing_assumption": "Priced as 19mm acoustic tile pending reply.", "severity": "HIGH"},
        {"id": "F-02", "eitl_disposition": {"value": "INTERNAL_NOTE", "source": eng}, "discipline": "MEP",
         "internal_summary": "Ductwork weight understated vs layout; hold as internal variation note."},
    ]
    # 2. No default disposition: a finding without the Engineer's disposition stops the export (exit 3).
    undecided = tmp_path / "undecided.json"
    undecided.write_text(json.dumps({"findings": [findings[0], {k: v for k, v in findings[1].items()
                                                                if k != "eitl_disposition"}]}), encoding="utf-8")
    env = json.loads(run_cli(rfi_script, ["--input-json", str(undecided), "--out-dir", str(tmp_path / "u")],
                             expect_code=3).stdout)
    assert env["ask_now"]["field"] == "findings[F-02].eitl_disposition"

    clean = tmp_path / "clean_rfi.json"
    clean.write_text(json.dumps({"findings": findings}), encoding="utf-8")
    out_dir = tmp_path / "rfi_out"
    rr = json.loads(run_cli(rfi_script, ["--input-json", str(clean), "--out-dir", str(out_dir)]).stdout)
    assert rr["consultant_rfi_count"] == 1
    assert rr["total_findings_tracked"] == 2
    assert rr["unquantified_findings"] == ["F-02"]  # blank exposure, never counted as 0
    assert rr["formula_verification"]["status"] == recalc_status


def test_boq_packager_leveler_and_dry_cost_end_to_end(
    sample_tender_dir: Path, sample_schema_file: Path, tmp_path: Path, recalc_status: str
) -> None:
    boq_path = sample_tender_dir / "01_Client_BOQ.xlsx"
    parse_script = SKILLS_DIR / "boq-packager" / "scripts" / "parse_boq_hierarchy.py"

    # Must block if neither --probe-only nor --schema-json is passed (exit 3)
    run_cli(parse_script, ["--boq", str(boq_path)], expect_code=3)

    # Pass 1 probe-only works cleanly
    p_pr = run_cli(parse_script, ["--boq", str(boq_path), "--probe-only"])
    assert json.loads(p_pr.stdout)["total_sheets"] == 4

    # Pass 2 schema-bound parse
    pp = run_cli(parse_script, ["--boq", str(boq_path), "--schema-json", str(sample_schema_file), "--exclude-hidden"])
    rp = json.loads(pp.stdout)
    assert "Hidden_Engineer_Estimate" in rp["hidden_sheets"]
    ditto_row = next(r for r in rp["rows"] if r["item_code"] == "01.02")
    assert "600x600mm mineral fiber" in ditto_row["full_inherited_description"]
    assert "POMI" in ditto_row["full_inherited_description"]

    measured_ids = [r["master_boq_id"] for r in rp["rows"] if r["row_kind"] == "MEASURED_ITEM"]
    arch_ids = [i for i in measured_ids if "BILL01" in i]
    mep_ids = [i for i in measured_ids if "BILL02" in i]

    plan_file = tmp_path / "pkg_plan.json"
    plan_file.write_text(
        json.dumps(
            {
                # Row 8 of the bill is hidden (a consultant reserve line): the Engineer confirmed it is not scope.
                "include_hidden_rows": {"value": False, "source": {"type": "engineer",
                    "question": "Are the hidden rows of the client bill part of the tendered scope?",
                    "answer": "No", "confirmed_at": "2026-12-06T10:00:00Z"}},
                "attendance_matrix": {
                    "value": {
                        "Scaffolding": "By Subcontractor",
                        "Temporary Power & Water": "At central point by Main Contractor",
                    },
                    "source": {"type": "engineer", "question": "Who provides each site attendance?", "answer": "as listed", "confirmed_at": "2026-12-06T10:00:00Z"},
                },
                "packages": [
                    {
                        "package_code": "WP-09",
                        "package_name": "Ceilings_and_Partitions",
                        "procurement_mode": "SUPPLY_ONLY",
                        "discipline": "Architectural",
                        "approved_vendors": ["Armstrong", "Knauf", "USG"],
                        "master_boq_ids": arch_ids,
                    },
                    {
                        "package_code": "WP-23",
                        "package_name": "HVAC_Works",
                        "procurement_mode": "SUBCONTRACT_SUPPLY_APPLY",
                        "discipline": "MEP",
                        "approved_vendors": ["Daikin", "Carrier"],
                        "master_boq_ids": mep_ids,
                    },
                ],
            }
        ),
        encoding="utf-8",
    )
    pkg_script = SKILLS_DIR / "boq-packager" / "scripts" / "generate_rfq_packages.py"
    p_pkg = run_cli(
        pkg_script,
        [
            "--boq",
            str(boq_path),
            "--schema-json",
            str(sample_schema_file),
            "--plan-json",
            str(plan_file),
            "--out-dir",
            str(tmp_path / "rfqs"),
        ],
    )
    r_pkg = json.loads(p_pkg.stdout)
    assert r_pkg["conservation_check"] == "100%_MEASURED_ITEMS_ACCOUNTED"
    assert r_pkg["formula_verification"]["status"] == recalc_status

    def fact(v, file, loc):
        return {"value": v, "source": {"type": "document", "file": file, "locator": loc}}

    def eng(v, q):
        return {"value": v, "source": {"type": "engineer", "question": q, "answer": str(v), "confirmed_at": "2026-12-06T10:00:00Z"}}

    lvl_cfg = tmp_path / "leveling_wp23.json"
    lvl_cfg.write_text(
        json.dumps(
            {
                "package_code": "WP-23",
                "base_currency": fact("SAR", "Form_of_Tender.pdf", "Page 1, tender currency"),
                "plug_rate_strategy": eng("MAX_PEER", "How should unpriced lines be filled?"),
                # Only CoolAir priced the ductwork: no peer rule applies, so the plug for that line is its own Fact.
                "custom_plug_rates": {mep_ids[1]: eng(30, "Ductwork: only CoolAir priced it; what plug rate for the others?")},
                "selected_winner": "CoolAir_MEP",
                "boq_items": [
                    {"master_boq_id": mep_ids[0], "item_code": "02.01", "description": "FCU 3.5 TR", "unit": "Nr", "quantity": 8},
                    {"master_boq_id": mep_ids[1], "item_code": "02.02", "description": "GI Ductwork", "unit": "kg", "quantity": 1500},
                ],
                "bidders": [
                    {
                        "name": "CheapIncomplete_Co",
                        "currency": fact("SAR", "CheapIncomplete_quote.pdf", "Page 1 header"),
                        "prices_include_vat": fact(False, "CheapIncomplete_quote.pdf", "Page 2, 'prices exclusive of VAT'"),
                        "quote_units_match_boq": fact(True, "CheapIncomplete_quote.pdf", "Page 2 unit column"),
                        "avl_status": "NON_AVL_ALTERNATIVE",
                        "confirmed_exclusions_loading": eng(18000, "Loading for excluded scaffolding and T&C?"),
                        "confirmed_financing_loading": eng(4500, "Loading for payment terms?"),
                        "exclusions": ["Scaffolding", "T&C"],
                        "quoted_items": [
                            {"master_boq_id": mep_ids[0], "raw_rate": 4100, "quoted_qty": 8, "printed_amount": 32000}
                        ],
                    },
                    {
                        "name": "CoolAir_MEP",
                        "currency": fact("SAR", "CoolAir_quote.pdf", "Page 1 header"),
                        "prices_include_vat": fact(True, "CoolAir_quote.pdf", "Page 3, 'prices include VAT'"),
                        "vat_rate_pct": fact(15, "CoolAir_quote.pdf", "Page 3, 'VAT 15%'"),
                        "quote_units_match_boq": fact(True, "CoolAir_quote.pdf", "Page 2 unit column"),
                        "avl_status": "AVL_COMPLIANT",
                        "confirmed_exclusions_loading": eng(0, "Loading for excluded scope?"),
                        "confirmed_financing_loading": eng(0, "Loading for payment terms?"),
                        "exclusions": [],
                        "quoted_items": [
                            {"master_boq_id": mep_ids[0], "raw_rate": 4830},
                            {"master_boq_id": mep_ids[1], "raw_rate": 34.50},
                        ],
                    },
                ],
            }
        ),
        encoding="utf-8",
    )
    lvl_script = SKILLS_DIR / "bid-leveler" / "scripts" / "audit_and_level_bids.py"
    lvl_out = tmp_path / "Bid_Comparison_WP23.xlsx"
    p_lvl = run_cli(lvl_script, ["--input-json", str(lvl_cfg), "--out", str(lvl_out)])
    r_lvl = json.loads(p_lvl.stdout)
    assert r_lvl["formula_verification"]["status"] == recalc_status
    assert len(r_lvl["bidder_arithmetic_errors_caught"]) == 1
    assert r_lvl["leveled_ranking"][0]["bidder"] == "CoolAir_MEP"

    ps_id = next(r["master_boq_id"] for r in rp["rows"] if r["row_kind"] == "PROVISIONAL_SUM")
    dc_cfg = tmp_path / "dry_cost.json"
    dc_cfg.write_text(
        json.dumps(
            {
                "boq_cost_items": [
                    {
                        "master_boq_id": arch_ids[0],
                        "discipline": "Architectural",
                        "item_code": "01.01",
                        "description": "Acoustic Ceiling 600x600",
                        "cost_route": "FIRST_PRINCIPLES",
                        "unit": "m2",
                        "quantity": 120,
                        "material_net": 55.0,
                        "wastage_pct": 8.0,
                        "gang_daily_cost": 900.0,
                        "gang_daily_output": 30.0,
                        "plant_unit_rate": 4.0,
                        "specific_other_rate": 0,
                        "rate_card_source": eng("rate card RC-01", "Confirm rate card RC-01 for acoustic ceiling?")["source"],
                        "rfi_flag": "RFI-001 (19mm assumed)",
                    },
                    {
                        "master_boq_id": arch_ids[1],
                        "discipline": "Architectural",
                        "item_code": "01.02",
                        "description": "Moisture Resistant Ceiling",
                        "cost_route": "FIRST_PRINCIPLES",
                        "unit": "m2",
                        "quantity": 45,
                        "material_net": 68.0,
                        "wastage_pct": 8.0,
                        "labor_unit_rate": 32.0,
                        "plant_unit_rate": 4.0,
                        "specific_other_rate": 0,
                        "rate_card_source": eng("rate card RC-02", "Confirm rate card RC-02?")["source"],
                    },
                    {
                        "master_boq_id": arch_ids[2],
                        "discipline": "Architectural",
                        "item_code": "01.04",
                        "description": "Fire-rated Gypsum Partition 150mm",
                        "cost_route": "FIRST_PRINCIPLES",
                        "unit": "m2",
                        "quantity": 200,
                        "material_net": 92.0,
                        "wastage_pct": 10.0,
                        "labor_unit_rate": 45.0,
                        "plant_unit_rate": 5.0,
                        "specific_other_rate": 0,
                        "rate_card_source": eng("rate card RC-04", "Confirm rate card RC-04?")["source"],
                    },
                    {
                        "master_boq_id": mep_ids[0],
                        "discipline": "MEP",
                        "item_code": "02.01",
                        "description": "FCU 3.5 TR",
                        "cost_route": "SUBCONTRACT",
                        "unit": "Nr",
                        "quantity": 8,
                        "unit_rate": fact(4200.0, "Bid_Comparison_WP23.xlsx", "Commercial_Leveling, CoolAir_MEP net rate"),
                    },
                    {
                        "master_boq_id": mep_ids[1],
                        "discipline": "MEP",
                        "item_code": "02.02",
                        "description": "GI Ductwork",
                        "cost_route": "SUBCONTRACT",
                        "unit": "kg",
                        "quantity": 1500,
                        "unit_rate": fact(30.0, "Bid_Comparison_WP23.xlsx", "Commercial_Leveling, CoolAir_MEP net rate"),
                    },
                    {
                        "master_boq_id": ps_id,
                        "discipline": "Architectural",
                        "item_code": "01.03",
                        "description": "Provisional Sum Feature Signage",
                        "cost_route": "PROVISIONAL_SUM",
                        "unit": "PS",
                        "quantity": 1,
                        "unit_rate": fact(50000.0, "01_Client_BOQ.xlsx", "Bill_01 item 01.03 provisional sum"),
                    },
                ],
                "pricing_assumptions": [
                    {"linked_ref": "RFI-001", "statement": "Acoustic ceiling priced as 19mm Armstrong Dune."}
                ],
            }
        ),
        encoding="utf-8",
    )
    dc_script = SKILLS_DIR / "dry-cost-builder" / "scripts" / "build_dry_cost_workbook.py"
    dc_out = tmp_path / "Master_Dry_Cost_Workbook.xlsx"
    p_dc = run_cli(dc_script, ["--input-json", str(dc_cfg), "--out", str(dc_out)])
    r_dc = json.loads(p_dc.stdout)
    assert r_dc["formula_verification"]["status"] == recalc_status
    assert r_dc["pareto_cutoff_pct"] is None and r_dc["pareto_drivers_count"] == 6  # no cut-off fact: full ranking
    assert r_dc["formula_verification"]["total_errors"] == 0


def test_pdf_math_trap_docx_redlines_pptx_and_branding(tmp_path: Path) -> None:
    pdf_script = SKILLS_DIR / "pdf" / "scripts" / "pdf_triage_and_crop.py"
    bad_ocr = tmp_path / "bad_ocr.json"
    bad_ocr.write_text(
        json.dumps(
            {
                "items": [{"item_code": "01.01", "quantity": 120, "unit_rate": 95, "amount": 11900}],
                "printed_grand_total": 11900,
            }
        ),
        encoding="utf-8",
    )
    run_cli(pdf_script, ["verify-math", "--json-file", str(bad_ocr)], expect_code=3)

    good_ocr = tmp_path / "good_ocr.json"
    good_ocr.write_text(
        json.dumps(
            {
                "items": [{"item_code": "01.01", "quantity": 120, "unit_rate": 95, "amount": 11400}],
                "printed_grand_total": 11400,
            }
        ),
        encoding="utf-8",
    )
    run_cli(pdf_script, ["verify-math", "--json-file", str(good_ocr)], expect_code=0)

    docx_script = SKILLS_DIR / "docx" / "scripts" / "build_and_validate_docx.py"
    doc_spec = tmp_path / "contract_quals.json"
    doc_spec.write_text(
        json.dumps(
            {
                "title": "Commercial Qualifications & Contract Redlines",
                "author": "Engineer-confirmed company name",
                "sections": [
                    {
                        "heading": "Particular Conditions Amendments",
                        "redlines": [
                            {
                                "clause_ref": "Clause 14.2 Advance Payment:",
                                "original_text": "Zero percent (0%) advance payment.",
                                "proposed_text": "Ten percent (10%) advance payment against bank guarantee.",
                            }
                        ],
                    }
                ],
            }
        ),
        encoding="utf-8",
    )
    out_docx = tmp_path / "Qualifications.docx"
    pd = run_cli(docx_script, ["build", "--spec-json", str(doc_spec), "--out", str(out_docx)])
    rd = json.loads(pd.stdout)
    assert rd["status"] == "ok"
    assert rd["tracked_insertions"] == 1
    assert rd["tracked_deletions"] == 1

    pptx_script = SKILLS_DIR / "pptx" / "scripts" / "build_adjudication_pptx.py"
    deck_spec = tmp_path / "deck.json"
    deck_spec.write_text(
        json.dumps(
            {
                "project_title": "Riyadh Clinic Fit-Out - Bid Adjudication",
                "slides": [
                    {
                        "title": "Executive Summary & Go/No-Go",
                        "bullets": ["Verdict: CONDITIONAL GO (80/100)", "Total Dry Cost: SAR 175,454.00"],
                    }
                ],
            }
        ),
        encoding="utf-8",
    )
    out_pptx = tmp_path / "Adjudication.pptx"
    pp = run_cli(pptx_script, ["--spec-json", str(deck_spec), "--out", str(out_pptx)])
    rp = json.loads(pp.stdout)
    assert rp["slides_count"] == 2
    assert rp["overflow_warnings"] == []
