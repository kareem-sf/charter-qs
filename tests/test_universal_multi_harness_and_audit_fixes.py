"""Comprehensive Regression Suite for CharterQS v0.0.1 Universal Multi-Harness, Zero-Hardcode & Goldfish Audit Fixes."""

from __future__ import annotations

import hashlib
import json
import subprocess
import sys
import zipfile
from decimal import Decimal
from pathlib import Path

import docx
import ezdxf
import openpyxl
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.workbook.defined_name import DefinedName
import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "_shared"))
sys.path.insert(0, str(REPO_ROOT / "scripts"))

import qs_excel_engine  # noqa: E402
from qs_core_math import (  # noqa: E402
    is_caps_banner,
    quantize_dec,
    resolve_currency_decimals,
    to_decimal,
)
from qs_graph_db import (  # noqa: E402
    GraphNode,
    TenderGraphDB,
    parse_dxf_drawing,
    probe_dxf_structure,
    stream_parse_ifc,
)
from qs_schedule_engine import (  # noqa: E402
    is_msp_project_xml,
    parse_msp_xml_file,
    parse_xer_file,
)


def _run_py(script_rel: str | Path, args: list[str], expect_code: int = 0, env: dict[str, str] | None = None) -> subprocess.CompletedProcess[str]:
    script_path = script_rel if isinstance(script_rel, Path) else (REPO_ROOT / script_rel)
    proc = subprocess.run(
        [sys.executable, str(script_path), *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        env=env,
    )
    assert proc.returncode == expect_code, (
        f"{script_path} exited {proc.returncode} (expected {expect_code})\n"
        f"STDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
    )
    return proc


# ---------------------------------------------------------------------------
# 1. Pure-Stdlib Core Math, Decimal-Comma Disambiguation & ISO-4217 Precision
# ---------------------------------------------------------------------------

def test_core_math_decimal_comma_iso4217_and_script_safe_banners() -> None:
    # 3-decimal & 4-decimal comma values must NEVER inflate by 1,000x/10,000x
    assert to_decimal("0,125") == Decimal("0.125")
    assert to_decimal("-0,375") == Decimal("-0.375")
    assert to_decimal("12,3750") == Decimal("12.3750")
    assert to_decimal("1.250.000") == Decimal("1250000")
    # European decimal_comma_mode="true" integer thousands
    assert to_decimal("25.000", decimal_comma_mode="true") == Decimal("25000")
    assert to_decimal("1.250.000", decimal_comma_mode="true") == Decimal("1250000")
    assert to_decimal("1.250,75", decimal_comma_mode="true") == Decimal("1250.75")
    # Apostrophe thousands, trailing negative, Unicode Sc symbols, and arbitrary ISO-4217 codes
    assert to_decimal("CHF 1'250.50") == Decimal("1250.50")
    assert to_decimal("1,250.50 SAR-") == Decimal("-1250.50")
    assert to_decimal("(1,500.500 KWD)") == Decimal("-1500.500")
    assert to_decimal("NGN 45,000.25") == Decimal("45000.25")
    assert to_decimal("₦ 45,000.25") == Decimal("45000.25")
    assert to_decimal("12,500 د.ك.") == Decimal("12500")
    # Engineering unit abbreviations must NOT be stripped as ISO-4217 currency codes
    assert to_decimal("120 SQM") is None
    assert to_decimal("50 KGS") is None
    assert to_decimal("20ft") is None
    assert to_decimal("120 ft") is None
    assert to_decimal("250kN") is None
    assert to_decimal("50 RM") is None
    assert to_decimal("10 ozs") is None
    assert to_decimal("RM 1,250.50") == Decimal("1250.50")
    assert to_decimal("1,250 HUF") == Decimal("1250")

    # ISO-4217 minor-unit exponents
    assert resolve_currency_decimals("KWD") == 3
    assert resolve_currency_decimals("BHD") == 3
    assert resolve_currency_decimals("OMR") == 3
    assert resolve_currency_decimals("JPY") == 0
    assert resolve_currency_decimals("KRW") == 0
    assert resolve_currency_decimals("SAR") == 2
    assert quantize_dec(Decimal("12.3456"), 3) == Decimal("12.346")
    assert quantize_dec(Decimal("1250.6"), 0) == Decimal("1251")

    # Script-safe banner check: Arabic spec containing short English acronym must NOT become an ALL-CAPS banner
    assert is_caps_banner("توريد وتركيب مواسير UPVC قطر 110 مم طبقاً لمواصفات ASTM") is False
    assert is_caps_banner("DIVISION 09 - ARCHITECTURAL FINISHES") is True


def test_stdlib_xlsx_probe_fallback_without_openpyxl(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    xlsx_p = tmp_path / "fallback_test.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "BOQ_Main"
    ws.append(["Code", "Description", "Unit", "Qty"])
    ws.append(["01.01", "Excavation in rock", "m3", 250])
    wb.save(xlsx_p)

    monkeypatch.setattr(qs_excel_engine, "openpyxl", None)
    probe = qs_excel_engine.probe_workbook_structure(xlsx_p)
    assert probe["total_sheets"] == 1
    assert probe["sheets"][0]["sheet_name"] == "BOQ_Main"
    assert probe["sheets"][0]["engine"] == "stdlib_ooxml_fallback"
    assert probe["sheets"][0]["non_empty_rows_count"] == 2


# ---------------------------------------------------------------------------
# 2. Addendum Row-Insertion Collision Immunity, FTS5 Punctuation & IFC/DXF/XER
# ---------------------------------------------------------------------------

def test_addendum_mid_sheet_row_insertion_never_overwrites_new_item_and_fts_punctuation(tmp_path: Path) -> None:
    db = TenderGraphDB(tmp_path / "rev_test.db")
    rev0 = [
        GraphNode(
            node_id="BOQ-BILL1-R0003",
            node_type="BOQ_ITEM",
            title="1.1: Excavation",
            body="Excavation for foundations",
            zone_or_building="Bill1",
            logical_key="Bill1::1.1",
            quantity="100",
            unit="m3",
            source_file="BOQ_v1.xlsx",
            source_locator="Bill1!R0003",
            metadata={"item_code": "1.1", "raw_description": "Excavation"},
        ),
        GraphNode(
            node_id="BOQ-BILL1-R0004",
            node_type="BOQ_ITEM",
            title="1.2: Blinding concrete",
            body="Plain concrete blinding",
            zone_or_building="Bill1",
            logical_key="Bill1::1.2",
            quantity="50",
            unit="m2",
            source_file="BOQ_v1.xlsx",
            source_locator="Bill1!R0004",
            metadata={"item_code": "1.2", "raw_description": "Blinding concrete"},
        ),
    ]
    db.upsert_revision("REV-00", "Baseline")
    db.upsert_nodes(rev0)

    # Addendum inserts a brand-new item 1.05 at Row 3, shifting 1.1 -> Row 4 and 1.2 -> Row 5!
    rev1 = [
        GraphNode(
            node_id="BOQ-BILL1-R0003",
            node_type="BOQ_ITEM",
            title="1.05: Site clearing & grubbing",
            body="بند جديد إزالة العوائق؟،؛",
            zone_or_building="Bill1",
            logical_key="Bill1::1.05",
            quantity="1",
            unit="Item",
            first_seen_rev="REV-01",
            last_modified_rev="REV-01",
            source_file="BOQ_v2.xlsx",
            source_locator="Bill1!R0003",
            metadata={"item_code": "1.05", "raw_description": "Site clearing & grubbing"},
        ),
        GraphNode(
            node_id="BOQ-BILL1-R0004",
            node_type="BOQ_ITEM",
            title="1.1: Excavation",
            body="Excavation for foundations",
            zone_or_building="Bill1",
            logical_key="Bill1::1.1",
            quantity="120",
            unit="m3",
            first_seen_rev="REV-01",
            last_modified_rev="REV-01",
            source_file="BOQ_v2.xlsx",
            source_locator="Bill1!R0004",
            metadata={"item_code": "1.1", "raw_description": "Excavation"},
        ),
        GraphNode(
            node_id="BOQ-BILL1-R0005",
            node_type="BOQ_ITEM",
            title="1.2: Blinding concrete",
            body="Plain concrete blinding",
            zone_or_building="Bill1",
            logical_key="Bill1::1.2",
            quantity="50",
            unit="m2",
            first_seen_rev="REV-01",
            last_modified_rev="REV-01",
            source_file="BOQ_v2.xlsx",
            source_locator="Bill1!R0005",
            metadata={"item_code": "1.2", "raw_description": "Blinding concrete"},
        ),
    ]
    delta = db.diff_and_prepare_boq_revision("REV-01", rev1, ["BOQ_v1.xlsx"])
    db.upsert_nodes(rev1)
    assert delta["added"] == 1
    assert delta["modified"] == 1
    assert delta["deleted"] == 0

    active_rows = db.conn.execute("SELECT title, change_status, quantity FROM nodes WHERE node_type='BOQ_ITEM'").fetchall()
    assert len(active_rows) == 3, f"Inserted row must NEVER collide with shifted row node_id: {active_rows}"

    # Unicode punctuation & underscores in FTS5 must never raise sqlite3.OperationalError
    assert db.search_fts("إزالة العوائق؟،؛ ___")
    assert db.search_fts("؟ ، ؛ ___ ()") == []
    db.close()


def test_ifc_millimeter_units_parenthesized_qto_dxf_visual_closure_and_xer_decimal_comma(tmp_path: Path) -> None:
    # 1. IFC with .MILLI. length unit + parenthesized Qto name + \S\' (§) escape
    ifc_file = tmp_path / "milli_slab.ifc"
    ifc_file.write_text(
        """ISO-10303-21;
HEADER;
FILE_DESCRIPTION(('ViewDefinition [CoordinationView]'),'2;1');
FILE_NAME('milli_slab.ifc','2026-12-08T10:00:00',(''),(''),'','','');
FILE_SCHEMA(('IFC4'));
ENDSEC;
DATA;
#1=IFCSIUNIT(*,.LENGTHUNIT.,.MILLI.,.METRE.);
#2=IFCSIUNIT(*,.AREAUNIT.,$,.SQUARE_METRE.);
#3=IFCUNITASSIGNMENT((#1,#2));
#4=IFCPROJECT('0xScRe4drECQ4DMSqUjd6d',$,'Proj',$,$,$,$,$,#3);
#10=IFCBEAM('2O2Fr$t4X7Zf8NOew3FLOH',$,'B-01','Steel Beam \\S\\' 1',$,$,$,$,.BEAM.);
#20=IFCQUANTITYLENGTH('Length',$,$,6000.,$);
#21=IFCELEMENTQUANTITY('3Q8Hr$t4X7Zf8NOew3FL99',$,'Qto_BeamBaseQuantities (Net)',$,$,(#20));
#22=IFCRELDEFINESBYPROPERTIES('1A2Br$t4X7Zf8NOew3FL11',$,$,$,(#10),#21);
ENDSEC;
END-ISO-10303-21;
""",
        encoding="utf-8",
    )
    ifc_nodes = list(stream_parse_ifc(ifc_file))
    assert len(ifc_nodes) == 1
    assert "§" in ifc_nodes[0].title
    assert Decimal(ifc_nodes[0].quantity or "0") == Decimal("6"), f"6000 mm must normalize to 6.0 m, got {ifc_nodes[0]}"

    # 2. DXF visually closed polyline (first vertex == last vertex, close=False)
    dxf_path = tmp_path / "room.dxf"
    doc = ezdxf.new("R2010")
    doc.header["$INSUNITS"] = 6  # meters
    msp = doc.modelspace()
    msp.add_lwpolyline([(0, 0), (10, 0), (10, 5), (0, 5), (0, 0)], close=False, dxfattribs={"layer": "A-ROOM"})
    doc.saveas(dxf_path)
    dxf_nodes, _ = parse_dxf_drawing(dxf_path)
    assert Decimal(dxf_nodes[0].metadata["layer_qto_summary"]["A-ROOM"]["closed_area"]) == Decimal("50.00")

    # 3. Primavera .xer with European decimal-comma hours ("160,0")
    xer_path = tmp_path / "eu_comma.xer"
    xer_path.write_text(
        "\r\n".join([
            "ERMHDR\t19.12\t2026-01-01\tProject\tadmin\tadmin\tdbx\tPM\tEUR",
            "%T\tCALENDAR", "%F\tclndr_id\tclndr_name\tday_hr_cnt", "%R\tC8\tStd\t8,0",
            "%T\tPROJECT", "%F\tproj_id\tproj_short_name", "%R\tP1\tEU-01",
            "%T\tTASK",
            "%F\ttask_id\tproj_id\tclndr_id\ttask_code\ttask_name\ttask_type\tstatus_code\ttarget_drtn_hr_cnt\ttotal_float_hr_cnt",
            "%R\tT1\tP1\tC8\tA100\tExcavation\tTT_Task\tTK_NotStart\t160,0\t24,0",
            "%E",
        ]),
        encoding="utf-8",
    )
    xer_res = parse_xer_file(xer_path)
    assert xer_res["activities"][0]["orig_duration_days"] == "20.00"
    assert xer_res["activities"][0]["total_float_days"] == "3.00"

    # 4. Non-Project .xml must NOT be misidentified as MS Project XML
    non_msp = tmp_path / "invoice.xml"
    non_msp.write_text("<Invoice><Total>500</Total></Invoice>", encoding="utf-8")
    assert is_msp_project_xml(non_msp) is False


# ---------------------------------------------------------------------------
# 3. External Main Contractor RFQ Two-Pass Schema Binding & PQS 8-Vector Sanitizer
# ---------------------------------------------------------------------------

def test_external_rfq_two_pass_audit_fill_and_quote_extraction(tmp_path: Path) -> None:
    ext_rfq = tmp_path / "External_MC_Inquiry.xlsx"
    wb = openpyxl.Workbook()
    ws_att = wb.active
    ws_att.title = "Facilities_Matrix"
    ws_att.append(["#", "Site Facility / Item", "Main Contractor", "Subcontractor"])
    ws_att.append([1, "رافعات شوكية وسقالات للمقاول الباطن", "", "X"])
    ws_att.append([2, "Temporary substation power connection", "X", ""])

    ws_bill = wb.create_sheet("MEP_Bill")
    ws_bill.append(["Ref", "Scope Description", "UOM", "Qty", "Combined Rate", "Total", "Make"])
    ws_bill.append(["E-01", "Supply & install LV panelboard", "Nr", "=2+3", None, "=D2*E2", None])
    ws_bill.append(["E-02", "Standby ATS switch (Rate Only)", "Nr", 0, None, "=D3*E3", None])
    wb.save(ext_rfq)

    # Without --schema-json on unknown external template, both subcontractor tools must fail closed (exit 3)
    _run_py("skills/scope-and-attendance-auditor/scripts/audit_main_contractor_rfq.py", ["--rfq", str(ext_rfq)], expect_code=3)
    quote_json = tmp_path / "sub_quote.json"
    quote_json.write_text(
        json.dumps({
            "currency": "AED",
            "markup_pct": "20",
            "items": [
                {"master_boq_id": "E-01", "supply_dry_cost": "1000", "install_dry_cost": "250", "proposed_brand": "ABB"},
                {"master_boq_id": "E-02", "supply_dry_cost": "400", "install_dry_cost": "100", "proposed_brand": "ABB"},
            ],
        }),
        encoding="utf-8",
    )
    _run_py(
        "skills/trade-quotation-builder/scripts/fill_subcontractor_rfq.py",
        ["--rfq-in", str(ext_rfq), "--quote-json", str(quote_json), "--out", str(tmp_path / "blocked.xlsx")],
        expect_code=3,
    )

    # Pass 1 probe + Pass 2 schema-bound audit & fill
    p_probe = _run_py("skills/scope-and-attendance-auditor/scripts/audit_main_contractor_rfq.py", ["--rfq", str(ext_rfq), "--probe-only"])
    assert json.loads(p_probe.stdout)["total_sheets"] == 2

    rfq_schema = tmp_path / "ext_rfq_schema.json"
    rfq_schema.write_text(
        json.dumps({
            "currency": "AED",
            "attendance_sheets": [
                {
                    "sheet_name": "Facilities_Matrix",
                    "data_start_row": 2,
                    "item_col": 2,
                    "allocation_col": 0,
                    "main_contractor_check_col": 3,
                    "subcontractor_check_col": 4,
                }
            ],
            "sheets": [
                {
                    "sheet_name": "MEP_Bill",
                    "sheet_role": "BOQ_BILL",
                    "data_start_row": 2,
                    "columns": {
                        "code_col": 1,
                        "description_col": 2,
                        "unit_col": 3,
                        "qty_col": 4,
                        "rate_col": 5,
                        "amount_col": 6,
                        "brand_col": 7,
                    },
                }
            ],
        }),
        encoding="utf-8",
    )

    aud = json.loads(
        _run_py(
            "skills/scope-and-attendance-auditor/scripts/audit_main_contractor_rfq.py",
            ["--rfq", str(ext_rfq), "--schema-json", str(rfq_schema)],
        ).stdout
    )
    assert len(aud["subcontractor_cost_obligations_in_attendance"]) == 1
    assert not any("substation" in s.lower() for s in aud["subcontractor_cost_obligations_in_attendance"])

    filled_out = tmp_path / "Filled_External_RFQ.xlsx"
    fill_res = json.loads(
        _run_py(
            "skills/trade-quotation-builder/scripts/fill_subcontractor_rfq.py",
            [
                "--rfq-in", str(ext_rfq),
                "--schema-json", str(rfq_schema),
                "--quote-json", str(quote_json),
                "--out", str(filled_out),
            ],
        ).stdout
    )
    # Formula qty (=2+3 = 5) * (1250 * 1.20 = 1500) = 7500.00!
    assert fill_res["total_quotation_excl_tax"] == "7500.00"

    # Extract returned quote from external layout via bid-leveler
    ext_extracted = json.loads(
        _run_py(
            "skills/bid-leveler/scripts/extract_returned_rfq_quotes.py",
            ["--rfq", str(filled_out), "--schema-json", str(rfq_schema), "--bidder-name", "ElectroSub"],
        ).stdout
    )
    q_by_id = {it["master_boq_id"]: it for it in ext_extracted["bidders"][0]["quoted_items"]}
    matched_e01 = next(v for k, v in q_by_id.items() if "E-01" in k or v.get("item_code") == "E-01" or Decimal(str(v["raw_rate"])) == Decimal("1500.00"))
    assert Decimal(str(matched_e01["raw_rate"])) == Decimal("1500.00")


def test_pqs_eight_vector_pte_sanitizer_and_kwd_rfi_leak_guard(tmp_path: Path) -> None:
    dirty_boq = tmp_path / "Draft_PTE_Dirty.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bill_1"
    ws.append(["Item", "Description", "Unit", "Qty", "Rate", "Amount", "PTE Secret Note"])
    ws.append(["1.1", "Concrete Grade C40", "m3", 100, 420, "=D2*420.00", "Target 390"])
    ws.append(["1.2", "Provisional Sum for Sculptures", "PS", 1, 25000, 25000, ""])
    ws.append(["1.9", "Hidden Contingency Row", "m3", 10, 999, 9990, "Secret"])
    ws.row_dimensions[4].hidden = True
    ws.column_dimensions["G"].hidden = True
    ws["E2"].comment = Comment("Engineer target 400 SAR", "Lead PQS")
    ws.conditional_formatting.add("E2:E10", CellIsRule(operator="greaterThan", formula=["420"]))

    ws_vh = wb.create_sheet("Legacy_IPC_04")
    ws_vh.sheet_state = "veryHidden"
    ws_vh.append(["Previous Contractor Rate", 415])

    wb.defined_names.add(DefinedName("SecretTargetRate", attr_text="420.00"))
    wb.properties.creator = "Confidential PQS Director"
    wb.properties.comments = "Internal budget 2.4M"
    wb.save(dirty_boq)

    # Inject a simulated Excel 365 threadedComment XML part into the .xlsx archive
    with zipfile.ZipFile(dirty_boq, "a") as zf:
        zf.writestr("xl/threadedComments/threadedComment1.xml", "<ThreadedComments><text>PTE 420</text></ThreadedComments>")

    schema_p = tmp_path / "pqs_schema.json"
    schema_p.write_text(
        json.dumps({
            "currency": "SAR",
            "sheets": [
                {
                    "sheet_name": "Bill_1",
                    "sheet_role": "BOQ_BILL",
                    "data_start_row": 2,
                    "pte_extra_cols_to_clear": [7],
                    "columns": {"code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6},
                    "row_semantics": {"provisional_unit_tokens": ["PS"], "provisional_phrases": ["provisional sum"]},
                }
            ],
        }),
        encoding="utf-8",
    )
    clean_boq = tmp_path / "Clean_Issued_BOQ.xlsx"
    res = json.loads(
        _run_py(
            "skills/pte-and-boq-auditor/scripts/audit_unpriced_boq_and_pte.py",
            ["--boq", str(dirty_boq), "--schema-json", str(schema_p), "--export-clean-unpriced", str(clean_boq)],
        ).stdout
    )
    assert res["publication_ready_as_is"] is False
    assert clean_boq.exists()

    with zipfile.ZipFile(clean_boq, "r") as zf:
        names = zf.namelist()
        assert not any("threadedComments" in n for n in names)

    wb_c = openpyxl.load_workbook(clean_boq, data_only=False)
    assert "Legacy_IPC_04" not in wb_c.sheetnames
    assert "SecretTargetRate" not in wb_c.defined_names
    ws_c = wb_c["Bill_1"]
    assert ws_c["E2"].value is None
    assert "420" not in str(ws_c["F2"].value or "")
    assert ws_c["F3"].value == 25000  # Provisional Sum preserved
    assert ws_c["B4"].value is None   # Hidden reserve row scrubbed

    # RFI 3-decimal KWD (.500) & 1.25M shorthand leak blocks
    for leaked_q, exp_val in [
        ("Please clarify the 12,500.500 KWD allowance on item 4.", "12,500.500"),
        ("Please clarify whether the 1.25M scope is included.", "1,250,000"),
    ]:
        rfi_in = tmp_path / "rfi_kwd.json"
        rfi_in.write_text(
            json.dumps({
                "currency": "KWD",
                "findings": [{
                    "id": "R-1",
                    "discipline": "MEP",
                    "eitl_disposition": "SEND_RFI",
                    "agent_zero_leak_certified": True,
                    "neutral_consultant_query": leaked_q,
                    "estimated_cost_exposure": exp_val,
                }],
            }),
            encoding="utf-8",
        )
        _run_py(
            "skills/tender-rfi-hunter/scripts/export_rfi_logs.py",
            ["--input-json", str(rfi_in), "--out-dir", str(tmp_path / "rfi_out")],
            expect_code=4,
        )


# ---------------------------------------------------------------------------
# 4. Universal Multi-Harness Bundler (`pack_plugin.py`), Installer & Web Micro-Kernel
# ---------------------------------------------------------------------------

def test_multi_harness_pack_plugin_install_local_and_web_micro_kernel(tmp_path: Path) -> None:
    # 1. pack_plugin.py across all 5 harness targets
    out_pkgs = tmp_path / "packages"
    pack_res = json.loads(
        _run_py("scripts/pack_plugin.py", ["--target", "all", "--role", "all", "--output", str(out_pkgs)]).stdout
    )
    assert pack_res["status"] == "ok"
    by_target = {p["target"]: p for p in pack_res["packages"]}

    # Claude Cowork archive must have single root .claude-plugin/plugin.json and ZERO nested .claude-plugin/
    with zipfile.ZipFile(by_target["claude"]["zip_archive"], "r") as zf:
        c_names = zf.namelist()
        claude_manifests = [n for n in c_names if n.endswith(".claude-plugin/plugin.json")]
        assert claude_manifests == [".claude-plugin/plugin.json"]
        assert sum(1 for n in c_names if n.endswith("/SKILL.md")) == 24

    # OpenAI Codex archive must have .codex-plugin/plugin.json + 24 agents/openai.yaml + assets/icon.svg
    with zipfile.ZipFile(by_target["openai"]["zip_archive"], "r") as zf:
        o_names = zf.namelist()
        assert ".codex-plugin/plugin.json" in o_names
        assert sum(1 for n in o_names if n.endswith("/agents/openai.yaml")) == 24

    # Antigravity / omp archive must omit $schema & closed-schema invalid keys in root plugin.json, and carry .antigravity-plugin/plugin.json
    with zipfile.ZipFile(by_target["antigravity"]["zip_archive"], "r") as zf:
        a_names = set(zf.namelist())
        assert ".antigravity-plugin/plugin.json" in a_names
        pjson = json.loads(zf.read("plugin.json").decode("utf-8"))
        assert "$schema" not in pjson
        assert "skills" not in pjson
        ag_json = json.loads(zf.read(".antigravity-plugin/plugin.json").decode("utf-8"))
        assert ag_json["skills"] == "./skills/"

    # Web-sandbox runnable .pyz zipapp + web/charterqs_web_kernel.py end-to-end
    boq_in = tmp_path / "web_boq.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bill_1"
    ws.append(["Code", "Desc", "Unit", "Qty", "Rate", "Amount"])
    ws.append(["A-1", "Concrete footing", "m3", 10, None, "=ROUND(D2*E2,3)"])
    wb.save(boq_in)

    pyz_path = Path(by_target["web-sandbox"]["pyz_archive"])
    probe_out = json.loads(_run_py(pyz_path, ["probe", "--input", str(boq_in)]).stdout)
    assert probe_out["workbooks"]["web_boq.xlsx"]["sheets"][0]["sheet_name"] == "Bill_1"

    w_schema = tmp_path / "w_schema.json"
    w_schema.write_text(
        json.dumps({
            "currency": "KWD",
            "sheets": [{"sheet_name": "Bill_1", "sheet_role": "BOQ_BILL", "data_start_row": 2,
                        "columns": {"code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6}}],
        }),
        encoding="utf-8",
    )
    parsed_web = json.loads(_run_py(pyz_path, ["parse-boq", "--boq", str(boq_in), "--schema-json", str(w_schema)]).stdout)
    mid = parsed_web["rows"][0]["master_boq_id"]
    rates_p = tmp_path / "w_rates.json"
    rates_p.write_text(json.dumps({mid: "45.125"}), encoding="utf-8")
    priced_web = tmp_path / "web_boq_priced.xlsx"
    wb_res = json.loads(
        _run_py(pyz_path, ["writeback", "--boq-in", str(boq_in), "--boq-out", str(priced_web),
                           "--schema-json", str(w_schema), "--rates-json", str(rates_p)]).stdout
    )
    assert wb_res["mutated_non_rate_cells_count"] == 0
    assert wb_res["computed_measured_selling_total"] == "451.250"

    # 2. install_local.py upgrades legacy CharterQS-owned `xlsx` folder -> `qs-xlsx` and installs 24 skills
    install_dest = tmp_path / "agent_skills"
    legacy_xlsx = install_dest / "xlsx"
    legacy_xlsx.mkdir(parents=True)
    (legacy_xlsx / "SKILL.md").write_text("---\nname: xlsx\nmetadata:\n  author: Kareem Safwat\n---\nOld\n", encoding="utf-8")
    _run_py("scripts/install_local.py", ["--dest", str(install_dest), "--role", "all"])
    installed_dirs = sorted(d.name for d in install_dest.iterdir() if d.is_dir())
    assert "xlsx" not in installed_dirs
    assert "qs-xlsx" in installed_dirs
    assert len(installed_dirs) == 24


def test_docx_tables_ingestion_unique_tracked_change_ids_and_rtl_bidi(tmp_path: Path) -> None:
    # 1. Word .docx with FIDIC Contract Data inside a table -> extracted in probe & ingest
    tdir = tmp_path / "docx_tender"
    tdir.mkdir()
    dpath = tdir / "Contract_Conditions.docx"
    wdoc = docx.Document()
    wdoc.add_heading("Particular Conditions", level=1)
    tbl = wdoc.add_table(rows=2, cols=2)
    tbl.cell(0, 0).text = "Sub-Clause 14.2 Advance Payment"
    tbl.cell(0, 1).text = "15% interest-free advance against bank guarantee"
    tbl.cell(1, 0).text = "Sub-Clause 8.7 Delay Damages"
    tbl.cell(1, 1).text = "0.1% per day capped at 10%"
    wdoc.save(dpath)

    pr = json.loads(_run_py("skills/tender-graph/scripts/probe_tender_structure.py", ["--input", str(tdir)]).stdout)
    docx_preview = json.dumps(pr, ensure_ascii=False)
    assert "15% interest-free advance" in docx_preview

    # 2. build_and_validate_docx.py unique w:id across multiple redlines + Arabic RTL <w:bidi/> + ragged None table
    spec = tmp_path / "doc_spec.json"
    spec.write_text(
        json.dumps({
            "title": "خطاب التحفظات التعاقدية والمالية",
            "direction": "auto",
            "sections": [
                {
                    "heading": "أولاً: الشروط المالية",
                    "paragraphs": ["تخضع جميع الأسعار لشروط الدفع الموضحة أدناه."],
                    "bullets": ["الالتزام بالجدول الزمني", "تقديم خطاب الضمان البنكي"],
                    "table": {"headers": ["البند", "القيمة", "ملاحظات"], "rows": [["دفعة مقدمة", "10%"], ["غرامة", None, "حد أقصى"]]},
                }
            ],
            "redlines": [
                {"clause_ref": "14.2", "original_text": "0%", "proposed_text": "10%", "rationale": "مطابقة التدفق النقدي"},
                {"clause_ref": "8.7", "original_text": "Uncapped", "proposed_text": "10% Cap"},
            ],
        }, ensure_ascii=False),
        encoding="utf-8",
    )
    out_docx = tmp_path / "Redlined_AR.docx"
    _run_py("skills/qs-docx/scripts/build_and_validate_docx.py", ["build", "--spec-json", str(spec), "--out", str(out_docx)])
    val = json.loads(_run_py("skills/qs-docx/scripts/build_and_validate_docx.py", ["validate", "--docx", str(out_docx)]).stdout)
    assert val["status"] == "ok"
    assert val["tracked_insertions"] == 2
    assert val["tracked_deletions"] == 2
    with zipfile.ZipFile(out_docx, "r") as zf:
        xml_txt = zf.read("word/document.xml").decode("utf-8")
        assert "bidi" in xml_txt
        assert "مطابقة التدفق النقدي" in xml_txt
        assert ">None<" not in xml_txt


# ---------------------------------------------------------------------------
# 5. Round-2 EGM Goldfish Convergence Regressions
# ---------------------------------------------------------------------------

def test_round2_skill_json_schemas_formula_injection_guard_and_bidi_leak_trap(tmp_path: Path) -> None:
    from openpyxl.formatting.rule import FormulaRule

    # 1. boq-packager: untrusted "=" text guard + dict & list attendance_matrix + assigned_master_boq_ids
    untrusted_boq = tmp_path / "Untrusted_Client_BOQ.xlsx"
    wb_u = openpyxl.Workbook()
    ws_u = wb_u.active
    ws_u.title = "Bill_1"
    ws_u.append(["Code", "Description", "Unit", "Qty", "Rate", "Amount"])
    ws_u.append(["01.01", "'+4.50m FFL", "m3", 100, None, "=ROUND(D2*E2,2)"])
    # Force an explicit string starting with "=" (as seen in imported/converted spreadsheets)
    ws_u["B2"].value = "= +4.50m FFL Concrete Slab"
    ws_u["B2"].data_type = "s"
    wb_u.save(untrusted_boq)

    c_schema = tmp_path / "c_schema.json"
    c_schema.write_text(
        json.dumps({
            "currency": "SAR",
            "sheets": [{"sheet_name": "Bill_1", "sheet_role": "BOQ_BILL", "data_start_row": 2,
                        "columns": {"code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6}}],
        }),
        encoding="utf-8",
    )
    parsed_u = json.loads(
        _run_py("skills/boq-packager/scripts/parse_boq_hierarchy.py", ["--boq", str(untrusted_boq), "--schema-json", str(c_schema)]).stdout
    )
    u_mid = parsed_u["rows"][0]["master_boq_id"]

    pkg_plan = tmp_path / "pkg_plan.json"
    pkg_plan.write_text(
        json.dumps({
            "currency": "SAR",
            "attendance_matrix": {"Tower Crane": "By Main Contractor", "Scaffolding": "By Subcontractor"},
            "packages": [
                {
                    "package_code": "PKG-CONC",
                    "package_name": "Structural Concrete",
                    "discipline": "Civil",
                    "procurement_mode": "SUBCONTRACT_SUPPLY_APPLY",
                    "assigned_master_boq_ids": [u_mid],
                }
            ],
        }),
        encoding="utf-8",
    )
    rfq_dir = tmp_path / "rfqs"
    _run_py(
        "skills/boq-packager/scripts/generate_rfq_packages.py",
        ["--boq", str(untrusted_boq), "--schema-json", str(c_schema), "--plan-json", str(pkg_plan), "--out-dir", str(rfq_dir)],
    )
    rfq_xlsx = next(rfq_dir.glob("RFQ_*.xlsx"))
    with zipfile.ZipFile(rfq_xlsx, "r") as zf:
        sheet_xmls = "\n".join(zf.read(n).decode("utf-8") for n in zf.namelist() if n.startswith("xl/worksheets/sheet"))
        assert "+4.50m FFL Concrete Slab</f>" not in sheet_xmls

    # 2. dry-cost-builder: boq_cost_items + plural materials + direct_unit_cost
    dc_cfg = tmp_path / "dc_cfg.json"
    dc_cfg.write_text(
        json.dumps({
            "currency": "SAR",
            "boq_cost_items": [
                {
                    "master_boq_id": "BOQ-B1-R0002",
                    "item_code": "01.01",
                    "description": "Concrete Slab",
                    "row_kind": "MEASURED_ITEM",
                    "unit": "m3",
                    "quantity": "100",
                    "pricing_method": "FIRST_PRINCIPLES",
                    "materials": [
                        {"name": "Ready-mix C40", "base_price": "300", "wastage_pct": "5"},
                        {"name": "Curing compound", "base_price": "10", "wastage_pct": "0"},
                    ],
                    "labor": {"direct_unit_cost": "45"},
                    "plant": {"direct_unit_cost": "20"},
                    "sub_unit_rate": "0",
                }
            ],
        }),
        encoding="utf-8",
    )
    dc_out = tmp_path / "Master_Dry_Cost.xlsx"
    dc_res = json.loads(
        _run_py(
            "skills/dry-cost-builder/scripts/build_dry_cost_workbook.py",
            ["--input-json", str(dc_cfg), "--out", str(dc_out)],
        ).stdout
    )
    # (300*1.05 + 10 + 45 + 20) * 100 = 390 * 100 = 39000.00
    assert Decimal(str(dc_res["grand_total_dry_cost"])) == Decimal("39000.00")

    # 3. commercial-closer: preliminaries qty/monthly_or_unit_rate + write-back
    client_boq = tmp_path / "Client_Close.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bill_1"
    ws.append(["Code", "Description", "Unit", "Qty", "Rate", "Amount"])
    ws.append(["01.01", "Concrete Slab", "m3", 100, None, "=ROUND(D2*E2,2)"])
    wb.save(client_boq)
    parsed_for_close = json.loads(
        _run_py("skills/boq-packager/scripts/parse_boq_hierarchy.py", ["--boq", str(client_boq), "--schema-json", str(c_schema)]).stdout
    )
    cid = parsed_for_close["rows"][0]["master_boq_id"]
    close_cfg = tmp_path / "close_cfg.json"
    close_cfg.write_text(
        json.dumps({
            "currency": "SAR",
            "duration_months": 12,
            "risk_contingency_pct": "2.0",
            "ohp_markup_pct": "10.0",
            "cashflow_terms": {
                "advance_payment_pct": "10.0",
                "retention_pct": "10.0",
                "retention_cap_pct": "5.0",
                "dlp_months": 12,
                "toc_retention_release_pct": "50.0",
                "payment_lag_months": 2,
                "annual_cost_of_capital_pct": "8.0",
            },
            "preliminaries": [
                {"code": "P-01", "description": "Project Manager", "kind": "TIME_RELATED", "qty": "12", "monthly_or_unit_rate": "25000"},
            ],
            "dry_cost_items": [
                {"master_boq_id": cid, "item_code": "01.01", "description": "Concrete Slab", "discipline": "Civil", "row_kind": "MEASURED_ITEM", "unit": "m3", "quantity": "100", "dry_unit_rate": "390.00"}
            ],
        }),
        encoding="utf-8",
    )
    close_res = json.loads(
        _run_py(
            "skills/commercial-closer/scripts/close_tender_and_writeback.py",
            [
                "--config-json", str(close_cfg),
                "--out-settlement", str(tmp_path / "Commercial_Model.xlsx"),
                "--client-boq", str(client_boq),
                "--schema-json", str(c_schema),
                "--out-priced-boq", str(tmp_path / "Priced_Out.xlsx"),
            ],
        ).stdout
    )
    prelim_val = close_res.get("prelims_total") or close_res.get("site_preliminaries_total") or close_res.get("preliminaries_total")
    assert Decimal(str(prelim_val)) == Decimal("300000.00")

    # 4. qto-takeoff-verifier: boq_qty + source_kind + layer_or_key
    dxf_p = tmp_path / "slab_r2.dxf"
    doc = ezdxf.new("R2010")
    doc.header["$INSUNITS"] = 6
    doc.modelspace().add_lwpolyline([(0, 0), (10, 0), (10, 10), (0, 10)], close=True, dxfattribs={"layer": "S-SLAB"})
    doc.saveas(dxf_p)
    qto_map = tmp_path / "qto_map.json"
    qto_map.write_text(
        json.dumps({
            "contract_type": "LUMP_SUM",
            "tolerance_pct": "5.0",
            "dxf_files": [str(dxf_p)],
            "mappings": [
                {
                    "master_boq_id": cid,
                    "item_code": "01.01",
                    "description": "Slab area",
                    "unit": "m2",
                    "boq_qty": "80",
                    "source_kind": "DXF_AREA",
                    "layer_or_key": "S-SLAB",
                }
            ],
        }),
        encoding="utf-8",
    )
    qto_res = json.loads(
        _run_py(
            "skills/qto-takeoff-verifier/scripts/reconcile_qto_vs_boq.py",
            ["--config-json", str(qto_map), "--out", str(tmp_path / "QTO_Rec.xlsx")],
        ).stdout
    )
    assert "100" in json.dumps(qto_res)

    # 5. tender-rfi-hunter: BiDi + Arabic alef/hamza normalization on confidential_terms_to_block
    rfi_bidi = tmp_path / "rfi_bidi.json"
    rfi_bidi.write_text(
        json.dumps({
            "currency": "SAR",
            "confidential_terms_to_block": ["إدارة التسعير"],
            "findings": [{
                "id": "RFI-B1",
                "discipline": "Commercial",
                "eitl_disposition": "SEND_RFI",
                "agent_zero_leak_certified": True,
                "neutral_consultant_query": "يرجى التوضيح بخصوص اد\u200fارة التسعير للبند ٤.",
                "internal_commercial_note": "Keep confidential",
            }],
        }, ensure_ascii=False),
        encoding="utf-8",
    )
    _run_py(
        "skills/tender-rfi-hunter/scripts/export_rfi_logs.py",
        ["--input-json", str(rfi_bidi), "--out-dir", str(tmp_path / "rfi_bidi_out")],
        expect_code=4,
    )

    # 6. tender-brief: hold_insufficient_facts -> HOLD - INSUFFICIENT FACTS
    gng_in = tmp_path / "gng_hold.json"
    gng_in.write_text(
        json.dumps({
            "hold_insufficient_facts": True,
            "criteria": [{"name": "Cashflow", "weight": 100, "score_0_to_100": 90, "evidence_citation": "[Contract p.4]"}],
        }),
        encoding="utf-8",
    )
    gng_res = json.loads(_run_py("skills/tender-brief/scripts/score_gonogo.py", ["--input-json", str(gng_in)]).stdout)
    assert gng_res["verdict"] == "HOLD - INSUFFICIENT FACTS"

    # 7. bid-leveler: missing prices_include_vat fails closed (exit 3) + approved_vendor_list evaluation
    lvl_bad = tmp_path / "lvl_missing_vat.json"
    lvl_bad.write_text(
        json.dumps({
            "package_code": "PKG-01",
            "base_currency": "SAR",
            "plug_rate_strategy": "MAX_PEER",
            "boq_items": [{"master_boq_id": "M1", "item_code": "1", "description": "Pump", "unit": "Nr", "quantity": "2"}],
            "bidders": [
                {"name": "SubA", "currency": "SAR", "quoted_items": [{"master_boq_id": "M1", "raw_rate": "4500", "proposed_brand": "Grundfos"}]},
                {"name": "SubB", "currency": "SAR", "quoted_items": [{"master_boq_id": "M1", "raw_rate": "4800", "proposed_brand": "UnapprovedMake"}]},
            ],
        }),
        encoding="utf-8",
    )
    _run_py(
        "skills/bid-leveler/scripts/audit_and_level_bids.py",
        ["--input-json", str(lvl_bad), "--out", str(tmp_path / "blocked_lvl.xlsx")],
        expect_code=3,
    )
    lvl_ok_data = json.loads(lvl_bad.read_text(encoding="utf-8"))
    lvl_ok_data["approved_vendor_list"] = ["Grundfos", "KSB"]
    lvl_ok_data["bidders"][0]["prices_include_vat"] = False
    lvl_ok_data["bidders"][1]["prices_include_vat"] = False
    lvl_ok = tmp_path / "lvl_ok.json"
    lvl_ok.write_text(json.dumps(lvl_ok_data), encoding="utf-8")
    lvl_res = json.loads(
        _run_py(
            "skills/bid-leveler/scripts/audit_and_level_bids.py",
            ["--input-json", str(lvl_ok), "--out", str(tmp_path / "Bid_Comparison.xlsx")],
        ).stdout
    )
    statuses = {r["bidder"]: r["avl_status"] for r in lvl_res["leveled_ranking"]}
    assert "APPROVED" in statuses["SubA"]
    assert "NON_AVL" in statuses["SubB"]

    # 8. pte-and-boq-auditor Vector-8 formula body inspection when sqref is on description column B
    cf_boq = tmp_path / "cf_body_leak.xlsx"
    wb_cf = openpyxl.Workbook()
    ws_cf = wb_cf.active
    ws_cf.title = "Bill_1"
    ws_cf.append(["Code", "Desc", "Unit", "Qty", "Rate", "Amount"])
    ws_cf.append(["1.1", " Excavation", "m3", 10, None, "=D2*E2"])
    ws_cf.conditional_formatting.add("B2:B10", FormulaRule(formula=["$E2>420"]))
    wb_cf.save(cf_boq)
    cf_clean = tmp_path / "cf_clean.xlsx"
    cf_aud = json.loads(
        _run_py(
            "skills/pte-and-boq-auditor/scripts/audit_unpriced_boq_and_pte.py",
            ["--boq", str(cf_boq), "--schema-json", str(c_schema), "--export-clean-unpriced", str(cf_clean)],
        ).stdout
    )
    assert cf_aud["publication_ready_as_is"] is False
    wb_cf_clean = openpyxl.load_workbook(cf_clean)
    assert len(list(wb_cf_clean["Bill_1"].conditional_formatting)) == 0


def test_round2_web_kernel_arabic_multisheet_lockfiles_and_deterministic_pyz(tmp_path: Path) -> None:
    # 1. Multi-sheet Arabic BOQ + ~$ lock file
    tdir = tmp_path / "ar_web"
    tdir.mkdir()
    (tdir / "~$Arabic_BOQ.xlsx").write_bytes(b"corrupt_office_lock_stub")
    ar_boq = tdir / "Arabic_BOQ.xlsx"
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "أعمال الخرسانة"
    ws1.append(["م", "البيان", "الوحدة", "الكمية", "الفئة", "الإجمالي"])
    ws1.append(["1", "خرسانة مسلحة للقواعد", "م3", 50, None, "=D2*E2"])
    ws2 = wb.create_sheet("أعمال التشطيبات")
    ws2.append(["م", "البيان", "الوحدة", "الكمية", "الفئة", "الإجمالي"])
    ws2.append(["1", "دهانات داخلية", "م2", 200, None, "=D2*E2"])
    wb.save(ar_boq)

    # Both probe_tender_structure.py and web kernel must ignore ~$Arabic_BOQ.xlsx
    pr = json.loads(_run_py("skills/tender-graph/scripts/probe_tender_structure.py", ["--input", str(tdir)]).stdout)
    assert not any("~$Arabic_BOQ.xlsx" in k for k in pr.get("workbooks", {}))

    wk_probe = json.loads(_run_py("web/charterqs_web_kernel.py", ["probe", "--input", str(tdir)]).stdout)
    assert "~$Arabic_BOQ.xlsx" not in wk_probe["workbooks"]
    assert "Arabic_BOQ.xlsx" in wk_probe["workbooks"]

    ar_schema = tmp_path / "ar_schema.json"
    ar_schema.write_text(
        json.dumps({
            "currency": "EGP",
            "sheets": [
                {"sheet_name": "أعمال الخرسانة", "sheet_role": "BOQ_BILL", "data_start_row": 2,
                 "columns": {"code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6}},
                {"sheet_name": "أعمال التشطيبات", "sheet_role": "BOQ_BILL", "data_start_row": 2,
                 "columns": {"code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6}},
            ],
        }, ensure_ascii=False),
        encoding="utf-8",
    )
    wk_parsed = json.loads(
        _run_py("web/charterqs_web_kernel.py", ["parse-boq", "--boq", str(ar_boq), "--schema-json", str(ar_schema)]).stdout
    )
    ids = [r["master_boq_id"] for r in wk_parsed["rows"]]
    assert len(ids) == 2 and len(set(ids)) == 2, f"Non-Latin sheet names must NEVER collide on master_boq_id: {ids}"

    # 2. Deterministic charterqs.pyz SHA-256 across two separate pack_plugin.py builds + Copilot/Windsurf/icon bundling
    p1 = tmp_path / "build1"
    p2 = tmp_path / "build2"
    r1 = json.loads(_run_py("scripts/pack_plugin.py", ["--target", "web-sandbox", "--role", "all", "--output", str(p1)]).stdout)
    r2 = json.loads(_run_py("scripts/pack_plugin.py", ["--target", "web-sandbox", "--role", "all", "--output", str(p2)]).stdout)
    h1 = hashlib.sha256(Path(r1["packages"][0]["pyz_archive"]).read_bytes()).hexdigest()
    h2 = hashlib.sha256(Path(r2["packages"][0]["pyz_archive"]).read_bytes()).hexdigest()
    assert h1 == h2, "charterqs.pyz must be 100% deterministic across builds"

    role_out = tmp_path / "role_build"
    r_claude = json.loads(_run_py("scripts/pack_plugin.py", ["--target", "claude", "--role", "contractor", "--output", str(role_out)]).stdout)
    with zipfile.ZipFile(r_claude["packages"][0]["zip_archive"], "r") as zf:
        cnames = set(zf.namelist())
        assert ".claude-plugin/icon.png" in cnames
        c_manifest = json.loads(zf.read(".claude-plugin/plugin.json").decode("utf-8"))
        assert "Main Contractor" in c_manifest["description"]

    r_agy = json.loads(_run_py("scripts/pack_plugin.py", ["--target", "antigravity", "--role", "contractor", "--output", str(role_out)]).stdout)
    with zipfile.ZipFile(r_agy["packages"][0]["zip_archive"], "r") as zf:
        anames = set(zf.namelist())
        assert ".github/agents/charter-qs.agent.md" in anames
        assert "com.github.copilot/agents/charter-qs.agent.md" in anames
        assert ".windsurf/rules/charter-qs.md" in anames
        assert "opencode.json" in anames


def test_round3_goldfish_convergence_regressions(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    import pymupdf
    from openpyxl.worksheet.formula import ArrayFormula
    import qs_pdf_vision

    # 1. Lazy pymupdf find_tables() fallback when pdfplumber is absent (zero NameError on _fitz)
    pdf_p = tmp_path / "pymupdf_fallback.pdf"
    doc = pymupdf.open()
    page = doc.new_page()
    # Draw a simple 2-row ruled table for PyMuPDF find_tables()
    x_cols = [40, 100, 320, 380, 450]
    y_rows = [50, 75, 100]
    for y in y_rows:
        page.draw_line((x_cols[0], y), (x_cols[-1], y))
    for x in x_cols:
        page.draw_line((x, y_rows[0]), (x, y_rows[-1]))
    headers = ["Code", "Description", "Unit", "Qty"]
    vals = ["01.01", "Concrete Foundation", "m3", "150"]
    for idx, txt in enumerate(headers):
        page.insert_text((x_cols[idx] + 5, y_rows[0] + 16), txt, fontsize=10)
    for idx, txt in enumerate(vals):
        page.insert_text((x_cols[idx] + 5, y_rows[1] + 16), txt, fontsize=10)
    doc.save(str(pdf_p))
    doc.close()

    monkeypatch.setitem(sys.modules, "pdfplumber", None)
    pdf_res = qs_pdf_vision.parse_pdf_boq_with_schema(
        pdf_p,
        {
            "sections": [{"zone_name": "Bill_1", "start_page": 1, "end_page": 1}],
            "columns": {"code_idx": 0, "description_idx": 1, "unit_idx": 2, "qty_idx": 3},
            "row_semantics": {"skip_col0_tokens": ["code"]},
        },
    )
    assert any(r.item_code == "01.01" and Decimal(r.quantity or "0") == Decimal("150") for r in pdf_res)
    monkeypatch.setattr(qs_pdf_vision, "_load_fitz", lambda: None)
    with pytest.raises(RuntimeError, match="DEPENDENCY_MISSING"):
        qs_pdf_vision.parse_pdf_boq_with_schema(
            pdf_p,
            {"sections": [{"zone_name": "Bill_1", "start_page": 1, "end_page": 1}], "columns": {"description_idx": 1}},
        )

    # 2. Negative ROUND(1256.78, -2) == 1300, nested SUBTOTAL exclusion, 9 vs 109 hidden rows, empty AVERAGE -> None
    wb_f = openpyxl.Workbook()
    ws_f = wb_f.active
    ws_f.title = "Calc"
    ws_f["A1"] = 100
    ws_f["A2"] = 200
    ws_f["A3"] = "=SUBTOTAL(9,A1:A2)"  # Section subtotal = 300
    ws_f["A4"] = 50                    # Hidden row
    ws_f.row_dimensions[4].hidden = True
    ws_f["A5"] = "=SUBTOTAL(9,A1:A4)"    # Must ignore A3 (nested SUBTOTAL) AND include manually hidden A4 -> 350!
    ws_f["A6"] = "=SUBTOTAL(109,A1:A4)"  # Must ignore A3 AND ignore manually hidden A4 -> 300!
    ws_f["A7"] = "=ROUND(1256.78,-2)"    # Must round to hundreds -> 1300!
    ws_f["A8"] = "=SUBTOTAL(1,B1:B3)"    # Empty AVERAGE -> None
    calc_xlsx = tmp_path / "uncached_calc.xlsx"
    wb_f.save(calc_xlsx)

    wb_v_loaded = openpyxl.load_workbook(calc_xlsx, data_only=True)
    wb_f_loaded = openpyxl.load_workbook(calc_xlsx, data_only=False)
    assert qs_excel_engine._resolve_uncached_cell(wb_v_loaded, wb_f_loaded, "Calc", 5, 1) == Decimal("350")
    assert qs_excel_engine._resolve_uncached_cell(wb_v_loaded, wb_f_loaded, "Calc", 6, 1) == Decimal("300")
    assert qs_excel_engine._resolve_uncached_cell(wb_v_loaded, wb_f_loaded, "Calc", 7, 1) == Decimal("1300")
    assert qs_excel_engine._resolve_uncached_cell(wb_v_loaded, wb_f_loaded, "Calc", 8, 1) is None
    wb_v_loaded.close()
    wb_f_loaded.close()

    # 3. .xlsm LibreOffice recalculation output stem handling
    xlsm_p = tmp_path / "Macro_BOQ.xlsm"
    wb_m = openpyxl.Workbook()
    ws_m = wb_m.active
    ws_m.title = "Bill"
    ws_m["A1"] = 10
    ws_m["B1"] = 25
    ws_m["C1"] = "=A1*B1"
    wb_m.save(xlsm_p)
    xlsm_ver = qs_excel_engine.recalculate_and_verify_xlsx(xlsm_p)
    assert xlsm_ver["status"] == "ok"
    if xlsm_ver["engine"] == "libreoffice_headless":
        assert xlsm_ver["recalculated_by_calc_engine"] is True

    # 4. Standalone web/charterqs_web_kernel.py writeback with ArrayFormula cell (isolated from _shared)
    iso_kernel = tmp_path / "charterqs_web_kernel_iso.py"
    iso_kernel.write_text((REPO_ROOT / "web" / "charterqs_web_kernel.py").read_text(encoding="utf-8"), encoding="utf-8")
    arr_boq = tmp_path / "Array_BOQ.xlsx"
    wb_arr = openpyxl.Workbook()
    ws_arr = wb_arr.active
    ws_arr.title = "Bill_1"
    ws_arr.append(["Code", "Desc", "Unit", "Qty", "Rate", "Amount", "ExtraArray"])
    ws_arr.append(["1.1", "Excavation", "m3", 10, None, "=D2*E2", None])
    ws_arr["G2"] = ArrayFormula("G2:G2", "=D2*1")
    wb_arr.save(arr_boq)
    arr_schema = tmp_path / "arr_schema.json"
    arr_schema.write_text(
        json.dumps({
            "currency": "SAR",
            "sheets": [{"sheet_name": "Bill_1", "sheet_role": "BOQ_BILL", "data_start_row": 2,
                        "columns": {"code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6}}],
        }),
        encoding="utf-8",
    )
    arr_parsed = json.loads(_run_py(iso_kernel, ["parse-boq", "--boq", str(arr_boq), "--schema-json", str(arr_schema)]).stdout)
    arr_mid = arr_parsed["rows"][0]["master_boq_id"]
    arr_rates = tmp_path / "arr_rates.json"
    arr_rates.write_text(json.dumps({arr_mid: "55.00"}), encoding="utf-8")
    arr_out = tmp_path / "Array_BOQ_Priced.xlsx"
    arr_wb_res = json.loads(
        _run_py(iso_kernel, ["writeback", "--boq-in", str(arr_boq), "--boq-out", str(arr_out),
                             "--schema-json", str(arr_schema), "--rates-json", str(arr_rates)]).stdout
    )
    assert arr_wb_res["mutated_non_rate_cells_count"] == 0
    assert arr_wb_res["computed_measured_selling_total"] == "550.00"

    # 5. Addendum 0-decimal (JPY) & 3-decimal (KWD) total_amount preservation + RATE_ONLY -> MEASURED transition
    db = TenderGraphDB(tmp_path / "r3_rev.db")
    db.upsert_revision("REV-00", "Base")
    db.upsert_nodes([
        GraphNode(node_id="B-JPY", node_type="BOQ_ITEM", title="1: Pile", body="Pile", zone_or_building="B1",
                  logical_key="B1::1", quantity="10", unit="m", unit_rate="1250", total_amount="12500",
                  tracking_stage="PRICED_DRY_COST", source_file="b.xlsx", source_locator="B1!R2",
                  metadata={"item_code": "1", "raw_description": "Pile"}),
        GraphNode(node_id="B-KWD", node_type="BOQ_ITEM", title="2: Pump", body="Pump", zone_or_building="B1",
                  logical_key="B1::2", quantity="3", unit="Nr", unit_rate="15.125", total_amount="45.375",
                  tracking_stage="QUOTED", source_file="b.xlsx", source_locator="B1!R3",
                  metadata={"item_code": "2", "raw_description": "Pump"}),
        GraphNode(node_id="B-RO", node_type="BOQ_ITEM", title="3: Rock", body="Rock", zone_or_building="B1",
                  logical_key="B1::3", quantity=None, unit="m3", tracking_stage="RATE_ONLY",
                  source_file="b.xlsx", source_locator="B1!R4",
                  metadata={"item_code": "3", "raw_description": "Rock"}),
    ])
    rev1_nodes = [
        GraphNode(node_id="B-JPY", node_type="BOQ_ITEM", title="1: Pile", body="Pile", zone_or_building="B1",
                  logical_key="B1::1", quantity="12", unit="m", first_seen_rev="REV-01", last_modified_rev="REV-01",
                  source_file="b2.xlsx", source_locator="B1!R2", metadata={"item_code": "1", "raw_description": "Pile"}),
        GraphNode(node_id="B-KWD", node_type="BOQ_ITEM", title="2: Pump", body="Pump", zone_or_building="B1",
                  logical_key="B1::2", quantity="4", unit="Nr", first_seen_rev="REV-01", last_modified_rev="REV-01",
                  source_file="b2.xlsx", source_locator="B1!R3", metadata={"item_code": "2", "raw_description": "Pump"}),
        GraphNode(node_id="B-RO", node_type="BOQ_ITEM", title="3: Rock", body="Rock", zone_or_building="B1",
                  logical_key="B1::3", quantity="25", unit="m3", tracking_stage="UNASSIGNED",
                  first_seen_rev="REV-01", last_modified_rev="REV-01",
                  source_file="b2.xlsx", source_locator="B1!R4", metadata={"item_code": "3", "raw_description": "Rock"}),
    ]
    db.diff_and_prepare_boq_revision("REV-01", rev1_nodes, ["b.xlsx"])
    by_id = {n.node_id: n for n in rev1_nodes}
    assert by_id["B-JPY"].total_amount == "15000"    # Exact 0-decimal JPY preserved (no .00 appended!)
    assert by_id["B-KWD"].total_amount == "60.500"   # Exact 3-decimal KWD preserved!
    assert by_id["B-RO"].tracking_stage == "UNASSIGNED"  # Formerly RATE_ONLY now quantified -> UNASSIGNED!
    db.close()

    # 6. MSP XML DCMA-14 evaluated_activities parity & completed-task is_critical=False
    msp_xml = tmp_path / "prog.xml"
    msp_xml.write_text(
        """<?xml version="1.0" encoding="UTF-8"?>
<Project xmlns="http://schemas.microsoft.com/project">
  <Name>ProgTest</Name>
  <MinutesPerDay>480</MinutesPerDay>
  <Tasks>
    <Task><UID>1</UID><Name>Done Task</Name><Duration>PT40H0M0S</Duration><RemainingDuration>PT0H0M0S</RemainingDuration><PercentComplete>100</PercentComplete><Critical>1</Critical><Summary>0</Summary><Milestone>0</Milestone></Task>
    <Task><UID>2</UID><Name>Active Start</Name><Duration>PT40H0M0S</Duration><RemainingDuration>PT40H0M0S</RemainingDuration><PercentComplete>0</PercentComplete><Critical>1</Critical><Summary>0</Summary><Milestone>0</Milestone><Start>2026-02-01T08:00:00</Start><Finish>2026-02-06T17:00:00</Finish></Task>
    <Task><UID>3</UID><Name>Active End</Name><Duration>PT40H0M0S</Duration><RemainingDuration>PT40H0M0S</RemainingDuration><PercentComplete>0</PercentComplete><Critical>0</Critical><Summary>0</Summary><Milestone>0</Milestone><Start>2026-02-07T08:00:00</Start><Finish>2026-02-12T17:00:00</Finish><PredecessorLink><PredecessorUID>2</PredecessorUID><Type>1</Type><LinkLag>0</LinkLag></PredecessorLink></Task>
  </Tasks>
</Project>""",
        encoding="utf-8",
    )
    msp_res = parse_msp_xml_file(msp_xml)
    assert msp_res["dcma_14_health"]["evaluated_activities"] == 2
    assert msp_res["critical_activities_count"] == 1
    assert (REPO_ROOT / ".claude-plugin" / "plugin.json").is_file()
    assert (REPO_ROOT / "opencode.json").is_file()


# ---------------------------------------------------------------------------
# 6. Universal Multi-Backend DWG -> DXF Converter & Calibrated Vector PDF QTO
# ---------------------------------------------------------------------------

def test_dwg_converter_custom_backend_header_audit_and_vector_pdf_qto(tmp_path: Path) -> None:
    import os
    import pymupdf
    import qs_cad_converter

    # 1. Pure-stdlib DWG binary header inspection (AC1032 = AutoCAD 2018-2026+)
    fake_dwg = tmp_path / "Arch_Plan.dwg"
    fake_dwg.write_bytes(b"AC1032" + b"\x00" * 64)
    hdr = qs_cad_converter.inspect_dwg_header(fake_dwg)
    assert hdr["valid_dwg_signature"] is True
    assert hdr["version_code"] == "AC1032"
    assert "2018" in hdr["version_name"]

    # 2. Custom CHARTERQS_DWG_CONVERTER_CMD dynamic backend -> converts .dwg -> real .dxf + probes + reconciles QTO
    mock_conv = tmp_path / "mock_dwg_conv.py"
    mock_conv.write_text(
        """import sys, ezdxf
src, dst = sys.argv[1], sys.argv[2]
doc = ezdxf.new("R2010")
doc.header["$INSUNITS"] = 6
doc.modelspace().add_lwpolyline([(0, 0), (10, 0), (10, 5), (0, 5)], close=True, dxfattribs={"layer": "A-ROOM"})
doc.saveas(dst)
""",
        encoding="utf-8",
    )
    env_custom = dict(os.environ)
    env_custom["CHARTERQS_DWG_CONVERTER_CMD"] = f'"{sys.executable}" "{mock_conv}" {{input}} {{output}}'

    bk_out = json.loads(
        _run_py("skills/qto-takeoff-verifier/scripts/convert_dwg_to_dxf.py", ["--detect-backends"], env=env_custom).stdout
    )
    assert bk_out["has_converter"] is True
    assert any(b["name"] == "custom" for b in bk_out["available_backends"])

    conv_dir = tmp_path / "converted_dxfs"
    conv_res = json.loads(
        _run_py(
            "skills/qto-takeoff-verifier/scripts/convert_dwg_to_dxf.py",
            ["--input", str(fake_dwg), "--out-dir", str(conv_dir), "--backend", "custom", "--probe-dxf"],
            env=env_custom,
        ).stdout
    )
    assert conv_res["status"] == "ok"
    assert conv_res["converted_count"] == 1
    assert "A-ROOM" in conv_res["results"][0]["dxf_probe"]["layers"]

    # Pass-1 --probe-only --dwg automatically converts and exposes DWG layers
    pr_dwg = json.loads(
        _run_py(
            "skills/qto-takeoff-verifier/scripts/reconcile_qto_vs_boq.py",
            ["--probe-only", "--dwg", str(fake_dwg), "--dwg-backend", "custom"],
            env=env_custom,
        ).stdout
    )
    assert pr_dwg["dwg_probes"][0]["conversion"]["status"] == "ok"
    assert "A-ROOM" in pr_dwg["dxf_probes"][0]["layers"]

    # 3. Calibrated Vector PDF CAD Drawing QTO (ISO A3 at exact 1:100 scale + sheet border exclusion)
    # 1 m at 1:100 = 10 mm on paper = (10 / 25.4) * 72 = 28.3464566929 pt
    pt_per_m_100 = (10.0 / 25.4) * 72.0
    vec_pdf = tmp_path / "S-101_Vector_Plan.pdf"
    doc = pymupdf.open()
    # ISO A3 Landscape: 420 x 297 mm -> 1190.55 x 841.89 pt
    page = doc.new_page(width=420.0 * 72.0 / 25.4, height=297.0 * 72.0 / 25.4)
    # Outer sheet border covering ~96% of page (must be excluded by exclude_page_border_pct=92)
    sh_frame = page.new_shape()
    sh_frame.draw_rect(pymupdf.Rect(10, 10, page.rect.width - 10, page.rect.height - 10))
    sh_frame.finish(color=(0, 0, 0), width=1.0)
    sh_frame.commit()
    # 10m x 5m room rectangle in red (#FF0000) -> 50.00 m2 at 1:100
    sh_room = page.new_shape()
    sh_room.draw_rect(pymupdf.Rect(100, 100, 100 + 10.0 * pt_per_m_100, 100 + 5.0 * pt_per_m_100))
    sh_room.finish(color=(1.0, 0.0, 0.0), width=1.5)
    sh_room.commit()
    # 6m linear pipe in blue (#0000FF) -> 6.00 m at 1:100
    sh_pipe = page.new_shape()
    sh_pipe.draw_line(pymupdf.Point(100, 400), pymupdf.Point(100 + 6.0 * pt_per_m_100, 400))
    sh_pipe.finish(color=(0.0, 0.0, 1.0), width=1.5)
    sh_pipe.commit()
    page.insert_text((900, 800), "SCALE 1:100", fontsize=12)
    doc.save(str(vec_pdf))
    doc.close()

    # Pass-1 Vector PDF Probe
    pdf_pr = json.loads(
        _run_py("skills/qto-takeoff-verifier/scripts/convert_dwg_to_dxf.py", ["--probe-pdf", str(vec_pdf)]).stdout
    )
    assert pdf_pr["status"] == "ok"
    assert pdf_pr["vector_qto_eligible_pages"] == 1
    assert "ISO A3" in pdf_pr["pages"][0]["sheet_size_guess"]
    assert "1:100" in pdf_pr["detected_scale_candidates_advisory_only"]
    assert "#FF0000" in pdf_pr["stroke_fill_colors_counts"]
    assert "#0000FF" in pdf_pr["stroke_fill_colors_counts"]

    # Zero-Assumption Calibration Gate: missing --scale and --cal-pt/--cal-real must exit 3
    _run_py(
        "skills/qto-takeoff-verifier/scripts/convert_dwg_to_dxf.py",
        ["--measure-pdf", str(vec_pdf)],
        expect_code=3,
    )

    # Pass-2 Nominal Scale 1:100 measurement
    m_scale = json.loads(
        _run_py(
            "skills/qto-takeoff-verifier/scripts/convert_dwg_to_dxf.py",
            ["--measure-pdf", str(vec_pdf), "--scale", "100", "--unit", "m"],
        ).stdout
    )
    assert m_scale["page_borders_excluded_count"] == 1
    assert abs(Decimal(m_scale["by_color"]["#FF0000"]["closed_area"]) - Decimal("50.0")) < Decimal("0.05")
    assert abs(Decimal(m_scale["by_color"]["#0000FF"]["open_linear_length"]) - Decimal("6.0")) < Decimal("0.05")

    # Pass-2 Two-Point Calibration mode (simulating Fit-to-Page exact calibration)
    m_cal = json.loads(
        _run_py(
            "skills/qto-takeoff-verifier/scripts/convert_dwg_to_dxf.py",
            ["--measure-pdf", str(vec_pdf), "--cal-pt", f"{6.0 * pt_per_m_100:.6f}", "--cal-real", "6.0", "--unit", "m"],
        ).stdout
    )
    assert abs(Decimal(m_cal["by_color"]["#FF0000"]["closed_area"]) - Decimal("50.0")) < Decimal("0.05")

    # 4. Combined DWG + Calibrated Vector PDF QTO Reconciliation inside reconcile_qto_vs_boq.py
    qto_cfg = tmp_path / "qto_dwg_and_pdf.json"
    qto_cfg.write_text(
        json.dumps({
            "contract_type": "LUMP_SUM",
            "tolerance_pct": "5.0",
            "dwg_backend": "custom",
            "dwg_files": [str(fake_dwg)],
            "pdf_files": [{"file": str(vec_pdf), "pages": [1], "scale_denominator": "100", "target_unit": "m"}],
            "mappings": [
                {
                    "master_boq_id": "BOQ-DWG-01",
                    "item_code": "A.01",
                    "description": "Room floor tiling from converted DWG",
                    "unit": "m2",
                    "boq_quantity": "50.00",
                    "source_type": "CAD_LAYER",
                    "layer": "A-ROOM",
                    "metric": "closed_area",
                },
                {
                    "master_boq_id": "BOQ-PDF-01",
                    "item_code": "S.01",
                    "description": "Slab area from calibrated Vector PDF",
                    "unit": "m2",
                    "boq_quantity": "40.00",
                    "source_type": "PDF_VECTOR_COLOR",
                    "stroke_color": "#FF0000",
                    "metric": "closed_area",
                },
                {
                    "master_boq_id": "BOQ-PDF-02",
                    "item_code": "M.01",
                    "description": "Pipe run from calibrated Vector PDF",
                    "unit": "m",
                    "boq_quantity": "6.00",
                    "source_type": "PDF_VECTOR_COLOR",
                    "stroke_color": "#0000FF",
                    "metric": "open_linear_length",
                },
            ],
        }),
        encoding="utf-8",
    )
    qto_out = tmp_path / "QTO_DWG_PDF.xlsx"
    qto_res = json.loads(
        _run_py(
            "skills/qto-takeoff-verifier/scripts/reconcile_qto_vs_boq.py",
            ["--config-json", str(qto_cfg), "--out", str(qto_out)],
            env=env_custom,
        ).stdout
    )
    assert qto_res["status"] == "ok"
    assert qto_res["items_checked"] == 3
    assert qto_res["variance_alerts_count"] == 1
    assert qto_res["variance_alerts"][0]["master_boq_id"] == "BOQ-PDF-01"
    assert qto_res["variance_alerts"][0]["status"] == "SIGNIFICANT_OVERRUN"

    # 5. Tender Graph probe & audit_tender_docs surface DWG + RVT notes transparently
    t_dir = tmp_path / "tender_dwg_rvt"
    t_dir.mkdir()
    (t_dir / "Plan.dwg").write_bytes(b"AC1032" + b"\x00" * 64)
    (t_dir / "Model.rvt").write_bytes(b"\xd0\xcf\x11\xe0" + b"\x00" * 64)
    pr_t = json.loads(_run_py("skills/tender-graph/scripts/probe_tender_structure.py", ["--input", str(t_dir)]).stdout)
    alerts_by_fmt = {a["format"]: a for a in pr_t["proprietary_binary_alerts"]}
    assert ".DWG" in alerts_by_fmt and alerts_by_fmt[".DWG"]["dwg_version_code"] == "AC1032"
    assert ".RVT" in alerts_by_fmt and "IFC" in alerts_by_fmt[".RVT"]["note"]

    aud_t = json.loads(_run_py("skills/tender-brief/scripts/audit_tender_docs.py", ["--input", str(t_dir)]).stdout)
    cats = {i["category"] for i in aud_t["inventory"]}
    assert "DWG_DRAWING" in cats and "BIM_RVT" in cats


def test_concept_inquiry_site_photos_empty_folders_and_hybrid_visual_pdf_guard(tmp_path: Path) -> None:
    import pymupdf
    from PIL import Image

    # Build a realistic concept-only fit-out inquiry folder (like 794-Wellmade):
    # - Empty inquiry folders (1-BOQ, 2-Drawings, 3-Specs, 4-Contract)
    # - Site photos (.heic + .jpg)
    # - Legacy .doc contract form
    # - Concept PDF with a hybrid visual floorplan slide (large raster image + overlay text labels)
    inq = tmp_path / "Concept_Fitout_Inquiry"
    for sub in ("1-BOQ", "2-Drawings", "3-Specs", "4-Contract", "5-Site Pictures"):
        (inq / sub).mkdir(parents=True)
    (inq / "5-Site Pictures" / "IMG_001.HEIC").write_bytes(b"\x00\x00\x00\x18ftypheic" + b"\x00" * 32)
    (inq / "5-Site Pictures" / "IMG_002.jpg").write_bytes(b"\xff\xd8\xff\xe0" + b"\x00" * 32)
    (inq / "Variation_Order_Form.doc").write_bytes(b"\xd0\xcf\x11\xe0" + b"\x00" * 64)

    img_p = tmp_path / "floorplan_raster.png"
    Image.new("RGB", (800, 600), color=(235, 232, 225)).save(img_p)
    cpt_pdf = inq / "CONCEPT_REV01.pdf"
    doc = pymupdf.open()
    page = doc.new_page(width=842, height=595)
    page.insert_image(pymupdf.Rect(50, 50, 790, 540), filename=str(img_p))
    # Insert overlay text labels + 3 decorative lines (< 60 vector primitives)
    page.insert_text((80, 90), "CONCEPT FLOORPLAN - KITCHEN 34 m2 - COUNTER 8 m2 - 15 SEATS - SAR", fontsize=12)
    page.insert_text((80, 120), "Note: Existing vacated restaurant requires strip-out before fit-out works.", fontsize=11)
    page.draw_rect(pymupdf.Rect(50, 50, 790, 540), color=(0.2, 0.2, 0.2), width=1.0)
    doc.save(str(cpt_pdf))
    doc.close()

    # 1. Pass-1 Probe detects site photos, empty folders, legacy .doc, hybrid visual PDF page & concept_or_no_boq_inquiry_detected
    pr = json.loads(_run_py("skills/tender-graph/scripts/probe_tender_structure.py", ["--input", str(inq)]).stdout)
    assert pr["site_photos_summary"]["total_photos"] == 2
    assert pr["site_photos_summary"]["by_extension"].get(".heic") == 1
    assert set(pr["empty_inquiry_folders"]) == {"1-BOQ", "2-Drawings", "3-Specs", "4-Contract"}
    assert pr["project_maturity_signals"]["concept_or_no_boq_inquiry_detected"] is True
    assert len(pr["legacy_office_docs"]) == 1
    assert pr["pdfs"]["CONCEPT_REV01.pdf"]["hybrid_visual_pages"] == [1]

    # 2. Audit Tender Docs classifies SITE_PHOTOS, LEGACY_OFFICE_DOC, and empty_inquiry_folders
    aud = json.loads(_run_py("skills/tender-brief/scripts/audit_tender_docs.py", ["--input", str(inq)]).stdout)
    aud_cats = {i["category"] for i in aud["inventory"]}
    assert "SITE_PHOTOS" in aud_cats
    assert "LEGACY_DOC" in aud_cats
    photo_inv = next(i for i in aud["inventory"] if i["category"] == "SITE_PHOTOS")
    assert photo_inv["total_photos"] == 2
    assert len(aud["empty_inquiry_folders"]) == 4

    # 3. Vector PDF CAD QTO probe refuses false-positive CAD eligibility on the hybrid raster slide!
    vec = json.loads(
        _run_py("skills/qto-takeoff-verifier/scripts/convert_dwg_to_dxf.py", ["--probe-pdf", str(cpt_pdf)]).stdout
    )
    assert vec["vector_qto_eligible_pages"] == 0
    assert vec["pages"][0]["hybrid_raster_drawing_detected"] is True
    assert vec["pages"][0]["vector_qto_eligible"] is False


def test_egypt_ifad_9_bug_regressions_and_pdf_to_xlsx_exporter(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    import types
    import pymupdf
    import qs_pdf_vision

    # Bug 2a: _detect_table_spacer_cols must drop TRAILING empty cols first (not leading cols!)
    spacer_tbl = [
        ["", "Code", "Desc", "Qty", "", ""],
        ["", "1", "Concrete", "50", "", ""],
    ]
    dropped = qs_pdf_vision._detect_table_spacer_cols(spacer_tbl, expected_cols=4)
    assert dropped == {4, 5}, f"Expected trailing spacer cols {{4, 5}}, got {dropped}"

    # EGM Blocker 1: _filter_nested_tables must NOT mutually annihilate tight <=3pt double-border tables
    t_outer = types.SimpleNamespace(bbox=(10.0, 10.0, 500.0, 400.0))
    t_inner = types.SimpleNamespace(bbox=(12.0, 12.0, 498.0, 398.0))
    t_dup = types.SimpleNamespace(bbox=(10.0, 10.0, 500.0, 400.0))
    kept_tables = qs_pdf_vision._filter_nested_tables([t_inner, t_outer, t_dup])
    assert len(kept_tables) == 1 and kept_tables[0] is t_outer

    # Bug 4a: Visual-reversed Arabic cell repair restores logical reading order ("ةناسرخ" -> "خرسانة")
    # while NEVER false-reversing valid logical Arabic prose containing "2م" or "كاملا"
    assert "خرسانة" in qs_pdf_vision._fix_visual_rtl_arabic_cell("ةيداع ةناسرخ")
    assert qs_pdf_vision._fix_visual_rtl_arabic_cell("3م") == "م3"
    assert qs_pdf_vision._fix_visual_rtl_arabic_cell("حفر بعمق 2م في تربة رملية") == "حفر بعمق 2م في تربة رملية"
    assert qs_pdf_vision._fix_visual_rtl_arabic_cell("شاملا وعزلا وكاملا") == "شاملا وعزلا وكاملا"
    assert qs_pdf_vision._normalize_item_code(".1") == "1."
    assert qs_pdf_vision._normalize_item_code("12 .") == "12."

    # Bug 4b: Broken Arabic font ToUnicode / orthographic impossibility detector
    # Word/LibreOffice Symbol/Wingdings bullets (U+F0B7) MUST NOT trigger false-positive font corruption!
    clean_diag = qs_pdf_vision._inspect_page_font_corruption(None, None, "بالمتر المكعب توريد وصب خرسانة عادية طبقاً للمواصفات", {})
    assert clean_diag["corrupted"] is False
    bullet_diag = qs_pdf_vision._inspect_page_font_corruption(None, None, "\uf0b7 Scope A \uf0b7 Scope B \uf0b7 Scope C", {})
    assert bullet_diag["corrupted"] is False
    corrupt_diag = qs_pdf_vision._inspect_page_font_corruption(
        None, None, "بىالمتر المكعىب حفىر ةى تربة ابقا للمةاصفات ةةرغ حارث", {}
    )
    assert corrupt_diag["corrupted"] is True
    assert corrupt_diag["arabic_ortho_anomalies"] >= 3

    # Bug 1, Bug 2b, Bug 3, Bug 4, Bug 8: Synthetic multi-row PDF BOQ with:
    # - Row 1: normal item with Qty
    # - Row 2: item with blank unit/qty (must be flushed when Row 3 arrives, NOT silently lost like Lot 1 Item 197!)
    # - Row 3: item with blank description cell + Qty (must NOT be silently dropped; flagged MISSING_PDF_DESCRIPTION)
    # - Row 4: stray amount with NO qty on an unpriced BOQ (must be flagged RATE_OR_AMOUNT_WITHOUT_QTY + SUSPECT_SHIFTED_AMOUNT_NO_QTY)
    pdf_p = tmp_path / "synthetic_boq_9bugs.pdf"
    doc = pymupdf.open()
    page = doc.new_page(width=620, height=500)
    xs = [30, 100, 170, 240, 310, 520, 580]  # 6 cols: Amt, Rate, Qty, Unit, Desc, Code
    ys = [40, 70, 105, 140, 175, 210]
    for y in ys:
        page.draw_line((xs[0], y), (xs[-1], y))
    for x in xs:
        page.draw_line((x, ys[0]), (x, ys[-1]))

    grid_rows = [
        ["Amount", "Rate", "Qty", "Unit", "Description", "Code"],
        ["", "", "500", "m3", "Excavation and concrete works", "1."],
        ["", "", "", "", "One gang 16A light switch (omitted unit and qty)", "2."],
        ["", "", "25", "No", "", "3."],
        ["28050", "", "", "m2", "Stray shifted amount with no qty", "4."],
    ]
    for r_i, r_vals in enumerate(grid_rows):
        for c_i, val in enumerate(r_vals):
            if val:
                page.insert_text((xs[c_i] + 4, ys[r_i] + 20), val, fontsize=9)
    doc.save(str(pdf_p))
    doc.close()

    pdf_schema = {
        "currency": "EGP",
        "columns": {"amount_idx": 0, "rate_idx": 1, "qty_idx": 2, "unit_idx": 3, "description_idx": 4, "code_idx": 5},
        "expected_cols": 6,
        "skip_col0_tokens": ["code", "amount"],
        "sections": [{"zone_name": "Lot_1", "start_page": 1, "end_page": 1, "default_discipline": "Civil"}],
    }
    schema_p = tmp_path / "pdf_schema.json"
    schema_p.write_text(json.dumps(pdf_schema), encoding="utf-8")

    rep = json.loads(
        _run_py("skills/qs-pdf/scripts/pdf_triage_and_crop.py", ["parse-boq", "--pdf", str(pdf_p), "--schema-json", str(schema_p)]).stdout
    )
    items = [r for r in rep["rows"] if r["row_kind"] in ("MEASURED_ITEM", "RATE_ONLY", "PROVISIONAL_SUM")]
    assert len(items) == 4, f"Expected all 4 items captured (zero silent drops), got {len(items)}: {items}"
    by_code = {r["item_code"]: r for r in items}
    assert by_code["1."]["quantity"] == "500"
    assert "MISSING_UNIT_AND_QTY_IN_PDF" in by_code["2."]["anomalies"]
    assert "MISSING_PDF_DESCRIPTION" in by_code["3."]["anomalies"]
    assert by_code["3."]["quantity"] == "25"
    assert "RATE_OR_AMOUNT_WITHOUT_QTY" in by_code["4."]["anomalies"]
    assert "SUSPECT_SHIFTED_AMOUNT_NO_QTY" in by_code["4."]["anomalies"]
    assert rep["boq_pricing_status"] == "UNPRICED_TENDER_BOQ"

    # Bug 5: triage_and_extract_pdf defaults to 300 DPI for scanned pages
    scan_pdf = tmp_path / "scanned_only.pdf"
    sdoc = pymupdf.open()
    sdoc.new_page(width=400, height=300)
    sdoc.save(str(scan_pdf))
    sdoc.close()
    triage_res = qs_pdf_vision.triage_and_extract_pdf(scan_pdf, crops_dir=tmp_path / "crops_300")
    assert triage_res.scanned_crops_for_llm_vision[0]["dpi"] == 300

    # Bug 8 + Bug 6: Export parsed PDF BOQ to clean Excel BOQ -> parse_boq_hierarchy MUST report UNPRICED_TENDER_BOQ
    # (not PRICED_COMPUTED!), capture exact 4 items (zero phantom TOTAL - rows), AND round-trip cleanly when priced!
    out_xlsx = tmp_path / "Clean_From_PDF.xlsx"
    exp_res = json.loads(
        _run_py(
            "skills/qs-pdf/scripts/export_pdf_boq_to_xlsx.py",
            ["--pdf", str(pdf_p), "--schema-json", str(schema_p), "--out", str(out_xlsx), "--currency", "EGP", "--unpriced"],
        ).stdout
    )
    assert exp_res["status"] == "ok"
    assert exp_res["formula_verification"]["status"] == "ok"
    assert exp_res["items_by_sheet"]["Lot_1"]["total_items"] == 4
    wb_schema_p = tmp_path / "wb_schema.json"
    wb_schema_p.write_text(json.dumps(exp_res["workbook_schema_contract"]), encoding="utf-8")
    boq_aud = json.loads(
        _run_py("skills/boq-packager/scripts/parse_boq_hierarchy.py", ["--boq", str(out_xlsx), "--schema-json", str(wb_schema_p)]).stdout
    )
    assert boq_aud["reconciliation_diagnostics"][0]["reconciliation_status"] == "UNPRICED_TENDER_BOQ"
    assert len(boq_aud["rows"]) == 4, f"Expected exact 4 items (no phantom TOTAL row), got {len(boq_aud['rows'])}"

    # Verify per-sheet row_semantics.subtotal_phrases filters TOTAL - Lot_1 even when data_end_row is omitted,
    # AND verify PROVISIONAL_SUM row_overrides round-trip cleanly through export_pdf_boq_to_xlsx -> parse_boq_hierarchy!
    wb_schema_no_end = json.loads(json.dumps(exp_res["workbook_schema_contract"]))
    wb_schema_no_end["sheets"][0].pop("data_end_row", None)
    wb_schema_no_end_p = tmp_path / "wb_schema_no_end.json"
    wb_schema_no_end_p.write_text(json.dumps(wb_schema_no_end), encoding="utf-8")
    boq_no_end = json.loads(
        _run_py("skills/boq-packager/scripts/parse_boq_hierarchy.py", ["--boq", str(out_xlsx), "--schema-json", str(wb_schema_no_end_p)]).stdout
    )
    assert len(boq_no_end["rows"]) == 4, f"Subtotal row leaked without data_end_row: {boq_no_end['rows']}"

    ps_parsed_p = tmp_path / "ps_parsed.json"
    ps_parsed_p.write_text(
        json.dumps({
            "currency": "EGP",
            "rows": [
                {
                    "sheet_name": "Lot_PS",
                    "row_kind": "PROVISIONAL_SUM",
                    "item_code": "PS-1",
                    "raw_description": "Statutory Utility Connection Allowance",
                    "unit": "L.S.",
                    "quantity": "1",
                    "rate": "50000",
                    "amount": "50000",
                    "discipline": "MEP",
                    "anomalies": [],
                }
            ],
        }),
        encoding="utf-8",
    )
    ps_xlsx = tmp_path / "PS_RoundTrip.xlsx"
    ps_exp = json.loads(
        _run_py("skills/qs-pdf/scripts/export_pdf_boq_to_xlsx.py", ["--parsed-json", str(ps_parsed_p), "--out", str(ps_xlsx), "--currency", "EGP"]).stdout
    )
    ps_schema_p = tmp_path / "ps_schema.json"
    ps_schema_p.write_text(json.dumps(ps_exp["workbook_schema_contract"]), encoding="utf-8")
    ps_rt = json.loads(
        _run_py("skills/boq-packager/scripts/parse_boq_hierarchy.py", ["--boq", str(ps_xlsx), "--schema-json", str(ps_schema_p)]).stdout
    )
    assert len(ps_rt["rows"]) == 1
    assert ps_rt["rows"][0]["row_kind"] == "PROVISIONAL_SUM"

    # Priced round-trip on exported Excel BOQ: fill rates (data_start_row=2) -> zero ZEROED_EXTENSION_ERROR & PRICED_COMPUTED
    priced_xlsx = tmp_path / "Clean_From_PDF_Priced.xlsx"
    wb_p = openpyxl.load_workbook(out_xlsx)
    ws_p = wb_p["Lot_1"]
    ws_p["E2"].value = 100.0  # Item 1 (qty 500 -> 50000)
    ws_p["E4"].value = 20.0   # Item 3 (qty 25 -> 500)
    wb_p.save(priced_xlsx)
    wb_p.close()
    boq_priced = json.loads(
        _run_py("skills/boq-packager/scripts/parse_boq_hierarchy.py", ["--boq", str(priced_xlsx), "--schema-json", str(wb_schema_p)]).stdout
    )
    assert boq_priced["reconciliation_diagnostics"][0]["reconciliation_status"] == "PRICED_COMPUTED"
    for prow in boq_priced["rows"]:
        assert "ZEROED_EXTENSION_ERROR" not in (prow.get("anomalies") or [])

    # Bug 3 Hub template check: isValidPricedBoqItem uses parseMeta(n), never stale n.metadata.*
    hub_tpl = (REPO_ROOT / "skills/tender-graph/assets/tender_map_template.html").read_text(encoding="utf-8")
    assert "function isValidPricedBoqItem(" in hub_tpl
    assert "parseMeta(n)" in hub_tpl
    assert "n.metadata." not in hub_tpl and "n.metadata ?" not in hub_tpl

    # Bug 7: commercial-closer settlement text must reflect exact entered OH&P markup (never hardcoded 8%)
    close_cfg_p = tmp_path / "close_145.json"
    close_cfg_p.write_text(
        json.dumps({
            "currency": "EGP",
            "duration_months": 6,
            "risk_contingency_pct": "2.5",
            "ohp_markup_pct": "14.5",
            "cashflow_terms": {
                "advance_payment_pct": "10.0",
                "retention_pct": "10.0",
                "payment_lag_months": 1,
                "annual_cost_of_capital_pct": "12.0",
            },
            "preliminaries": [
                {"code": "P-01", "description": "Site Supervision", "kind": "TIME_RELATED", "quantity": "6", "unit_rate": "5000.00"}
            ],
            "dry_cost_items": [
                {"master_boq_id": "M-1", "item_code": "1.", "description": "Concrete", "discipline": "Civil", "row_kind": "MEASURED_ITEM", "unit": "m3", "quantity": "100", "dry_unit_rate": "1000.00"}
            ],
        }),
        encoding="utf-8",
    )
    settle_xlsx = tmp_path / "Settlement_145.xlsx"
    _run_py("skills/commercial-closer/scripts/close_tender_and_writeback.py", ["--config-json", str(close_cfg_p), "--out-settlement", str(settle_xlsx)])
    wb_s = openpyxl.load_workbook(settle_xlsx, data_only=False)
    ohp_note = str(wb_s.worksheets[0]["C6"].value or "")
    wb_s.close()
    assert "14.5%" in ohp_note and "8%" not in ohp_note, f"Unexpected OH&P note: {ohp_note!r}"

    # Bug 9: PyMuPDF 2.x pin in pyproject.toml + runtime guard refuses find_tables() segfault path cleanly
    pyproject_txt = (REPO_ROOT / "pyproject.toml").read_text(encoding="utf-8")
    assert "pymupdf>=1.24.0,<2.0.0" in pyproject_txt
    fake_v2 = types.SimpleNamespace(__version__="2.0.1", open=lambda *a, **k: types.SimpleNamespace(close=lambda: None))
    assert qs_pdf_vision._is_pymupdf_v2(fake_v2) is True
    monkeypatch.setitem(sys.modules, "pdfplumber", None)
    monkeypatch.setattr(qs_pdf_vision, "_load_fitz", lambda: fake_v2)
    with pytest.raises(RuntimeError, match="INCOMPATIBLE_PYMUPDF_2X"):
        qs_pdf_vision.parse_pdf_boq_with_schema(pdf_p, pdf_schema)


def test_pdf_boq_heading_guard_total_strip_and_font_cmap_repair(tmp_path: Path) -> None:
    import pymupdf
    import qs_pdf_vision

    # 1. Unit tests for FontFile2 ToUnicode CMap repair helpers & Arabic ligature / digit preservation
    tu_sample = (
        b"3 beginbfchar\n<0012> <0020>\n<03C1> <0627>\n<03FB> <06440627>\nendbfchar\n"
        b"1 beginbfrange\n<0030> <0032> <0030>\nendbfrange\n"
        b"1 beginbfrange\n<0041> <0042> [<0041> <0042>]\nendbfrange\n"
    )
    parsed_tu = qs_pdf_vision._parse_pdf_tounicode_cmap(tu_sample)
    assert parsed_tu[0x0012] == " "
    assert parsed_tu[0x03C1] == "ا"
    assert parsed_tu[0x03FB] == "لا"
    assert parsed_tu[0x0031] == "1"
    assert parsed_tu[0x0042] == "B"

    # Arabic-Indic digits -> ASCII, Arabic decimal -> '.', Lam-Alef kept atomic in /ToUnicode, Farsi Yeh/Heh -> Arabic
    assert qs_pdf_vision._pick_best_unicode_for_gid([0x0665, 0x06F5]) == "5"
    assert qs_pdf_vision._pick_best_unicode_for_gid([0x066B]) == "."
    assert qs_pdf_vision._pick_best_unicode_for_gid([0xFEFB]) == "\ufefb"
    assert qs_pdf_vision._pick_best_unicode_for_gid([0x06BE, 0xFBAA, 0xFEEB]) == "ه"
    assert qs_pdf_vision._pick_best_unicode_for_gid([0x06CC, 0xFBFC]) == "ي"
    # Surrogates, NUL/C0 controls, and out-of-range codepoints must be rejected safely
    assert qs_pdf_vision._pick_best_unicode_for_gid([0x0000, 0xD800, 0xDFFF, 0x110000]) is None
    assert qs_pdf_vision._normalize_arabic_text("كاب\ufefbت ب\u0640المتر") == "كابلات بالمتر"

    # Concise _is_caps_banner rejects long >115-char ALL-CAPS spec continuations while accepting real short banners
    assert qs_pdf_vision._is_caps_banner("SECTION 03 - CONCRETE WORKS") is True
    assert qs_pdf_vision._is_caps_banner(
        "WITH TERMINATION UPVC CONDUIT CO-AXIAL CABLE RG6 TO ACHIEVE 75 OHM AT OUTLETS AND ALL NECESSARY ACCESSORIES TO FINISH WORKS COMPLETE AS SPECIFIED"
    ) is False

    # 2. End-to-end PDF BOQ regression for:
    #    - Issue 1: Long numbered sub-bullet continuation ("1 - Electric pump ... 2 - Diesel pump ...") and
    #               long ALL-CAPS spec continuation MUST merge into Item 1 and NEVER become parent_heading of Item 2!
    #    - Issue 2: Unquantified Lot/Grand Total summary row ("368 . Grand Total Inclusive of VAT") MUST be stripped
    #               even when caller omits subtotal_phrases from the schema!
    #    - Issue 3: --ocr-repair-json override path updates raw_description & full_inherited_description while
    #               preserving original text in unrepaired_raw_description & Excel Font_Repair_Audit tab!
    pdf_p = tmp_path / "heading_total_ocr_regression.pdf"
    doc = pymupdf.open()
    page = doc.new_page(width=640, height=620)
    xs = [25, 85, 145, 205, 265, 555, 615]  # Amt, Rate, Qty, Unit, Desc, Code
    ys = [30, 60, 125, 225, 315, 365, 415]
    for y in ys:
        page.draw_line((xs[0], y), (xs[-1], y))
    for x in xs:
        page.draw_line((x, ys[0]), (x, ys[-1]))

    long_pump_cont = (
        "1 - Electric fire pump 250 GPM at 8 bar 380V 50Hz UL/FM listed with OS&Y gate valve "
        "2 - Diesel fire pump 250 GPM at 8 bar complete with fuel tank and controller "
        "3 - Jockey pump 25 GPM complete with pressure switch and accessories"
    )
    long_caps_cont = (
        "WITH TERMINATION UPVC CONDUIT CO-AXIAL CABLE RG6 TO ACHIEVE 75 OHM AT OUTLETS AND ALL "
        "NECESSARY ACCESSORIES TO FINISH WORKS COMPLETE IN ACCORDANCE WITH SPECIFICATIONS"
    )
    grid = [
        ["Amount", "Rate", "Qty", "Unit", "Description", "Code"],
        ["", "", "1", "LS", "Fire fighting pump set factory assembled consisting of:", "1."],
        ["", "", "", "", long_pump_cont, ""],
        ["", "", "", "", long_caps_cont, ""],
        ["", "", "5", "No", "XLPE 3x10mm2 low voltage power cable corruped_glyph", "2."],
        ["", "", "", "", "368 . Grand Total Inclusive of VAT", ""],
    ]
    for r_i, r_vals in enumerate(grid):
        for c_i, val in enumerate(r_vals):
            if val:
                rect = pymupdf.Rect(xs[c_i] + 3, ys[r_i] + 3, xs[c_i + 1] - 3, ys[r_i + 1] - 3)
                page.insert_textbox(rect, val, fontsize=7.5)
    doc.save(str(pdf_p))
    doc.close()

    # Deliberately OMIT subtotal_phrases to prove universal summary-row stripping works out of the box!
    schema_p = tmp_path / "min_schema.json"
    schema_p.write_text(
        json.dumps({
            "currency": "EGP",
            "expected_cols": 6,
            "columns": {"amount_idx": 0, "rate_idx": 1, "qty_idx": 2, "unit_idx": 3, "description_idx": 4, "code_idx": 5},
            "skip_col0_tokens": ["code", "amount"],
            "sections": [{"zone_name": "Lot_2", "start_page": 1, "end_page": 1, "default_discipline": "MEP"}],
        }),
        encoding="utf-8",
    )
    ocr_p = tmp_path / "ocr_overrides.json"
    ocr_p.write_text(
        json.dumps({
            "items": {
                "Lot_2::2.": {"raw_description": "XLPE 3x10mm2 low voltage power cable repaired_text"}
            }
        }),
        encoding="utf-8",
    )

    rep = json.loads(
        _run_py(
            "skills/qs-pdf/scripts/pdf_triage_and_crop.py",
            ["parse-boq", "--pdf", str(pdf_p), "--schema-json", str(schema_p), "--ocr-repair-json", str(ocr_p)],
        ).stdout
    )
    items = [r for r in rep["rows"] if r["row_kind"] in ("MEASURED_ITEM", "RATE_ONLY", "PROVISIONAL_SUM")]
    assert len(items) == 2
    by_code = {r["item_code"]: r for r in items}

    # Issue 1: Item 1 absorbed both long continuations; Item 2 parent_heading is strictly "Lot_2" (never fire-pump text!)
    assert "Electric fire pump" in by_code["1."]["raw_description"]
    assert "UPVC CONDUIT" in by_code["1."]["raw_description"]
    assert by_code["2."]["parent_heading"] == "Lot_2"
    assert "Electric fire pump" not in by_code["2."]["full_inherited_description"]

    # Issue 2: Total line stripped cleanly from Item 2 even with no subtotal_phrases in schema
    assert "Grand Total" not in by_code["2."]["raw_description"]
    assert "368" not in by_code["2."]["raw_description"]

    # Issue 3: Repaired text stored in raw_description; original preserved in unrepaired_raw_description
    assert by_code["2."]["raw_description"] == "XLPE 3x10mm2 low voltage power cable repaired_text"
    assert "corruped_glyph" in by_code["2."]["unrepaired_raw_description"]
    assert by_code["2."]["font_repair_method"] == "ocr_override"
    assert rep["font_repair_summary"]["repaired"] is True
    assert rep["font_repair_summary"]["repaired_items_count"] == 1

    # Excel export stores repaired text in Lot_2 and preserves original raw text in Font_Repair_Audit tab
    exp_xlsx = tmp_path / "Repaired_BOQ.xlsx"
    exp_res = json.loads(
        _run_py(
            "skills/qs-pdf/scripts/export_pdf_boq_to_xlsx.py",
            ["--pdf", str(pdf_p), "--schema-json", str(schema_p), "--ocr-repair-json", str(ocr_p), "--out", str(exp_xlsx), "--currency", "EGP", "--unpriced"],
        ).stdout
    )
    assert exp_res["status"] == "ok"
    assert exp_res["font_repaired_items_count"] == 1
    wb_e = openpyxl.load_workbook(exp_xlsx, data_only=False)
    assert "Font_Repair_Audit" in wb_e.sheetnames
    assert "repaired_text" in str(wb_e["Lot_2"]["B3"].value)
    assert "corruped_glyph" in str(wb_e["Font_Repair_Audit"]["D2"].value)
    wb_e.close()


def test_pdf_repeated_column_header_classification_and_edge_guards(tmp_path: Path) -> None:
    import pymupdf
    import qs_pdf_vision

    # 1. Unit guards for _is_pdf_column_header_row:
    #    - Must recognize symbolic "#" / "№", bilingual multiline, and "(1) Item" / "Rate (15% VAT)" headers
    assert qs_pdf_vision._is_pdf_column_header_row(
        code_txt="#",
        desc_txt="Description of Works & Technical Specifications\nوصف الأعمال والمواصفات الفنية",
        unit_txt="Unit\nالوحدة",
        qty_txt="(4) Estimated Bill Quantity\nالكمية",
        rate_txt="Unit Rate (15% VAT)",
        amt_txt="Total (4x5)",
        row_sig=("#", "description", "unit", "qty", "rate", "total"),
        seen_header_sigs=set(),
        has_price_cols=True,
        has_emitted_item=False,
        eff_null_tokens=set(),
        dec_comma_mode="auto",
    ) is True

    #    - Must REJECT real BOQ items repeating status tokens ("Included | Included | Included")
    assert qs_pdf_vision._is_pdf_column_header_row(
        code_txt="",
        desc_txt="Testing and commissioning",
        unit_txt="LS",
        qty_txt="Included",
        rate_txt="Included",
        amt_txt="Included",
        row_sig=("testing and commissioning", "ls", "included"),
        seen_header_sigs=set(),
        has_price_cols=True,
        has_emitted_item=True,
        eff_null_tokens=set(),
        dec_comma_mode="auto",
    ) is False

    #    - Must REJECT Page-2 corrupted-OCR / unconfigured rate-only data item on a 6-col unpriced BOQ!
    assert qs_pdf_vision._is_pdf_column_header_row(
        code_txt="A",
        desc_txt="Supply and install gate valve",
        unit_txt="No",
        qty_txt="lOO",
        rate_txt="",
        amt_txt="",
        row_sig=("a", "supply and install gate valve", "no", "loo"),
        seen_header_sigs=set(),
        has_price_cols=True,
        has_emitted_item=True,
        eff_null_tokens=set(),
        dec_comma_mode="auto",
    ) is False

    #    - Must RECOGNIZE 4-col unpriced table header even after a row-0 Bill Title Banner (pre-data)
    assert qs_pdf_vision._is_pdf_column_header_row(
        code_txt="Item",
        desc_txt="Description",
        unit_txt="Unit",
        qty_txt="Quantity",
        rate_txt="",
        amt_txt="",
        row_sig=("item", "description", "unit", "quantity"),
        seen_header_sigs=set(),
        has_price_cols=False,
        has_emitted_item=False,
        eff_null_tokens=set(),
        dec_comma_mode="auto",
    ) is True

    # 2. Multi-page PDF BOQ with repeated headers on Page 1 & Page 2 (ZERO skip_col0_tokens):
    #    - Both headers classified as HEADER (non-item)
    #    - Cross-page continuation after Page 2 HEADER merges into Item 1
    #    - Page 2 corrupted-OCR item ("lOO") is NOT swallowed as HEADER (stays MEASURED_ITEM + UNREADABLE_PDF_QTY)
    #    - Real item with "Included | Included | Included" is NOT swallowed as HEADER
    mp_pdf = tmp_path / "multipage_repeated_headers.pdf"
    mp_doc = pymupdf.open()
    for p_rows in [
        [
            ["Amount", "Rate", "Qty", "Unit", "Description", "#"],
            ["", "", "120", "m3", "Excavation in ordinary soil to approved depth", "1."],
        ],
        [
            ["Amount", "Rate", "Qty", "Unit", "Description", "#"],
            ["", "", "", "", "including dewatering and disposal off site per specs", ""],
            ["", "", "45", "m2", "Lean concrete blinding C15 100mm thick", "2."],
            ["Included", "Included", "Included", "LS", "Testing and commissioning", "3."],
        ],
    ]:
        pg = mp_doc.new_page(width=620, height=420)
        xs_m = [25, 95, 165, 225, 285, 525, 595]
        ys_m = [30 + i * 48 for i in range(len(p_rows) + 1)]
        for y in ys_m:
            pg.draw_line((xs_m[0], y), (xs_m[-1], y))
        for x in xs_m:
            pg.draw_line((x, ys_m[0]), (x, ys_m[-1]))
        for ri, rv in enumerate(p_rows):
            for ci, val in enumerate(rv):
                if val:
                    pg.insert_textbox(pymupdf.Rect(xs_m[ci] + 3, ys_m[ri] + 4, xs_m[ci + 1] - 3, ys_m[ri + 1] - 4), val, fontsize=8)
    mp_doc.save(str(mp_pdf))
    mp_doc.close()

    mp_schema_p = tmp_path / "mp_schema_no_skip.json"
    mp_schema_p.write_text(
        json.dumps({
            "currency": "EGP",
            "expected_cols": 6,
            "columns": {"amount_idx": 0, "rate_idx": 1, "qty_idx": 2, "unit_idx": 3, "description_idx": 4, "code_idx": 5},
            "row_semantics": {"rate_only_tokens": ["included"]},
            "sections": [{"zone_name": "Bill_1", "start_page": 1, "end_page": 2, "default_discipline": "Civil"}],
        }),
        encoding="utf-8",
    )
    mp_rep = json.loads(
        _run_py("skills/qs-pdf/scripts/pdf_triage_and_crop.py", ["parse-boq", "--pdf", str(mp_pdf), "--schema-json", str(mp_schema_p)]).stdout
    )
    assert mp_rep["header_rows_count"] == 2
    assert mp_rep["measured_items_count"] == 2
    assert mp_rep["rate_only_count"] == 1
    assert mp_rep["pricing_ready"] is True
    assert mp_rep["unverified_qty_rows_count"] == 0
    mp_items = [r for r in mp_rep["rows"] if r["row_kind"] in ("MEASURED_ITEM", "RATE_ONLY")]
    assert len(mp_items) == 3
    assert "dewatering and disposal" in mp_items[0]["raw_description"]
    assert mp_items[1]["item_code"] == "2." and mp_items[1]["quantity"] == "45"
    assert mp_items[2]["item_code"] == "3." and mp_items[2]["row_kind"] == "RATE_ONLY"

    # Export to Excel must exclude HEADER rows cleanly (3 items only, zero circular formulas)
    mp_xlsx = tmp_path / "mp_clean.xlsx"
    mp_exp = json.loads(
        _run_py("skills/qs-pdf/scripts/export_pdf_boq_to_xlsx.py", ["--pdf", str(mp_pdf), "--schema-json", str(mp_schema_p), "--out", str(mp_xlsx), "--currency", "EGP", "--unpriced"]).stdout
    )
    assert mp_exp["items_by_sheet"]["Bill_1"]["total_items"] == 3

    # 3. Export guard: a parsed JSON with ONLY HEADER rows must fail cleanly (exit 3), never write circular =SUM(F2:F2)
    hdr_only_p = tmp_path / "hdr_only.json"
    hdr_only_p.write_text(
        json.dumps({"currency": "EGP", "rows": [{"sheet_name": "Bill_1", "row_kind": "HEADER", "item_code": "#", "raw_description": "Description"}]}),
        encoding="utf-8",
    )
    _run_py("skills/qs-pdf/scripts/export_pdf_boq_to_xlsx.py", ["--parsed-json", str(hdr_only_p), "--out", str(tmp_path / "hdr_only.xlsx")], expect_code=3)


def test_pdf_same_baseline_numeric_fragment_reconstruction_and_ambiguous_guard(tmp_path: Path):
    """Regression test: reconstruct unambiguous same-baseline RTL/decimal qty fragments from page geometry
    while recording raw fragments for provenance, and refuse ambiguous/non-numeric/spaced/stacked cells."""
    import pymupdf

    sys.path.insert(0, str(REPO_ROOT / "_shared"))
    from qs_pdf_vision import (
        _group_words_into_visual_bands,
        _reconstruct_numeric_visual_band,
        parse_pdf_boq_with_schema,
    )

    fs_map = {(1, 0): 11.04, (1, 1): 11.04, (1, 2): 11.04}

    # 1a. Direct unit geometry: RTL-ordered same-baseline integer fragments ['08', '12'] -> '1208'
    w_rtl_int = [
        (345.29, 95.99, 357.73, 108.30, "08", 1, 0, 0),
        (332.93, 95.99, 345.37, 108.30, "12", 1, 1, 0),
    ]
    bands_int = _group_words_into_visual_bands(w_rtl_int, fs_map)
    assert len(bands_int) == 1
    lines_int, meta_int = _reconstruct_numeric_visual_band(bands_int[0], fs_map, [])
    assert lines_int == ["1208"]
    assert meta_int is not None and meta_int["status"] == "RECONSTRUCTED_FROM_GEOMETRY"
    assert meta_int["raw_fragments"] == ["08", "12"]

    # 1b. Direct unit geometry: same-baseline decimal fragments ['75', '.', '75'] -> '75.75'
    w_dec = [
        (336.17, 660.07, 348.49, 672.38, "75", 1, 0, 0),
        (332.69, 660.07, 336.21, 672.38, ".", 1, 1, 0),
        (320.21, 660.07, 332.65, 672.38, "75", 1, 2, 0),
    ]
    bands_dec = _group_words_into_visual_bands(w_dec, fs_map)
    assert len(bands_dec) == 1
    lines_dec, meta_dec = _reconstruct_numeric_visual_band(bands_dec[0], fs_map, [])
    assert lines_dec == ["75.75"]
    assert meta_dec is not None and meta_dec["status"] == "RECONSTRUCTED_FROM_GEOMETRY"
    assert meta_dec["raw_fragments"] == ["75", ".", "75"]

    # 1c. Direct unit geometry: corrupted non-numeric fragment ['8', 'ذ'] -> NEVER guessed!
    w_ambig = [
        (343.97, 227.54, 350.17, 239.85, "8", 1, 0, 0),
        (340.13, 227.54, 343.92, 239.85, "ذ", 1, 1, 0),
    ]
    bands_ambig = _group_words_into_visual_bands(w_ambig, fs_map)
    assert len(bands_ambig) == 1
    lines_ambig, meta_ambig = _reconstruct_numeric_visual_band(bands_ambig[0], fs_map, [])
    assert lines_ambig == ["ذ8"]
    assert meta_ambig is not None and meta_ambig["status"] == "AMBIGUOUS_FRAGMENTS"
    assert meta_ambig["reconstructed"] is None
    assert meta_ambig["raw_fragments"] == ["8", "ذ"]

    # 1d. Direct unit geometry: spaced-apart numbers on same baseline ('12' and '34') -> NEVER concatenated into '1234'
    w_spaced = [
        (310.0, 100.0, 322.0, 112.0, "12", 1, 0, 0),
        (340.0, 100.0, 352.0, 112.0, "34", 1, 1, 0),
    ]
    bands_spaced = _group_words_into_visual_bands(w_spaced, fs_map)
    lines_spaced, meta_spaced = _reconstruct_numeric_visual_band(bands_spaced[0], fs_map, [])
    assert len(lines_spaced) == 2
    assert meta_spaced is not None and meta_spaced["reconstructed"] is None

    # 2. End-to-end real PDF with same-baseline split qty cells, corrupted non-numeric qty, spaced qty & vertically stacked qty
    pdf_path = tmp_path / "split_qty_geometry.pdf"
    doc = pymupdf.open()
    pg = doc.new_page(width=620, height=460)
    xs = [25, 95, 165, 235, 295, 535, 595]
    ys = [30, 68, 120, 172, 224, 276, 336]
    for y in ys:
        pg.draw_line((xs[0], y), (xs[-1], y))
    for x in xs:
        pg.draw_line((x, ys[0]), (x, ys[-1]))

    # Header row
    for ci, lbl in enumerate(["Amount", "Rate", "Qty", "Unit", "Description", "Item"]):
        pg.insert_text((xs[ci] + 6, ys[0] + 22), lbl, fontsize=9)

    def _put_row_base(ri: int, code: str, desc: str, unit: str):
        pg.insert_text((xs[5] + 6, ys[ri] + 24), code, fontsize=9)
        pg.insert_text((xs[4] + 6, ys[ri] + 24), desc, fontsize=9)
        pg.insert_text((xs[3] + 6, ys[ri] + 24), unit, fontsize=9)

    # Row 1 (Item 70): draw '08' right then '12' touching immediately left on same y-baseline -> '1208'
    _put_row_base(1, "70.", "Ceramic floor tiles 10mm thick", "m2")
    y1 = ys[1] + 24
    w12 = pymupdf.get_text_length("12", fontname="helv", fontsize=9)
    pg.insert_text((xs[2] + 18 + w12, y1), "08", fontname="helv", fontsize=9)
    pg.insert_text((xs[2] + 18, y1), "12", fontname="helv", fontsize=9)

    # Row 2 (Item 9): draw '75' right, '.' middle, '75' left on same y-baseline -> '75.75'
    _put_row_base(2, "9.", "Boundary wall concrete columns", "lm")
    y2 = ys[2] + 24
    w75 = pymupdf.get_text_length("75", fontname="helv", fontsize=9)
    wdot = pymupdf.get_text_length(".", fontname="helv", fontsize=9)
    pg.insert_text((xs[2] + 14 + w75 + wdot, y2), "75", fontname="helv", fontsize=9)
    pg.insert_text((xs[2] + 14 + w75, y2), ".", fontname="helv", fontsize=9)
    pg.insert_text((xs[2] + 14, y2), "75", fontname="helv", fontsize=9)

    # Row 3 (Item 225): draw '8' right and letter 'Z' touching left -> ambiguous, NEVER guessed!
    _put_row_base(3, "225.", "Addressable manual call point", "No")
    y3 = ys[3] + 24
    wz = pymupdf.get_text_length("Z", fontname="helv", fontsize=9)
    pg.insert_text((xs[2] + 20 + wz, y3), "8", fontname="helv", fontsize=9)
    pg.insert_text((xs[2] + 20, y3), "Z", fontname="helv", fontsize=9)

    # Row 4 (Item 226): spaced-apart side-by-side numbers '12' and '34' WITH a wrapped 2-line description ->
    # MUST NOT be split by can_split into 2 phantom BOQ items!
    pg.insert_text((xs[5] + 6, ys[4] + 20), "226.", fontsize=9)
    pg.insert_text((xs[4] + 6, ys[4] + 18), "Spaced side-by-side ambiguous qty", fontsize=9)
    pg.insert_text((xs[4] + 6, ys[4] + 34), "wrapped second line of description", fontsize=9)
    pg.insert_text((xs[3] + 6, ys[4] + 20), "No", fontsize=9)
    y4 = ys[4] + 20
    pg.insert_text((xs[2] + 8, y4), "12", fontname="helv", fontsize=9)
    pg.insert_text((xs[2] + 44, y4), "34", fontname="helv", fontsize=9)

    # Row 5 (Item 227): truly stacked vertical multi-line qty ('100' above '200') -> stays MULTILINE_CELL_UNVERIFIED
    _put_row_base(5, "227.", "Stacked vertical ambiguous qty", "m2")
    pg.insert_text((xs[2] + 16, ys[5] + 20), "100", fontname="helv", fontsize=9)
    pg.insert_text((xs[2] + 16, ys[5] + 40), "200", fontname="helv", fontsize=9)

    # Add a Page 2 verifying: priced currency ("SAR 1,250.00"), space-thousands ("165 315,00"), header with digits
    # ("Unit Rate (15% VAT)"), and touching corrupted traps ("1E5", "50KIT", "12.34,56") with an image logo block!
    pg2 = doc.new_page(width=620, height=460)
    # Insert a tiny 4x4 PNG banner above the table so block 0 in rawdict is an image block (tests zero index drift!)
    pix_logo = pymupdf.Pixmap(pymupdf.csRGB, pymupdf.IRect(0, 0, 4, 4), False)
    pix_logo.clear_with(200)
    pg2.insert_image(pymupdf.Rect(25, 8, 85, 22), pixmap=pix_logo)
    ys2 = [34, 72, 118, 164, 210, 256]
    for y in ys2:
        pg2.draw_line((xs[0], y), (xs[-1], y))
    for x in xs:
        pg2.draw_line((x, ys2[0]), (x, ys2[-1]))
    for ci, lbl in enumerate(["Total (4x5)", "Rate (15% VAT)", "Qty", "Unit", "Description", "Item"]):
        pg2.insert_text((xs[ci] + 4, ys2[0] + 22), lbl, fontname="helv", fontsize=7.5)
    # Row 1: Priced item with currency prefix & space-thousands
    pg2.insert_text((xs[5] + 6, ys2[1] + 22), "301.", fontname="helv", fontsize=9)
    pg2.insert_text((xs[4] + 6, ys2[1] + 22), "Structural concrete C35", fontname="helv", fontsize=9)
    pg2.insert_text((xs[3] + 6, ys2[1] + 22), "m3", fontname="helv", fontsize=9)
    pg2.insert_text((xs[2] + 8, ys2[1] + 22), "1 250", fontname="helv", fontsize=9)
    pg2.insert_text((xs[1] + 4, ys2[1] + 22), "SAR 100.00", fontname="helv", fontsize=8)
    pg2.insert_text((xs[0] + 4, ys2[1] + 22), "SAR 125,000.00", fontname="helv", fontsize=7.5)
    # Row 2: Touching RTL-split scientific-notation trap ['5', 'E', '1'] -> MUST be rejected (NOT 1E+5)
    pg2.insert_text((xs[5] + 6, ys2[2] + 22), "302.", fontname="helv", fontsize=9)
    pg2.insert_text((xs[4] + 6, ys2[2] + 22), "Corrupted sci-notation qty", fontname="helv", fontsize=9)
    pg2.insert_text((xs[3] + 6, ys2[2] + 22), "No", fontname="helv", fontsize=9)
    w_1 = pymupdf.get_text_length("1", fontname="helv", fontsize=9)
    w_e = pymupdf.get_text_length("E", fontname="helv", fontsize=9)
    pg2.insert_text((xs[2] + 16 + w_1 + w_e, ys2[2] + 22), "5", fontname="helv", fontsize=9)
    pg2.insert_text((xs[2] + 16 + w_1, ys2[2] + 22), "E", fontname="helv", fontsize=9)
    pg2.insert_text((xs[2] + 16, ys2[2] + 22), "1", fontname="helv", fontsize=9)
    # Row 3: Touching RTL-split unit-suffix trap ['KIT', '50'] -> MUST be rejected (NOT 50)
    pg2.insert_text((xs[5] + 6, ys2[3] + 22), "303.", fontname="helv", fontsize=9)
    pg2.insert_text((xs[4] + 6, ys2[3] + 22), "Corrupted suffix qty", fontname="helv", fontsize=9)
    pg2.insert_text((xs[3] + 6, ys2[3] + 22), "No", fontname="helv", fontsize=9)
    w_50 = pymupdf.get_text_length("50", fontname="helv", fontsize=9)
    pg2.insert_text((xs[2] + 14 + w_50, ys2[3] + 22), "KIT", fontname="helv", fontsize=9)
    pg2.insert_text((xs[2] + 14, ys2[3] + 22), "50", fontname="helv", fontsize=9)
    # Row 4: Touching RTL-split mixed punctuation trap ['56', ',', '34', '.', '12'] -> MUST be rejected (NOT 1234.56)
    pg2.insert_text((xs[5] + 6, ys2[4] + 22), "304.", fontname="helv", fontsize=9)
    pg2.insert_text((xs[4] + 6, ys2[4] + 22), "Corrupted mixed punct qty", fontname="helv", fontsize=9)
    pg2.insert_text((xs[3] + 6, ys2[4] + 22), "m2", fontname="helv", fontsize=9)
    toks_304 = ("12", ".", "34", ",", "56")
    xs_304 = []
    cur_x = xs[2] + 10
    for tok in toks_304:
        xs_304.append((cur_x, tok))
        cur_x += pymupdf.get_text_length(tok, fontname="helv", fontsize=9)
    for px, tok in reversed(xs_304):
        pg2.insert_text((px, ys2[4] + 22), tok, fontname="helv", fontsize=9)

    doc.save(str(pdf_path))
    doc.close()

    schema = {
        "currency": "SAR",
        "expected_cols": 6,
        "columns": {"amount_idx": 0, "rate_idx": 1, "qty_idx": 2, "unit_idx": 3, "description_idx": 4, "code_idx": 5},
        "sections": [{"zone_name": "Bill_1", "start_page": 1, "end_page": 2}],
    }
    res = parse_pdf_boq_with_schema(pdf_path, schema)
    by_code = {r.item_code: r for r in res.rows if r.row_kind == "MEASURED_ITEM"}

    assert by_code["70."].quantity == "1208"
    assert by_code["70."].anomalies == []
    assert by_code["70."].raw_qty_fragments == ["08", "12"]

    assert by_code["9."].quantity == "75.75"
    assert by_code["9."].anomalies == []
    assert by_code["9."].raw_qty_fragments == ["75", ".", "75"]

    assert by_code["225."].quantity is None
    assert "UNREADABLE_PDF_QTY" in by_code["225."].anomalies
    assert "UNVERIFIED_PDF_QTY" in by_code["225."].anomalies
    assert by_code["225."].raw_qty_fragments == ["8", "Z"]

    # Item 226 had a wrapped 2-line description + same-baseline '12   34' -> MUST NOT split into 2 items!
    item_226_rows = [r for r in res.rows if r.item_code == "226."]
    assert len(item_226_rows) == 1
    assert by_code["226."].quantity is None
    assert "MULTILINE_CELL_UNVERIFIED" in by_code["226."].anomalies

    assert by_code["227."].quantity is None
    assert "MULTILINE_CELL_UNVERIFIED" in by_code["227."].anomalies

    # Page 2 priced item with currency + space-thousands + header with digits must parse cleanly!
    assert by_code["301."].quantity == "1250"
    assert by_code["301."].rate == "100.00"
    assert by_code["301."].amount == "125000.00"
    assert by_code["301."].anomalies == []

    # Corrupted touching traps MUST be rejected (never silently parsed by to_decimal!)
    for bad_code in ("302.", "303.", "304."):
        assert by_code[bad_code].quantity is None
        assert "UNREADABLE_PDF_QTY" in by_code[bad_code].anomalies
        assert "UNVERIFIED_PDF_QTY" in by_code[bad_code].anomalies

    rep = res.to_dict()
    assert rep["header_rows_count"] == 2
    assert rep["reconstructed_qty_rows_count"] == 2
    assert rep["unverified_qty_rows_count"] == 6
    assert rep["pricing_ready"] is False


def test_pdf_arabic_glyph_gap_joining_relative_to_font_size_and_provenance():
    """Regression test: font-size-relative Arabic glyph-gap joining across line_no splits and out-of-order
    RTL fragments, with italic explicit-space protection and mixed Arabic+English BiDi preservation."""
    sys.path.insert(0, str(REPO_ROOT / "_shared"))
    from qs_pdf_vision import _group_words_into_visual_bands, _join_visual_band_text

    # 1. Cross-line_no split 'أصول ال صن اعة' (Lot 1 item 330 exact coordinates, size=11.04) -> 'أصول الصناعة'
    fs_11 = {(52, 5): 11.04, (52, 6): 11.04, (52, 7): 11.04}
    w_330 = [
        (519.43, 686.73, 524.41, 699.04, "و", 52, 5, 0),
        (495.29, 686.73, 516.26, 699.04, "أصول", 52, 5, 1),
        (487.15, 686.73, 492.17, 699.04, "ال", 52, 5, 2),
        (475.63, 686.73, 487.14, 699.04, "صن", 52, 6, 0),
        (462.43, 686.73, 475.57, 699.04, "اعة", 52, 7, 0),
    ]
    sp_330 = [(516.31, 686.73, 519.38, 699.04), (492.17, 686.73, 495.24, 699.04)]
    b_330 = _group_words_into_visual_bands(w_330, fs_11)
    assert len(b_330) == 1
    txt_330, joined_330 = _join_visual_band_text(b_330[0], fs_11, sp_330, apply_arabic_gap_join=True)
    raw_330, _ = _join_visual_band_text(b_330[0], fs_11, sp_330, apply_arabic_gap_join=False)
    assert txt_330 == "و أصول الصناعة"
    assert joined_330 is True
    assert raw_330 == "و أصول ال صن اعة"  # Unrepaired raw text preserved for unrepaired_raw_description

    # 2. Cross-line_no + intra-line split 'على أن تقدم ع ينة للاعتماد' (Lot 2 item 240 exact coords) -> 'عينة'
    fs_240 = {(17, 0): 11.04, (17, 1): 11.04}
    w_240 = [
        (660.64, 227.90, 675.36, 240.21, "على", 17, 0, 0),
        (649.02, 227.90, 657.39, 240.21, "أن", 17, 0, 1),
        (631.40, 227.90, 645.76, 240.21, "تقدم", 17, 0, 2),
        (622.18, 227.90, 628.15, 240.21, "ع", 17, 0, 3),
        (616.18, 227.90, 622.17, 240.21, "ين", 17, 1, 0),
        (611.35, 227.90, 615.93, 240.21, "ة", 17, 1, 1),
        (579.48, 227.90, 608.07, 240.21, "للاعتماد", 17, 1, 2),
    ]
    sp_240 = [(628.29, 227.90, 631.35, 240.21), (608.24, 227.90, 611.31, 240.21)]
    b_240 = _group_words_into_visual_bands(w_240, fs_240)
    assert len(b_240) == 1
    txt_240, joined_240 = _join_visual_band_text(b_240[0], fs_240, sp_240, apply_arabic_gap_join=True)
    assert txt_240 == "على أن تقدم عينة للاعتماد"
    assert joined_240 is True

    # 3. Out-of-stream-order RTL fragments ('الب', 'ش', 'د', 'ي', 'ن', 'مل') reassembled by visual X -> 'البند يشمل'
    fs_ooo = {(1, i): 11.04 for i in range(6)}
    w_ooo = [
        (500.0, 100.0, 512.0, 112.0, "الب", 1, 0, 0),
        (476.0, 100.0, 483.0, 112.0, "ش", 1, 1, 0),
        (492.0, 100.0, 496.0, 112.0, "د", 1, 2, 0),
        (483.1, 100.0, 488.8, 112.0, "ي", 1, 3, 0),
        (496.05, 100.0, 499.95, 112.0, "ن", 1, 4, 0),
        (466.0, 100.0, 475.95, 112.0, "مل", 1, 5, 0),
    ]
    sp_ooo = [(488.9, 100.0, 491.95, 112.0)]
    b_ooo = _group_words_into_visual_bands(w_ooo, fs_ooo)
    txt_ooo, joined_ooo = _join_visual_band_text(b_ooo[0], fs_ooo, sp_ooo, apply_arabic_gap_join=True)
    assert txt_ooo == "البند يشمل"
    assert joined_ooo is True

    # 4. Mixed Arabic + English line preserves LTR English phrase order ('1M RJ45 CAT6A LSZH')
    fs_mix = {(14, 2): 11.04, (14, 4): 11.04}
    w_mix = [
        (582.06, 176.87, 596.70, 189.18, "كابل", 14, 2, 0),
        (560.61, 176.87, 579.18, 189.18, "باتش", 14, 2, 1),
        (551.38, 176.87, 557.58, 189.18, "1", 14, 2, 2),
        (536.13, 176.87, 548.49, 189.18, "متر", 14, 4, 0),
        (417.55, 177.02, 433.49, 189.24, "1M", 14, 4, 1),
        (436.25, 177.02, 460.78, 189.24, "RJ45", 14, 4, 2),
        (463.39, 177.02, 500.03, 189.24, "CAT6A", 14, 4, 3),
        (502.85, 177.02, 532.19, 189.24, "LSZH", 14, 4, 4),
    ]
    b_mix = _group_words_into_visual_bands(w_mix, fs_mix)
    txt_mix, _ = _join_visual_band_text(b_mix[0], fs_mix, [], apply_arabic_gap_join=True)
    assert txt_mix == "كابل باتش 1 متر 1M RJ45 CAT6A LSZH"

    # 5. Italic sheared words with overlapping bboxes (-0.96pt) + explicit space glyph MUST NOT be glued
    fs_it = {(2, 2): 9.96}
    w_it = [
        (663.66, 780.0, 683.16, 791.0, "وحدة", 2, 2, 0),
        (640.99, 780.0, 664.62, 791.0, "صحية", 2, 2, 1),
    ]
    sp_it = [(660.92, 780.0, 667.39, 791.0)]
    b_it = _group_words_into_visual_bands(w_it, fs_it)
    txt_it, joined_it = _join_visual_band_text(b_it[0], fs_it, sp_it, apply_arabic_gap_join=True)
    assert txt_it == "وحدة صحية"
    assert joined_it is False

    # 6. Font-size scaling: 2.5pt gap joins at 24pt font (0.104*fs <= 0.14*fs) but stays separate at 10pt (0.25*fs > 0.14*fs)
    w_scale = [
        (202.5, 100.0, 220.0, 124.0, "ال", 1, 0, 0),
        (170.0, 100.0, 200.0, 124.0, "صناعة", 1, 1, 0),
    ]
    b_big = _group_words_into_visual_bands(w_scale, {(1, 0): 24.0, (1, 1): 24.0})
    txt_big, joined_big = _join_visual_band_text(b_big[0], {(1, 0): 24.0, (1, 1): 24.0}, [], apply_arabic_gap_join=True)
    assert txt_big == "الصناعة" and joined_big is True

    b_small = _group_words_into_visual_bands(w_scale, {(1, 0): 10.0, (1, 1): 10.0})
    txt_small, joined_small = _join_visual_band_text(b_small[0], {(1, 0): 10.0, (1, 1): 10.0}, [], apply_arabic_gap_join=True)
    assert txt_small == "ال صناعة" and joined_small is False

    # 7. LTR-dominant English sentence with an isolated Arabic word MUST stay in LTR order
    w_en_ar = [
        (40.0, 100.0, 80.0, 112.0, "Project:", 1, 0, 0),
        (84.0, 100.0, 130.0, 112.0, "Al-Salam", 1, 0, 1),
        (134.0, 100.0, 162.0, 112.0, "(برج)", 1, 0, 2),
        (166.0, 100.0, 172.0, 112.0, "-", 1, 0, 3),
        (176.0, 100.0, 210.0, 112.0, "Phase", 1, 0, 4),
        (214.0, 100.0, 222.0, 112.0, "2", 1, 0, 5),
    ]
    b_en_ar = _group_words_into_visual_bands(w_en_ar, {(1, 0): 11.0})
    txt_en_ar, _ = _join_visual_band_text(b_en_ar[0], {(1, 0): 11.0}, [], apply_arabic_gap_join=True)
    assert txt_en_ar == "Project: Al-Salam (برج) - Phase 2"

    # 8. Mixed Arabic + engineering expressions ('@', '=', balanced parens, consecutive punctuation)
    w_eng = [
        (500.0, 100.0, 535.0, 112.0, "مضخة", 1, 0, 0),
        (465.0, 100.0, 496.0, 112.0, "حريق", 1, 0, 1),
        (360.0, 100.0, 380.0, 112.0, "250", 1, 0, 2),
        (384.0, 100.0, 412.0, 112.0, "GPM", 1, 0, 3),
        (416.0, 100.0, 424.0, 112.0, "@", 1, 0, 4),
        (428.0, 100.0, 436.0, 112.0, "8", 1, 0, 5),
        (440.0, 100.0, 460.0, 112.0, "bar", 1, 0, 6),
    ]
    b_eng = _group_words_into_visual_bands(w_eng, {(1, 0): 11.0})
    txt_eng, _ = _join_visual_band_text(b_eng[0], {(1, 0): 11.0}, [], apply_arabic_gap_join=True)
    assert txt_eng == "مضخة حريق 250 GPM @ 8 bar"

    w_br = [
        (500.0, 100.0, 530.0, 112.0, "لوحة", 1, 0, 0),
        (350.0, 100.0, 380.0, 112.0, "IP65", 1, 0, 1),
        (384.0, 100.0, 388.0, 112.0, ",", 1, 0, 2),
        (392.0, 100.0, 396.0, 112.0, "(", 1, 0, 3),
        (400.0, 100.0, 416.0, 112.0, "UL", 1, 0, 4),
        (420.0, 100.0, 424.0, 112.0, "/", 1, 0, 5),
        (428.0, 100.0, 446.0, 112.0, "FM", 1, 0, 6),
        (450.0, 100.0, 454.0, 112.0, ")", 1, 0, 7),
    ]
    b_br = _group_words_into_visual_bands(w_br, {(1, 0): 11.0})
    txt_br, _ = _join_visual_band_text(b_br[0], {(1, 0): 11.0}, [], apply_arabic_gap_join=True)
    assert txt_br == "لوحة IP65 , ( UL / FM )"
