"""Strict-rule regressions for the tender graph (agentic round 02, B2).

No default, no silent pick, no similarity decision:
  * revision diffs never pair look-alike BOQ items by order: equal candidates become AMBIGUOUS_MATCH,
  * lexical BOQ -> spec links are CANDIDATE_LINK proposals that never clear the orphan list,
  * ingest contract rules state their edge type; skipped files are disclosed,
  * a unitless DXF yields no metric quantity (raw drawing units only) and is flagged,
  * BIM nodes carry set-qualified SI quantities and no primary pick among several.
"""
from __future__ import annotations

import json
import subprocess
import sys
from decimal import Decimal
from pathlib import Path

import ezdxf
import openpyxl

from qs_graph_db import GraphNode, TenderGraphDB, parse_dxf_drawing, stream_parse_ifc
from test_qto_real_world_regressions import _ifc

REPO_ROOT = Path(__file__).resolve().parent.parent
INGEST = REPO_ROOT / "contractor/skills/tender-graph/scripts/ingest_tender.py"
QUERY = REPO_ROOT / "contractor/skills/tender-graph/scripts/query_graph.py"
RENDER = REPO_ROOT / "contractor/skills/tender-graph/scripts/render_tender_map.py"


def _boq(code: str, desc: str, qty: str, pkg: str = "") -> GraphNode:
    return GraphNode(node_id=f"B:{code}:{desc}:{qty}", node_type="BOQ_ITEM", title=f"{code}: {desc}", body=desc,
                     zone_or_building="Bill 1", quantity=qty, unit="m3", package_code=pkg, source_file="BOQ.xlsx",
                     source_locator=f"Bill 1!{code}", metadata={"item_code": code, "raw_description": desc,
                                                                "parent_heading": "Concrete"})


def test_revision_diff_reports_equal_candidates_instead_of_pairing_by_order(tmp_path: Path) -> None:
    db = TenderGraphDB(tmp_path / "g.db")
    r0 = [_boq("1.1", "Concrete grade C30 in footings", "10"), _boq("1.2", "Concrete grade C30 in footings", "20")]
    db.diff_and_prepare_boq_revision("REV-00", r0, [])
    db.upsert_nodes(r0)
    # REV-01: codes removed and one quantity changed: two old items match the new one equally.
    r1 = [_boq("", "Concrete grade C30 in footings", "25")]
    stats = db.diff_and_prepare_boq_revision("REV-01", r1, ["BOQ.xlsx"])
    assert stats["ambiguous_matches"] == 1 and stats["modified"] == 0 and stats["deleted"] == 0
    assert r1[0].change_status == "AMBIGUOUS_MATCH"
    assert sorted(r1[0].metadata["ambiguous_match_candidates"]) == sorted(n.node_id for n in r0)
    kinds = [r["diff_kind"] for r in db.conn.execute("SELECT diff_kind FROM revision_diffs").fetchall()]
    assert kinds == ["AMBIGUOUS_MATCH"]
    db.close()


def test_revision_diff_still_pairs_unique_renumbered_items(tmp_path: Path) -> None:
    db = TenderGraphDB(tmp_path / "g.db")
    r0 = [_boq("1.1", "Formwork to footings", "40"), _boq("1.2", "Rebar to footings", "3")]
    db.diff_and_prepare_boq_revision("REV-00", r0, [])
    db.upsert_nodes(r0)
    r1 = [_boq("1.2", "Formwork to footings", "40"), _boq("1.3", "Rebar to footings", "4")]
    stats = db.diff_and_prepare_boq_revision("REV-01", r1, ["BOQ.xlsx"])
    assert stats == {"added": 0, "modified": 1, "deleted": 0, "stale_packages": 0, "ambiguous_matches": 0}
    assert r1[0].node_id == r0[0].node_id and r1[1].node_id == r0[1].node_id
    db.close()


def _tender(tmp_path: Path) -> Path:
    t = tmp_path / "tender"
    (t / "_tool_output").mkdir(parents=True)
    (t / "_tool_output" / "old.xlsx").write_bytes(b"x")
    (t / "notes.txt").write_text("not a tender format", encoding="utf-8")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bill 1"
    ws.append(["Item", "Description", "Unit", "Qty", "Rate", "Amount"])
    ws.append(["1.1", "Waterproofing membrane to basement walls", "m2", 120, None, None])
    wb.save(t / "BOQ.xlsx")
    doc = ezdxf.new("R2010")
    doc.header["$INSUNITS"] = 0
    doc.modelspace().add_lwpolyline([(0, 0), (4, 0), (4, 3), (0, 3)], close=True, dxfattribs={"layer": "WP"})
    doc.modelspace().add_text("Waterproofing membrane to basement walls", dxfattribs={"layer": "NOTES"})
    doc.saveas(t / "WP-01.dxf")
    return t


def _contract(**extra: object) -> dict:
    cols = {"code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6}
    c = {"excel_schemas": {"BOQ.xlsx": {"sheets": [{"sheet_name": "Bill 1", "sheet_role": "BOQ_BILL",
                                                     "default_discipline": "Civil", "data_start_row": 2,
                                                     "columns": cols}]}}}
    c.update(extra)
    return c


def _ingest(tmp_path: Path, contract: dict, name: str) -> subprocess.CompletedProcess[str]:
    cpath = tmp_path / f"{name}.json"
    cpath.write_text(json.dumps(contract), encoding="utf-8")
    tender = tmp_path / "tender" if (tmp_path / "tender").exists() else _tender(tmp_path)
    return subprocess.run([sys.executable, str(INGEST), "--input", str(tender),
                           "--schema-json", str(cpath), "--db", str(tmp_path / f"{name}.db"), "--json"],
                          capture_output=True, text=True, encoding="utf-8")


def test_ingest_discloses_exclusions_flags_unitless_dxf_and_keeps_lexical_links_as_proposals(tmp_path: Path) -> None:
    r = _ingest(tmp_path, _contract(), "plain")
    assert r.returncode == 0, r.stderr
    out = json.loads(r.stdout)
    excluded = {e["path"]: e["reason"] for e in out["excluded_paths"]}
    assert any(p.endswith("old.xlsx") for p in excluded) and "notes.txt" in excluded
    assert out["candidate_linker"]["run"] is False
    assert any(f["flag"] == "DXF_DRAWING_UNIT_NOT_STATED" for f in out["eitl_action_flags"])

    linker = {"rare_term_max_corpus_share": "0.9", "query_terms": 1, "min_token_chars": 5, "max_targets_per_node": None}
    r2 = _ingest(tmp_path, _contract(candidate_linker=linker), "linked")
    assert r2.returncode == 0, r2.stderr
    out2 = json.loads(r2.stdout)
    assert out2["candidate_linker"]["candidate_links_proposed"] >= 1
    db = TenderGraphDB(tmp_path / "linked.db")
    kinds = {r["edge_type"] for r in db.conn.execute("SELECT edge_type FROM edges").fetchall()}
    orphans = db.find_orphan_boq_items()
    db.close()
    assert "CANDIDATE_LINK" in kinds and "SPECIFIES" not in kinds and "DRAWN_ON" not in kinds
    assert len(orphans) == 1  # a proposal never clears the orphan list

    q = subprocess.run([sys.executable, str(QUERY), "--db", str(tmp_path / "linked.db"), "--orphans", "--limit", "0"],
                       capture_output=True, text=True, encoding="utf-8")
    qo = json.loads(q.stdout)
    assert qo["orphan_boq_items_total"] == 1 and qo["orphan_boq_items"] == []
    rm = subprocess.run([sys.executable, str(RENDER), "--db", str(tmp_path / "linked.db"), "--out",
                         str(tmp_path / "m.html"), "--max-nodes", "2", "--json"], capture_output=True, text=True,
                        encoding="utf-8")
    rmo = json.loads(rm.stdout)
    assert rmo["nodes_rendered"] == 2 and rmo["nodes_omitted"] == rmo["nodes_total"] - 2 > 0


def test_ingest_rules_must_state_their_edge_type(tmp_path: Path) -> None:
    bad = _contract(cross_reference_rules=[{"boq_regex": "(membrane)", "target_id_template": "SPEC:{match_upper}"}])
    r = _ingest(tmp_path, bad, "bad")
    assert r.returncode == 2 and "edge_type" in r.stderr
    bad2 = _contract(explicit_edges=[{"source_id": "a", "target_id": "b", "edge_type": "SPECIFIES"}])
    r2 = _ingest(tmp_path, bad2, "bad2")
    assert r2.returncode == 2 and "confidence_mode" in r2.stderr
    half = _contract(candidate_linker={"query_terms": 1})
    r3 = _ingest(tmp_path, half, "half")
    assert r3.returncode == 2 and "rare_term_max_corpus_share" in r3.stderr


def test_unitless_dxf_has_no_metric_quantity(tmp_path: Path) -> None:
    p = tmp_path / "u.dxf"
    doc = ezdxf.new("R2010")
    doc.header["$INSUNITS"] = 0
    doc.modelspace().add_line((0, 0), (2500, 0), dxfattribs={"layer": "W"})
    doc.saveas(p)
    meta = parse_dxf_drawing(p, discipline="Arch", drawing_code="A-1")[0][0].metadata
    assert meta["unit_scale_to_meters"] is None
    assert meta["layer_qto_summary"]["W"]["open_linear_length"] is None
    assert Decimal(meta["layer_qto_summary"]["W"]["raw_open_linear_length"]) == Decimal("2500")


def test_bim_nodes_carry_set_qualified_si_quantities_and_no_primary_pick(tmp_path: Path) -> None:
    nodes = {n.metadata["guid"]: n for n in stream_parse_ifc(_ifc(tmp_path / "mm.ifc"))}
    w1 = nodes["w1"]
    q = w1.metadata["quantities"]
    assert Decimal(q["BaseQuantities.Length"]["value"]) == Decimal("5")  # 5000 mm -> 5 m
    assert Decimal(q["BaseQuantities.Height"]["value"]) == Decimal("2.8")
    assert Decimal(q["VendorQuantities.Height"]["value"]) == Decimal("3")  # no last-wins overwrite
    assert Decimal(q["BaseQuantities.GrossSideArea"]["value"]) == Decimal("10.5")  # type-level set
    assert Decimal(q["BaseQuantities.NetVolume"]["value"]) == Decimal("2.8")  # occurrence overrides type
    assert w1.quantity is None and w1.metadata["primary_quantity"] is None
    win = nodes["x1"]
    assert win.quantity == "1.8" and win.unit == "m2"  # a single quantity is unambiguous


def test_bim_quantity_without_stated_unit_type_is_not_indexed(tmp_path: Path) -> None:
    path = _ifc(tmp_path / "nolen.ifc")
    path.write_text(path.read_text(encoding="utf-8").replace("#4=IFCUNITASSIGNMENT((#1,#2,#3));", "#4=IFCUNITASSIGNMENT((#2,#3));"))
    w1 = {n.metadata["guid"]: n for n in stream_parse_ifc(path)}["w1"]
    assert "BaseQuantities.Length" not in w1.metadata["quantities"]
    assert w1.metadata["quantities_without_stated_unit"]["BaseQuantities.Length"] == "LENGTHUNIT"


def test_completeness_audit_inventories_legacy_xls_and_discloses_every_skipped_file(tmp_path: Path) -> None:
    import shutil

    import pytest

    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        pytest.skip("LibreOffice is needed to write a legacy .xls fixture")
    src = tmp_path / "src"
    src.mkdir()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bill"
    ws.append(["No", "Description", "Unit", "Qty"])
    ws.append([1, "Excavation", "m3", 10])
    wb.save(src / "Legacy_BOQ.xlsx")
    pack = tmp_path / "pack"
    pack.mkdir()
    subprocess.run([soffice, "--headless", "--convert-to", "xls", "--outdir", str(pack), str(src / "Legacy_BOQ.xlsx")],
                   capture_output=True, text=True, timeout=180, check=True)
    (pack / "Programme.xml").write_text("<Project/>", encoding="utf-8")
    (pack / "notes.txt").write_text("site visit notes", encoding="utf-8")
    (pack / "_old").mkdir()
    (pack / "_old" / "superseded.pdf").write_bytes(b"%PDF-1.4")
    audit = REPO_ROOT / "contractor/skills/tender-brief/scripts/audit_tender_docs.py"
    r = subprocess.run([sys.executable, str(audit), "--input", str(pack)], capture_output=True, text=True, encoding="utf-8", check=True)
    out = json.loads(r.stdout)
    inv = {i["file"]: i for i in out["inventory"]}
    assert inv["Legacy_BOQ.xls"]["category"] == "BOQ_SPREADSHEET"
    assert inv["Programme.xml"]["category"] == "XML"
    excluded = {e["path"]: e["reason"] for e in out["excluded_paths"]}
    assert "notes.txt" in excluded and "not audited" in excluded["notes.txt"]
    assert str(Path("_old") / "superseded.pdf") in excluded
