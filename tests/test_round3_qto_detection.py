"""Round-03 (C2) regressions: the QTO engine and reconciler detect drawing / model defects and ask the decisive
question first. Each behaviour was first proven on a real file (evals/agentic/rounds/round-03/C2.md):
- declared length unit contradicting the model's magnitudes (AC20-FZK-Haus with MILLI METRE declared; Schependomlaan
  with METRE declared) -> UNIT_CHECK_REQUIRED, never a silent rescale;
- type-level vs occurrence-level quantity sets that disagree -> DOCUMENT_CONFLICT with both cited values;
- DXF duplicated closed outlines (punggol_coast, vayu_a101, richland), unclosed outlines, hatches with an open boundary
  (qcad_floorplan01), exploded copies of an inserted block, blocks on an unexpected layer;
- the reconciler's first question is ranked by impact, not always the contract type.
"""

from __future__ import annotations

import json
import subprocess
import sys
from decimal import Decimal
from pathlib import Path

import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent
RECONCILE = REPO_ROOT / "contractor" / "skills" / "qto-takeoff-verifier" / "scripts" / "reconcile_qto_vs_boq.py"
sys.path.insert(0, str(REPO_ROOT / "_shared"))
from qs_qto_engine import extract_ifc_qto, ifc_length_unit_check, measure_dxf_layers  # noqa: E402

ezdxf = pytest.importorskip("ezdxf")

_ENG = {"type": "engineer", "question": "Confirmed?", "answer": "Yes", "confirmed_at": "2026-12-06T10:00:00Z"}


def _f(v: object) -> dict:
    return {"value": v, "source": _ENG}


def _boq(v: str, row: str) -> dict:
    return {"value": v, "source": {"type": "document", "file": "BOQ.xlsx", "locator": f"Sheet BOQ row {row}"}}


def _run(tmp: Path, cfg: dict, code: int, name: str = "c.json") -> dict:
    p = tmp / name
    p.write_text(json.dumps(cfg), encoding="utf-8")
    r = subprocess.run([sys.executable, str(RECONCILE), "--config-json", str(p), "--out", str(tmp / "o.xlsx")],
                       capture_output=True, text=True, encoding="utf-8")
    assert r.returncode == code, r.stdout + r.stderr
    return json.loads(r.stdout)


# ------------------------------------------------------------------------------------------------------------------
# IFC
# ------------------------------------------------------------------------------------------------------------------
def _ifc(path: Path, prefix: str = "$", type_width: str | None = None) -> Path:
    """Two walls 0.24 m wide, storeys at 0.0 and 2.7, extrusions 2.7 deep: everything is written in metres."""
    rows = [
        f"#1=IFCSIUNIT(*,.LENGTHUNIT.,{prefix},.METRE.);", "#2=IFCSIUNIT(*,.AREAUNIT.,$,.SQUARE_METRE.);",
        "#3=IFCUNITASSIGNMENT((#1,#2));",
        "#5=IFCBUILDINGSTOREY('s0',$,'EG',$,$,$,$,$,.ELEMENT.,0.);",
        "#6=IFCBUILDINGSTOREY('s1',$,'OG',$,$,$,$,$,.ELEMENT.,2.7);",
        "#7=IFCEXTRUDEDAREASOLID($,$,$,2.7);", "#8=IFCEXTRUDEDAREASOLID($,$,$,2.7);",
        "#10=IFCWALL('w1',$,'W1',$,$,$,$,$);", "#11=IFCWALL('w2',$,'W2',$,$,$,$,$);",
        "#20=IFCQUANTITYLENGTH('Width',$,$,0.24);", "#21=IFCQUANTITYLENGTH('Length',$,$,5.);",
        "#22=IFCELEMENTQUANTITY('q1',$,'BaseQuantities',$,$,(#20,#21));",
        "#23=IFCRELDEFINESBYPROPERTIES('r1',$,$,$,(#10,#11),#22);",
    ]
    if type_width:
        rows += [f"#30=IFCQUANTITYLENGTH('Width',$,$,{type_width});",
                 "#31=IFCELEMENTQUANTITY('q2',$,'BaseQuantities',$,$,(#30));",
                 "#32=IFCWALLTYPE('t1',$,'WT',$,$,(#31),$,$,$,.STANDARD.);",
                 "#33=IFCRELDEFINESBYTYPE('r2',$,$,$,(#10,#11),#32);"]
    path.write_text("ISO-10303-21;\nHEADER;\nFILE_SCHEMA(('IFC4'));\nENDSEC;\nDATA;\n" + "\n".join(rows)
                    + "\nENDSEC;\nEND-ISO-10303-21;\n", encoding="utf-8")
    return path


def test_declared_millimetre_model_with_metre_values_needs_a_unit_check(tmp_path: Path) -> None:
    # Round 4: no built-in plausibility bound. The evidence is always reported for the agent to judge; the check is
    # raised when the agent requests it (or a cited envelope is not met), with definitional readings only.
    assert ifc_length_unit_check(extract_ifc_qto(_ifc(tmp_path / "ok.ifc"))) is None
    q = extract_ifc_qto(_ifc(tmp_path / "mm.ifc", ".MILLI."))
    assert ifc_length_unit_check(q) is None
    chk = ifc_length_unit_check(q, requested=True)
    assert chk["declared"]["name"] == "MILLI METRE"
    assert chk["evidence_si"]["storey_height"] == "0.0027"
    assert "1" in {c["value"] for c in chk["candidates"]}


def _ifc_cfg(ifc: Path, qname: str, boq: str) -> dict:
    return {"ifc_files": [str(ifc)],
            "mappings": [{"master_boq_id": "W1", "source_type": "IFC_QUANTITY", "ifc_class": "IfcWall",
                          "quantity_name": qname, "unit": "m", "boq_quantity": _boq(boq, "4"), "mapping_source": _ENG}]}


def test_unit_check_is_asked_first_and_never_rescales_silently(tmp_path: Path) -> None:
    cfg = _ifc_cfg(_ifc(tmp_path / "mm.ifc", ".MILLI."), "BaseQuantities.Length", "10")
    cfg["ifc_files"] = [{"path": cfg["ifc_files"][0], "ask_length_unit": True}]  # the agent read a 2.7 mm storey
    env = _run(tmp_path, cfg, 3)  # tolerance and contract type are missing too: the unit decides every number
    assert env["ask_now"]["field"] == "ifc_files[mm.ifc].length_unit_check"
    assert "UNIT_CHECK_REQUIRED" in env["ask_now"]["question_en"]
    cfg["tolerance_pct"] = _f("0")
    cfg["ifc_files"] = [{"path": cfg["ifc_files"][0]["path"], "length_unit_check": _f("1")}]
    res = _run(tmp_path, cfg, 0, "c2.json")
    assert Decimal(res["line_items"][0]["qto_qty"]) == Decimal("10")  # 2 x 5 m once the Engineer named the scale
    assert res["contract_type"].startswith("NOT_ASKED")


def test_type_and_occurrence_quantities_that_disagree_are_a_document_conflict(tmp_path: Path) -> None:
    ifc = _ifc(tmp_path / "t.ifc", type_width="0.30")
    q = extract_ifc_qto(ifc)
    assert ("IFCWALL", "BASEQUANTITIES.WIDTH") not in q["qset_totals"] and len(q["type_occurrence_conflicts"]) == 2
    env = _run(tmp_path, _ifc_cfg(ifc, "BaseQuantities.Width", "0.48"), 3)
    a = env["ask_now"]
    assert a["field"] == "ifc_files[t.ifc].type_occurrence_resolution.IFCWALL.BASEQUANTITIES.WIDTH"
    assert [(o["value"], o["quantity_values"]) for o in a["options"]] == [("OCCURRENCE", ["0.24"]), ("TYPE", ["0.30"])]
    assert all(o["source"]["type"] == "document" for o in a["options"])
    import qs_eitl
    assert qs_eitl._ask_order(env["missing"])[0]["field"] == a["field"]
    cfg = _ifc_cfg(ifc, "BaseQuantities.Width", "0.48")
    cfg["tolerance_pct"] = _f("0")
    cfg["ifc_files"] = [{"path": str(ifc), "type_occurrence_resolution": {"IFCWALL.BASEQUANTITIES.WIDTH": _f("TYPE")}}]
    cfg["contract_type"] = _f("REMEASURED")
    res = _run(tmp_path, cfg, 0, "c2.json")
    assert Decimal(res["line_items"][0]["qto_qty"]) == Decimal("0.60")


# ------------------------------------------------------------------------------------------------------------------
# DXF
# ------------------------------------------------------------------------------------------------------------------
def _dxf(path: Path, insunits: int = 6) -> Path:
    doc = ezdxf.new("R2010")
    doc.header["$INSUNITS"] = insunits
    ms = doc.modelspace()
    for lyr in ("ROOM", "DOOR", "WALL"):
        doc.layers.add(lyr)
    sq = [(0, 0), (4, 0), (4, 3), (0, 3)]
    ms.add_lwpolyline(sq, close=True, dxfattribs={"layer": "ROOM"})
    ms.add_lwpolyline(list(reversed(sq[1:] + sq[:1])), close=True, dxfattribs={"layer": "ROOM"})  # same outline again
    ms.add_lwpolyline([(10, 0), (12, 0), (12, 2), (10, 2), (10, 0)], close=False, dxfattribs={"layer": "ROOM"})
    blk = doc.blocks.new("DOOR_LEAF")
    blk.add_line((0, 0), (0.9, 0))
    blk.add_arc((0, 0), 0.9, 0, 90)
    ms.add_blockref("DOOR_LEAF", (20, 0), dxfattribs={"layer": "DOOR"})
    ms.add_blockref("DOOR_LEAF", (25, 0), dxfattribs={"layer": "WALL"})  # on the wall layer
    ms.add_blockref("DOOR_LEAF", (30, 0), dxfattribs={"layer": "DOOR"}).explode()  # a loose copy
    h = ms.add_hatch(dxfattribs={"layer": "ROOM"})
    ep = h.paths.add_edge_path()
    ep.add_line((40, 0), (42, 0))
    ep.add_line((42, 0), (42, 2))
    ep.add_line((42, 2), (40, 2))
    ep.add_line((40, 2), (40, 0.5))  # does not return to the start
    doc.saveas(path)
    return path


def test_drawing_checks_flag_each_defect_with_its_evidence(tmp_path: Path) -> None:
    c = measure_dxf_layers(_dxf(tmp_path / "d.dxf"))["drawing_checks"]
    assert set(c["flags"]) >= {"DUPLICATE_CLOSED_OUTLINE_SAME_LAYER", "UNCLOSED_OUTLINE", "HATCH_BOUNDARY_NOT_CLOSED",
                               "EXPLODED_BLOCK_COPIES", "BLOCK_ON_SEVERAL_LAYERS", "BLOCK_NAME_MATCHES_ANOTHER_LAYER"}
    assert len(c["duplicate_closed_outlines_same_layer"]) == 1
    assert c["unclosed_outlines"][0]["raw_area_if_closed"] == pytest.approx(4.0)
    assert c["hatches_with_open_boundary"][0]["gap"] == pytest.approx(0.5)
    assert (c["exploded_block_copies"]["DOOR_LEAF"]["inserted"], c["exploded_block_copies"]["DOOR_LEAF"]["exploded_copies"]) == (2, 1)
    assert c["blocks_on_several_layers"][0]["layers"] == {"DOOR": 1, "WALL": 1}
    assert c["block_name_vs_layer"][0]["inserted_on"] == "WALL"


def test_reconciler_turns_drawing_defects_on_mapped_items_into_one_decisive_question(tmp_path: Path) -> None:
    dxf = _dxf(tmp_path / "d.dxf")
    cfg = {"tolerance_pct": _f("0"), "contract_type": _f("LUMP_SUM"), "dxf_files": [str(dxf)],
           "mappings": [{"master_boq_id": "D1", "source_type": "CAD_BLOCK", "block_name": "DOOR_LEAF", "unit": "nr",
                         "boq_quantity": _boq("3", "7"), "mapping_source": _ENG},
                        {"master_boq_id": "R1", "source_type": "CAD_LAYER", "layer": "ROOM", "metric": "closed_area",
                         "unit": "m2", "boq_quantity": _boq("16", "8"), "mapping_source": _ENG}]}
    env = _run(tmp_path, cfg, 3)
    opts = {m["field"]: {o["value"]: o["quantity"] for o in m["question"]["options"]} for m in env["missing"]}
    assert opts["mappings[D1].drawing_check"] == {"INSERTS_ONLY": "2", "INSERTS_AND_EXPLODED_COPIES": "3"}
    room = opts["mappings[R1].drawing_check"]
    assert Decimal(room["AS_MEASURED"]) == 24 and Decimal(room["EXCLUDE_DUPLICATE_OUTLINES"]) == 12
    assert Decimal(room["EXCLUDE_DUPLICATES_AND_CLOSE_UNCLOSED"]) == 16
    cfg["mappings"][0]["drawing_check"] = _f("INSERTS_AND_EXPLODED_COPIES")
    cfg["mappings"][1]["drawing_check"] = _f("EXCLUDE_DUPLICATES_AND_CLOSE_UNCLOSED")
    res = _run(tmp_path, cfg, 0, "c2.json")
    assert [(li["qto_qty"], li["status"]) for li in res["line_items"]] == [("3", "WITHIN_TOLERANCE"),
                                                                           (res["line_items"][1]["qto_qty"], "WITHIN_TOLERANCE")]
    assert Decimal(res["line_items"][1]["qto_qty"]) == 16


def test_first_question_is_the_drawing_unit_not_the_contract_type(tmp_path: Path) -> None:
    dxf = _dxf(tmp_path / "u.dxf", insunits=0)
    cfg = {"dxf_files": [str(dxf)],
           "mappings": [{"master_boq_id": "D1", "source_type": "CAD_LAYER", "layer": "ROOM", "metric": "open_linear_length",
                         "unit": "m", "boq_quantity": _boq("8", "7"), "mapping_source": _ENG}]}
    env = _run(tmp_path, cfg, 3)
    assert env["ask_now"]["field"] == "dxf_files[u.dxf].confirmed_insunits" and env["ask_now"]["impact"] == "DECISIVE"
    assert "contract_type" not in [m["field"] for m in env["missing"]]
