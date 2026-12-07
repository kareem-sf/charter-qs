"""CAD / BIM quantity regressions distilled from real IFC and DXF files (agentic round 01, A2).

Each tiny synthetic fixture reproduces a defect found by grading CharterQS against IfcOpenShell and an
independent ezdxf measurement script on public models and drawings:
  * IFC lengths in a millimetre project were summed raw but labelled metres (1000x error),
  * identically named quantities in two quantity sets silently overwrote each other,
  * type-level quantity sets (IfcRelDefinesByType) and IFC4 definition sets were ignored,
  * geometry-only IFC classes produced 0 and a false "-100 % underrun",
  * R12 POLYLINE, ELLIPSE, SPLINE and HATCH entities were never measured; MINSERT arrays undercounted,
  * corrupt DXF files crashed the probe and ingestion, and mislabelled $INSUNITS went unnoticed,
  * a truncated XER was analysed as if complete.
"""
from __future__ import annotations

import json
import math
import subprocess
import sys
from decimal import Decimal
from pathlib import Path

import ezdxf
import pytest

from qs_qto_engine import (
    dxf_unit_plausibility,
    extract_ifc_qto,
    ifc_unit_plausibility,
    measure_dxf_layers,
    normalize_bim_node_quantities,
    read_ifc_project_units,
    summarize_ifc_qto,
)
from qs_schedule_engine import parse_xer_file

REPO_ROOT = Path(__file__).resolve().parent.parent
RECONCILE = REPO_ROOT / "contractor/skills/qto-takeoff-verifier/scripts/reconcile_qto_vs_boq.py"
PROBE = REPO_ROOT / "contractor/skills/tender-graph/scripts/probe_tender_structure.py"
INGEST = REPO_ROOT / "contractor/skills/tender-graph/scripts/ingest_tender.py"


def _ifc(path: Path, length_prefix: str = ".MILLI.") -> Path:
    """IFC2X3 millimetre model: 2 walls with BaseQuantities + a vendor set reusing 'Height' with other values,
    a wall type carrying a type-level quantity set, a slab with a per-quantity metre override, and 3 geometry-only
    beams. One window carries a quantity, the other does not (partial coverage)."""
    rows = [
        f"#1=IFCSIUNIT(*,.LENGTHUNIT.,{length_prefix},.METRE.);",
        "#2=IFCSIUNIT(*,.AREAUNIT.,$,.SQUARE_METRE.);",
        "#3=IFCSIUNIT(*,.VOLUMEUNIT.,$,.CUBIC_METRE.);",
        "#4=IFCUNITASSIGNMENT((#1,#2,#3));",
        "#9=IFCSIUNIT(*,.LENGTHUNIT.,$,.METRE.);",
        "#10=IFCWALL('w1',$,'Wall 1',$,$,$,$,$);",
        "#11=IFCWALLSTANDARDCASE('w2',$,'Wall 2',$,$,$,$,$);",
        "#12=IFCSLAB('s1',$,'Slab',$,$,$,$,$,$);",
        "#13=IFCBEAM('b1',$,'B',$,$,$,$,$);", "#14=IFCBEAM('b2',$,'B',$,$,$,$,$);", "#15=IFCBEAM('b3',$,'B',$,$,$,$,$);",
        "#16=IFCWINDOW('x1',$,'Win',$,$,$,$,$,$,$);", "#17=IFCWINDOW('x2',$,'Win',$,$,$,$,$,$,$);",
        # occurrence BaseQuantities on both walls: Length 5000 mm and 3000 mm, Height 2800 mm
        "#20=IFCQUANTITYLENGTH('Length',$,$,5000.);", "#21=IFCQUANTITYLENGTH('Height',$,$,2800.);",
        "#22=IFCQUANTITYVOLUME('NetVolume',$,$,2.8);",
        "#23=IFCELEMENTQUANTITY('q1',$,'BaseQuantities',$,$,(#20,#21,#22));",
        "#24=IFCQUANTITYLENGTH('Length',$,$,3000.);", "#25=IFCQUANTITYVOLUME('NetVolume',$,$,1.7);",
        "#26=IFCELEMENTQUANTITY('q2',$,'BaseQuantities',$,$,(#24,#21,#25));",
        "#27=IFCRELDEFINESBYPROPERTIES('r1',$,$,$,(#10),#23);",
        "#28=IFCRELDEFINESBYPROPERTIES('r2',$,$,$,(#11),#26);",
        # vendor set: same name 'Height', different value -> ambiguous unqualified 'Height'
        "#30=IFCQUANTITYLENGTH('Height',$,$,3000.);",
        "#31=IFCELEMENTQUANTITY('q3',$,'VendorQuantities',$,$,(#30));",
        "#32=IFCRELDEFINESBYPROPERTIES('r3',$,$,$,(#10,#11),#31);",
        # type-level quantities: GrossSideArea from the type; the occurrence wins for NetVolume
        "#40=IFCQUANTITYAREA('GrossSideArea',$,$,10.5);", "#41=IFCQUANTITYVOLUME('NetVolume',$,$,99.);",
        "#42=IFCELEMENTQUANTITY('q4',$,'BaseQuantities',$,$,(#40,#41));",
        "#43=IFCWALLTYPE('t1',$,'WT',$,$,(#42),$,$,$,.STANDARD.);",
        "#44=IFCRELDEFINESBYTYPE('r4',$,$,$,(#10,#11),#43);",
        # slab: per-quantity unit override in metres, attached through an IFC4-style definition set
        "#50=IFCQUANTITYLENGTH('Perimeter',$,#9,40.);", "#51=IFCQUANTITYAREA('NetArea',$,$,100.);",
        "#52=IFCELEMENTQUANTITY('q5',$,'BaseQuantities',$,$,(#50,#51));",
        "#53=IFCELEMENTQUANTITY('q6',$,'Extra',$,$,(#51));",
        "#54=IFCRELDEFINESBYPROPERTIES('r5',$,$,$,(#12),(#52,#53));",
        # one of two windows carries an area
        "#60=IFCQUANTITYAREA('Area',$,$,1.8);", "#61=IFCELEMENTQUANTITY('q7',$,'BaseQuantities',$,$,(#60));",
        "#62=IFCRELDEFINESBYPROPERTIES('r6',$,$,$,(#16),#61);",
    ]
    path.write_text(
        "ISO-10303-21;\nHEADER;\nFILE_DESCRIPTION((''),'2;1');\nFILE_NAME('t','',(''),(''),'','','');\n"
        "FILE_SCHEMA(('IFC2X3'));\nENDSEC;\nDATA;\n" + "\n".join(rows) + "\nENDSEC;\nEND-ISO-10303-21;\n",
        encoding="utf-8",
    )
    return path


def test_ifc_quantities_are_converted_to_si_from_the_models_own_units(tmp_path: Path) -> None:
    q = extract_ifc_qto(_ifc(tmp_path / "mm.ifc"))
    assert q["schema"] == "IFC2X3"
    assert Decimal(q["units"]["LENGTHUNIT"]["scale_to_si"]) == Decimal("0.001")
    assert q["qset_totals"][("IFCWALL", "BASEQUANTITIES.LENGTH")] == Decimal("5.000")       # not 5000 "m"
    assert q["totals"][("IFCWALLSTANDARDCASE", "LENGTH")] == Decimal("3.000")
    assert q["qset_totals"][("IFCSLAB", "BASEQUANTITIES.PERIMETER")] == Decimal("40")      # per-quantity unit wins
    assert q["element_counts"] == {"IFCWALL": 1, "IFCWALLSTANDARDCASE": 1, "IFCSLAB": 1, "IFCBEAM": 3, "IFCWINDOW": 2}
    assert read_ifc_project_units(tmp_path / "mm.ifc")["LENGTHUNIT"]["name"] == "MILLI METRE"


def test_duplicate_quantity_names_are_ambiguous_but_set_qualified_totals_survive(tmp_path: Path) -> None:
    q = extract_ifc_qto(_ifc(tmp_path / "mm.ifc"))
    assert ("IFCWALL", "HEIGHT") in q["ambiguous"] and ("IFCWALL", "HEIGHT") not in q["totals"]
    assert q["qset_totals"][("IFCWALL", "BASEQUANTITIES.HEIGHT")] == Decimal("2.800")
    assert q["qset_totals"][("IFCWALL", "VENDORQUANTITIES.HEIGHT")] == Decimal("3.000")
    # Same value in two sets is not ambiguous (slab NetArea in BaseQuantities and Extra).
    assert q["totals"][("IFCSLAB", "NETAREA")] == Decimal("100")


def test_type_level_quantity_sets_apply_and_a_disagreeing_occurrence_set_is_a_conflict(tmp_path: Path) -> None:
    q = extract_ifc_qto(_ifc(tmp_path / "mm.ifc"))
    assert q["type_level_links"] == 2  # one type set x two walls
    assert q["totals"][("IFCWALL", "GROSSSIDEAREA")] == Decimal("10.5")
    # Round 3: the occurrence says 2.8 and its type says 99. Neither is chosen silently: the quantity is not summed
    # and both cited values are reported for the Engineer (DOCUMENT_CONFLICT).
    assert ("IFCWALL", "NETVOLUME") not in q["totals"]
    c = q["type_occurrence_conflicts"][0]
    assert (c["quantity"], c["occurrence_value"], c["type_value"]) == ("BaseQuantities.NetVolume", "2.8", "99")
    chosen = extract_ifc_qto(_ifc(tmp_path / "mm.ifc"),
                             conflict_resolution={("IFCWALL", "BASEQUANTITIES.NETVOLUME"): "OCCURRENCE"})
    assert chosen["totals"][("IFCWALL", "NETVOLUME")] == Decimal("2.8")


_ENV = (Decimal("0.005"), Decimal("200"))  # fixture envelope; in use it is an Engineer / document Fact


def test_mislabelled_length_unit_only_raises_a_question_against_a_confirmed_envelope(tmp_path: Path) -> None:
    ok = extract_ifc_qto(_ifc(tmp_path / "mm.ifc"))
    assert ifc_unit_plausibility(ok, _ENV) == []
    bad_path = _ifc(tmp_path / "bad.ifc", length_prefix="$")  # mm values declared as metres
    bad = extract_ifc_qto(bad_path)
    assert ifc_unit_plausibility(bad, None) == []  # no envelope Fact -> no judgement at all
    assert "outside the confirmed envelope" in ifc_unit_plausibility(bad, _ENV)[0]
    assert bad["qset_totals"][("IFCWALL", "BASEQUANTITIES.LENGTH")] == Decimal("5000")  # never rescaled
    assert summarize_ifc_qto(bad_path)["classes_without_any_quantity_set"] == ["IFCBEAM"]


def test_ifc_unit_type_missing_from_unit_assignment_is_never_read_as_scale_one(tmp_path: Path) -> None:
    path = _ifc(tmp_path / "nolen.ifc")
    path.write_text(path.read_text(encoding="utf-8").replace("#4=IFCUNITASSIGNMENT((#1,#2,#3));", "#4=IFCUNITASSIGNMENT((#2,#3));"))
    q = extract_ifc_qto(path)
    assert q["missing_unit_types"].get("LENGTHUNIT", 0) > 0
    assert ("IFCWALL", "BASEQUANTITIES.LENGTH") not in q["qset_totals"]
    q2 = extract_ifc_qto(path, confirmed_unit_scales={"LENGTHUNIT": Decimal("0.001")})
    assert q2["qset_totals"][("IFCWALL", "BASEQUANTITIES.LENGTH")] == Decimal("5.000")


def test_graph_bim_nodes_are_rescaled_to_si(tmp_path: Path) -> None:
    class _N:
        def __init__(self) -> None:
            self.quantity, self.unit = "5000.", "m"
            self.metadata = {"quantities": {"Length": {"value": "5000.", "unit": "m", "ifc_type": "IFCQUANTITYLENGTH"},
                                            "NetVolume": {"value": "2.8", "unit": "m3", "ifc_type": "IFCQUANTITYVOLUME"}}}
    n = _N()
    assert normalize_bim_node_quantities([n], read_ifc_project_units(_ifc(tmp_path / "mm.ifc"))) == 1
    assert n.metadata["quantities"]["Length"]["value"] == "5" and n.quantity == "5"
    assert n.metadata["quantities"]["NetVolume"]["value"] == "2.8"


_DOC = {"type": "document", "file": "Fixture_BOQ.xlsx", "locator": "Sheet BOQ"}
_ENG = {"type": "engineer", "question": "Mapping confirmed?", "answer": "Yes", "confirmed_at": "2026-12-06T09:00:00Z"}


def _f(v: object, src: dict | None = None) -> dict:
    return {"value": v, "source": src or _DOC}


def _map(mid: str, qty: str, unit: str, **kw: object) -> dict:
    return {"master_boq_id": mid, "item_code": mid, "unit": unit, "boq_quantity": _f(qty), "mapping_source": _ENG, **kw}


def _reconcile(tmp_path: Path, cfg: dict, name: str = "cfg.json", code: int = 0) -> dict:
    cp = tmp_path / name
    cp.write_text(json.dumps(cfg), encoding="utf-8")
    r = subprocess.run([sys.executable, str(RECONCILE), "--config-json", str(cp), "--out", str(tmp_path / "out.xlsx")],
                       capture_output=True, text=True, encoding="utf-8")
    assert r.returncode == code, r.stdout + r.stderr
    return json.loads(r.stdout)


def _ifc_cfg(ifc: Path, rows: list[tuple]) -> dict:
    return {"contract_type": _f("LUMP_SUM"), "tolerance_pct": _f("0"), "ifc_files": [str(ifc)],
            "mappings": [_map(i, b, u, source_type="IFC_QUANTITY", ifc_class=c, quantity_name=q) for i, c, q, b, u in rows]}


def test_reconcile_never_turns_missing_model_data_into_a_variance(tmp_path: Path) -> None:
    ifc = _ifc(tmp_path / "mm.ifc")
    rows = [
        ("L1", ["IfcWall", "IfcWallStandardCase"], "BaseQuantities.Length", "8.00", "m"),  # 5 m + 3 m
        ("H1", "IfcWall", "Height", "2.8", "m"),
        ("B1", "IfcBeam", "NetVolume", "1.2", "m3"),
        ("W1", "IfcWindow", "Area", "1.8", "m\u00b2"),
        ("W0", "IfcWindow", "Area", "0", "m2"),
        ("C1", "IfcColumn", "COUNT", "4", "nr"),
        ("N1", "IfcBeam", "COUNT", "3", "nr"),
    ]
    cfg = _ifc_cfg(ifc, rows)
    # 'Height' differs between BaseQuantities and a vendor set: the Engineer picks the set from cited candidates.
    env = _reconcile(tmp_path, cfg, code=3)
    assert env["ask_now"]["field"] == "mappings[H1].quantity_set"
    assert {o["value"] for o in env["ask_now"]["options"]} == {"BaseQuantities", "VendorQuantities"}
    assert any("2.8" in o["evidence"] for o in env["ask_now"]["options"])
    cfg["mappings"][1]["quantity_set"] = _f("BaseQuantities", _ENG)
    res = _reconcile(tmp_path, cfg)
    st = {li["master_boq_id"]: li["status"] for li in res["line_items"]}
    assert st == {"L1": "WITHIN_TOLERANCE", "H1": "WITHIN_TOLERANCE", "B1": "NOT_MEASURABLE",
                  "W1": "PARTIAL_MODEL_COVERAGE", "W0": "UNMEASURED_IN_BOQ", "C1": "NO_MODEL_SOURCE",
                  "N1": "WITHIN_TOLERANCE"}
    q = {li["master_boq_id"]: li["qto_qty"] for li in res["line_items"]}
    assert Decimal(q["L1"]) == Decimal("8") and q["B1"] is None and q["C1"] is None  # no fabricated 0
    assert res["eitl_items_count"] == 3
    assert {p["field"] for p in res["provenance"]} >= {"contract_type", "tolerance_pct", "mappings[L1].boq_quantity"}

    # mm values declared as metres (round 3): the engine itself stops with UNIT_CHECK_REQUIRED and the evidence; it
    # never rescales. Keeping the declared unit leaves the quantity untouched; naming the scale applies only that.
    bad = _ifc_cfg(_ifc(tmp_path / "bad.ifc", length_prefix="$"), [("L1", "IfcWall", "BaseQuantities.Length", "8", "m")])
    bad["plausibility_envelopes"] = {"ifc_median_length_m": _f(["0.005", "200"], _ENG)}
    env = _reconcile(tmp_path, bad, "bad.json", code=3)
    assert env["ask_now"]["field"] == "ifc_files[bad.ifc].length_unit_check" and env["ask_now"]["impact"] == "DECISIVE"
    assert "UNIT_CHECK_REQUIRED" in env["ask_now"]["question_en"] and env["ask_now"]["options"][0]["value"] == "DECLARED"
    bad["ifc_files"] = [{"path": bad["ifc_files"][0], "length_unit_check": _f("DECLARED", _ENG)}]
    out = _reconcile(tmp_path, bad, "bad2.json")
    li = out["line_items"][0]
    assert Decimal(li["qto_qty"]) == Decimal("5000") and li["unit_questions"] and out["unit_questions"]
    bad["ifc_files"][0]["length_unit_check"] = _f("0.001", _ENG)
    out = _reconcile(tmp_path, bad, "bad3.json")
    assert Decimal(out["line_items"][0]["qto_qty"]) == Decimal("5")


@pytest.mark.parametrize("drop,field", [
    ("contract_type", "contract_type"),
    ("tolerance_pct", "tolerance_pct"),
    ("boq_quantity", "mappings[L1].boq_quantity"),
    ("mapping_source", "mappings[L1].mapping_source"),
])
def test_removing_a_qto_fact_stops_and_asks_for_exactly_it(tmp_path: Path, drop: str, field: str) -> None:
    # BOQ 7 m vs model 8 m: a significant variance, so the contract type decides the commercial action and is asked.
    cfg = _ifc_cfg(_ifc(tmp_path / "mm.ifc"), [("L1", ["IfcWall", "IfcWallStandardCase"], "BaseQuantities.Length", "7", "m")])
    if drop in cfg:
        del cfg[drop]
    else:
        del cfg["mappings"][0][drop]
    env = _reconcile(tmp_path, cfg, code=3)
    assert env["status"] == "NEEDS_ENGINEER" and [m["field"] for m in env["missing"]] == [field]


def test_contract_type_is_not_asked_when_no_variance_needs_it(tmp_path: Path) -> None:
    # Round 3 impact ranking: a question whose answer changes nothing is not asked.
    cfg = _ifc_cfg(_ifc(tmp_path / "mm.ifc"), [("L1", ["IfcWall", "IfcWallStandardCase"], "BaseQuantities.Length", "8", "m")])
    del cfg["contract_type"]
    res = _reconcile(tmp_path, cfg)
    assert res["contract_type"].startswith("NOT_ASKED") and res["line_items"][0]["status"] == "WITHIN_TOLERANCE"


def test_missing_boq_quantity_is_asked_not_turned_into_an_unmeasured_scope_rfi(tmp_path: Path) -> None:
    # B5 V-24: a missing BOQ quantity used to become 0 and an "URGENT RFI: scope missing from Client BOQ".
    cfg = _ifc_cfg(_ifc(tmp_path / "mm.ifc"), [("L1", ["IfcWall", "IfcWallStandardCase"], "BaseQuantities.Length", "8", "m")])
    cfg["mappings"][0]["boq_quantity"] = "8"  # bare value, no citation
    env = _reconcile(tmp_path, cfg, code=3)
    assert env["ask_now"]["field"] == "mappings[L1].boq_quantity" and "bare value" in env["missing"][0]["reason"]


def test_boq_unit_different_from_the_measured_unit_needs_a_sourced_conversion(tmp_path: Path) -> None:
    cfg = _ifc_cfg(_ifc(tmp_path / "mm.ifc"), [("L1", ["IfcWall", "IfcWallStandardCase"], "BaseQuantities.Length", "8000", "mm")])
    env = _reconcile(tmp_path, cfg, code=3)
    assert env["ask_now"]["field"] == "mappings[L1].unit_scale_factor"
    cfg["mappings"][0]["unit_scale_factor"] = _f("1000", _ENG)
    li = _reconcile(tmp_path, cfg)["line_items"][0]
    assert li["status"] == "WITHIN_TOLERANCE" and Decimal(li["qto_qty"]) == Decimal("8000")


def test_ifc_without_a_length_unit_asks_for_its_scale(tmp_path: Path) -> None:
    path = _ifc(tmp_path / "nolen.ifc")
    path.write_text(path.read_text(encoding="utf-8").replace("#4=IFCUNITASSIGNMENT((#1,#2,#3));", "#4=IFCUNITASSIGNMENT((#2,#3));"))
    cfg = _ifc_cfg(path, [("L1", ["IfcWall", "IfcWallStandardCase"], "BaseQuantities.Length", "8", "m")])
    env = _reconcile(tmp_path, cfg, code=3)
    assert env["ask_now"]["field"] == "ifc_files[nolen.ifc].confirmed_unit_scale_to_si.LENGTHUNIT"
    cfg["ifc_files"] = [{"path": str(path), "confirmed_unit_scale_to_si": {"LENGTHUNIT": _f("0.001", _ENG)}}]
    li = _reconcile(tmp_path, cfg)["line_items"][0]
    assert li["status"] == "WITHIN_TOLERANCE" and Decimal(li["qto_qty"]) == Decimal("8")


# Same failure as a real FreeCAD export: an R2000 SPLINE without its AcDbSpline subclass (recover mode fails too).
_BROKEN_DXF = (
    "0\nSECTION\n2\nHEADER\n9\n$ACADVER\n1\nAC1015\n0\nENDSEC\n0\nSECTION\n2\nENTITIES\n"
    "0\nSPLINE\n5\nAB\n100\nAcDbEntity\n8\n0\n0\nENDSEC\n0\nEOF\n"
)


def _dxf(path: Path, insunits: int = 6, version: str = "R2010") -> Path:
    doc = ezdxf.new(version)
    doc.header["$INSUNITS"] = insunits
    msp = doc.modelspace()
    if version == "R12":
        msp.add_polyline2d([(0, 0), (4, 0), (4, 3), (0, 3)], close=True, dxfattribs={"layer": "ROOMS"})
        doc.saveas(path)
        return path
    # closed 2D POLYLINE with one bulged edge: 4 x 2 rectangle whose top edge is a half circle bulging outwards
    pl = msp.add_polyline2d([(0, 0), (4, 0), (4, 2), (0, 2)], close=True, dxfattribs={"layer": "SLAB"})
    pl.vertices[2].dxf.bulge = 1.0
    msp.add_ellipse((10, 0), major_axis=(3, 0), ratio=0.5, dxfattribs={"layer": "POOL"})  # full: area pi*3*1.5
    msp.add_ellipse((20, 0), major_axis=(3, 0), ratio=0.5, start_param=0, end_param=math.pi,
                    dxfattribs={"layer": "KERB"})  # half ellipse, open
    sp = msp.add_spline([(0, 10), (5, 15), (10, 10)], dxfattribs={"layer": "PATH"})
    assert sp.dxf.layer == "PATH"
    h = msp.add_hatch(dxfattribs={"layer": "FINISH"})  # 10x10 outer, 4x4 hole, 2x2 island: 100 - 16 + 4 = 88
    h.paths.add_polyline_path([(30, 0), (40, 0), (40, 10), (30, 10)], is_closed=True)
    h.paths.add_polyline_path([(33, 3), (37, 3), (37, 7), (33, 7)], is_closed=True)
    h.paths.add_polyline_path([(34, 4), (36, 4), (36, 6), (34, 6)], is_closed=True)
    blk = doc.blocks.new("COLUMN")
    blk.add_lwpolyline([(0, 0), (0.4, 0), (0.4, 0.4), (0, 0.4)], close=True)
    blk2 = doc.blocks.new("DOOR")  # defined, never inserted: its instances were exploded
    blk2.add_line((0, 0), (0.9, 0))
    ins = msp.add_blockref("COLUMN", (50, 0), dxfattribs={"layer": "COLS"})
    ins.grid(size=(2, 3), spacing=(5, 5))  # MINSERT 2 rows x 3 columns
    msp.add_line((60, 0), (60.9, 0), dxfattribs={"layer": "DOORS-EXPLODED"})
    doc.saveas(path)
    return path


def test_dxf_measures_r12_polylines_ellipses_splines_hatches_and_minsert(tmp_path: Path) -> None:
    m = measure_dxf_layers(_dxf(tmp_path / "plan.dxf"))
    L = m["layer_qto_summary"]
    # exact values, no rounding: compare against the analytic areas
    assert abs(Decimal(L["SLAB"]["closed_area"]) - Decimal(repr(8 + 2 * math.pi))) < Decimal("1e-9")  # CCW bulge
    assert abs(Decimal(L["POOL"]["closed_area"]) - Decimal(repr(math.pi * 4.5))) < Decimal("1e-9")
    assert Decimal(L["KERB"]["open_linear_length"]) > Decimal("7.26")  # half of the ellipse perimeter ~7.266
    assert Decimal(L["PATH"]["open_linear_length"]) > Decimal("7.0")
    assert abs(Decimal(L["FINISH"]["hatch_area"]) - 88) < Decimal("1e-9")
    assert Decimal(L["FINISH"]["closed_area"]) == 0  # hatch area never double-counted as polyline area
    assert m["block_counts"]["COLUMN"] == 6
    assert abs(Decimal(L["COLS"]["closed_area"]) - Decimal("0.96")) < Decimal("1e-9")
    assert "DOOR" in m["blocks_defined_not_inserted"]
    assert m["unmeasured_entities"] == {}
    r12 = measure_dxf_layers(_dxf(tmp_path / "r12.dxf", insunits=4, version="R12"))
    # R12 has no $INSUNITS: the drawing is unitless, quantities stay in drawing units and the Engineer is asked.
    assert r12["insunits_code"] == 0 and r12["normalized_unit_area"] == "drawing_units2"
    assert r12["layer_qto_summary"]["ROOMS"]["closed_area"] is None  # no metres without a unit
    assert Decimal(r12["layer_qto_summary"]["ROOMS"]["raw_closed_area"]) == 12
    assert dxf_unit_plausibility(r12) and "unitless" in dxf_unit_plausibility(r12)[0]


def test_dxf_unit_sanity_and_reconcile_statuses(tmp_path: Path) -> None:
    plan = _dxf(tmp_path / "inches.dxf", insunits=1)  # metre geometry mislabelled as inches
    meta = measure_dxf_layers(plan)
    assert dxf_unit_plausibility(meta) == []  # no envelope Fact: no judgement
    assert "outside the confirmed envelope" in dxf_unit_plausibility(meta, (Decimal("2"), Decimal("20000")))[0]
    corrupt = tmp_path / "corrupt.dxf"
    corrupt.write_text(_BROKEN_DXF, encoding="utf-8")
    base = [
        _map("F1", "88", "m2", source_type="CAD_LAYER", layer="FINISH", metric="hatch_area"),
        _map("D1", "4", "nr", source_type="CAD_BLOCK", block_name="DOOR"),
        _map("C1", "6", "nr", source_type="CAD_BLOCK", block_name="COLUMN"),
    ]
    cfg = {"contract_type": _f("REMEASURED"), "tolerance_pct": _f("0.5"), "dxf_files": [str(plan), str(corrupt)],
           "plausibility_envelopes": {"dxf_extent_m": _f(["2", "20000"], _ENG)}, "mappings": base}
    res = _reconcile(tmp_path, cfg)
    st = {li["master_boq_id"]: li["status"] for li in res["line_items"]}
    # The stated unit (inches) is a file fact: the quantity is measured as stated and a unit question is attached.
    assert st == {"F1": "SIGNIFICANT_UNDERRUN", "D1": "POSSIBLE_EXPLODED_BLOCK", "C1": "WITHIN_TOLERANCE"}
    assert res["line_items"][0]["unit_questions"] and "inches.dxf" in res["unit_questions"]
    assert "corrupt.dxf" in res["unreadable_sources"]
    ok = _reconcile(tmp_path, {**cfg, "dxf_files": [{"path": str(plan), "confirmed_insunits": _f(6, _ENG)}],
                               "mappings": base[:1]}, "ok.json")
    li = ok["line_items"][0]
    assert li["status"] == "WITHIN_TOLERANCE" and abs(Decimal(li["qto_qty"]) - 88) < Decimal("1e-9")


def test_unitless_dxf_asks_for_the_drawing_unit(tmp_path: Path) -> None:
    r12 = _dxf(tmp_path / "r12.dxf", insunits=4, version="R12")
    cfg = {"contract_type": _f("REMEASURED"), "tolerance_pct": _f("0"), "dxf_files": [str(r12)],
           "mappings": [_map("R1", "12", "m2", source_type="CAD_LAYER", layer="ROOMS", metric="closed_area")]}
    env = _reconcile(tmp_path, cfg, code=3)
    assert env["ask_now"]["field"] == "dxf_files[r12.dxf].confirmed_insunits"
    cfg["dxf_files"] = [{"path": str(r12), "confirmed_insunits": _f(6, _ENG)}]
    assert _reconcile(tmp_path, cfg)["line_items"][0]["status"] == "WITHIN_TOLERANCE"


def test_probe_and_ingest_survive_corrupt_cad_truncated_xer_and_non_schedule_xml(tmp_path: Path) -> None:
    folder = tmp_path / "tender"
    folder.mkdir()
    (folder / "broken.dxf").write_text(_BROKEN_DXF, encoding="utf-8")
    (folder / "not_a.dxf").write_text("this is not a drawing", encoding="utf-8")
    (folder / "model.xml").write_text('<?xml version="1.0"?><ifcXML><x/></ifcXML>', encoding="utf-8")
    _ifc(folder / "model.ifc")
    xer = folder / "cut.xer"
    xer.write_text("ERMHDR\t19.12\n%T\tPROJECT\n%F\tproj_id\tproj_short_name\n%R\tP1\tX\n%T\tTASK\n"
                   "%F\ttask_id\tproj_id\ttask_code\ttask_name\ttask_type\ttarget_drtn_hr_cnt\n"
                   "%R\tT1\tP1\tA1\tOne\tTT_Task\t8\n%R\tT2\tP1\tA2\tTw", encoding="utf-8")
    parsed = parse_xer_file(xer)
    assert parsed["integrity_warnings"] and parsed["total_activities"] == 1
    assert parsed["dcma_14_health"]["file_integrity_ok"] is False

    r = subprocess.run([sys.executable, str(PROBE), "--input", str(folder)], capture_output=True, text=True, encoding="utf-8")
    assert r.returncode == 0, r.stderr
    x = json.loads(r.stdout)
    assert "qto_note" in x["cad_drawings"]["broken.dxf"] and "qto_note" in x["cad_drawings"]["not_a.dxf"]
    assert "parse_note" in x["schedules"]["model.xml"]
    assert x["schedules"]["cut.xer"]["integrity_warnings"]
    assert x["bim_models"]["model.ifc"]["project_units"]["LENGTHUNIT"]["name"] == "MILLI METRE"

    contract = tmp_path / "contract.json"
    contract.write_text("{}", encoding="utf-8")
    r = subprocess.run([sys.executable, str(INGEST), "--input", str(folder), "--schema-json", str(contract),
                        "--db", str(tmp_path / "g.db"), "--json"], capture_output=True, text=True, encoding="utf-8")
    assert r.returncode == 0, r.stderr
    flags = {f["flag"] for f in json.loads(r.stdout)["eitl_action_flags"]}
    assert {"CAD_DXF_UNREADABLE", "SCHEDULE_UNREADABLE_OR_NOT_A_SCHEDULE", "SCHEDULE_FILE_INCOMPLETE"} <= flags


@pytest.mark.parametrize("prefix,expected", [(".MILLI.", "5"), (".CENTI.", "50")])
def test_si_prefix_scaling(tmp_path: Path, prefix: str, expected: str) -> None:
    q = extract_ifc_qto(_ifc(tmp_path / "p.ifc", length_prefix=prefix))
    assert q["qset_totals"][("IFCWALL", "BASEQUANTITIES.LENGTH")].normalize() == Decimal(expected)
