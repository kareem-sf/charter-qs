#!/usr/bin/env python3
"""Build a fictional, bilingual demo tender hub for visual review of tender_map_template.html.

All project data below is invented for design review (no real client, consultant, rate or
tender). It exercises every view of the hub: KPIs, lifecycle stages, systems, matrix, BOQ
(Arabic + English), documents, packages, RFIs, scanned-page queue, EITL decisions and an
addendum (REV-01) with a stale-package alert.

Usage:
    python brand/scripts/build_demo_hub.py --out /tmp/demo/tender-map.html
"""

from __future__ import annotations

import argparse
import subprocess
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(REPO_ROOT / "_shared"))

from qs_graph_db import GraphEdge, GraphNode, TenderGraphDB  # noqa: E402

RENDER = REPO_ROOT / "contractor/skills/tender-graph/scripts/render_tender_map.py"


def _boq(code: str, title: str, body: str, sys_code: str, disc: str, sheet: str, pkg: str, stage: str,
         qty: str, unit: str, rate: str | None, row: int, **kw: object) -> GraphNode:
    amount = f"{float(qty) * float(rate):.2f}" if rate else None
    return GraphNode(
        node_id=f"BOQ:{code}", node_type="BOQ_ITEM", title=f"{code}: {title}", body=body, discipline=disc,
        system_code=sys_code, zone_or_building=sheet, package_code=pkg, tracking_stage=stage, quantity=qty,
        unit=unit, unit_rate=rate, total_amount=amount, source_file="01_Client_BOQ.xlsx",
        source_locator=f"{sheet}!R{row:04d}", metadata={"item_code": code, **kw.pop("meta", {})}, **kw,  # type: ignore[arg-type]
    )


def build_db(db_path: Path, files_dir: Path) -> None:
    db = TenderGraphDB(db_path)
    systems = [
        ("SYS:SUBSTRUCTURE", "Substructure", "Substructure"),
        ("SYS:STRUCTURE", "Concrete frame", "Structure"),
        ("SYS:ARCHITECTURAL", "Architectural finishes", "Architectural"),
        ("SYS:MEP", "Mechanical & electrical", "MEP"),
        ("SYS:EXTERNAL", "External works", "External"),
    ]
    nodes = [GraphNode(node_id=s, node_type="SYSTEM_SCOPE", title=t, discipline=d, system_code=s) for s, t, d in systems]
    nodes += [
        GraphNode(node_id="CLAUSE:PC-14.2", node_type="CONTRACT_CLAUSE", title="Particular Conditions 14.2: advance payment 10%, repaid by 25% deductions",
                  body="Advance payment guarantee required before release. Retention 5%, half released at Taking-Over.", discipline="Commercial",
                  system_code="SYS:STRUCTURE", tracking_stage="VERIFIED", source_file="03_Particular_Conditions.pdf", source_locator="Page 12"),
        GraphNode(node_id="PRE:B02", node_type="CONTRACT_CLAUSE", title="Bill 02 preamble: concrete measured net, formwork measured separately",
                  body="Rates for in-situ concrete include compaction and curing; formwork measured to contact surfaces.", discipline="Structure",
                  system_code="SYS:STRUCTURE", tracking_stage="VERIFIED", source_file="01_Client_BOQ.xlsx", source_locator="Bill_02!R0003"),
        GraphNode(node_id="SPEC:03 30 00", node_type="SPEC_SECTION", title="Spec 03 30 00: Cast-in-place concrete (C40/50, SRC for substructure)",
                  body="Sulphate-resisting cement below DPC. Cube tests at 7 and 28 days.", discipline="Structure", system_code="SYS:STRUCTURE",
                  tracking_stage="VERIFIED", source_file="02_Specifications.pdf", source_locator="Page 88"),
        GraphNode(node_id="SPEC:09 51 13", node_type="SPEC_SECTION", title="Spec 09 51 13: Acoustical panel ceilings",
                  body="Mineral fibre, NRC 0.70 minimum, 600 x 600 mm grid. Two approved makes, or approved equal.", discipline="Architectural",
                  system_code="SYS:ARCHITECTURAL", tracking_stage="VERIFIED", source_file="02_Specifications.pdf", source_locator="Page 214"),
        GraphNode(node_id="SPEC:23 21 13", node_type="SPEC_SECTION", title="Spec 23 21 13: Chilled water piping",
                  body="Pre-insulated steel pipe, pressure tested to 1.5 x working pressure.", discipline="MEP", system_code="SYS:MEP",
                  tracking_stage="VERIFIED", source_file="02_Specifications.pdf", source_locator="Page 402"),
        GraphNode(node_id="DRW:S-201", node_type="DRAWING", title="S-201: Ground floor slab reinforcement", body="Slab 250 mm, T12@150 B1/B2.",
                  discipline="Structure", system_code="SYS:STRUCTURE", tracking_stage="VERIFIED", source_file="S-201.dxf", source_locator="Modelspace",
                  metadata={"layers": ["S-SLAB", "S-REBAR", "S-GRID"]}),
        GraphNode(node_id="DRW:A-301", node_type="DRAWING", title="A-301: Reflected ceiling plan, clinic wing", body="Linear metal baffle shown in corridor C-02.",
                  discipline="Architectural", system_code="SYS:ARCHITECTURAL", tracking_stage="VERIFIED", source_file="A-301_RCP.dxf",
                  source_locator="Modelspace", metadata={"layers": ["A-CLNG", "A-LITE", "A-DIFF"]}),
        GraphNode(node_id="PKG:WP-03", node_type="PACKAGE", title="WP-03: Concrete frame", body="Supply of ready-mix concrete; self-perform placing.",
                  discipline="Structure", system_code="SYS:STRUCTURE", package_code="WP-03", tracking_stage="QUOTED",
                  source_file="Procurement_Schedule.xlsx", source_locator="WP-03"),
        GraphNode(node_id="PKG:WP-09", node_type="PACKAGE", title="WP-09: Ceilings & drywall", body="Supply and install, back-to-back with main contract.",
                  discipline="Architectural", system_code="SYS:ARCHITECTURAL", package_code="WP-09", tracking_stage="PACKAGED_RFQ",
                  status_flag="STALE_PACKAGE", source_file="Procurement_Schedule.xlsx", source_locator="WP-09"),
        GraphNode(node_id="PKG:WP-23", node_type="PACKAGE", title="WP-23: HVAC", body="Supply, install, test & commission.", discipline="MEP",
                  system_code="SYS:MEP", package_code="WP-23", tracking_stage="QUOTED", source_file="Procurement_Schedule.xlsx", source_locator="WP-23"),
        GraphNode(node_id="VEN:SUB-A", node_type="VENDOR", title="Subcontractor A (fictional)", discipline="MEP", system_code="SYS:MEP",
                  package_code="WP-23", source_file="Bid_Comparison.xlsx", source_locator="Bidder 1"),
        GraphNode(node_id="RFI:001", node_type="RFI", title="RFI-001: BOQ 09.01 mineral fibre vs. A-301 metal baffle in corridor C-02",
                  body="Confirm ceiling type in corridor C-02 before pricing WP-09.", discipline="Architectural", system_code="SYS:ARCHITECTURAL",
                  package_code="WP-09", status_flag="RFI_CONFLICT", source_file="Consultant_RFI_Log.xlsx", source_locator="RFI-001"),
        GraphNode(node_id="RFI:002", node_type="RFI", title="RFI-002: تعارض منسوب أسفل القواعد بين اللوحة S-101 وتقرير التربة",
                  body="Founding level -2.40 on S-101 vs -2.90 recommended in the geotechnical report.", discipline="Substructure",
                  system_code="SYS:SUBSTRUCTURE", status_flag="RFI_CONFLICT", source_file="Consultant_RFI_Log.xlsx", source_locator="RFI-002"),
    ]
    for p in range(1, 7):
        nodes.append(GraphNode(node_id=f"PAGE:GEO-{p}", node_type="DOCUMENT_PAGE", title=f"Geotechnical report, page {p}",
                               body="Scanned page: borehole logs and SPT values.", discipline="Substructure", system_code="SYS:SUBSTRUCTURE",
                               tracking_stage="PENDING_VISION", source_file="05_Geotechnical_Report.pdf", source_locator=f"Page {p}"))
    for p in (87, 88, 89):
        nodes.append(GraphNode(node_id=f"PAGE:SPEC-{p}", node_type="DOCUMENT_PAGE", title=f"Specifications, page {p}",
                               body="Section 03 30 00 cast-in-place concrete: materials, mixes, testing and curing requirements.",
                               discipline="Structure", system_code="SYS:STRUCTURE", tracking_stage="VERIFIED",
                               source_file="02_Specifications.pdf", source_locator=f"Page {p}"))
    boq = [
        _boq("01.01", "Excavation to reduced level, not exceeding 2 m deep", "[Bill 01 > Earthworks] Excavate in any material other than rock; dispose off site.",
             "SYS:SUBSTRUCTURE", "Substructure", "Bill_01", "", "SELF_PERFORM_PENDING", "1840.00", "m3", "18.50", 8),
        _boq("01.02", "خرسانة عادية تحت القواعد سمك 100 مم", "[Bill 01 > Concrete] Blinding concrete C15, 100 mm thick under foundations.",
             "SYS:SUBSTRUCTURE", "Substructure", "Bill_01", "", "PRICED_DRY_COST", "410.00", "m2", "32.00", 12),
        _boq("02.01", "Reinforced concrete C40/50 in ground floor slab, 250 mm", "[Bill 02 > In-situ concrete] Including compaction and curing per Spec 03 30 00.",
             "SYS:STRUCTURE", "Structure", "Bill_02", "WP-03", "QUOTED", "612.50", "m3", "465.00", 6, meta={"preamble": "Bill 02 preamble: concrete measured net."}),
        _boq("02.02", "حديد تسليح عالي المقاومة B500B مقطوع ومثني ومركب", "[Bill 02 > Reinforcement] High-yield bar to BS 4449, cut, bent and fixed.",
             "SYS:STRUCTURE", "Structure", "Bill_02", "WP-03", "QUOTED", "96.40", "t", "3150.00", 9),
        _boq("02.03", "Formwork to soffits of suspended slabs", "[Bill 02 > Formwork] Measured to contact surfaces; props to 3.5 m.",
             "SYS:STRUCTURE", "Structure", "Bill_02", "", "UNASSIGNED", "2450.00", "m2", None, 14),
        _boq("09.01", "توريد وتركيب أسقف معلقة أكوستيك 600 × 600 مم", "[Bill 05 > Ceilings] Mineral fibre panel ceiling per Spec 09 51 13 and A-301.",
             "SYS:ARCHITECTURAL", "Architectural", "Bill_05", "WP-09", "PACKAGED_RFQ", "1450.00", "m2", None, 14,
             status_flag="RFI_CONFLICT", change_status="MODIFIED", last_modified_rev="REV-01", meta={"anomalies": ["Drawing conflict: A-301 shows metal baffle"]}),
        _boq("09.02", "Gypsum board partition, 2 layers each side, 100 mm stud", "[Bill 05 > Drywall] Fire-rated 60 min where indicated.",
             "SYS:ARCHITECTURAL", "Architectural", "Bill_05", "WP-09", "PACKAGED_RFQ", "980.00", "m2", None, 18),
        _boq("09.03", "Provisional sum: specialist signage", "[Bill 05 > Provisional sums] Expend in whole or part as directed.",
             "SYS:ARCHITECTURAL", "Architectural", "Bill_05", "", "PROVISIONAL_SUM", "1.00", "sum", "85000.00", 30),
        _boq("23.01", "وحدات ملف ومروحة مياه مبردة 3.5 طن تبريد", "[Bill 07 > HVAC] Fan coil unit 3.5 TR complete with valve package.",
             "SYS:MEP", "MEP", "Bill_07", "WP-23", "SUBMITTED_SELLING_RATE", "18.00", "nr", "8900.00", 8),
        _boq("23.02", "Chilled water pipework DN100, pre-insulated", "[Bill 07 > HVAC] Including fittings, supports and pressure testing per Spec 23 21 13.",
             "SYS:MEP", "MEP", "Bill_07", "WP-23", "QUOTED", "340.00", "m", "410.00", 11),
        _boq("23.03", "EV charger 22 kW, wall-mounted (added by Addendum 01)", "[Bill 07 > Electrical] Supply, install and commission.",
             "SYS:MEP", "MEP", "Bill_07", "", "UNASSIGNED", "6.00", "nr", None, 24, change_status="ADDED", first_seen_rev="REV-01", last_modified_rev="REV-01"),
        _boq("31.01", "Interlocking paving 80 mm on 50 mm sand bed", "[Bill 09 > External works] Rate only item.",
             "SYS:EXTERNAL", "External", "Bill_09", "", "RATE_ONLY", "1.00", "m2", None, 6),
    ]
    nodes += boq
    db.upsert_nodes(nodes)
    db.upsert_edges([
        GraphEdge("BOQ:02.01", "SPEC:03 30 00", "SPECIFIES", "Item cites Spec 03 30 00"),
        GraphEdge("BOQ:02.01", "PRE:B02", "GOVERNED_BY_PREAMBLE", "Bill 02 preamble"),
        GraphEdge("BOQ:02.01", "DRW:S-201", "DRAWN_ON", "Slab shown on S-201"),
        GraphEdge("BOQ:02.01", "PKG:WP-03", "BELONGS_TO_PACKAGE", "Assigned to WP-03"),
        GraphEdge("BOQ:02.02", "PKG:WP-03", "BELONGS_TO_PACKAGE", "Assigned to WP-03"),
        GraphEdge("BOQ:09.01", "SPEC:09 51 13", "SPECIFIES", "Item cites Spec 09 51 13"),
        GraphEdge("BOQ:09.01", "DRW:A-301", "DRAWN_ON", "RCP A-301"),
        GraphEdge("BOQ:09.01", "PKG:WP-09", "BELONGS_TO_PACKAGE", "Assigned to WP-09"),
        GraphEdge("RFI:001", "BOQ:09.01", "CONFLICTS_WITH", "Mineral fibre vs metal baffle"),
        GraphEdge("BOQ:23.01", "PKG:WP-23", "BELONGS_TO_PACKAGE", "Assigned to WP-23"),
        GraphEdge("BOQ:23.02", "SPEC:23 21 13", "SPECIFIES", "Item cites Spec 23 21 13"),
        GraphEdge("PKG:WP-23", "VEN:SUB-A", "QUOTED_BY", "Quote received"),
        GraphEdge("RFI:002", "CLAUSE:PC-14.2", "CONFLICTS_WITH", "Founding level affects programme"),
    ])
    files_dir.mkdir(parents=True, exist_ok=True)
    for name, fmt in (("01_Client_BOQ.xlsx", "xlsx"), ("02_Specifications.pdf", "pdf"), ("03_Particular_Conditions.pdf", "pdf"),
                      ("05_Geotechnical_Report.pdf", "pdf"), ("S-201.dxf", "dxf"), ("A-301_RCP.dxf", "dxf")):
        f = files_dir / name
        f.write_text(name, encoding="utf-8")
        change = "MODIFIED_FILE" if name.startswith("01_") else "NEW_FILE"
        db.record_manifest(f, f"sha-{name}", fmt, revision_code="REV-01" if change == "MODIFIED_FILE" else "REV-00", change_type=change)
    db.upsert_revision("REV-00", "Tender issue", files_added=6)
    db.upsert_revision("REV-01", "Addendum 01", files_modified=1, items_added=1, items_modified=1, stale_packages=1)
    db.record_diff("REV-01", "BOQ:09.01", "09.01 Acoustic ceiling", "BOQ_ITEM", "QTY_CHANGED", "quantity", "1320.00", "1450.00",
                   "Quantity +130.00 m2 (+9.85%)", "STALE_PACKAGE: Item belongs to WP-09", "Bill_05!R0014")
    db.record_diff("REV-01", "BOQ:23.03", "23.03 EV charger 22 kW", "BOQ_ITEM", "ADDED_ITEM", "", "", "6 nr",
                   "New item added by Addendum 01", "", "Bill_07!R0024")
    db.record_diff("REV-01", "PKG:WP-09", "WP-09 Ceilings & drywall", "PACKAGE", "STALE_PACKAGE_ALERT", "", "", "",
                   "Issued RFQ no longer matches BOQ scope", "Re-issue RFQ for WP-09", "WP-09")
    db.record_diff("REV-01", "FILE:01_Client_BOQ.xlsx", "01_Client_BOQ.xlsx", "FILE", "NEW_FILE_UPLOADED", "", "", "",
                   "Revised BOQ workbook received with Addendum 01", "", "01_Client_BOQ.xlsx")
    db.record_eitl_decision("tender-brief", "go_no_go", "Proceed to price with conditions?", "CONDITIONAL GO: subject to RFI-002")
    db.record_eitl_decision("commercial-closer", "retention_pct", "Retention per PC 14.3?", "5% confirmed by Engineer [03_Particular_Conditions.pdf - Page 13]")
    db.close()


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--out", type=Path, required=True)
    ap.add_argument("--title", default="Al Noor Clinic, Package B (fictional demo)")
    args = ap.parse_args()
    with tempfile.TemporaryDirectory() as tmp:
        db = Path(tmp) / "demo.db"
        build_db(db, Path(tmp) / "files")
        subprocess.run([sys.executable, str(RENDER), "--db", str(db), "--out", str(args.out), "--title", args.title], check=True)


if __name__ == "__main__":
    main()
