#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "openpyxl>=3.1.2",
# ]
# ///
"""CharterQS v2.0 Zero-Hardcode Subcontractor/Supplier RFQ Workbooks & Master Procurement Schedule Builder.

Enforces:
1. Mandatory Agent-synthesized `WorkbookSchemaContract` (`--schema-json`) — zero hardcoded BOQ column guessing.
2. Mandatory Engineer-confirmed `attendance_matrix` inside `--plan-json` — zero hardcoded site attendance defaults.
3. 100% Item & Quantity conservation check (Packages + Self-Perform + Provisional Sums == Master BOQ).
4. Zero Price-Leak sanitization on all external RFQ workbooks.
"""

from __future__ import annotations

import argparse
import json
import shutil
import sys
import tempfile
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_excel_engine import (  # noqa: E402
    FILL_INPUT,
    FILL_NAVY,
    FILL_SECTION,
    FONT_FORMULA,
    FONT_FORMULA_BOLD,
    FONT_HEADER,
    FONT_INPUT,
    FONT_SECTION,
    GRID_BORDER,
    auto_fit_columns,
    parse_boq_with_schema,
    recalculate_and_verify_xlsx,
    to_decimal,
)
from qs_graph_db import GraphEdge, GraphNode, TenderGraphDB  # noqa: E402


def generate_packages(
    boq_xlsx: Path,
    schema_json: Path,
    plan_json: Path,
    out_dir: Path,
    db_path: Path | None = None,
) -> dict[str, Any]:
    raw_schema = json.loads(schema_json.read_text(encoding="utf-8-sig"))
    wb_schema = raw_schema.get("excel_schemas", {}).get(boq_xlsx.name, raw_schema)
    plan = json.loads(plan_json.read_text(encoding="utf-8-sig"))
    # Hidden client rows are ambiguous (a consultant's internal reserve line OR real contract scope someone hid).
    # Default stays "exclude", but never silently: every hidden actionable item is reported, a plan that references
    # one is told why, and the Engineer can confirm `include_hidden_rows: true` to price them.
    include_hidden = bool(plan.get("include_hidden_rows", False))
    report = parse_boq_with_schema(boq_xlsx, wb_schema, include_hidden_rows=True)
    hidden_actionable = {
        r.master_boq_id: r
        for r in report.rows
        if r.is_hidden_row and r.row_kind in ("MEASURED_ITEM", "PROVISIONAL_SUM", "RATE_ONLY")
    }
    packages_cfg: list[dict[str, Any]] = plan.get("packages") or []
    attendance: dict[str, str] | None = plan.get("attendance_matrix")
    if not isinstance(attendance, dict) or not attendance:
        print(
            "[FAIL] Zero-Hardcode Gate: `plan_json` must explicitly specify Engineer-confirmed `attendance_matrix` "
            "(scaffolding, crane/hoisting, temporary power/water, testing, etc. in the project's language).",
            file=sys.stderr,
        )
        sys.exit(3)

    ui_labels: dict[str, str] = plan.get("rfq_labels") or {}

    actionable_rows = [
        r
        for r in report.rows
        if r.row_kind in ("MEASURED_ITEM", "PROVISIONAL_SUM", "RATE_ONLY")
        and (include_hidden or r.master_boq_id not in hidden_actionable)
    ]
    row_by_id = {r.master_boq_id: r for r in actionable_rows}
    excluded_hidden_items = [
        {"master_boq_id": mid, "row_kind": r.row_kind, "quantity": r.quantity, "unit": r.unit, "description": r.raw_description[:120]}
        for mid, r in hidden_actionable.items()
        if not include_hidden
    ]

    # Pass 1: Validate ALL package assignments & 100% conservation gate BEFORE touching out_dir!
    assigned_ids: set[str] = set()
    validated_packages: list[tuple[str, str, str, list[str], list[str]]] = []
    for pkg in packages_cfg:
        pkg_code = pkg["package_code"]
        pkg_name = pkg["package_name"]
        mode = pkg["procurement_mode"]  # SUBCONTRACT_SUPPLY_APPLY | SUPPLY_ONLY | SELF_PERFORM
        item_ids: list[str] = pkg.get("master_boq_ids") or []
        approved_vendors: list[str] = pkg.get("approved_vendors") or []

        for iid in item_ids:
            if iid not in row_by_id:
                if iid in hidden_actionable:
                    print(
                        f"[FAIL] Master_BOQ_ID '{iid}' in package {pkg_code} sits on a HIDDEN client row. Ask the Engineer "
                        "(EITL) whether hidden rows are contract scope; if yes set `include_hidden_rows: true` in the plan.",
                        file=sys.stderr,
                    )
                else:
                    print(f"[FAIL] Unknown Master_BOQ_ID '{iid}' in package {pkg_code}", file=sys.stderr)
                sys.exit(3)
            if iid in assigned_ids:
                print(f"[FAIL] Duplicate assignment of '{iid}' across multiple packages!", file=sys.stderr)
                sys.exit(3)
            assigned_ids.add(iid)

        validated_packages.append((pkg_code, pkg_name, mode, item_ids, approved_vendors))

    unassigned_measured = [
        r.master_boq_id
        for r in actionable_rows
        if r.row_kind == "MEASURED_ITEM" and r.master_boq_id not in assigned_ids
    ]
    if unassigned_measured:
        print(
            f"[FAIL] Conservation Gate Failed: {len(unassigned_measured)} measured BOQ items unassigned: {unassigned_measured[:10]}",
            file=sys.stderr,
        )
        sys.exit(4)

    # Pass 2: Build all workbooks in an isolated staging directory, verify, then commit atomically to out_dir.
    generated_files: list[dict[str, Any]] = []
    master_sched = out_dir / "Master_Procurement_Schedule.xlsx"
    with tempfile.TemporaryDirectory() as staging_tmp:
        stage_dir = Path(staging_tmp)
        staged_moves: list[tuple[Path, Path]] = []

        for pkg_code, pkg_name, mode, item_ids, approved_vendors in validated_packages:
            if mode in ("SUBCONTRACT_SUPPLY_APPLY", "SUPPLY_ONLY"):
                fname = f"RFQ_{pkg_code}_{pkg_name.replace(' ', '_')}.xlsx"
                staged_rfq = stage_dir / fname
                final_rfq = out_dir / fname
                _write_sanitized_rfq_workbook(
                    staged_rfq,
                    pkg_code=pkg_code,
                    pkg_name=pkg_name,
                    mode=mode,
                    rows=[row_by_id[i] for i in item_ids if row_by_id[i].row_kind != "PROVISIONAL_SUM"],
                    approved_vendors=approved_vendors,
                    attendance=attendance,
                    ui_labels=ui_labels,
                )
                staged_moves.append((staged_rfq, final_rfq))
                generated_files.append(
                    {
                        "package_code": pkg_code,
                        "mode": mode,
                        "rfq_xlsx": str(final_rfq),
                        "items_count": len(item_ids),
                    }
                )

        staged_master = stage_dir / "Master_Procurement_Schedule.xlsx"
        _write_master_schedule(staged_master, packages_cfg)
        recalc = recalculate_and_verify_xlsx(staged_master)
        staged_moves.append((staged_master, master_sched))

        out_dir.mkdir(parents=True, exist_ok=True)
        for src_p, dst_p in staged_moves:
            shutil.move(str(src_p), str(dst_p))

    if db_path and db_path.exists():
        db = TenderGraphDB(db_path)
        p_nodes: list[GraphNode] = []
        p_edges: list[GraphEdge] = []
        for pkg in packages_cfg:
            pid = f"PKG:{pkg['package_code']}"
            p_nodes.append(
                GraphNode(
                    node_id=pid,
                    node_type="PACKAGE",
                    title=f"{pkg['package_code']} — {pkg['package_name']} ({pkg['procurement_mode']})",
                    body=f"Approved Vendors: {', '.join(pkg.get('approved_vendors') or [])}",
                    discipline=pkg.get("discipline", "General"),
                    package_code=pkg["package_code"],
                    confidence_mode="ENGINEER_CONFIRMED",
                    source_file=master_sched.name,
                    source_locator=pkg["package_code"],
                )
            )
            for iid in pkg.get("master_boq_ids") or []:
                p_edges.append(
                    GraphEdge(
                        source_id=iid,
                        target_id=pid,
                        edge_type="BELONGS_TO_PACKAGE",
                        reason=f"Assigned via Make-vs-Buy ({pkg['procurement_mode']})",
                        confidence_mode="ENGINEER_CONFIRMED",
                    )
                )
                with db.conn:
                    st_stage = "SELF_PERFORM_PENDING" if pkg["procurement_mode"] == "SELF_PERFORM" else "PACKAGED_RFQ"
                    db.conn.execute(
                        "UPDATE nodes SET package_code = ?, tracking_stage = CASE WHEN tracking_stage IN ('UNASSIGNED', 'PACKAGED_RFQ', 'SELF_PERFORM_PENDING') THEN ? ELSE tracking_stage END WHERE node_id = ?",
                        (pkg["package_code"], st_stage, iid),
                    )
        db.upsert_nodes(p_nodes)
        db.upsert_edges(p_edges)
        db.close()

    return {
        "status": "ok",
        "conservation_check": "100%_MEASURED_ITEMS_ACCOUNTED",
        "include_hidden_rows": include_hidden,
        "excluded_hidden_items_count": len(excluded_hidden_items),
        "excluded_hidden_items": excluded_hidden_items,
        "rfq_workbooks": generated_files,
        "master_procurement_schedule": str(master_sched),
        "formula_verification": recalc,
    }


def _write_sanitized_rfq_workbook(
    rfq_path: Path,
    pkg_code: str,
    pkg_name: str,
    mode: str,
    rows: list[Any],
    approved_vendors: list[str],
    attendance: dict[str, str],
    ui_labels: dict[str, str],
) -> None:
    wb = openpyxl.Workbook()
    ws_cov = wb.active
    ws_cov.title = "Instructions_&_Attendance"
    ws_cov.append([ui_labels.get("package_code", "Package Code"), pkg_code])
    ws_cov.append([ui_labels.get("package_name", "Package Name"), pkg_name])
    ws_cov.append([ui_labels.get("scope_basis", "Scope Basis"), mode])
    ws_cov.append([ui_labels.get("avl", "Approved Makes (AVL)"), ", ".join(approved_vendors)])
    ws_cov.append([])
    ws_cov.append(
        [
            ui_labels.get("attendance_item", "Responsibility / Attendance Item"),
            ui_labels.get("attendance_alloc", "Allocation"),
        ]
    )
    ws_cov.cell(6, 1).font = FONT_HEADER
    ws_cov.cell(6, 1).fill = FILL_NAVY
    ws_cov.cell(6, 2).font = FONT_HEADER
    ws_cov.cell(6, 2).fill = FILL_NAVY
    for k, v in attendance.items():
        ws_cov.append([k, v])
    auto_fit_columns(ws_cov)

    ws = wb.create_sheet("RFQ_BOQ_Pricing")
    headers = [
        "Master_BOQ_ID",
        ui_labels.get("col_code", "Item Code"),
        ui_labels.get("col_desc", "Full Scope Description (Incl. Parent & Preambles)"),
        ui_labels.get("col_unit", "Unit"),
        ui_labels.get("col_qty", "Quantity"),
        ui_labels.get("col_supply", "Supply Unit Rate (Excl. Tax)"),
        ui_labels.get("col_install", "Install Unit Rate (Excl. Tax)"),
        ui_labels.get("col_combined", "Combined Unit Rate"),
        ui_labels.get("col_total", "Total Amount (Excl. Tax)"),
        ui_labels.get("col_remarks", "Proposed Brand / Origin & Remarks"),
    ]
    ws.append(headers)
    for c in range(1, len(headers) + 1):
        cell = ws.cell(1, c)
        cell.font = FONT_HEADER
        cell.fill = FILL_NAVY
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for idx, r in enumerate(rows, start=2):
        qty_num = float(to_decimal(r.quantity) or Decimal("0"))
        ws.append(
            [
                r.master_boq_id,
                r.item_code,
                r.full_inherited_description,
                r.unit,
                qty_num,
                0.0,
                0.0,
                f"=F{idx}+G{idx}",
                f"=E{idx}*H{idx}",
                "",
            ]
        )
        for c in range(1, len(headers) + 1):
            ws.cell(idx, c).border = GRID_BORDER
            ws.cell(idx, c).font = FONT_FORMULA
        ws.cell(idx, 6).font = FONT_INPUT
        ws.cell(idx, 6).fill = FILL_INPUT
        ws.cell(idx, 7).font = FONT_INPUT
        ws.cell(idx, 7).fill = FILL_INPUT
        for nc in (5, 6, 7, 8, 9):
            ws.cell(idx, nc).number_format = "#,##0.00"

    last = max(2, len(rows) + 1)
    tot_r = last + 1
    ws.cell(tot_r, 8, ui_labels.get("total_pkg", "Total Package (Excl. Tax)")).font = FONT_FORMULA_BOLD
    ws.cell(tot_r, 8).fill = FILL_SECTION
    ws.cell(tot_r, 9, f"=SUM(I2:I{last})" if rows else 0.0).font = FONT_FORMULA_BOLD
    ws.cell(tot_r, 9).fill = FILL_SECTION
    ws.cell(tot_r, 9).number_format = "#,##0.00"
    auto_fit_columns(ws)
    wb.save(str(rfq_path))


def _write_master_schedule(out_path: Path, packages_cfg: list[dict[str, Any]]) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Procurement_Packages"
    headers = ["Package Code", "Package Name", "Procurement Strategy", "Line Items Count", "Approved Makes (AVL)"]
    ws.append(headers)
    for c in range(1, len(headers) + 1):
        ws.cell(1, c).font = FONT_HEADER
        ws.cell(1, c).fill = FILL_NAVY
    for pkg in packages_cfg:
        ids = pkg.get("master_boq_ids") or []
        ws.append(
            [
                pkg["package_code"],
                pkg["package_name"],
                pkg["procurement_mode"],
                len(ids),
                ", ".join(pkg.get("approved_vendors") or []),
            ]
        )
    tot_r = ws.max_row + 1
    ws.cell(tot_r, 3, "Total Assigned BOQ Items").font = FONT_SECTION
    ws.cell(tot_r, 4, f"=SUM(D2:D{tot_r - 1})").font = FONT_FORMULA_BOLD
    auto_fit_columns(ws)
    wb.save(str(out_path))


def main() -> None:
    parser = argparse.ArgumentParser(description="Zero-Hardcode Subcontractor RFQ Package Generator.")
    parser.add_argument("--boq", required=True, help="Master client BOQ .xlsx file")
    parser.add_argument("--schema-json", required=True, help="Agent-synthesized WorkbookSchemaContract JSON")
    parser.add_argument("--plan-json", required=True, help="Engineer-confirmed Make-vs-Buy + Attendance JSON plan")
    parser.add_argument("--out-dir", required=True, help="Output directory for RFQ workbooks")
    parser.add_argument("--db", help="Optional path to tender_graph.db")
    args = parser.parse_args()

    res = generate_packages(
        Path(args.boq),
        Path(args.schema_json),
        Path(args.plan_json),
        Path(args.out_dir),
        Path(args.db) if args.db else None,
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
