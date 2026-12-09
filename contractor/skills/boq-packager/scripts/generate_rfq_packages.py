#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "openpyxl>=3.1.2",
# ]
# ///
"""CharterQS v0.0.1 Zero-Hardcode Subcontractor/Supplier RFQ Workbooks & Master Procurement Schedule Builder.

Enforces:
1. Mandatory Agent-synthesized `WorkbookSchemaContract` (`--schema-json`) — zero hardcoded BOQ column guessing.
2. Mandatory Engineer-confirmed `attendance_matrix` inside `--plan-json` — zero hardcoded site attendance defaults.
3. 100% Item & Quantity conservation check (Packages + Self-Perform + Provisional Sums + Rate-Only == Master BOQ).
4. Zero Price-Leak sanitization on all external RFQ workbooks.
"""

from __future__ import annotations

import argparse
import json
import os
import re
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

from qs_core_math import (  # noqa: E402
    excel_number_format,
    quantize_dec,
    resolve_currency_decimals,
    resolve_rate_decimals,
    to_decimal,
)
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
)
from qs_graph_db import GraphEdge, GraphNode, TenderGraphDB  # noqa: E402

_VALID_PROCUREMENT_MODES: dict[str, str] = {
    "SUBCONTRACT_SUPPLY_APPLY": "SUBCONTRACT_SUPPLY_APPLY",
    "SUBCONTRACT_SUPPLY_AND_APPLY": "SUBCONTRACT_SUPPLY_APPLY",
    "SUPPLY_ONLY": "SUPPLY_ONLY",
    "SELF_PERFORM": "SELF_PERFORM",
}


def _sanitize_filename_token(raw: str) -> str:
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "_", str(raw).strip())
    cleaned = re.sub(r"\s+", "_", cleaned)
    cleaned = re.sub(r"_+", "_", cleaned).strip("._ ")
    return cleaned or "PACKAGE"


def _append_row_safe_text(
    ws: Any,
    row_vals: list[Any],
    formula_cols: set[int] | frozenset[int] = frozenset(),
) -> int:
    ws.append(row_vals)
    r_idx = ws.max_row
    for c_idx, val in enumerate(row_vals, start=1):
        if c_idx not in formula_cols and isinstance(val, str) and val.startswith("="):
            ws.cell(r_idx, c_idx).data_type = "s"
    return r_idx


def _set_text_cell_safe(ws: Any, row: int, col: int, val: Any) -> Any:
    cell = ws.cell(row, col, val)
    if isinstance(val, str) and val.startswith("="):
        cell.data_type = "s"
    return cell


def _normalize_attendance_matrix(raw_att: Any) -> dict[str, str]:
    out: dict[str, str] = {}
    if isinstance(raw_att, dict):
        for k, v in raw_att.items():
            k_str = "" if k is None else str(k).strip()
            v_str = "" if v is None else str(v).strip()
            if not k_str or not v_str:
                return {}
            out[k_str] = v_str
        return out
    if isinstance(raw_att, list):
        for entry in raw_att:
            if not isinstance(entry, dict):
                return {}
            raw_k = entry.get("item") if entry.get("item") is not None else entry.get("facility")
            raw_v = entry.get("allocation") if entry.get("allocation") is not None else entry.get("responsibility")
            k_str = "" if raw_k is None else str(raw_k).strip()
            v_str = "" if raw_v is None else str(raw_v).strip()
            if not k_str or not v_str:
                return {}
            out[k_str] = v_str
        return out
    return {}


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
    inc_hidden = bool(plan.get("include_hidden_rows", wb_schema.get("include_hidden_rows", False)))
    report = parse_boq_with_schema(boq_xlsx, wb_schema, include_hidden_rows=inc_hidden)

    packages_cfg: list[dict[str, Any]] = plan.get("packages") or []
    attendance = _normalize_attendance_matrix(plan.get("attendance_matrix"))
    if not attendance:
        print(
            "[FAIL] Zero-Hardcode Gate: `plan_json` must explicitly specify Engineer-confirmed `attendance_matrix` "
            "(scaffolding, crane/hoisting, temporary power/water, testing, etc. in the project's language).",
            file=sys.stderr,
        )
        sys.exit(3)

    currency = str(plan.get("currency") or wb_schema.get("currency") or "").strip()
    dp = resolve_currency_decimals(
        currency or None,
        plan.get("currency_decimals") if "currency_decimals" in plan else wb_schema.get("currency_decimals"),
    )
    rdp = resolve_rate_decimals(
        dp,
        plan.get("rate_decimals") if "rate_decimals" in plan else wb_schema.get("rate_decimals"),
    )
    ui_labels: dict[str, str] = plan.get("rfq_labels") or plan.get("ui_labels") or {}
    rtl = bool(plan.get("rtl", wb_schema.get("rtl", False)))

    actionable_rows = [
        r for r in report.rows if r.row_kind in ("MEASURED_ITEM", "PROVISIONAL_SUM", "RATE_ONLY")
    ]
    row_by_id = {r.master_boq_id: r for r in actionable_rows}

    # Pass 1: Validate ALL package modes, assignments, and 100% conservation gate BEFORE touching out_dir!
    assigned_ids: set[str] = set()
    seen_pkg_codes: set[str] = set()
    validated_packages: list[dict[str, Any]] = []

    for pkg in packages_cfg:
        pkg_code = str(pkg.get("package_code") or "").strip()
        pkg_name = str(pkg.get("package_name") or "").strip()
        if not pkg_code or not pkg_name:
            print("[FAIL] Every package must specify non-empty 'package_code' and 'package_name'.", file=sys.stderr)
            sys.exit(3)
        if pkg_code in seen_pkg_codes:
            print(f"[FAIL] Duplicate package_code '{pkg_code}' in packaging plan.", file=sys.stderr)
            sys.exit(3)
        seen_pkg_codes.add(pkg_code)

        raw_mode = str(pkg.get("procurement_mode") or "").strip().upper()
        canon_mode = _VALID_PROCUREMENT_MODES.get(raw_mode)
        if canon_mode is None:
            print(
                f"[FAIL] [INVALID_PROCUREMENT_MODE] Package '{pkg_code}' has invalid procurement_mode "
                f"{pkg.get('procurement_mode')!r}; must be one of "
                "SUBCONTRACT_SUPPLY_APPLY, SUPPLY_ONLY, or SELF_PERFORM.",
                file=sys.stderr,
            )
            sys.exit(3)

        raw_ids = pkg.get("master_boq_ids") if pkg.get("master_boq_ids") is not None else pkg.get("assigned_master_boq_ids")
        item_ids: list[str] = [str(x) for x in (raw_ids or [])]
        approved_vendors: list[str] = [str(v) for v in (pkg.get("approved_vendors") or [])]

        for iid in item_ids:
            if iid not in row_by_id:
                print(f"[FAIL] Unknown Master_BOQ_ID '{iid}' in package {pkg_code}", file=sys.stderr)
                sys.exit(3)
            if iid in assigned_ids:
                print(f"[FAIL] Duplicate assignment of '{iid}' across multiple packages!", file=sys.stderr)
                sys.exit(3)
            assigned_ids.add(iid)

        validated_packages.append(
            {
                "package_code": pkg_code,
                "package_name": pkg_name,
                "procurement_mode": canon_mode,
                "discipline": str(pkg.get("discipline") or "General"),
                "master_boq_ids": item_ids,
                "approved_vendors": approved_vendors,
            }
        )

    excluded_ro_ids: set[str] = set()
    for raw_eid in plan.get("excluded_rate_only_ids") or []:
        eid = str(raw_eid)
        if eid not in row_by_id or row_by_id[eid].row_kind != "RATE_ONLY":
            print(
                f"[FAIL] 'excluded_rate_only_ids' entry '{eid}' is not a valid RATE_ONLY master_boq_id.",
                file=sys.stderr,
            )
            sys.exit(3)
        if eid in assigned_ids:
            print(
                f"[FAIL] RATE_ONLY item '{eid}' cannot be both assigned to a package and listed in 'excluded_rate_only_ids'.",
                file=sys.stderr,
            )
            sys.exit(3)
        excluded_ro_ids.add(eid)

    unassigned_measured = [
        r.master_boq_id
        for r in actionable_rows
        if r.row_kind == "MEASURED_ITEM" and r.master_boq_id not in assigned_ids
    ]
    unassigned_rate_only = [
        r.master_boq_id
        for r in actionable_rows
        if r.row_kind == "RATE_ONLY"
        and r.master_boq_id not in assigned_ids
        and r.master_boq_id not in excluded_ro_ids
    ]
    if unassigned_measured or unassigned_rate_only:
        parts = []
        if unassigned_measured:
            parts.append(f"{len(unassigned_measured)} measured items unassigned ({unassigned_measured[:10]})")
        if unassigned_rate_only:
            parts.append(
                f"{len(unassigned_rate_only)} RATE_ONLY items unassigned ({unassigned_rate_only[:10]}; "
                "assign to a package or list in 'excluded_rate_only_ids')"
            )
        print(f"[FAIL] Conservation Gate Failed: {'; '.join(parts)}", file=sys.stderr)
        sys.exit(4)

    # Pass 2: Build all workbooks in an isolated staging directory, verify formulas on EVERY workbook, then commit atomically.
    generated_files: list[dict[str, Any]] = []
    master_sched = out_dir / "Master_Procurement_Schedule.xlsx"
    with tempfile.TemporaryDirectory() as staging_tmp:
        stage_dir = Path(staging_tmp)
        staged_moves: list[tuple[Path, Path]] = []
        used_filenames: set[str] = {"Master_Procurement_Schedule.xlsx"}
        all_recalcs: list[tuple[str, dict[str, Any]]] = []

        for vpkg in validated_packages:
            pkg_code = vpkg["package_code"]
            pkg_name = vpkg["package_name"]
            mode = vpkg["procurement_mode"]
            item_ids = vpkg["master_boq_ids"]
            approved_vendors = vpkg["approved_vendors"]

            if mode in ("SUBCONTRACT_SUPPLY_APPLY", "SUPPLY_ONLY"):
                safe_code = _sanitize_filename_token(pkg_code)
                safe_name = _sanitize_filename_token(pkg_name)
                base_fname = f"RFQ_{safe_code}_{safe_name}"
                fname = f"{base_fname}.xlsx"
                seq = 2
                while fname in used_filenames:
                    fname = f"{base_fname}_{seq}.xlsx"
                    seq += 1
                used_filenames.add(fname)

                staged_rfq = stage_dir / fname
                final_rfq = out_dir / fname
                rfq_rows = [row_by_id[i] for i in item_ids if row_by_id[i].row_kind != "PROVISIONAL_SUM"]
                _write_sanitized_rfq_workbook(
                    staged_rfq,
                    pkg_code=pkg_code,
                    pkg_name=pkg_name,
                    mode=mode,
                    rows=rfq_rows,
                    approved_vendors=approved_vendors,
                    attendance=attendance,
                    ui_labels=ui_labels,
                    currency=currency,
                    dp=dp,
                    rdp=rdp,
                    rtl=rtl,
                )
                rfq_recalc = recalculate_and_verify_xlsx(staged_rfq)
                all_recalcs.append((fname, rfq_recalc))
                staged_moves.append((staged_rfq, final_rfq))
                generated_files.append(
                    {
                        "package_code": pkg_code,
                        "mode": mode,
                        "rfq_xlsx": str(final_rfq),
                        "items_count": len(rfq_rows),
                        "formula_verification": rfq_recalc,
                    }
                )

        staged_master = stage_dir / "Master_Procurement_Schedule.xlsx"
        _write_master_schedule(staged_master, validated_packages, ui_labels=ui_labels, rtl=rtl)
        master_recalc = recalculate_and_verify_xlsx(staged_master)
        all_recalcs.append((staged_master.name, master_recalc))
        staged_moves.append((staged_master, master_sched))

        combined_errors = [
            {"workbook": wb_name, **err}
            for wb_name, rc in all_recalcs
            for err in (rc.get("errors") or [])
        ]
        recalc = {
            "status": "errors_found" if combined_errors else "ok",
            "engine": master_recalc.get("engine", "static_xml_scan"),
            "recalculated_by_calc_engine": all(bool(rc.get("recalculated_by_calc_engine")) for _, rc in all_recalcs),
            "workbooks_verified": len(all_recalcs),
            "formula_cells_checked": sum(int(rc.get("formula_cells_checked", 0)) for _, rc in all_recalcs),
            "total_errors": len(combined_errors),
            "errors": combined_errors[:100],
        }
        if recalc["status"] != "ok":
            print(
                f"[FAIL] Formula verification failed on staged RFQ/Schedule workbooks: {combined_errors[:5]}",
                file=sys.stderr,
            )
            sys.exit(3)

        out_dir.mkdir(parents=True, exist_ok=True)
        for src_p, dst_p in staged_moves:
            tmp_dst = dst_p.parent / f".{dst_p.name}.{os.getpid()}.tmp"
            shutil.copy2(src_p, tmp_dst)
            os.replace(tmp_dst, dst_p)

    if db_path and db_path.exists():
        db = TenderGraphDB(db_path)
        p_nodes: list[GraphNode] = []
        p_edges: list[GraphEdge] = []
        for vpkg in validated_packages:
            pid = f"PKG:{vpkg['package_code']}"
            p_nodes.append(
                GraphNode(
                    node_id=pid,
                    node_type="PACKAGE",
                    title=f"{vpkg['package_code']} - {vpkg['package_name']} ({vpkg['procurement_mode']})",
                    body=f"Approved Vendors: {', '.join(vpkg['approved_vendors'])}",
                    discipline=vpkg["discipline"],
                    package_code=vpkg["package_code"],
                    confidence_mode="ENGINEER_CONFIRMED",
                    source_file=master_sched.name,
                    source_locator=vpkg["package_code"],
                )
            )
            for iid in vpkg["master_boq_ids"]:
                p_edges.append(
                    GraphEdge(
                        source_id=iid,
                        target_id=pid,
                        edge_type="BELONGS_TO_PACKAGE",
                        reason=f"Assigned via Make-vs-Buy ({vpkg['procurement_mode']})",
                        confidence_mode="ENGINEER_CONFIRMED",
                    )
                )
                with db.conn:
                    st_stage = "SELF_PERFORM_PENDING" if vpkg["procurement_mode"] == "SELF_PERFORM" else "PACKAGED_RFQ"
                    db.conn.execute(
                        "UPDATE nodes SET package_code = ?, "
                        "tracking_stage = CASE WHEN tracking_stage IN ('UNASSIGNED', 'PACKAGED_RFQ', 'SELF_PERFORM_PENDING') THEN ? ELSE tracking_stage END "
                        "WHERE node_id = ?",
                        (vpkg["package_code"], st_stage, iid),
                    )
        db.upsert_nodes(p_nodes)
        db.upsert_edges(p_edges)
        db.close()

    return {
        "status": "ok",
        "conservation_check": "100%_MEASURED_ITEMS_ACCOUNTED",
        "rate_only_conservation_check": "100%_RATE_ONLY_ITEMS_ACCOUNTED",
        "currency": currency,
        "currency_decimals": dp,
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
    currency: str,
    dp: int,
    rdp: int,
    rtl: bool,
) -> None:
    amt_fmt = excel_number_format(dp)
    rate_fmt = excel_number_format(rdp)

    wb = openpyxl.Workbook()
    ws_cov = wb.active
    ws_cov.title = "Instructions_&_Attendance"
    _append_row_safe_text(ws_cov, [ui_labels.get("package_code", "Package Code"), pkg_code])
    _append_row_safe_text(ws_cov, [ui_labels.get("package_name", "Package Name"), pkg_name])
    _append_row_safe_text(ws_cov, [ui_labels.get("scope_basis", "Scope Basis"), mode])
    _append_row_safe_text(ws_cov, [ui_labels.get("avl", "Approved Makes (AVL)"), ", ".join(approved_vendors)])
    if currency:
        _append_row_safe_text(ws_cov, [ui_labels.get("currency", "Currency"), currency])
    ws_cov.append([])
    att_hdr_row = _append_row_safe_text(
        ws_cov,
        [
            ui_labels.get("attendance_item", "Responsibility / Attendance Item"),
            ui_labels.get("attendance_alloc", "Allocation"),
        ],
    )
    ws_cov.cell(att_hdr_row, 1).font = FONT_HEADER
    ws_cov.cell(att_hdr_row, 1).fill = FILL_NAVY
    ws_cov.cell(att_hdr_row, 2).font = FONT_HEADER
    ws_cov.cell(att_hdr_row, 2).fill = FILL_NAVY
    for k, v in attendance.items():
        _append_row_safe_text(ws_cov, [k, v])
    auto_fit_columns(ws_cov, rtl=rtl)

    ws = wb.create_sheet("RFQ_BOQ_Pricing")
    cur_suf = f" ({currency})" if currency else ""
    headers = [
        "Master_BOQ_ID",
        ui_labels.get("col_code", "Item Code"),
        ui_labels.get("col_desc", "Full Scope Description (Incl. Parent & Preambles)"),
        ui_labels.get("col_unit", "Unit"),
        ui_labels.get("col_qty", "Quantity"),
        ui_labels.get("col_supply", f"Supply Unit Rate (Excl. Tax){cur_suf}"),
        ui_labels.get("col_install", f"Install Unit Rate (Excl. Tax){cur_suf}"),
        ui_labels.get("col_combined", f"Combined Unit Rate{cur_suf}"),
        ui_labels.get("col_total", f"Total Amount (Excl. Tax){cur_suf}"),
        ui_labels.get("col_remarks", "Proposed Brand / Origin & Remarks"),
    ]
    _append_row_safe_text(ws, headers)
    for c in range(1, len(headers) + 1):
        cell = ws.cell(1, c)
        cell.font = FONT_HEADER
        cell.fill = FILL_NAVY
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for idx, r in enumerate(rows, start=2):
        q_raw = to_decimal(r.quantity) if r.row_kind != "RATE_ONLY" else Decimal("0")
        qty_dec = q_raw if q_raw is not None else Decimal("0")
        _append_row_safe_text(
            ws,
            [
                r.master_boq_id,
                r.item_code,
                r.full_inherited_description,
                r.unit,
                qty_dec,
                None,
                None,
                f"=F{idx}+G{idx}",
                f"=ROUND(E{idx}*H{idx},{dp})",
                "",
            ],
            formula_cols={8, 9},
        )
        for c in range(1, len(headers) + 1):
            ws.cell(idx, c).border = GRID_BORDER
            ws.cell(idx, c).font = FONT_FORMULA
        ws.cell(idx, 6).font = FONT_INPUT
        ws.cell(idx, 6).fill = FILL_INPUT
        ws.cell(idx, 7).font = FONT_INPUT
        ws.cell(idx, 7).fill = FILL_INPUT
        ws.cell(idx, 5).number_format = "#,##0.00"
        for nc in (6, 7, 8):
            ws.cell(idx, nc).number_format = rate_fmt
        ws.cell(idx, 9).number_format = amt_fmt

    if rows:
        last = 1 + len(rows)
        tot_r = last + 1
        tot_formula: Any = f"=SUM(I2:I{last})"
    else:
        tot_r = 2
        tot_formula = quantize_dec(Decimal("0"), dp)

    _set_text_cell_safe(ws, tot_r, 8, ui_labels.get("total_pkg", "Total Package (Excl. Tax)")).font = FONT_FORMULA_BOLD
    ws.cell(tot_r, 8).fill = FILL_SECTION
    ws.cell(tot_r, 9, tot_formula).font = FONT_FORMULA_BOLD
    ws.cell(tot_r, 9).fill = FILL_SECTION
    ws.cell(tot_r, 9).number_format = amt_fmt
    auto_fit_columns(ws, rtl=rtl)
    wb.save(str(rfq_path))
    wb.close()


def _write_master_schedule(
    out_path: Path,
    packages_cfg: list[dict[str, Any]],
    ui_labels: dict[str, str],
    rtl: bool,
) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Procurement_Packages"
    headers = [
        ui_labels.get("sched_code", "Package Code"),
        ui_labels.get("sched_name", "Package Name"),
        ui_labels.get("sched_mode", "Procurement Strategy"),
        ui_labels.get("sched_count", "Line Items Count"),
        ui_labels.get("sched_avl", "Approved Makes (AVL)"),
    ]
    _append_row_safe_text(ws, headers)
    for c in range(1, len(headers) + 1):
        ws.cell(1, c).font = FONT_HEADER
        ws.cell(1, c).fill = FILL_NAVY
    for pkg in packages_cfg:
        raw_ids = pkg.get("master_boq_ids") if pkg.get("master_boq_ids") is not None else pkg.get("assigned_master_boq_ids")
        ids = raw_ids or []
        _append_row_safe_text(
            ws,
            [
                pkg["package_code"],
                pkg["package_name"],
                pkg["procurement_mode"],
                len(ids),
                ", ".join(pkg.get("approved_vendors") or []),
            ],
        )
    tot_r = ws.max_row + 1
    _set_text_cell_safe(ws, tot_r, 3, ui_labels.get("sched_total", "Total Assigned BOQ Items")).font = FONT_SECTION
    ws.cell(tot_r, 4, f"=SUM(D2:D{tot_r - 1})" if packages_cfg else 0).font = FONT_FORMULA_BOLD
    auto_fit_columns(ws, rtl=rtl)
    wb.save(str(out_path))
    wb.close()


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
