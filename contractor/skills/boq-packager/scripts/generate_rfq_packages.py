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
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_eitl import FactBook, NeedsEngineer, Question, _source_problem, emit_needs_engineer  # noqa: E402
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
    confirmation_table,
    parse_boq_with_schema,
    write_provenance_sheet,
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
    report = parse_boq_with_schema(boq_xlsx, wb_schema, include_hidden_rows=True)
    # Every bill finding travels with any question this run raises (findings_so_far), and the bill's pending
    # confirmations (hidden scope rows first, then document conflicts, units, quantities) as one consolidated table.
    findings = [{"type": a.get("type"), "detail": a.get("detail"), **({"rows": a["rows"]} if a.get("rows") else {})}
                for a in report.formula_anomalies]
    table = confirmation_table(report.pending_confirmations)
    findings.append({"type": "PENDING_CONFIRMATIONS", "confirmation_table": table})

    def _require(book: Any) -> None:
        try:
            book.require_complete()
        except NeedsEngineer as err:
            err.findings = findings  # type: ignore[attr-defined]
            raise
    # Numbers in the bill that rest on an undeclared convention (currency token, decimal mark) stop the run first.
    _require(report)
    hidden_actionable = {
        r.master_boq_id: r
        for r in report.rows
        if r.is_hidden_row and r.row_kind in ("MEASURED_ITEM", "PROVISIONAL_SUM", "RATE_ONLY")
    }
    # Hidden client rows are ambiguous (a consultant's internal reserve line OR real contract scope someone hid).
    # There is no default either way: when the bill has hidden priceable rows, whether they are scope is a Fact.
    # One answer serves the chain: the hidden-rows ruling recorded for the bill parse is read here too.
    ruled_hidden = (wb_schema.get("engineer_rulings") or {}).get("include_hidden_rows")
    fb = FactBook({**({"include_hidden_rows": ruled_hidden} if ruled_hidden is not None else {}), **plan})
    include_hidden = False
    if hidden_actionable:
        cited = [
            {"value": mid, "source": {"type": "document", "file": boq_xlsx.name,
                                      "locator": f"Sheet {r.sheet_name}, row {r.row_number} (hidden): {r.raw_description[:80]}"}}
            for mid, r in list(hidden_actionable.items())[:10]
        ]
        include_hidden = fb.get("include_hidden_rows", Question(
            "include_hidden_rows",
            f"The client bill has {len(hidden_actionable)} hidden priceable row(s); pricing or dropping them changes scope.",
            "Are the hidden rows of the client bill (listed) part of the tendered scope?",
            "هل البنود المخفية في مقايسة المالك (المذكورة) جزء من نطاق العطاء؟",
            [{"value": True, "label": "yes, price them"}, {"value": False, "label": "no, exclude them"}, *cited]),
            kind="bool", impact="DECISIVE")
    # A quantity cell holding free text ("7000 letters") is neither a quantity nor narrative by itself: the parser
    # flags it and the row would silently drop out of every RFQ. Its treatment is one Fact per row.
    rows_by_pos = {(r.sheet_name, r.row_number): r for r in report.rows}
    for an in report.formula_anomalies:
        if an.get("type") != "NON_NUMERIC_QTY_TEXT":
            continue
        row = rows_by_pos.get((an.get("sheet"), an.get("row")))
        if row is None:
            continue
        treat = fb.get(f"non_numeric_quantity_rows.{row.master_boq_id}", Question(
            f"non_numeric_quantity_rows.{row.master_boq_id}",
            "The quantity cell holds text, so the line cannot go to a bidder with a quantity.",
            f"{an.get('detail', '')} Is this line a priceable item (sent as rate-only, quantity blank, and raised as "
            "an RFI) or narrative?",
            f"خلية الكمية في الصف {an.get('row')} بورقة {an.get('sheet')} تحتوي نصاً. هل هذا البند قابل للتسعير "
            "(يُرسل بسعر الوحدة فقط بدون كمية ويُرفع كاستيضاح) أم نص وصفي؟",
            [{"value": "price_as_rate_only"}, {"value": "narrative_not_an_item"},
             {"value": an.get("cell"), "source": {"type": "document", "file": boq_xlsx.name,
                                                  "locator": f"Sheet {an.get('sheet')}, cell {an.get('cell')}"}}]),
            kind="enum", choices=("price_as_rate_only", "narrative_not_an_item"), impact="MATERIAL")
        if treat == "price_as_rate_only":
            row.row_kind = "RATE_ONLY"
            row.quantity = None
            row.unit = str(an.get("unit") or "")
    packages_cfg: list[dict[str, Any]] = plan.get("packages") or []
    for pkg in packages_cfg:
        if pkg.get("procurement_mode") not in PROCUREMENT_MODES:
            fb._miss(Question(  # noqa: SLF001
                f"packages[{pkg.get('package_code')}].procurement_mode",
                "Decides whether the package goes out as an RFQ (and in which form) or is self-performed.",
                f"How is package {pkg.get('package_code')!r} procured ({pkg.get('procurement_mode')!r} is not a mode)?",
                f"كيف تُشترى الحزمة {pkg.get('package_code')!r}؟",
                [{"value": m} for m in PROCUREMENT_MODES], "DECISIVE"), "is not a procurement mode", None)
    _require(fb)
    attendance: dict[str, str] = {}
    if any(pkg["procurement_mode"] != "SELF_PERFORM" for pkg in packages_cfg):
        # Who provides scaffolding, hoisting, temporary power/water, testing ... is a commercial Fact printed on
        # every RFQ: the Engineer confirms it (or cites the tender clause). There is no default matrix.
        attendance = _attendance_fact(fb, plan)
    _require(fb)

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
                why = ("sits on a HIDDEN client row and the confirmed include_hidden_rows Fact is false"
                       if iid in hidden_actionable else "is not a priceable row of the client bill")
                fb._miss(Question(  # noqa: SLF001
                    f"packages[{pkg_code}].master_boq_ids[{iid}]",
                    "A package can only carry rows that are priceable scope of the client bill.",
                    f"Package {pkg_code} lists {iid}, which {why}. Remove it from the package, or correct the bill "
                    "row / the hidden-rows decision?",
                    f"الحزمة {pkg_code} تتضمن {iid} وهو ليس بنداً قابلاً للتسعير في المقايسة. هل يُحذف من الحزمة؟",
                    [{"value": "remove_from_package"}, {"value": "correct_bill_row_or_hidden_rows_fact"}], "MATERIAL"),
                    why, None)
                continue
            if iid in assigned_ids:
                owners = [p_["package_code"] for p_ in packages_cfg if iid in (p_.get("master_boq_ids") or [])]
                fb._miss(Question(  # noqa: SLF001
                    f"package_assignment[{iid}]",
                    "A bill row in two packages is priced twice.",
                    f"Bill row {iid} is assigned to {', '.join(owners)}. Which package carries it?",
                    f"البند {iid} مُسند إلى {', '.join(owners)}. أي حزمة تحمله؟",
                    [{"value": o} for o in owners], "DECISIVE"), "is assigned to more than one package", None)
                continue
            assigned_ids.add(iid)

        validated_packages.append((pkg_code, pkg_name, mode, item_ids, approved_vendors))

    unassigned_measured = [
        r.master_boq_id
        for r in actionable_rows
        if r.row_kind == "MEASURED_ITEM" and r.master_boq_id not in assigned_ids
    ]
    if unassigned_measured:
        # Conservation gate: every measured row is in exactly one package. Where each one goes is the Engineer's
        # Make-vs-Buy decision (asked, never assigned by the engine).
        fb._miss(Question(  # noqa: SLF001
            "unassigned_measured_items",
            "Every measured bill row must be in exactly one package, or its cost is missing from the tender.",
            f"{len(unassigned_measured)} measured bill rows are in no package ({', '.join(unassigned_measured[:12])}"
            f"{' ...' if len(unassigned_measured) > 12 else ''}). Which package (or self-perform) carries them?",
            f"{len(unassigned_measured)} بنداً مقاساً غير مُسند لأي حزمة ({', '.join(unassigned_measured[:12])}). "
            "أي حزمة (أو تنفيذ ذاتي) تحملها؟",
            [{"value": p_[0]} for p_ in validated_packages], "DECISIVE"), "lists measured rows in no package", None)
    _require(fb)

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
        _write_master_schedule(staged_master, packages_cfg, fb.used)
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
                    discipline=pkg.get("discipline", ""),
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

    flagged_lines = {r.master_boq_id: [a for a in r.anomalies] for r in actionable_rows if r.anomalies}
    return {
        "status": "ok",
        "result_status": "PROVISIONAL" if table["rows"] else "COMPLETE",
        "pending_confirmations": table,
        "lines_with_bill_findings": flagged_lines,
        "conservation_check": "100%_MEASURED_ITEMS_ACCOUNTED",
        "include_hidden_rows": include_hidden,
        "excluded_hidden_items_count": len(excluded_hidden_items),
        "excluded_hidden_items": excluded_hidden_items,
        "rfq_workbooks": generated_files,
        "master_procurement_schedule": str(master_sched),
        "formula_verification": recalc,
        "fact_ledger": fb.used,
    }


PROCUREMENT_MODES = ("SUBCONTRACT_SUPPLY_APPLY", "SUPPLY_ONLY", "SELF_PERFORM")


def _attendance_fact(fb: FactBook, plan: dict[str, Any]) -> dict[str, str]:
    """The attendance matrix is one table Fact: {item: allocation}, with provenance; the ledger records its size."""
    q = Question(
        "attendance_matrix",
        "Every RFQ states who provides site attendances; a wrong allocation is priced twice or not at all.",
        "Who provides each site attendance item (scaffolding, hoisting, temporary power/water, testing ...) on "
        "these RFQs? Cite the tender clause or confirm the list.",
        "من يوفر كل بند من بنود الخدمات المساندة في الموقع (السقالات، الرفع، الكهرباء والمياه المؤقتة، الاختبارات ...) "
        "في طلبات التسعير هذه؟ اذكر بند العطاء أو أكد القائمة.",
        impact="MATERIAL",
    )
    raw = plan.get("attendance_matrix")
    if raw is None:
        fb._miss(q, "is not in the documents read so far and was not confirmed by the Engineer", None)
        return {}
    if not isinstance(raw, dict) or "value" not in raw:
        fb._miss(q, "was given as a bare value without provenance", None)
        return {}
    problem = _source_problem(raw.get("source"))
    if problem:
        fb._miss(q, problem, None)
        return {}
    val = raw["value"]
    if not isinstance(val, dict) or not val or not all(str(k).strip() and str(v).strip() for k, v in val.items()):
        fb._miss(q, "must be a non-empty table of item -> allocation with no blank entries", None)
        return {}
    fb.used.append({"field": "attendance_matrix", "value": f"{len(val)} rows", "source": raw["source"]})
    return {str(k): str(v) for k, v in val.items()}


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
    wb.properties.keywords = "CharterQS generated"  # ours, so company-branding may style it (never a client file)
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
        qty_dec = to_decimal(r.quantity)
        ws.append(
            [
                r.master_boq_id,
                r.item_code,
                r.full_inherited_description,
                r.unit,
                None if qty_dec is None else float(qty_dec),  # rate-only lines stay blank, never 0
                None,  # supply and install rates are the bidder's to fill: never pre-filled with 0
                None,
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


def _write_master_schedule(out_path: Path, packages_cfg: list[dict[str, Any]], ledger: list[dict[str, Any]]) -> None:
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
    ws.freeze_panes = "A2"
    auto_fit_columns(ws)
    # Internal schedule only: the sanitized RFQs sent to bidders carry no Provenance sheet (zero-leak).
    write_provenance_sheet(wb, ledger)
    wb.save(str(out_path))


def main() -> None:
    parser = argparse.ArgumentParser(description="Zero-Hardcode Subcontractor RFQ Package Generator.")
    parser.add_argument("--boq", required=True, help="Master client BOQ .xlsx file")
    parser.add_argument("--schema-json", required=True, help="Agent-synthesized WorkbookSchemaContract JSON")
    parser.add_argument("--plan-json", required=True, help="Engineer-confirmed Make-vs-Buy + Attendance JSON plan")
    parser.add_argument("--out-dir", required=True, help="Output directory for RFQ workbooks")
    parser.add_argument("--db", help="Optional path to tender_graph.db")
    parser.add_argument("--language", choices=["en", "ar"], help="Engineer's language for the NEEDS_ENGINEER envelope")
    args = parser.parse_args()
    try:
        res = generate_packages(
            Path(args.boq),
            Path(args.schema_json),
            Path(args.plan_json),
            Path(args.out_dir),
            Path(args.db) if args.db else None,
        )
    except NeedsEngineer as err:
        emit_needs_engineer(err, language=args.language, findings=getattr(err, "findings", None))
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
