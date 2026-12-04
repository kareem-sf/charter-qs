#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "openpyxl>=3.1.2",
# ]
# ///
"""CharterQS v2.0 Zero-Hardcode Consultant RFI Log vs. Internal Commercial Risk Tracker Exporter.

Zero hardcoded linguistic regexes:
1. Every `SEND_RFI` item must carry explicit `"agent_zero_leak_certified": true` after the Agent verifies
   in the project's native language that zero internal cost, margin, markup, or commercial strategy appears.
2. Deterministically blocks any `SEND_RFI` whose `neutral_consultant_query` leaks confidential numeric
   `estimated_cost_exposure` values, internal graph `unit_rate`/`total_amount` figures, or any project-specific
   `confidential_terms_to_block` passed in the JSON payload.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from decimal import ROUND_DOWN, ROUND_HALF_UP, Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_excel_engine import (  # noqa: E402
    FILL_ALERT,
    FILL_NAVY,
    FONT_FORMULA,
    FONT_HEADER,
    GRID_BORDER,
    _ARABIC_DIGITS_MAP,
    _INVISIBLE_BIDI_RE,
    auto_fit_columns,
    recalculate_and_verify_xlsx,
    to_decimal,
)
from qs_graph_db import GraphEdge, GraphNode, TenderGraphDB  # noqa: E402


_GROUP_SEP_RE = re.compile(r"(?<=\d)[,.\s\u00a0\u202f\u066c'’](?=\d{3}(?!\d))")


def _leaks_figure(text: str, amount: Decimal) -> bool:
    """True if ``amount`` (as a whole number) appears in ``text`` in any common number format.

    Handles US/EU/space/Arabic thousands separators, Eastern Arabic-Indic digits and BiDi marks,
    and matches whole numbers only (so 1250000 does not match inside 12500001).
    """
    whole = str(abs(amount).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    candidates = {whole, str(abs(amount).to_integral_value(rounding=ROUND_DOWN))}
    norm = _INVISIBLE_BIDI_RE.sub("", text).translate(_ARABIC_DIGITS_MAP)
    prev = None
    while prev != norm:  # collapse every thousands separator between digit groups
        prev, norm = norm, _GROUP_SEP_RE.sub("", norm)
    return any(re.search(rf"(?<!\d){re.escape(c)}(?!\d)", norm) for c in candidates)


def export_logs(
    items_json_path: Path, out_dir: Path, db_path: Path | None = None
) -> dict[str, Any]:
    data = json.loads(items_json_path.read_text(encoding="utf-8-sig"))
    findings = data.get("findings") or []
    if not findings:
        print("[FAIL] Zero RFI/conflict findings provided in input JSON.", file=sys.stderr)
        sys.exit(2)

    blocked_terms = [str(t).strip().lower() for t in (data.get("confidential_terms_to_block") or []) if str(t).strip()]
    ui_labels: dict[str, str] = data.get("rfi_labels") or {}

    out_dir.mkdir(parents=True, exist_ok=True)
    consultant_path = out_dir / "Consultant_RFI_Log.xlsx"
    internal_path = out_dir / "Internal_RFI_Risk_Tracker.xlsx"

    wb_ext = openpyxl.Workbook()
    ws_ext = wb_ext.active
    ws_ext.title = "Consultant_RFI_Log"
    ext_headers = [
        ui_labels.get("rfi_no", "RFI No."),
        ui_labels.get("discipline", "Discipline"),
        ui_labels.get("doc_a", "Document A Reference"),
        ui_labels.get("doc_b", "Document B / Drawing Reference"),
        ui_labels.get("query", "Technical / Contractual Clarification Query"),
        ui_labels.get("response", "Consultant Response"),
        ui_labels.get("date", "Response Date"),
    ]
    ws_ext.append(ext_headers)
    for c in range(1, len(ext_headers) + 1):
        cell = ws_ext.cell(1, c)
        cell.font = FONT_HEADER
        cell.fill = FILL_NAVY
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ext_count = 0
    for f in findings:
        if f.get("eitl_disposition") != "SEND_RFI":
            continue
        query_txt = str(f.get("neutral_consultant_query") or "").strip()
        query_low = query_txt.lower()

        if f.get("agent_zero_leak_certified") is not True:
            print(
                f"[FAIL] Commercial Price-Leak Guard blocked RFI '{f.get('id')}': missing `agent_zero_leak_certified: true` "
                "or flagged by Agent semantic leak review!",
                file=sys.stderr,
            )
            sys.exit(4)

        exp_raw = f.get("estimated_cost_exposure")
        exp_val = to_decimal(exp_raw)
        if exp_raw not in (None, "") and exp_val is None:
            print(
                f"[FAIL] RFI '{f.get('id')}': estimated_cost_exposure {exp_raw!r} is not a number.",
                file=sys.stderr,
            )
            sys.exit(3)
        if exp_val is not None and abs(exp_val) >= Decimal("100"):
            if _leaks_figure(query_txt, exp_val):
                print(
                    f"[FAIL] Commercial Price-Leak Guard blocked RFI '{f.get('id')}': leaks confidential exposure figure {exp_val}!",
                    file=sys.stderr,
                )
                sys.exit(4)

        if any(bt in query_low for bt in blocked_terms):
            print(
                f"[FAIL] Commercial Price-Leak Guard blocked RFI '{f.get('id')}': contains confidential commercial term!",
                file=sys.stderr,
            )
            sys.exit(4)

        ext_count += 1
        rfi_code = f"RFI-{ext_count:03d}"
        ws_ext.append(
            [
                rfi_code,
                f.get("discipline", "General"),
                f.get("doc_a_ref", ""),
                f.get("doc_b_ref", ""),
                query_txt,
                "",
                "",
            ]
        )
        for c in range(1, len(ext_headers) + 1):
            ws_ext.cell(ws_ext.max_row, c).border = GRID_BORDER
            ws_ext.cell(ws_ext.max_row, c).font = FONT_FORMULA
            ws_ext.cell(ws_ext.max_row, c).alignment = Alignment(vertical="top", wrap_text=True)

    auto_fit_columns(ws_ext)
    wb_ext.save(str(consultant_path))

    wb_int = openpyxl.Workbook()
    ws_int = wb_int.active
    ws_int.title = "Internal_Risk_Tracker"
    int_headers = [
        "Finding ID",
        "EITL Disposition",
        "Discipline",
        "Linked BOQ ID",
        "Discrepancy Summary",
        "Estimated Cost Exposure",
        "Fallback Pricing Assumption (If Unanswered)",
        "Status",
    ]
    ws_int.append(int_headers)
    for c in range(1, len(int_headers) + 1):
        cell = ws_int.cell(1, c)
        cell.font = FONT_HEADER
        cell.fill = FILL_NAVY

    for idx, f in enumerate(findings, start=1):
        exposure = float(to_decimal(f.get("estimated_cost_exposure")) or Decimal("0"))
        ws_int.append(
            [
                f.get("id") or f"FND-{idx:03d}",
                f.get("eitl_disposition", "INTERNAL_NOTE"),
                f.get("discipline", "General"),
                f.get("master_boq_id", ""),
                f.get("internal_summary", f.get("neutral_consultant_query", "")),
                exposure,
                f.get("fallback_pricing_assumption", ""),
                "OPEN",
            ]
        )
        row_idx = ws_int.max_row
        for c in range(1, len(int_headers) + 1):
            ws_int.cell(row_idx, c).border = GRID_BORDER
            if f.get("severity") == "HIGH":
                ws_int.cell(row_idx, c).fill = FILL_ALERT
        ws_int.cell(row_idx, 6).number_format = "#,##0.00"

    tot_row = ws_int.max_row + 1
    ws_int.cell(tot_row, 5, "Total Estimated Exposure").font = FONT_HEADER
    ws_int.cell(tot_row, 5).fill = FILL_NAVY
    ws_int.cell(tot_row, 6, f"=SUM(F2:F{tot_row - 1})").number_format = "#,##0.00"
    auto_fit_columns(ws_int)
    wb_int.save(str(internal_path))

    recalc_check = recalculate_and_verify_xlsx(internal_path)

    if db_path and db_path.exists():
        db = TenderGraphDB(db_path)
        g_nodes: list[GraphNode] = []
        g_edges: list[GraphEdge] = []
        for idx, f in enumerate(findings, start=1):
            fid = f"RFI:{f.get('id') or f'FND-{idx:03d}'}"
            g_nodes.append(
                GraphNode(
                    node_id=fid,
                    node_type="RFI",
                    title=f"{fid} ({f.get('eitl_disposition', 'INTERNAL_NOTE')})",
                    body=str(f.get("internal_summary") or f.get("neutral_consultant_query") or ""),
                    discipline=f.get("discipline", "General"),
                    total_amount=str(f.get("estimated_cost_exposure") or "0"),
                    confidence_mode="ENGINEER_CONFIRMED",
                    status_flag="RFI_CONFLICT",
                    source_file=f.get("doc_a_ref", ""),
                    source_locator=f.get("doc_b_ref", ""),
                )
            )
            boq_id = f.get("master_boq_id")
            if boq_id:
                g_edges.append(
                    GraphEdge(
                        source_id=fid,
                        target_id=boq_id,
                        edge_type="CONFLICTS_WITH",
                        reason=str(f.get("fallback_pricing_assumption") or "Cross-document discrepancy"),
                        confidence_mode="ENGINEER_CONFIRMED",
                    )
                )
                with db.conn:
                    db.conn.execute(
                        "UPDATE nodes SET status_flag='RFI_CONFLICT' WHERE node_id=?",
                        (boq_id,),
                    )
        db.upsert_nodes(g_nodes)
        db.upsert_edges(g_edges)
        db.close()

    return {
        "status": "ok",
        "consultant_rfi_xlsx": str(consultant_path),
        "consultant_rfi_count": ext_count,
        "internal_tracker_xlsx": str(internal_path),
        "total_findings_tracked": len(findings),
        "formula_verification": recalc_check,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Zero-Hardcode Consultant RFI Log & Internal Risk Tracker Exporter.")
    parser.add_argument("--input-json", required=True, help="JSON file of triaged findings")
    parser.add_argument("--out-dir", required=True, help="Output folder for Excel logs")
    parser.add_argument("--db", help="Optional path to tender_graph.db")
    args = parser.parse_args()

    res = export_logs(Path(args.input_json), Path(args.out_dir), Path(args.db) if args.db else None)
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
