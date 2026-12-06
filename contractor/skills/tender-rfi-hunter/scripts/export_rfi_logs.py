#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "openpyxl>=3.1.2",
# ]
# ///
"""CharterQS Consultant RFI Log vs. Internal Commercial Risk Tracker Exporter (fact-gated).

Strict EITL rule (read through ``qs_eitl.FactBook``; a missing Fact exits 3 with one ``ask_now`` question):
1. Each finding's ``eitl_disposition`` (SEND_RFI | INTERNAL_NOTE | DISMISS) is the Engineer's decision and must be
   an engineer-sourced Fact. There is no default disposition.
2. ``estimated_cost_exposure`` is optional, but when given it is a Fact (cited estimate or Engineer figure). A
   finding without one is reported as unquantified: its exposure cell stays blank and it is never counted as 0.
3. Every `SEND_RFI` must carry `"agent_zero_leak_certified": true`, and is blocked (exit 4) when its
   `neutral_consultant_query` contains its own exposure figure (any size, any common number format) or any
   project-specific `confidential_terms_to_block`.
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

from qs_eitl import FactBook, NeedsEngineer, Question, emit_needs_engineer  # noqa: E402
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
)
from qs_graph_db import GraphEdge, GraphNode, TenderGraphDB  # noqa: E402


_GROUP_SEP_RE = re.compile(r"(?<=\d)[,.\s\u00a0\u202f\u066c'’](?=\d{3}(?!\d))")


def _leaks_figure(text: str, amount: Decimal) -> bool:
    """True if ``amount`` (as a whole number) appears in ``text`` in any common number format.

    Handles US/EU/space/Arabic thousands separators, Eastern Arabic-Indic digits and BiDi marks,
    and matches whole numbers only (so 1250000 does not match inside 12500001).
    """
    # Detection only (nothing is written): the exact figure and its whole-number spellings.
    whole = str(abs(amount).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    candidates = {whole, str(abs(amount).to_integral_value(rounding=ROUND_DOWN)), format(abs(amount).normalize(), "f")}
    norm = _INVISIBLE_BIDI_RE.sub("", text).translate(_ARABIC_DIGITS_MAP)
    prev = None
    while prev != norm:  # collapse every thousands separator between digit groups
        prev, norm = norm, _GROUP_SEP_RE.sub("", norm)
    return any(re.search(rf"(?<!\d){re.escape(c)}(?!\d)", norm) for c in candidates)


DISPOSITIONS = ["SEND_RFI", "INTERNAL_NOTE", "DISMISS"]


def _finding_facts(findings: list[dict[str, Any]]) -> tuple[list[str], list[Decimal | None], FactBook]:
    """Read every finding's disposition and exposure Facts; raises NeedsEngineer (first missing = ask_now)."""
    fb = FactBook({})
    disp: list[str] = []
    expo: list[Decimal | None] = []
    for idx, f in enumerate(findings, start=1):
        fid = str(f.get("id") or f"FND-{idx:03d}")
        sub = FactBook(f)
        qd = Question(
            f"findings[{fid}].eitl_disposition",
            "Decides whether the finding goes to the Consultant, stays internal or is dropped.",
            f"Finding {fid}: send it to the Consultant as an RFI, keep it as an internal note, or dismiss it?",
            f"الملاحظة {fid}: هل نرسلها للاستشاري كاستفسار، أم نحتفظ بها كملاحظة داخلية، أم نستبعدها؟",
            options=[{"value": v} for v in DISPOSITIONS])
        d = sub.get("eitl_disposition", qd, kind="enum", choices=DISPOSITIONS)
        if d is not None and f["eitl_disposition"]["source"].get("type") != "engineer":
            d = None
            sub.used.pop()
            sub._miss(qd, "must be the Engineer's own decision (an engineer source)", None)
        e = None
        if f.get("estimated_cost_exposure") not in (None, ""):
            e = sub.get("estimated_cost_exposure", Question(
                f"findings[{fid}].estimated_cost_exposure", "Internal exposure figure; also used by the leak guard.",
                f"Finding {fid}: what is the estimated cost exposure (cite the estimate or confirm the figure)?",
                f"الملاحظة {fid}: ما قيمة التعرض التقديري للتكلفة (اذكر مصدر التقدير أو أكّد الرقم)؟"), kind="decimal")
        for m in sub.missing:
            m["field"] = m["question"]["field"]
        fb.missing.extend(sub.missing)
        fb.used.extend(sub.used)
        disp.append(str(d) if d is not None else "")
        expo.append(e)
    fb.require_complete()
    return disp, expo, fb


def export_logs(
    items_json_path: Path, out_dir: Path, db_path: Path | None = None
) -> dict[str, Any]:
    data = json.loads(items_json_path.read_text(encoding="utf-8-sig"))
    findings = data.get("findings") or []
    if not findings:
        print("[FAIL] Zero RFI/conflict findings provided in input JSON.", file=sys.stderr)
        sys.exit(2)
    dispositions, exposures, fb = _finding_facts(findings)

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
    for f, disp, exp_val in zip(findings, dispositions, exposures):
        if disp != "SEND_RFI":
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

        if exp_val is not None:  # any size: no threshold decides whether a figure may leak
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
                f.get("discipline") or "",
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

    for idx, (f, disp, exp_val) in enumerate(zip(findings, dispositions, exposures), start=1):
        exposure = float(exp_val) if exp_val is not None else None  # blank when unquantified, never 0
        ws_int.append(
            [
                f.get("id") or f"FND-{idx:03d}",
                disp,
                f.get("discipline") or "",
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
    unquantified = [str(f.get("id") or f"FND-{i:03d}") for i, (f, e) in enumerate(zip(findings, exposures), start=1)
                    if e is None]
    ws_int.cell(tot_row, 5, "Total Estimated Exposure (quantified findings only)").font = FONT_HEADER
    ws_int.cell(tot_row, 5).fill = FILL_NAVY
    ws_int.cell(tot_row, 6, f"=SUM(F2:F{tot_row - 1})").number_format = "#,##0.00"
    ws_int.cell(tot_row, 7, f"Unquantified findings: {len(unquantified)}")
    prov = wb_int.create_sheet("Provenance")
    prov.append(["Fact", "Value", "Source"])
    for u in fb.ledger():
        prov.append([u["field"], u["value"], json.dumps(u["source"], ensure_ascii=False)])
    auto_fit_columns(ws_int)
    wb_int.save(str(internal_path))

    recalc_check = recalculate_and_verify_xlsx(internal_path)

    if db_path and db_path.exists():
        db = TenderGraphDB(db_path)
        g_nodes: list[GraphNode] = []
        g_edges: list[GraphEdge] = []
        for idx, (f, disp, exp_val) in enumerate(zip(findings, dispositions, exposures), start=1):
            fid = f"RFI:{f.get('id') or f'FND-{idx:03d}'}"
            g_nodes.append(
                GraphNode(
                    node_id=fid,
                    node_type="RFI",
                    title=f"{fid} ({disp})",
                    body=str(f.get("internal_summary") or f.get("neutral_consultant_query") or ""),
                    discipline=f.get("discipline") or "",
                    total_amount="" if exp_val is None else str(exp_val),
                    confidence_mode="ENGINEER_CONFIRMED",  # the disposition is an engineer-sourced Fact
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
        "unquantified_findings": unquantified,
        "formula_verification": recalc_check,
        "provenance": fb.ledger(),
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Zero-Hardcode Consultant RFI Log & Internal Risk Tracker Exporter.")
    parser.add_argument("--input-json", required=True, help="JSON file of triaged findings")
    parser.add_argument("--out-dir", required=True, help="Output folder for Excel logs")
    parser.add_argument("--db", help="Optional path to tender_graph.db")
    parser.add_argument("--language", help="Engineer's language for the question envelope (ar | en)")
    args = parser.parse_args()

    try:
        res = export_logs(Path(args.input_json), Path(args.out_dir), Path(args.db) if args.db else None)
    except NeedsEngineer as err:
        emit_needs_engineer(err, language=args.language)
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
