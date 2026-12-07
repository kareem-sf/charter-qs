#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "openpyxl>=3.1.2",
#     "pymupdf>=1.24.0",
#     "pdfplumber>=0.11.0",
#     "ezdxf>=1.3.0",
#     "shapely>=2.0.0",
#     "python-docx>=1.1.0",
# ]
# ///
"""CharterQS v2.1 — Versioned, Full-Detail, Multi-Layer Connected Tender Ingestor.

Zero hardcoded column names, units, sheet names, stopwords, or language regexes:
1. Full Untruncated Storage: preserves 100% of BOQ descriptions, Preambles, Section hierarchies,
   PDF vector pages, DOCX contract paragraphs, CAD texts/layers/areas, and BIM elements.
2. Git-Style Tender Versioning & Addendum Diffs (`REV-00` -> `REV-01`...): automatically detects
   new/modified files, diffs BOQ items (`ADDED_ITEM`, `DELETED_ITEM`, `QTY_CHANGED`, `DESCRIPTION_CHANGED`,
   `UNIT_CHANGED`, `RATE_CHANGED`), and triggers `STALE_PACKAGE_ALERT` on affected RFQ packages.
3. Multi-Layer Graph Connectivity: links `DOCUMENT -> BOQ_SECTION -> BOQ_ITEM <-> PREAMBLE <-> SYSTEM_SCOPE`
   plus Agent `cross_reference_rules` AND pure corpus-IDF BM25 cross-document semantic linking (`SEMANTIC_MATCH`).
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import shutil
import subprocess
import sys
from collections import Counter
from decimal import Decimal
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from openpyxl.utils import get_column_letter  # noqa: E402
from qs_eitl import _ask_order  # noqa: E402
from qs_excel_engine import (  # noqa: E402
    compare_boq_documents,
    confirmation_table,
    contract_form_conflicts,
    fact_probe_conflicts,
    find_contract_form_mentions,
    materialize_openxml_workbook,
    parse_boq_with_schema,
    text_words_figures_conflicts,
)
from qs_graph_db import (  # noqa: E402
    GraphEdge,
    GraphNode,
    TenderGraphDB,
    parse_dxf_drawing,
    stream_parse_ifc,
)
from qs_pdf_vision import overlay_conflict_questions, parse_pdf_boq_with_schema, triage_and_extract_pdf  # noqa: E402
from qs_qto_engine import (  # noqa: E402
    IFC_ELEMENT_CLASSES,
    IFC_MEASURED_SPATIAL_CLASSES,
)
from qs_schedule_engine import schedule_to_graph_entities  # noqa: E402


def _slug(text: str) -> str:
    s = re.sub(r"[^\w\u0600-\u06FF]+", "_", text.strip(), flags=re.UNICODE).strip("_")
    return s.upper() or "GENERAL"


def _dxf_flags(fname: str, nodes: list[GraphNode]) -> list[dict[str, Any]]:
    """Disclose DXF unit / recovery facts that the Engineer must confirm before any quantity is used."""
    out: list[dict[str, Any]] = []
    for dn in nodes:
        md = dn.metadata or {}
        if md.get("unit_scale_to_meters") is None:
            out.append({"file": fname, "flag": "DXF_DRAWING_UNIT_NOT_STATED",
                        "insunits": md.get("insunits_name"),
                        "eitl_prompt": f"'{fname}' does not state a usable drawing unit ($INSUNITS "
                                       f"{md.get('insunits_name')}). Metric quantities stay blank until the Engineer "
                                       "confirms the unit from the title block or drawing notes."})
        if md.get("recovered_from_structure_errors"):
            out.append({"file": fname, "flag": "DXF_RECOVERED_FROM_STRUCTURE_ERRORS",
                        "audit_errors": md.get("audit_errors"),
                        "eitl_prompt": f"'{fname}' was read in recover mode; check its quantities or ask for a "
                                       "clean re-export."})
    return out


def _anomaly_flags(fname: str, anomalies: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Every parse anomaly surfaces as an EITL flag: one flag per anomaly type, listing every instance with its cell."""
    by_type: dict[str, list[dict[str, Any]]] = {}
    for a in anomalies:
        by_type.setdefault(str(a.get("type") or "ANOMALY"), []).append(a)
    out = []
    for t, lst in by_type.items():
        out.append({
            "file": fname, "flag": t, "count": len(lst),
            "instances": [{k: v for k, v in a.items() if k != "type"} for a in lst],
            "eitl_prompt": str(lst[0].get("detail") or t) + (f" (+{len(lst) - 1} more, all listed)" if len(lst) > 1 else ""),
        })
    return out


def _excel_cells(wb_schema: dict[str, Any]) -> dict[str, dict[str, Any]]:
    """Column of each field per bound bill, so a cross-document finding cites the exact cell."""
    out: dict[str, dict[str, Any]] = {}
    for sp in wb_schema.get("sheets") or []:
        cols = sp.get("columns") or {}
        out[str(sp.get("sheet_name"))] = {"description": int(cols.get("description_col") or 0),
                                         "unit": int(cols.get("unit_col") or 0), "qty": int(cols.get("qty_col") or 0),
                                         "rate": int(cols.get("rate_col") or 0), "amount": int(cols.get("amount_col") or 0),
                                         "code": int(cols.get("code_col") or 0)}
    return out


def _workbook_texts(fpath: Path) -> list[tuple[str, str, str]]:
    """Every text cell of a workbook (hidden sheets included) as (file, 'Sheet!A1', text)."""
    import openpyxl

    out: list[tuple[str, str, str]] = []
    wb = openpyxl.load_workbook(str(materialize_openxml_workbook(fpath)), read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    v = getattr(c, "value", None)
                    if isinstance(v, str) and v.strip() and getattr(c, "coordinate", None):
                        out.append((fpath.name, f"{ws.title}!{c.coordinate}", v))
    finally:
        wb.close()
    return out


def ingest_path(
    target: Path,
    db_path: Path,
    contract: dict[str, Any],
    revision_code: str = "",
    revision_label: str = "",
    force_reindex: bool = False,
) -> dict[str, Any]:
    if not target.exists():
        print(f"[FAIL] Path does not exist: {target}", file=sys.stderr)
        sys.exit(2)

    files = [target] if target.is_file() else sorted(p for p in target.rglob("*") if p.is_file())
    base = target if target.is_dir() else target.parent
    supported = {".xlsx", ".xlsm", ".xls", ".pdf", ".dxf", ".dwg", ".ifc", ".rvt", ".docx", ".xer", ".xml"}
    tender_files: list[Path] = []
    excluded_paths: list[dict[str, str]] = []  # disclosed, never silently dropped
    for p in files:
        rel = p.relative_to(base)
        if any(part.startswith(("_", ".")) for part in rel.parts):
            excluded_paths.append({"path": str(rel), "reason": "inside a '_' or '.' folder/name (tool output or hidden)"})
        elif p.suffix.lower() not in supported:
            excluded_paths.append({"path": str(rel), "reason": f"unsupported extension '{p.suffix.lower()}'"})
        else:
            tender_files.append(p)
    if not tender_files:
        print(f"[FAIL] Zero supported tender documents found in {target}", file=sys.stderr)
        sys.exit(2)

    excel_schemas: dict[str, Any] = contract.get("excel_schemas") or {}
    pdf_boq_schemas: dict[str, Any] = contract.get("pdf_boq_schemas") or {}
    pdf_drawing_sets: dict[str, Any] = contract.get("pdf_drawing_sets") or {}
    # Technical render budget only (it changes no number): absent = render every scanned page.
    _crop_cap = contract.get("max_scanned_crops_per_pdf")
    max_scanned_crops = sys.maxsize if _crop_cap is None else int(_crop_cap)
    supersedes_map: dict[str, str] = contract.get("supersedes_files") or {}
    dxf_meta: dict[str, Any] = contract.get("dxf_metadata") or {}
    ifc_meta: dict[str, Any] = contract.get("ifc_metadata") or {}
    pdf_section_rules: list[dict[str, Any]] = contract.get("pdf_section_rules") or []
    cross_ref_rules: list[dict[str, Any]] = contract.get("cross_reference_rules") or []
    explicit_edges_cfg: list[dict[str, Any]] = contract.get("explicit_edges") or []

    contract_hash = hashlib.sha256(
        json.dumps(contract, sort_keys=True, ensure_ascii=False).encode("utf-8")
    ).hexdigest()[:12]

    db = TenderGraphDB(db_path)
    crops_root = db_path.parent / "vision_crops"

    # Pre-check which files actually changed or are brand new
    file_plan: list[tuple[Path, str, str]] = []  # (fpath, combined_sha, file_change_type)
    skipped_cached = 0
    for fpath in tender_files:
        _, raw_sha = db.needs_reindexing(fpath)
        base_sha = raw_sha.split(":")[0]
        combined_sha = f"{base_sha}:{contract_hash}"
        row_manifest = db.conn.execute(
            "SELECT sha256 FROM file_manifest WHERE file_path = ?", (str(fpath),)
        ).fetchone()
        if not force_reindex and row_manifest and row_manifest["sha256"] == combined_sha:
            skipped_cached += 1
            continue
        change_kind = "MODIFIED_FILE" if row_manifest else "NEW_FILE"
        file_plan.append((fpath, combined_sha, change_kind))

    if not file_plan:
        stats = db.summary_stats()
        db.close()
        return {
            "status": "ok",
            "database_path": str(db_path),
            "revision_code": stats["latest_revision"],
            "processed_files": [],
            "skipped_unchanged_cached_files": skipped_cached,
            "reconciliation_reports": {},
            "eitl_action_flags": [],
            "eitl_questions": [],
            "needs_engineer": None,
            "note": "No file changed since the last ingest; flags and questions of that run still apply.",
            "excluded_paths": excluded_paths,
            "graph_summary": stats,
        }

    # Determine active revision code (`REV-00` on initial load, `REV-01+` on new/modified uploads!)
    existing_rev_cnt = db.conn.execute("SELECT COUNT(*) AS cnt FROM revisions").fetchone()["cnt"]
    eff_rev_code = revision_code or ("REV-00" if existing_rev_cnt == 0 else f"REV-{existing_rev_cnt:02d}")
    eff_rev_label = revision_label or (
        "Initial Tender Baseline" if eff_rev_code == "REV-00" else f"Tender Update / Addendum ({eff_rev_code})"
    )

    processed: list[dict[str, Any]] = []
    manual_action_flags: list[dict[str, Any]] = []
    # Questions the documents raise themselves (number conventions, document conflicts, overlays, unit families).
    eitl_questions: list[dict[str, Any]] = []
    rulings: dict[str, Any] = contract.get("engineer_rulings") or {}
    doc_texts: list[tuple[str, str, str]] = []  # (file, locator, text) for cross-document fact checks
    boq_docs: list[tuple[str, list[Any], dict[str, dict[str, Any]]]] = []
    reconciliation_reports: dict[str, Any] = {}
    rev_totals = {"files_added": 0, "files_modified": 0, "items_added": 0, "items_modified": 0, "items_deleted": 0, "stale_packages": 0, "ambiguous_matches": 0}
    system_nodes_map: dict[str, GraphNode] = {}

    def _ensure_system_node(disc_name: str) -> str:
        clean_d = (disc_name or "General").strip() or "General"
        sys_id = f"SYS:{_slug(clean_d)}"
        if sys_id not in system_nodes_map:
            system_nodes_map[sys_id] = GraphNode(
                node_id=sys_id,
                node_type="SYSTEM_SCOPE",
                title=clean_d,
                body=f"Engineering System / Trade Scope: {clean_d}",
                discipline=clean_d,
                system_code=sys_id,
                tracking_stage="VERIFIED",
                first_seen_rev=eff_rev_code,
                last_modified_rev=eff_rev_code,
                source_file="Project Systems Index",
                source_locator=clean_d,
            )
        return sys_id

    for fpath, combined_sha, f_change in file_plan:
        if f_change == "NEW_FILE":
            rev_totals["files_added"] += 1
        else:
            rev_totals["files_modified"] += 1

        ext = fpath.suffix.lower()
        doc_node_id = f"DOC:{fpath.name}"
        db.upsert_nodes(
            [
                GraphNode(
                    node_id=doc_node_id,
                    node_type="DOCUMENT",
                    title=fpath.name,
                    body=f"Format {ext.upper()} ({fpath.stat().st_size:,} bytes) - Indexed in {eff_rev_code} ({f_change})",
                    tracking_stage="VERIFIED",
                    first_seen_rev=eff_rev_code if f_change == "NEW_FILE" else "REV-00",
                    last_modified_rev=eff_rev_code,
                    change_status="ADDED" if (f_change == "NEW_FILE" and eff_rev_code != "REV-00") else ("MODIFIED" if f_change == "MODIFIED_FILE" else "BASELINE"),
                    source_file=fpath.name,
                    source_locator="Document Root",
                    metadata={"size_bytes": fpath.stat().st_size, "change_type": f_change, "revision": eff_rev_code},
                )
            ]
        )

        if f_change == "NEW_FILE" and eff_rev_code != "REV-00":
            db.record_diff(
                revision_code=eff_rev_code,
                entity_id=doc_node_id,
                entity_title=fpath.name,
                entity_type="DOCUMENT",
                diff_kind="NEW_FILE_UPLOADED",
                field_name="file",
                old_value="",
                new_value=f"{fpath.name} ({fpath.stat().st_size:,} bytes)",
                delta_summary=f"New document '{fpath.name}' uploaded in {eff_rev_code}",
                source_locator=fpath.name,
            )

        if ext in (".xlsx", ".xlsm", ".xls"):
            wb_schema = excel_schemas.get(fpath.name)
            if not wb_schema:
                db.close()
                print(
                    f"[FAIL] Missing Agent `WorkbookSchemaContract` for '{fpath.name}' inside --schema-json `excel_schemas`. "
                    f"Run `probe_tender_structure.py` first and synthesize the schema for '{fpath.name}'.",
                    file=sys.stderr,
                )
                sys.exit(3)

            report = parse_boq_with_schema(fpath, {**wb_schema, "engineer_rulings": {
                **(wb_schema.get("engineer_rulings") or {}), **rulings}})
            reconciliation_reports[fpath.name] = report.reconciliation_diagnostics
            manual_action_flags.extend(_anomaly_flags(fpath.name, report.formula_anomalies))
            eitl_questions.extend(report.open_questions)
            # Non-blocking bill findings (hidden scope rows, leaks, units, quantities ...) join the same ordered list.
            eitl_questions.extend(report.pending_confirmations)
            bound = {str(sp.get("sheet_name")) for sp in wb_schema.get("sheets") or []
                     if str(sp.get("sheet_role", "")).upper() == "BOQ_BILL"}
            wb_texts = _workbook_texts(fpath)
            doc_texts.extend(wb_texts)
            for f_n, loc, txt in wb_texts:
                if loc.split("!")[0] in bound:
                    continue
                wa, wq = text_words_figures_conflicts(f_n, loc, txt, rulings, readings=contract.get("stated_readings") or {})
                manual_action_flags.extend(_anomaly_flags(f_n, wa))
                eitl_questions.extend(wq)
            boq_docs.append((fpath.name, report.rows, _excel_cells(wb_schema)))

            boq_item_nodes: list[GraphNode] = []
            cells_by_sheet = _excel_cells(wb_schema)
            struct_nodes: list[GraphNode] = []
            edges: list[GraphEdge] = []
            seen_sections: set[str] = set()
            preamble_ids_by_sheet: dict[str, list[str]] = {}
            seq_by_logical_prefix: Counter[str] = Counter()

            for row in report.rows:
                sys_id = _ensure_system_node(row.discipline)
                sec_title = row.parent_heading or row.sheet_name
                sec_id = f"SEC:{_slug(row.sheet_name)}:{_slug(sec_title)}"

                if sec_id not in seen_sections:
                    seen_sections.add(sec_id)
                    struct_nodes.append(
                        GraphNode(
                            node_id=sec_id,
                            node_type="BOQ_SECTION",
                            title=sec_title,
                            body=f"BOQ Section / Trade Group in {fpath.name} ({row.sheet_name}): {sec_title}",
                            discipline=row.discipline,
                            system_code=sys_id,
                            zone_or_building=row.sheet_name.strip(),
                            tracking_stage="VERIFIED",
                            first_seen_rev=eff_rev_code,
                            last_modified_rev=eff_rev_code,
                            source_file=fpath.name,
                            source_locator=row.sheet_name,
                        )
                    )
                    edges.append(
                        GraphEdge(
                            source_id=doc_node_id,
                            target_id=sec_id,
                            edge_type="CONTAINS_SECTION",
                            reason=f"Workbook '{fpath.name}' contains section '{sec_title}'",
                            source_locator=row.sheet_name,
                        )
                    )
                    edges.append(
                        GraphEdge(
                            source_id=sec_id,
                            target_id=sys_id,
                            edge_type="BELONGS_TO_SYSTEM",
                            reason=f"Section belongs to system '{row.discipline}'",
                            source_locator=row.sheet_name,
                        )
                    )

                if row.row_kind == "PREAMBLE":
                    preamble_ids_by_sheet.setdefault(row.sheet_name, []).append(row.master_boq_id)
                    struct_nodes.append(
                        GraphNode(
                            node_id=row.master_boq_id,
                            node_type="CONTRACT_CLAUSE",
                            title=f"BOQ Preamble / Pricing Note ({row.sheet_name}!R{row.row_number})",
                            body=row.raw_description,  # 100% UNTRUNCATED!
                            discipline=row.discipline,
                            system_code=sys_id,
                            zone_or_building=row.sheet_name.strip(),
                            tracking_stage="VERIFIED",
                            first_seen_rev=eff_rev_code,
                            last_modified_rev=eff_rev_code,
                            source_file=fpath.name,
                            source_locator=f"{row.sheet_name}!R{row.row_number}",
                        )
                    )
                    edges.append(
                        GraphEdge(
                            source_id=sec_id,
                            target_id=row.master_boq_id,
                            edge_type="GOVERNED_BY_PREAMBLE",
                            reason=f"Governing BOQ Preamble on {row.sheet_name} row {row.row_number}",
                            source_locator=f"{row.sheet_name}!R{row.row_number}",
                        )
                    )
                    edges.append(
                        GraphEdge(
                            source_id=row.master_boq_id,
                            target_id=sys_id,
                            edge_type="BELONGS_TO_SYSTEM",
                            reason="Preamble governs system scope",
                            source_locator=f"{row.sheet_name}!R{row.row_number}",
                        )
                    )

                elif row.row_kind in ("MEASURED_ITEM", "PROVISIONAL_SUM", "RATE_ONLY"):
                    status = "RFI_CONFLICT" if row.anomalies else "OK"  # every row anomaly also reaches a flag
                    if row.row_kind == "PROVISIONAL_SUM":
                        stage = "PROVISIONAL_SUM"
                    elif row.row_kind == "RATE_ONLY":
                        stage = "RATE_ONLY"
                    else:
                        stage = "UNASSIGNED"

                    base_lkey = f"{row.sheet_name.strip()}::{_slug(sec_title)}::{row.item_code.strip()}" if row.item_code.strip() else f"{row.sheet_name.strip()}::{_slug(sec_title)}::{row.raw_description.strip()}"
                    seq_by_logical_prefix[base_lkey] += 1
                    occ = seq_by_logical_prefix[base_lkey]
                    logical_key = base_lkey if occ == 1 else f"{base_lkey}#{occ}"

                    bnode = GraphNode(
                        node_id=row.master_boq_id,
                        node_type="BOQ_ITEM",
                        title=f"{row.item_code or f'R{row.row_number}'}: {row.raw_description}",
                        body=row.full_inherited_description,  # 100% UNTRUNCATED!
                        discipline=row.discipline,
                        system_code=sys_id,
                        zone_or_building=row.sheet_name.strip(),
                        tracking_stage=stage,
                        logical_key=logical_key,
                        first_seen_rev=eff_rev_code,
                        last_modified_rev=eff_rev_code,
                        quantity=row.quantity,
                        unit=row.unit,
                        unit_rate=row.rate,
                        total_amount=row.amount,
                        confidence_mode="EXTRACTED_CODE",
                        status_flag=status,
                        source_file=fpath.name,
                        source_locator=f"{row.sheet_name}!R{row.row_number}",
                        metadata={
                            "row_kind": row.row_kind,
                            "item_code": row.item_code,
                            "raw_description": row.raw_description,
                            "parent_heading": row.parent_heading,
                            "preamble": row.preamble_context,
                            "formula_str": row.formula_str,
                            "is_hidden_row": row.is_hidden_row,
                            "anomalies": row.anomalies,
                            # The exact cell of each value, so every later step cites the cell it carries.
                            "cells": {k: f"{row.sheet_name}!{get_column_letter(c)}{row.row_number}"
                                      for k, c in (cells_by_sheet.get(row.sheet_name) or {}).items() if c},
                        },
                    )
                    boq_item_nodes.append(bnode)

            # Diff BOQ items against prior revision if modifying an existing file or superseding a prior BOQ!
            prior_files: list[str] = []
            if f_change == "MODIFIED_FILE":
                prior_files.append(fpath.name)
            if fpath.name in supersedes_map:
                prior_files.append(supersedes_map[fpath.name])

            diff_stats = db.diff_and_prepare_boq_revision(eff_rev_code, boq_item_nodes, prior_files)
            rev_totals["items_added"] += diff_stats["added"]
            rev_totals["items_modified"] += diff_stats["modified"]
            rev_totals["items_deleted"] += diff_stats["deleted"]
            rev_totals["stale_packages"] += diff_stats["stale_packages"]
            rev_totals["ambiguous_matches"] += diff_stats["ambiguous_matches"]
            if diff_stats["ambiguous_matches"]:
                manual_action_flags.append({
                    "file": fpath.name, "flag": "REVISION_AMBIGUOUS_MATCH", "count": diff_stats["ambiguous_matches"],
                    "eitl_prompt": "Some revised BOQ items match several prior items equally (see AMBIGUOUS_MATCH diffs); "
                                   "ask the Engineer which prior item each one revises."})

            # Build edges using final preserved `node_id`s on `boq_item_nodes`
            for bnode in boq_item_nodes:
                meta = bnode.metadata
                sh_name = bnode.zone_or_building
                sec_id = f"SEC:{_slug(sh_name)}:{_slug(meta.get('parent_heading') or sh_name)}"
                edges.append(
                    GraphEdge(
                        source_id=sec_id,
                        target_id=bnode.node_id,
                        edge_type="CONTAINS_ITEM",
                        reason=f"Section contains item at {bnode.source_locator}",
                        source_locator=bnode.source_locator,
                    )
                )
                edges.append(
                    GraphEdge(
                        source_id=bnode.node_id,
                        target_id=doc_node_id,
                        edge_type="INHERITS_CONTEXT",
                        reason=f"Extracted from {bnode.source_locator}",
                        source_locator=bnode.source_locator,
                    )
                )
                edges.append(
                    GraphEdge(
                        source_id=bnode.node_id,
                        target_id=bnode.system_code,
                        edge_type="BELONGS_TO_SYSTEM",
                        reason=f"Item belongs to {bnode.discipline}",
                        source_locator=bnode.source_locator,
                    )
                )
                # Connect item to every preamble / pricing note of its sheet
                for pid in preamble_ids_by_sheet.get(sh_name, []):
                    edges.append(
                        GraphEdge(
                            source_id=bnode.node_id,
                            target_id=pid,
                            edge_type="GOVERNED_BY_PREAMBLE",
                            reason="Governed by sheet preamble/pricing note",
                            source_locator=bnode.source_locator,
                        )
                    )

            wb_qa_nodes: list[GraphNode] = []
            for a_idx, anom in enumerate(report.formula_anomalies, start=1):
                a_sheet = str(anom.get("sheet") or "Workbook")
                a_row = anom.get("row", "")
                a_type = str(anom.get("type") or "WORKBOOK_ANOMALY")
                a_det = str(anom.get("detail") or a_type)
                rfi_id = f"RFI:WB:{fpath.stem}:{a_idx:03d}"
                wb_qa_nodes.append(
                    GraphNode(
                        node_id=rfi_id,
                        node_type="RFI",
                        title=f"{a_type}: {a_sheet}{f'!R{a_row}' if a_row else ''}",
                        body=a_det,
                        discipline="Commercial & QA Audit",
                        system_code=_ensure_system_node("Commercial & QA Audit"),
                        tracking_stage="OPEN_RFI",
                        first_seen_rev=eff_rev_code,
                        last_modified_rev=eff_rev_code,
                        status_flag="RFI_CONFLICT",
                        source_file=fpath.name,
                        source_locator=f"{a_sheet}{f'!R{a_row}' if a_row else ''}",
                        metadata={"anomaly_type": a_type, "detail": a_det},
                    )
                )
                edges.append(GraphEdge(source_id=doc_node_id, target_id=rfi_id, edge_type="TRIGGERS_RFI", reason=a_type, source_locator=a_sheet))
                edges.append(GraphEdge(source_id=rfi_id, target_id=_ensure_system_node("Commercial & QA Audit"), edge_type="BELONGS_TO_SYSTEM", reason="Workbook QA Flag"))

            if report.hidden_sheets:
                hid_id = f"RFI:HIDDEN:{fpath.stem}"
                hid_preview = ", ".join(report.hidden_sheets[:12]) + (f" (+{len(report.hidden_sheets)-12} more)" if len(report.hidden_sheets) > 12 else "")
                wb_qa_nodes.append(
                    GraphNode(
                        node_id=hid_id,
                        node_type="RFI",
                        title=f"Hidden Worksheets Isolated ({len(report.hidden_sheets)} hidden tabs in {fpath.name})",
                        body=f"Workbook '{fpath.name}' contains {len(report.hidden_sheets)} hidden worksheets isolated from active BOQ pricing: {hid_preview}. Verify no scope or addendum rates are buried in hidden tabs.",
                        discipline="Commercial & QA Audit",
                        system_code=_ensure_system_node("Commercial & QA Audit"),
                        tracking_stage="VERIFIED",
                        first_seen_rev=eff_rev_code,
                        last_modified_rev=eff_rev_code,
                        status_flag="RFI_CONFLICT",
                        source_file=fpath.name,
                        source_locator=f"{len(report.hidden_sheets)} hidden sheets",
                        metadata={"hidden_sheets_count": len(report.hidden_sheets), "hidden_sheets": report.hidden_sheets},
                    )
                )
                edges.append(GraphEdge(source_id=doc_node_id, target_id=hid_id, edge_type="TRIGGERS_RFI", reason="Hidden sheets isolated"))
                edges.append(GraphEdge(source_id=hid_id, target_id=_ensure_system_node("Commercial & QA Audit"), edge_type="BELONGS_TO_SYSTEM", reason="Workbook QA Flag"))

            db.upsert_nodes(list(system_nodes_map.values()) + struct_nodes + boq_item_nodes + wb_qa_nodes)
            db.upsert_edges(edges)
            db.record_manifest(
                fpath,
                combined_sha,
                ext,
                "OK",
                f"{report.measured_items_count} measured items, {len(report.formula_anomalies)} anomalies",
                revision_code=eff_rev_code,
                change_type=f_change,
            )
            processed.append(
                {
                    "file": fpath.name,
                    "type": "BOQ_EXCEL",
                    "change_type": f_change,
                    "measured_items": report.measured_items_count,
                    "hidden_sheets": report.hidden_sheets,
                    "hidden_rows": report.hidden_rows_count,
                    "anomalies_count": len(report.formula_anomalies),
                    "revision_diff": diff_stats,
                    "reconciliation": report.reconciliation_diagnostics,
                }
            )

        elif ext == ".pdf":
            pdf_res = triage_and_extract_pdf(fpath, crops_dir=crops_root / fpath.stem, max_scanned_crops=max_scanned_crops, max_chars_per_page=None)
            manual_action_flags.extend(_anomaly_flags(fpath.name, pdf_res.text_overlay_findings))
            eitl_questions.extend(overlay_conflict_questions(fpath.name, pdf_res.text_overlay_findings, rulings))
            for p_pg in pdf_res.pages:
                if p_pg.mode != "VECTOR_TEXT" or not p_pg.extracted_text:
                    continue
                doc_texts.append((fpath.name, f"Page {p_pg.page_number}", p_pg.extracted_text))
                wa, wq = text_words_figures_conflicts(fpath.name, f"Page {p_pg.page_number}", p_pg.extracted_text, rulings,
                                              readings=contract.get("stated_readings") or {})
                manual_action_flags.extend(_anomaly_flags(fpath.name, wa))
                eitl_questions.extend(wq)
            p_nodes: list[GraphNode] = []
            p_edges: list[GraphEdge] = []
            compiled_rules = [
                (rule, re.compile(str(rule["regex"]), re.IGNORECASE))
                for rule in pdf_section_rules
                if rule.get("regex")
            ]
            spec_best_by_id: dict[str, tuple[int, GraphNode, list[GraphEdge]]] = {}
            spec_occurrences: dict[str, list[dict[str, Any]]] = {}
            for p in pdf_res.pages:
                pid = f"PAGE:{fpath.stem}:P{p.page_number}"
                if p.mode == "SCANNED_NEEDS_VISION":
                    manual_action_flags.append(
                        {
                            "file": fpath.name,
                            "page": p.page_number,
                            "flag": "SCANNED_PAGE_VISION_REQUIRED",
                            "crop_png": p.crop_image_path,
                            **({} if p.crop_image_path else
                               {"note": "No crop rendered: max_scanned_crops_per_pdf reached; render this page."}),
                        }
                    )
                    p_nodes.append(
                        GraphNode(
                            node_id=pid,
                            node_type="DOCUMENT_PAGE",
                            title=f"{fpath.name} - Page {p.page_number} [SCANNED - NEEDS VISION]",
                            body="Scanned drawing or image page requiring LLM Vision inspection.",
                            tracking_stage="PENDING_VISION",
                            first_seen_rev=eff_rev_code,
                            last_modified_rev=eff_rev_code,
                            status_flag="RFI_CONFLICT",
                            source_file=fpath.name,
                            source_locator=f"Page {p.page_number}",
                            metadata={"mode": "SCANNED_NEEDS_VISION", "crop_png": p.crop_image_path, "page": p.page_number},
                        )
                    )
                    p_edges.append(
                        GraphEdge(source_id=doc_node_id, target_id=pid, edge_type="CONTAINS_ITEM", reason=f"Page {p.page_number}")
                    )
                    continue

                first_line = next((ln.strip() for ln in p.extracted_text.splitlines() if ln.strip()), f"Page {p.page_number}")
                p_nodes.append(
                    GraphNode(
                        node_id=pid,
                        node_type="DOCUMENT_PAGE",
                        title=f"{fpath.name} p.{p.page_number}: {first_line[:90]}",
                        body=p.extracted_text,  # FULL UNTRUNCATED PAGE TEXT!
                        tracking_stage="VERIFIED",
                        first_seen_rev=eff_rev_code,
                        last_modified_rev=eff_rev_code,
                        source_file=fpath.name,
                        source_locator=f"Page {p.page_number}",
                        metadata={"mode": "VECTOR_TEXT", "char_count": p.char_count, "page": p.page_number},
                    )
                )
                p_edges.append(
                    GraphEdge(source_id=doc_node_id, target_id=pid, edge_type="CONTAINS_ITEM", reason=f"Page {p.page_number}")
                )

                # Detect Table-of-Contents pages structurally (>= 5 lines ending with dot leaders or spaced page numbers)
                page_lines = [ln.strip() for ln in p.extracted_text.splitlines() if ln.strip()]
                toc_like_lines = sum(
                    1 for ln in page_lines
                    if re.search(r"(?:\.\s*){3,}\d{1,4}\s*$|\s{3,}\d{1,4}\s*$", ln)
                )
                standalone_pnum_lines = sum(1 for ln in page_lines if re.fullmatch(r"\d{1,4}", ln))
                is_toc_page = (
                    (p.page_number <= 15 and (toc_like_lines >= 5 or standalone_pnum_lines >= 8))
                    or ("table of contents" in p.extracted_text[:250].lower())
                )

                for rule, rx in compiled_rules:
                    target_files = rule.get("files")
                    if target_files and fpath.name not in target_files:
                        continue
                    r_start_p = int(rule.get("start_page") or 1)
                    r_end_p = int(rule.get("end_page") or pdf_res.total_pages)
                    if not (r_start_p <= p.page_number <= r_end_p):
                        continue
                    r_disc = str(rule.get("discipline", "General"))
                    sys_id = _ensure_system_node(r_disc) if r_disc != "General" else ""
                    for m in rx.finditer(p.extracted_text):
                        raw_m = m.group(1) if m.lastindex else m.group(0)
                        norm_m = re.sub(r"\s+", " ", raw_m.strip())
                        nid = str(rule.get("id_template", "SPEC:{match}")).format(
                            match=norm_m,
                            match_upper=norm_m.upper(),
                            match_compact=re.sub(r"\s+", "", norm_m).upper(),
                            file=fpath.stem,
                            page=p.page_number,
                        )
                        # Compute structural definition priority: 3 = non-TOC line-start heading, 2 = non-TOC inline, 1 = TOC
                        line_prefix = p.extracted_text[p.extracted_text.rfind("\n", 0, m.start()) + 1 : m.start()]
                        is_line_start = len(line_prefix.strip()) <= 4
                        prio = 1 if is_toc_page else (3 if is_line_start else 2)
                        spec_occurrences.setdefault(nid, []).append(
                            {"page": p.page_number, "class": {1: "TOC_LIKE_PAGE", 2: "INLINE", 3: "LINE_START"}[prio]})
                        prev_entry = spec_best_by_id.get(nid)
                        if prev_entry is not None and prio <= prev_entry[0]:
                            continue
                        ntitle = str(rule.get("title_template", "{match}")).format(
                            match=norm_m, file=fpath.name, page=p.page_number
                        )
                        snode = GraphNode(
                            node_id=nid,
                            node_type=str(rule.get("node_type", "SPEC_SECTION")),
                            title=ntitle,
                            body=p.extracted_text,
                            discipline=r_disc,
                            system_code=sys_id,
                            tracking_stage="VERIFIED",
                            first_seen_rev=eff_rev_code,
                            last_modified_rev=eff_rev_code,
                            source_file=fpath.name,
                            source_locator=f"Page {p.page_number}",
                        )
                        sedges = [GraphEdge(source_id=nid, target_id=pid, edge_type="INHERITS_CONTEXT", reason=f"Primary definition on Page {p.page_number}")]
                        if sys_id:
                            sedges.append(GraphEdge(source_id=nid, target_id=sys_id, edge_type="BELONGS_TO_SYSTEM", reason=f"Spec governs {r_disc}"))
                        spec_best_by_id[nid] = (prio, snode, sedges)

            for s_nid, (win_prio, win_snode, win_sedges) in spec_best_by_id.items():
                occ = spec_occurrences.get(s_nid, [])
                win_snode.metadata = {**(win_snode.metadata or {}), "occurrences": occ,
                                      "selection_basis": "first page in the highest structural class "
                                                         "(LINE_START > INLINE > TOC_LIKE_PAGE); all pages listed"}
                top_cls = {1: "TOC_LIKE_PAGE", 2: "INLINE", 3: "LINE_START"}[win_prio]
                if sum(1 for o in occ if o["class"] == top_cls) > 1:
                    manual_action_flags.append({
                        "file": fpath.name, "flag": "SPEC_DEFINITION_PAGE_CANDIDATES", "node_id": s_nid,
                        "candidate_pages": [o["page"] for o in occ if o["class"] == top_cls],
                        "note": "Same section reference found at the start of a line on several pages; the first is "
                                "linked. Confirm which page defines it."})
                p_nodes.append(win_snode)
                p_edges.extend(win_sedges)

            if fpath.name in pdf_drawing_sets:
                dset_cfg = pdf_drawing_sets[fpath.name] or {}
                d_disc = str(dset_cfg.get("discipline") or "General")
                d_sys_id = _ensure_system_node(d_disc)
                sheet_rx_str = dset_cfg.get("sheet_code_regex")
                sheet_rx = re.compile(str(sheet_rx_str), re.IGNORECASE) if sheet_rx_str else None
                disc_map: list[dict[str, Any]] = dset_cfg.get("page_discipline_rules") or []

                if pdf_res.vector_pages_count > 0:
                    seen_drw_ids: set[str] = set()
                    for p in pdf_res.pages:
                        if p.mode != "VECTOR_TEXT":
                            continue
                        p_disc = d_disc
                        txt_low = p.extracted_text.lower()
                        hit_discs = list(dict.fromkeys(
                            str(drm.get("discipline") or d_disc) for drm in disc_map
                            if str(drm.get("text_contains") or "").lower()
                            and str(drm.get("text_contains")).lower() in txt_low))
                        if len(hit_discs) == 1:
                            p_disc = hit_discs[0]
                        elif len(hit_discs) > 1:
                            manual_action_flags.append({
                                "file": fpath.name, "page": p.page_number, "flag": "DRAWING_DISCIPLINE_AMBIGUOUS",
                                "candidates": hit_discs,
                                "note": f"Several page_discipline_rules match; page kept under '{d_disc}' until confirmed."})
                        p_sys = _ensure_system_node(p_disc)
                        sh_code = f"{fpath.stem}-P{p.page_number}"
                        if sheet_rx:
                            m_sh = sheet_rx.search(p.extracted_text)
                            if m_sh:
                                sh_code = re.sub(r"\s+", "", (m_sh.group(1) if m_sh.lastindex else m_sh.group(0)).strip()).upper()
                        drw_id = f"DRW:{sh_code}"
                        if drw_id in seen_drw_ids:
                            drw_id = f"DRW:{sh_code}:P{p.page_number}"
                        seen_drw_ids.add(drw_id)
                        lines_ne = [ln.strip() for ln in p.extracted_text.splitlines() if len(ln.strip()) > 3]
                        sh_title = f"Drawing {sh_code} ({fpath.name} p.{p.page_number})"
                        p_nodes.append(
                            GraphNode(
                                node_id=drw_id,
                                node_type="DRAWING",
                                title=sh_title,
                                body="\n".join(lines_ne[:30]),
                                discipline=p_disc,
                                system_code=p_sys,
                                tracking_stage="VERIFIED",
                                first_seen_rev=eff_rev_code,
                                last_modified_rev=eff_rev_code,
                                source_file=fpath.name,
                                source_locator=f"Sheet p.{p.page_number}",
                                metadata={"sheet_code": sh_code, "page": p.page_number, "format": "VECTOR_PDF_DRAWING"},
                            )
                        )
                        p_edges.append(GraphEdge(source_id=doc_node_id, target_id=drw_id, edge_type="CONTAINS_ITEM", reason=f"Drawing sheet p.{p.page_number}"))
                        p_edges.append(GraphEdge(source_id=drw_id, target_id=p_sys, edge_type="BELONGS_TO_SYSTEM", reason=f"Drawing in {p_disc}"))
                else:
                    # Scanned multi-sheet drawing volume: create a structured DRAWING volume node linked to its system(s)
                    vol_code = str(dset_cfg.get("volume_code") or fpath.stem)
                    drw_id = f"DRW:{_slug(vol_code)}"
                    p_nodes.append(
                        GraphNode(
                            node_id=drw_id,
                            node_type="DRAWING",
                            title=f"Drawing Volume: {fpath.name} ({pdf_res.total_pages} A1/A3 sheets)",
                            body=str(dset_cfg.get("scope_summary") or f"Scanned engineering drawing set '{fpath.name}' ({pdf_res.total_pages} sheets) covering {d_disc}."),
                            discipline=d_disc,
                            system_code=d_sys_id,
                            tracking_stage="PENDING_VISION",
                            first_seen_rev=eff_rev_code,
                            last_modified_rev=eff_rev_code,
                            source_file=fpath.name,
                            source_locator=f"Pages 1-{pdf_res.total_pages}",
                            metadata={"sheets_count": pdf_res.total_pages, "format": "SCANNED_PDF_DRAWING_SET"},
                        )
                    )
                    p_edges.append(GraphEdge(source_id=doc_node_id, target_id=drw_id, edge_type="CONTAINS_ITEM", reason=f"{pdf_res.total_pages} drawing sheets"))
                    p_edges.append(GraphEdge(source_id=drw_id, target_id=d_sys_id, edge_type="BELONGS_TO_SYSTEM", reason=f"Drawing set for {d_disc}"))
                    for extra_d in (dset_cfg.get("additional_disciplines") or []):
                        ex_sys = _ensure_system_node(str(extra_d))
                        p_edges.append(GraphEdge(source_id=drw_id, target_id=ex_sys, edge_type="BELONGS_TO_SYSTEM", reason=f"Drawing set also covers {extra_d}"))

            pdf_boq_diff_stats: dict[str, int] = {}
            pdf_boq_measured_cnt = 0
            if fpath.name in pdf_boq_schemas:
                pdf_rows = parse_pdf_boq_with_schema(fpath, {**pdf_boq_schemas[fpath.name], "engineer_rulings": {
                    **(pdf_boq_schemas[fpath.name].get("engineer_rulings") or {}), **rulings}})
                manual_action_flags.extend(_anomaly_flags(fpath.name, pdf_rows.anomalies))
                manual_action_flags.extend(_anomaly_flags(fpath.name, pdf_rows.number_anomalies))
                if pdf_rows.unverified_qty_rows:
                    manual_action_flags.append({
                        "file": fpath.name, "flag": "PDF_QUANTITY_NOT_VERIFIED", "count": len(pdf_rows.unverified_qty_rows),
                        "instances": pdf_rows.unverified_qty_rows,
                        "eitl_prompt": f"{len(pdf_rows.unverified_qty_rows)} PDF bill quantities could not be read one "
                                       "way; read them from the page image before pricing (all listed)."})
                if pdf_rows.no_actionable_rows:
                    manual_action_flags.append({
                        "file": fpath.name, "flag": "PDF_BILL_NO_ACTIONABLE_ROWS", "count": 1,
                        "eitl_prompt": "The PDF bill schema produced no priceable row; check the schema against the probe."})
                row_anoms = [{"type": a.split(":")[0], "sheet": r.sheet_name, "row": r.row_number,
                              "detail": f"{r.master_boq_id} ({r.item_code}) {r.raw_description[:60]!r}: {a}"}
                             for r in pdf_rows for a in r.anomalies
                             if a.split(":")[0] not in ("UNVERIFIED_PDF_QTY", "UNREADABLE_PDF_QTY", "MULTILINE_CELL_UNVERIFIED")]
                manual_action_flags.extend(_anomaly_flags(fpath.name, row_anoms))
                eitl_questions.extend(pdf_rows.open_questions)
                eitl_questions.extend(getattr(pdf_rows, "pending_confirmations", []))
                boq_docs.append((fpath.name, list(pdf_rows), {z: {"pdf": True} for z in {r.sheet_name for r in pdf_rows}}))
                pdf_boq_nodes: list[GraphNode] = []
                seen_p_secs: set[str] = set()
                seq_p_lkey: Counter[str] = Counter()
                for row in pdf_rows:
                    sys_id = _ensure_system_node(row.discipline)
                    sec_title = row.parent_heading or row.sheet_name
                    sec_id = f"SEC:{_slug(row.sheet_name)}:{_slug(sec_title)}"
                    if sec_id not in seen_p_secs:
                        seen_p_secs.add(sec_id)
                        p_nodes.append(
                            GraphNode(
                                node_id=sec_id,
                                node_type="BOQ_SECTION",
                                title=sec_title,
                                body=f"PDF Schedule Section in {fpath.name} ({row.sheet_name}): {sec_title}",
                                discipline=row.discipline,
                                system_code=sys_id,
                                zone_or_building=row.sheet_name,
                                tracking_stage="VERIFIED",
                                first_seen_rev=eff_rev_code,
                                last_modified_rev=eff_rev_code,
                                source_file=fpath.name,
                                source_locator=f"Page {row.row_number // 1000}",
                            )
                        )
                        p_edges.append(GraphEdge(source_id=doc_node_id, target_id=sec_id, edge_type="CONTAINS_SECTION", reason=f"Contains section '{sec_title}'"))
                        p_edges.append(GraphEdge(source_id=sec_id, target_id=sys_id, edge_type="BELONGS_TO_SYSTEM", reason=f"Belongs to {row.discipline}"))
                    if row.row_kind in ("MEASURED_ITEM", "PROVISIONAL_SUM", "RATE_ONLY"):
                        pdf_boq_measured_cnt += 1 if row.row_kind == "MEASURED_ITEM" else 0
                        stg = "PROVISIONAL_SUM" if row.row_kind == "PROVISIONAL_SUM" else ("RATE_ONLY" if row.row_kind == "RATE_ONLY" else "UNASSIGNED")
                        base_lk = f"{row.sheet_name}::{_slug(sec_title)}::{row.item_code}" if row.item_code else f"{row.sheet_name}::{_slug(sec_title)}::{row.raw_description}"
                        seq_p_lkey[base_lk] += 1
                        occ_p = seq_p_lkey[base_lk]
                        lkey_p = base_lk if occ_p == 1 else f"{base_lk}#{occ_p}"
                        pno_loc = f"Page {row.row_number // 1000}"
                        pdf_boq_nodes.append(
                            GraphNode(
                                node_id=row.master_boq_id,
                                node_type="BOQ_ITEM",
                                title=f"{row.item_code or 'Item'}: {row.raw_description}",
                                body=row.full_inherited_description,
                                discipline=row.discipline,
                                system_code=sys_id,
                                zone_or_building=row.sheet_name,
                                tracking_stage=stg,
                                logical_key=lkey_p,
                                first_seen_rev=eff_rev_code,
                                last_modified_rev=eff_rev_code,
                                quantity=row.quantity,
                                unit=row.unit,
                                unit_rate=row.rate,
                                total_amount=row.amount,
                                confidence_mode="EXTRACTED_CODE",
                                status_flag="RFI_CONFLICT" if row.anomalies else "OK",
                                source_file=fpath.name,
                                source_locator=pno_loc,
                                metadata={
                                    "row_kind": row.row_kind,
                                    "item_code": row.item_code,
                                    "spec_ref": row.preamble_context,
                                    "raw_description": row.raw_description,
                                    "parent_heading": row.parent_heading,
                                    "preamble": row.preamble_context,
                                    "formula_str": "",
                                    "anomalies": list(row.anomalies),
                                },
                            )
                        )
                prior_p_files: list[str] = []
                if f_change == "MODIFIED_FILE":
                    prior_p_files.append(fpath.name)
                if fpath.name in supersedes_map:
                    prior_p_files.append(supersedes_map[fpath.name])
                pdf_boq_diff_stats = db.diff_and_prepare_boq_revision(eff_rev_code, pdf_boq_nodes, prior_p_files)
                rev_totals["items_added"] += pdf_boq_diff_stats["added"]
                rev_totals["items_modified"] += pdf_boq_diff_stats["modified"]
                rev_totals["items_deleted"] += pdf_boq_diff_stats["deleted"]
                rev_totals["stale_packages"] += pdf_boq_diff_stats["stale_packages"]
                rev_totals["ambiguous_matches"] += pdf_boq_diff_stats["ambiguous_matches"]
                if pdf_boq_diff_stats["ambiguous_matches"]:
                    manual_action_flags.append({
                        "file": fpath.name, "flag": "REVISION_AMBIGUOUS_MATCH", "count": pdf_boq_diff_stats["ambiguous_matches"],
                        "eitl_prompt": "Some revised BOQ items match several prior items equally (see AMBIGUOUS_MATCH diffs); "
                                       "ask the Engineer which prior item each one revises."})
                for bnode in pdf_boq_nodes:
                    meta_b = bnode.metadata
                    sec_id_b = f"SEC:{_slug(bnode.zone_or_building)}:{_slug(meta_b.get('parent_heading') or bnode.zone_or_building)}"
                    p_edges.append(GraphEdge(source_id=sec_id_b, target_id=bnode.node_id, edge_type="CONTAINS_ITEM", reason=f"Contains {bnode.title[:60]}", source_locator=bnode.source_locator))
                    p_edges.append(GraphEdge(source_id=bnode.node_id, target_id=doc_node_id, edge_type="INHERITS_CONTEXT", reason=f"Extracted from {bnode.source_locator}", source_locator=bnode.source_locator))
                    p_edges.append(GraphEdge(source_id=bnode.node_id, target_id=bnode.system_code, edge_type="BELONGS_TO_SYSTEM", reason=f"Belongs to {bnode.discipline}", source_locator=bnode.source_locator))
                p_nodes.extend(pdf_boq_nodes)

            db.upsert_nodes(list(system_nodes_map.values()) + p_nodes)
            db.upsert_edges(p_edges)
            db.record_manifest(
                fpath,
                combined_sha,
                ext,
                "OK",
                f"{pdf_res.total_pages} pages ({pdf_res.scanned_pages_count} scanned)",
                revision_code=eff_rev_code,
                change_type=f_change,
            )
            processed.append(
                {
                    "file": fpath.name,
                    "type": "PDF",
                    "change_type": f_change,
                    "pages": pdf_res.total_pages,
                    "scanned_pages_needing_llm_vision": pdf_res.scanned_pages_count,
                    "tables_extracted": len(pdf_res.extracted_tables),
                    "pdf_boq_measured_items": pdf_boq_measured_cnt,
                    "pdf_boq_revision_diff": pdf_boq_diff_stats,
                }
            )

        elif ext == ".dxf":
            try:
                dm = dxf_meta.get(fpath.name) or {}
                disc = str(dm.get("discipline", "General"))
                sys_id = _ensure_system_node(disc)
                d_nodes, d_edges = parse_dxf_drawing(
                    fpath, discipline=disc, drawing_code=str(dm.get("drawing_code", fpath.stem))
                )
                for dn in d_nodes:
                    dn.system_code = sys_id
                    dn.first_seen_rev = eff_rev_code
                    dn.last_modified_rev = eff_rev_code
                    d_edges.append(GraphEdge(source_id=doc_node_id, target_id=dn.node_id, edge_type="CONTAINS_ITEM", reason="CAD Modelspace"))
                    d_edges.append(GraphEdge(source_id=dn.node_id, target_id=sys_id, edge_type="BELONGS_TO_SYSTEM", reason=f"Drawing in {disc}"))
                db.upsert_nodes(list(system_nodes_map.values()) + d_nodes)
                db.upsert_edges(d_edges)
                db.record_manifest(fpath, combined_sha, ext, "OK", revision_code=eff_rev_code, change_type=f_change)
                manual_action_flags.extend(_dxf_flags(fpath.name, d_nodes))
                processed.append({"file": fpath.name, "type": "CAD_DXF", "drawings_indexed": len(d_nodes)})
            except Exception as exc:  # one unreadable file must never abort the whole tender ingestion
                db.record_manifest(fpath, combined_sha, ext, "PARSE_FAILED", str(exc)[:300], revision_code=eff_rev_code, change_type=f_change)
                manual_action_flags.append({
                    "file": fpath.name,
                    "flag": "CAD_DXF_UNREADABLE",
                    "eitl_prompt": f"DXF drawing '{fpath.name}' could not be parsed ({str(exc)[:160]}). Ask the Engineer for a clean re-export.",
                })

        elif ext == ".dwg":
            dwg2dxf = shutil.which("dwg2dxf")
            if dwg2dxf:
                out_dxf = db_path.parent / "converted_dxf" / f"{fpath.stem}.dxf"
                out_dxf.parent.mkdir(parents=True, exist_ok=True)
                subprocess.run([dwg2dxf, "-o", str(out_dxf), str(fpath)], check=True, capture_output=True)
                dm = dxf_meta.get(fpath.name) or {}
                disc = str(dm.get("discipline", "General"))
                sys_id = _ensure_system_node(disc)
                d_nodes, d_edges = parse_dxf_drawing(
                    out_dxf, discipline=disc, drawing_code=str(dm.get("drawing_code", fpath.stem))
                )
                for dn in d_nodes:
                    dn.system_code = sys_id
                    d_edges.append(GraphEdge(source_id=dn.node_id, target_id=sys_id, edge_type="BELONGS_TO_SYSTEM", reason=f"Drawing in {disc}"))
                db.upsert_nodes(list(system_nodes_map.values()) + d_nodes)
                db.upsert_edges(d_edges)
                db.record_manifest(fpath, combined_sha, ext, "CONVERTED_TO_DXF", revision_code=eff_rev_code, change_type=f_change)
                manual_action_flags.extend(_dxf_flags(fpath.name, d_nodes))
                processed.append({"file": fpath.name, "type": "CAD_DWG_CONVERTED", "drawings_indexed": len(d_nodes)})
            else:
                db.record_manifest(fpath, combined_sha, ext, "NEEDS_DXF_OR_VECTOR_PDF", revision_code=eff_rev_code, change_type=f_change)
                manual_action_flags.append(
                    {
                        "file": fpath.name,
                        "flag": "BINARY_DWG_CONVERTER_ABSENT",
                        "eitl_prompt": f"Binary DWG '{fpath.name}' detected without local dwg2dxf converter. Ask Engineer for DXF export or Vector PDF plot.",
                    }
                )

        elif ext == ".ifc":
            try:
                im = ifc_meta.get(fpath.name) or {}
                disc = str(im.get("discipline", "General"))
                sys_id = _ensure_system_node(disc)
                # Default to real building elements + spaces (schema-defined), not every STEP entity class.
                cls_set = (
                    {str(c).upper() for c in im["include_ifc_classes"]}
                    if im.get("include_ifc_classes")
                    else set(IFC_ELEMENT_CLASSES | IFC_MEASURED_SPATIAL_CLASSES)
                )
                # stream_parse_ifc returns SI quantities (via qs_qto_engine.extract_ifc_qto); no second rescale.
                b_nodes = list(stream_parse_ifc(fpath, discipline=disc, include_ifc_classes=cls_set))
                for bn in b_nodes:
                    if bn.metadata.get("quantities_without_stated_unit"):
                        manual_action_flags.append({
                            "file": fpath.name, "node_id": bn.node_id, "flag": "IFC_QUANTITY_UNIT_NOT_STATED",
                            "quantities": bn.metadata["quantities_without_stated_unit"],
                            "eitl_prompt": f"'{fpath.name}' has quantities whose unit type is missing from "
                                           "IfcUnitAssignment; they are not indexed until the Engineer confirms the unit."})
                b_edges: list[GraphEdge] = []
                for bn in b_nodes:
                    bn.system_code = sys_id
                    bn.first_seen_rev = eff_rev_code
                    bn.last_modified_rev = eff_rev_code
                    b_edges.append(GraphEdge(source_id=bn.node_id, target_id=sys_id, edge_type="BELONGS_TO_SYSTEM", reason=f"BIM element in {disc}"))
                db.upsert_nodes(list(system_nodes_map.values()) + b_nodes)
                db.upsert_edges(b_edges)
                db.record_manifest(fpath, combined_sha, ext, "OK", f"{len(b_nodes)} IFC elements", revision_code=eff_rev_code, change_type=f_change)
                processed.append({"file": fpath.name, "type": "BIM_IFC", "elements_indexed": len(b_nodes)})
            except Exception as exc:  # one unreadable file must never abort the whole tender ingestion
                db.record_manifest(fpath, combined_sha, ext, "PARSE_FAILED", str(exc)[:300], revision_code=eff_rev_code, change_type=f_change)
                manual_action_flags.append({
                    "file": fpath.name,
                    "flag": "BIM_IFC_UNREADABLE",
                    "eitl_prompt": f"IFC model '{fpath.name}' could not be parsed ({str(exc)[:160]}). Ask the Engineer for a clean re-export.",
                })

        elif ext == ".rvt":
            db.record_manifest(fpath, combined_sha, ext, "PROPRIETARY_RVT_NEEDS_IFC_EXPORT", revision_code=eff_rev_code, change_type=f_change)
            manual_action_flags.append(
                {
                    "file": fpath.name,
                    "flag": "PROPRIETARY_RVT_DETECTED",
                    "eitl_prompt": f"Proprietary Revit '{fpath.name}' requires IFC or schedule export from Engineer.",
                }
            )

        elif ext in (".xer", ".xml"):
            try:
                sys_id = _ensure_system_node("Project Controls & Planning")
                sched_info, s_nodes, s_edges = schedule_to_graph_entities(fpath, rev_code=eff_rev_code)
                for sn in s_nodes:
                    sn.system_code = sys_id
                    s_edges.append(GraphEdge(source_id=doc_node_id, target_id=sn.node_id, edge_type="CONTAINS_ITEM", reason="Schedule Activity"))
                    s_edges.append(GraphEdge(source_id=sn.node_id, target_id=sys_id, edge_type="BELONGS_TO_SYSTEM", reason="Schedule Scope"))
                db.upsert_nodes(list(system_nodes_map.values()) + s_nodes)
                db.upsert_edges(s_edges)
                dcma = sched_info["dcma_14_health"]
                for warn in sched_info.get("integrity_warnings") or []:
                    manual_action_flags.append({"file": fpath.name, "flag": "SCHEDULE_FILE_INCOMPLETE", "eitl_prompt": warn})
                db.record_manifest(
                    fpath, combined_sha, ext, "OK",
                    f"{sched_info['total_activities']} activities (threshold-free metrics; assessed only against a confirmed standard)",
                    revision_code=eff_rev_code, change_type=f_change,
                )
                processed.append({
                    "file": fpath.name,
                    "type": sched_info["format"],
                    "activities_indexed": len(s_nodes),
                    "dcma_14_health": dcma,
                })
            except Exception as exc:  # one unreadable file must never abort the whole tender ingestion
                db.record_manifest(fpath, combined_sha, ext, "PARSE_FAILED", str(exc)[:300], revision_code=eff_rev_code, change_type=f_change)
                manual_action_flags.append({
                    "file": fpath.name,
                    "flag": "SCHEDULE_UNREADABLE_OR_NOT_A_SCHEDULE",
                    "eitl_prompt": f"Schedule file '{fpath.name}' could not be parsed ({str(exc)[:160]}). Ask the Engineer for a clean re-export.",
                })

        elif ext == ".docx":
            import docx

            wdoc = docx.Document(str(fpath))
            paras = [p.text.strip() for p in wdoc.paragraphs if p.text.strip()]
            full_txt = "\n\n".join(paras)  # FULL UNTRUNCATED DOCX TEXT!
            d_texts = [(fpath.name, f"Paragraph {i}", t) for i, t in enumerate(paras, start=1)]
            for t_i, tbl in enumerate(wdoc.tables, start=1):
                for r_i, trow in enumerate(tbl.rows, start=1):
                    cells_txt = " | ".join(dict.fromkeys(c.text.strip() for c in trow.cells if c.text.strip()))
                    if cells_txt:
                        d_texts.append((fpath.name, f"Table {t_i} row {r_i}", cells_txt))
            doc_texts.extend(d_texts)
            for f_n, loc, txt in d_texts:
                wa, wq = text_words_figures_conflicts(f_n, loc, txt, rulings, readings=contract.get("stated_readings") or {})
                manual_action_flags.extend(_anomaly_flags(f_n, wa))
                eitl_questions.extend(wq)
            cid = f"CLAUSE:{fpath.stem}"
            db.upsert_nodes(
                [
                    GraphNode(
                        node_id=cid,
                        node_type="CONTRACT_CLAUSE",
                        title=f"Contract / Clarifications Document: {fpath.name}",
                        body=full_txt,
                        tracking_stage="VERIFIED",
                        first_seen_rev=eff_rev_code,
                        last_modified_rev=eff_rev_code,
                        source_file=fpath.name,
                        source_locator=f"{len(paras)} paragraphs",
                    )
                ]
            )
            db.upsert_edges([GraphEdge(source_id=doc_node_id, target_id=cid, edge_type="CONTAINS_ITEM", reason="Word Document Body")])
            db.record_manifest(fpath, combined_sha, ext, "OK", f"{len(paras)} paragraphs", revision_code=eff_rev_code, change_type=f_change)
            processed.append({"file": fpath.name, "type": "DOCX", "paragraphs": len(paras)})

    db.upsert_revision(
        revision_code=eff_rev_code,
        revision_label=eff_rev_label,
        files_added=rev_totals["files_added"],
        files_modified=rev_totals["files_modified"],
        items_added=rev_totals["items_added"],
        items_modified=rev_totals["items_modified"],
        items_deleted=rev_totals["items_deleted"],
        stale_packages=rev_totals["stale_packages"],
    )

    # Cross-document facts: conditions of contract, Agent-declared fact probes, and every pair of bills.
    form_mentions = [{**m, "file": f_n, "locator": loc} for f_n, loc, txt in doc_texts
                     for m in find_contract_form_mentions(txt)]
    xa, xq = contract_form_conflicts(form_mentions, rulings)
    # The Agent's own reading of the form each document names (edition and book included, e.g. NEC3 vs NEC4 ECC) is
    # recorded as cited readings; the engine only checks they all agree. Any two readings that differ (case and
    # spacing aside) are one DOCUMENT_CONFLICT whose options are the cited readings.
    ra, rq = _contract_form_reading_conflicts(contract.get("contract_form_readings") or [], rulings,
                                              already_asked=bool(xq))
    xa, xq = xa + ra, xq + rq
    pa, pq = fact_probe_conflicts(contract.get("fact_probes") or [], doc_texts, rulings)
    manual_action_flags.extend(_anomaly_flags("(tender documents)", xa + pa))
    eitl_questions.extend(xq + pq)
    for i_a in range(len(boq_docs)):
        for i_b in range(i_a + 1, len(boq_docs)):
            fa, ra, ca = boq_docs[i_a]
            fb_name, rb, cb = boq_docs[i_b]
            rel = "supersedes" if supersedes_map.get(fa) == fb_name or supersedes_map.get(fb_name) == fa else "same_tender"
            ba, bq = compare_boq_documents(fa, ra, ca, fb_name, rb, cb, relation=rel, rulings=rulings,
                                           confirmed_pairs=(contract.get("confirmed_boq_pairs") or {}).get(f"{fa}|{fb_name}"))
            manual_action_flags.extend(_anomaly_flags(f"{fa} | {fb_name}", ba))
            eitl_questions.extend(bq)
    seen_q: set[str] = set()
    # The shared order (qs_eitl): impact first (DECISIVE, MATERIAL, PRESENTATION), document conflicts first within an
    # impact. A DECISIVE scope question (hidden priced rows) is therefore asked before a MATERIAL unit conflict.
    eitl_questions = [q for q in _ask_order(eitl_questions) if not (q["field"] in seen_q or seen_q.add(q["field"]))]

    # Agent-review items (a reading of words, a candidate pairing) are the Agent's own work, never the ask_now.
    eng_q = [q for q in eitl_questions if not q.get("agent_review")]
    linker_report = _apply_cross_document_intelligence(db, cross_ref_rules, explicit_edges_cfg,
                                                       contract.get("candidate_linker"))
    stats = db.summary_stats()
    db.close()

    return {
        "status": "ok",
        "database_path": str(db_path),
        "revision_code": eff_rev_code,
        "revision_label": eff_rev_label,
        "revision_deltas": rev_totals,
        "processed_files": processed,
        "skipped_unchanged_cached_files": skipped_cached,
        "reconciliation_reports": reconciliation_reports,
        "eitl_action_flags": manual_action_flags,
        "eitl_questions": eitl_questions,
        # Everything above as ONE consolidated confirmation (PRESENTATION rows held back until the rest is settled).
        "confirmation_table": confirmation_table(eitl_questions),
        # The one question to ask first (document conflicts, then decisive facts); the graph is built either way.
        "needs_engineer": {"ask_now": eng_q[0]["question"], "missing_count": len(eng_q)} if eng_q else None,
        "excluded_paths": excluded_paths,
        "candidate_linker": linker_report,
        "graph_summary": stats,
    }


def _fail(msg: str) -> None:
    print(f"[FAIL] {msg}", file=sys.stderr)
    sys.exit(2)


def _apply_cross_document_intelligence(
    db: TenderGraphDB,
    cross_ref_rules: list[dict[str, Any]],
    explicit_edges_cfg: list[dict[str, Any]],
    candidate_linker: dict[str, Any] | None,
) -> dict[str, Any]:
    """Link BOQ items to Specs, PDF pages, Drawings and BIM.

    1. Agent `cross_reference_rules` (exact citation regexes; each states its `edge_type`) and `explicit_edges`
       (each states `edge_type` and `confidence_mode`): confirmed links.
    2. Optional lexical candidate linker (`candidate_linker` in the contract, every parameter stated): rare shared
       terms propose `CANDIDATE_LINK` edges only. They are proposals for the Engineer and never count as a
       SPECIFIES / DRAWN_ON link (an unlinked BOQ item stays reported as unlinked).
    """
    existing_ids = {r["node_id"] for r in db.conn.execute("SELECT node_id FROM nodes").fetchall()}
    boq_rows = [dict(r) for r in db.conn.execute(
        "SELECT node_id, node_type, title, body, source_file, system_code FROM nodes "
        "WHERE node_type IN ('BOQ_ITEM', 'BOQ_SECTION') AND change_status!='DELETED' ORDER BY node_id").fetchall()]

    compiled_xref = []
    for i, rule in enumerate(cross_ref_rules):
        rx_src = rule.get("boq_regex") or rule.get("regex")
        if not rx_src or not rule.get("target_id_template") or not rule.get("edge_type"):
            _fail(f"cross_reference_rules[{i}] needs boq_regex, target_id_template and edge_type (no defaults).")
        compiled_xref.append((rule, re.compile(str(rx_src), re.IGNORECASE)))

    new_edges: list[GraphEdge] = []
    for brow in boq_rows:
        if brow["node_type"] != "BOQ_ITEM":
            continue
        combined = f"{brow['title']} {brow['body']}"
        for rule, rx in compiled_xref:
            tmpl = str(rule["target_id_template"])
            for m in rx.finditer(combined):
                raw_m = m.group(1) if m.lastindex else m.group(0)
                norm_m = re.sub(r"\s+", " ", raw_m.strip())
                cand_id = tmpl.format(match=norm_m, match_upper=norm_m.upper(),
                                      match_compact=re.sub(r"\s+", "", norm_m).upper())
                if cand_id in existing_ids:
                    new_edges.append(GraphEdge(source_id=brow["node_id"], target_id=cand_id,
                                               edge_type=str(rule["edge_type"]),
                                               reason=f"Explicit citation -> {cand_id}", confidence_mode="EXTRACTED_CODE"))

    linker_report: dict[str, Any] = {"run": False, "reason": "no candidate_linker parameters in the contract"}
    if candidate_linker:
        try:
            share = Decimal(str(candidate_linker["rare_term_max_corpus_share"]))
            n_terms = int(candidate_linker["query_terms"])
            min_chars = int(candidate_linker["min_token_chars"])
            max_targets = candidate_linker["max_targets_per_node"]
            max_targets = None if max_targets is None else int(max_targets)
        except (KeyError, TypeError, ValueError, ArithmeticError):
            _fail("candidate_linker needs rare_term_max_corpus_share, query_terms, min_token_chars and "
                  "max_targets_per_node (null = all); none is defaulted.")
        tok_re = re.compile(rf"[A-Za-z\u0600-\u06FF\u00C0-\u017F]{{{min_chars},}}")
        corpus = db.conn.execute(
            "SELECT node_type, title, body FROM nodes WHERE change_status != 'DELETED'").fetchall()
        doc_freq: Counter[str] = Counter()
        for crow in corpus:
            txt = crow["title"] if crow["node_type"] == "BOQ_ITEM" else f"{crow['title']} {crow['body']}"
            doc_freq.update({t.lower() for t in tok_re.findall(txt or "")})
        total = len(corpus)
        proposed = 0
        for brow in boq_rows:
            toks = list(dict.fromkeys(t.lower() for t in tok_re.findall(brow["title"] or "")))
            rare = sorted((t for t in toks if Decimal(doc_freq[t]) / Decimal(total) < share),
                          key=lambda x: (doc_freq[x], x))[:n_terms]
            if len(rare) < n_terms:
                continue
            sql = """
                SELECT n.node_id, n.node_type, n.source_file, n.source_locator
                FROM nodes_fts f JOIN nodes n ON n.rowid = f.rowid
                WHERE nodes_fts MATCH ?
                  AND n.node_type IN ('SPEC_SECTION', 'DOCUMENT_PAGE', 'DRAWING', 'BIM_ELEMENT')
                ORDER BY bm25(nodes_fts), n.node_id
            """
            params: tuple[Any, ...] = (" AND ".join(f'"{t}"' for t in rare),)
            if max_targets is not None:
                sql += " LIMIT ?"
                params = (params[0], max_targets)
            for h in db.conn.execute(sql, params).fetchall():
                proposed += 1
                new_edges.append(GraphEdge(
                    source_id=brow["node_id"], target_id=h["node_id"], edge_type="CANDIDATE_LINK",
                    reason=f"Proposed: shared rare terms {rare} -> {h['source_file']} {h['source_locator']} "
                           "(confirm before treating as SPECIFIES / DRAWN_ON)",
                    confidence_mode="SEMANTIC_MATCH"))
        linker_report = {"run": True, "parameters": {"rare_term_max_corpus_share": str(share), "query_terms": n_terms,
                                                     "min_token_chars": min_chars, "max_targets_per_node": max_targets},
                         "candidate_links_proposed": proposed}

    for i, ex in enumerate(explicit_edges_cfg):
        if not ex.get("edge_type") or not ex.get("confidence_mode"):
            _fail(f"explicit_edges[{i}] needs edge_type and confidence_mode (no defaults).")
        if ex.get("source_id") in existing_ids and ex.get("target_id") in existing_ids:
            new_edges.append(GraphEdge(source_id=str(ex["source_id"]), target_id=str(ex["target_id"]),
                                       edge_type=str(ex["edge_type"]), reason=str(ex.get("reason") or ""),
                                       confidence_mode=str(ex["confidence_mode"])))

    if new_edges:
        db.upsert_edges(new_edges)
    return linker_report


def _contract_form_reading_conflicts(readings: list[dict[str, Any]], rulings: dict[str, Any], *,
                                     already_asked: bool) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """`contract_form_readings`: [{"value": "NEC4 ECC Option A", "source": {document citation}}, ...] as the Agent read
    each document. Readings that differ are a DOCUMENT_CONFLICT on `conditions_of_contract` (never picked)."""
    from qs_eitl import Question

    good = [r for r in readings if isinstance(r, dict) and r.get("value") and isinstance(r.get("source"), dict)
            and r["source"].get("type") == "document" and r["source"].get("file") and r["source"].get("locator")]
    norm = {" ".join(str(r["value"]).split()).casefold() for r in good}
    if len(norm) < 2:
        return [], []
    anomalies = [{"type": "CONTRACT_FORM_CONFLICT", "detail": "The Agent's cited readings of the conditions of contract "
                  "differ: " + "; ".join(f"{r['value']} ({r['source']['file']} {r['source']['locator']})" for r in good),
                  "mentions": [{"value": r["value"], "file": r["source"]["file"], "locator": r["source"]["locator"]}
                               for r in good]}]
    if "conditions_of_contract" in (rulings or {}) or already_asked:
        return anomalies, []
    distinct: list[dict[str, Any]] = []
    for r in good:
        if not any(" ".join(str(d["value"]).split()).casefold() == " ".join(str(r["value"]).split()).casefold()
                   for d in distinct):
            distinct.append(r)
    q = Question("conditions_of_contract", "The conditions of contract decide payment, time-bar and risk terms.",
                 "The documents name different conditions of contract ("
                 + ", ".join(f"{d['value']} in {d['source']['file']} {d['source']['locator']}" for d in distinct)
                 + "). Which one governs this tender?",
                 "تذكر الوثائق شروط تعاقد مختلفة (" + "، ".join(f"{d['value']} في {d['source']['file']}" for d in distinct)
                 + "). أيها يحكم هذا العطاء؟", [{"value": d["value"], "source": d["source"]} for d in distinct], "DECISIVE")
    return anomalies, [{"field": "conditions_of_contract", "reason": "'conditions_of_contract' is read differently in "
                        "the documents", "question": q.as_dict()}]


def main() -> None:
    parser = argparse.ArgumentParser(description="CharterQS v2.1 Versioned & Connected Tender Ingestor.")
    parser.add_argument("--input", required=True, help="Tender folder or single file path")
    parser.add_argument("--schema-json", required=True, help="Path to Agent TenderIngestionContract JSON")
    parser.add_argument("--db", default=".tender/tender_graph.db", help="Output SQLite graph database path")
    parser.add_argument("--revision-code", default="", help="Optional explicit revision code (e.g. REV-01)")
    parser.add_argument("--revision-label", default="", help="Human-readable label (e.g. 'Addendum No. 01')")
    parser.add_argument("--force", action="store_true", help="Force re-indexing even if SHA-256 matches")
    parser.add_argument("--json", action="store_true", help="Emit JSON output to stdout")
    args = parser.parse_args()

    schema_path = Path(args.schema_json)
    if not schema_path.exists():
        print(f"[FAIL] --schema-json file not found: {schema_path}", file=sys.stderr)
        sys.exit(2)
    contract = json.loads(schema_path.read_text(encoding="utf-8-sig"))

    result = ingest_path(
        Path(args.input),
        Path(args.db),
        contract=contract,
        revision_code=args.revision_code,
        revision_label=args.revision_label,
        force_reindex=args.force,
    )
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        print(f"[OK] Indexed {result['revision_code']} into {result['database_path']}: {result['graph_summary']}")


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
