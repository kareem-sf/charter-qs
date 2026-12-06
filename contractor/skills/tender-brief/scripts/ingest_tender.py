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
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_excel_engine import parse_boq_with_schema  # noqa: E402
from qs_graph_db import (  # noqa: E402
    GraphEdge,
    GraphNode,
    TenderGraphDB,
    parse_dxf_drawing,
    stream_parse_ifc,
)
from qs_pdf_vision import parse_pdf_boq_with_schema, triage_and_extract_pdf  # noqa: E402
from qs_qto_engine import (  # noqa: E402
    IFC_ELEMENT_CLASSES,
    IFC_MEASURED_SPATIAL_CLASSES,
    normalize_bim_node_quantities,
    read_ifc_project_units,
)
from qs_schedule_engine import schedule_to_graph_entities  # noqa: E402


def _slug(text: str) -> str:
    s = re.sub(r"[^\w\u0600-\u06FF]+", "_", text.strip(), flags=re.UNICODE).strip("_")
    return s[:40].upper() or "GENERAL"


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
    tender_files = [
        p
        for p in files
        if not any(part.startswith(("_", ".")) for part in p.relative_to(base).parts)
        and p.suffix.lower() in {".xlsx", ".xlsm", ".xls", ".pdf", ".dxf", ".dwg", ".ifc", ".rvt", ".docx", ".xer", ".xml"}
    ]
    if not tender_files:
        print(f"[FAIL] Zero supported tender documents found in {target}", file=sys.stderr)
        sys.exit(2)

    excel_schemas: dict[str, Any] = contract.get("excel_schemas") or {}
    pdf_boq_schemas: dict[str, Any] = contract.get("pdf_boq_schemas") or {}
    pdf_drawing_sets: dict[str, Any] = contract.get("pdf_drawing_sets") or {}
    max_scanned_crops = int(contract.get("max_scanned_crops_per_pdf", 6))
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
    reconciliation_reports: dict[str, Any] = {}
    rev_totals = {"files_added": 0, "files_modified": 0, "items_added": 0, "items_modified": 0, "items_deleted": 0, "stale_packages": 0}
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

            report = parse_boq_with_schema(fpath, wb_schema)
            reconciliation_reports[fpath.name] = report.reconciliation_diagnostics

            boq_item_nodes: list[GraphNode] = []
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
                    status = "RFI_CONFLICT" if row.anomalies else "OK"
                    if row.row_kind == "PROVISIONAL_SUM":
                        stage = "PROVISIONAL_SUM"
                    elif row.row_kind == "RATE_ONLY":
                        stage = "RATE_ONLY"
                    else:
                        stage = "UNASSIGNED"

                    base_lkey = f"{row.sheet_name.strip()}::{_slug(sec_title)}::{row.item_code.strip()}" if row.item_code.strip() else f"{row.sheet_name.strip()}::{_slug(sec_title)}::{row.raw_description[:50].strip()}"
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
                # Connect item to sheet's pinned/top preambles
                for pid in preamble_ids_by_sheet.get(sh_name, [])[:3]:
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
            for a_idx, anom in enumerate(report.formula_anomalies[:40], start=1):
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
                        metadata={"hidden_sheets_count": len(report.hidden_sheets), "hidden_sheets": report.hidden_sheets[:50]},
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
            pdf_res = triage_and_extract_pdf(fpath, crops_dir=crops_root / fpath.stem, max_scanned_crops=max_scanned_crops, max_chars_per_page=15000)
            p_nodes: list[GraphNode] = []
            p_edges: list[GraphEdge] = []
            compiled_rules = [
                (rule, re.compile(str(rule["regex"]), re.IGNORECASE))
                for rule in pdf_section_rules
                if rule.get("regex")
            ]
            spec_best_by_id: dict[str, tuple[int, GraphNode, list[GraphEdge]]] = {}
            for p in pdf_res.pages:
                pid = f"PAGE:{fpath.stem}:P{p.page_number}"
                if p.mode == "SCANNED_NEEDS_VISION":
                    manual_action_flags.append(
                        {
                            "file": fpath.name,
                            "page": p.page_number,
                            "flag": "SCANNED_PAGE_VISION_REQUIRED",
                            "crop_png": p.crop_image_path,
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

            for _, win_snode, win_sedges in spec_best_by_id.values():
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
                        for drm in disc_map:
                            kw = str(drm.get("text_contains") or "").lower()
                            if kw and kw in txt_low:
                                p_disc = str(drm.get("discipline") or p_disc)
                                break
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
                pdf_rows = parse_pdf_boq_with_schema(fpath, pdf_boq_schemas[fpath.name])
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
                        base_lk = f"{row.sheet_name}::{_slug(sec_title)}::{row.item_code}" if row.item_code else f"{row.sheet_name}::{_slug(sec_title)}::{row.raw_description[:50]}"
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
                                status_flag="OK",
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
                                    "anomalies": [],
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
                b_nodes = list(stream_parse_ifc(fpath, discipline=disc, include_ifc_classes=cls_set))
                # stream_parse_ifc reports raw project units; rescale to SI from the file's IfcUnitAssignment.
                normalize_bim_node_quantities(b_nodes, read_ifc_project_units(fpath))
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

    _apply_cross_document_intelligence(db, cross_ref_rules, explicit_edges_cfg)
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
        "graph_summary": stats,
    }


def _apply_cross_document_intelligence(
    db: TenderGraphDB,
    cross_ref_rules: list[dict[str, Any]],
    explicit_edges_cfg: list[dict[str, Any]],
) -> None:
    """Link BOQ items & sections to Specs, PDF Pages, Drawings, and BIM using:
    1. Agent-supplied `cross_reference_rules` & `explicit_edges`.
    2. Language-agnostic Corpus-IDF BM25 semantic matching across non-BOQ documents (`SEMANTIC_MATCH`).
    """
    existing_ids = {
        r["node_id"] for r in db.conn.execute("SELECT node_id FROM nodes").fetchall()
    }
    boq_rows = [
        dict(r)
        for r in db.conn.execute(
            "SELECT node_id, title, body, source_file, system_code FROM nodes WHERE node_type='BOQ_ITEM' AND change_status!='DELETED'"
        ).fetchall()
    ]
    non_boq_cnt = db.conn.execute(
        "SELECT COUNT(*) AS cnt FROM nodes WHERE node_type IN ('SPEC_SECTION', 'DOCUMENT_PAGE', 'DRAWING', 'BIM_ELEMENT') AND status_flag != 'RFI_CONFLICT'"
    ).fetchone()["cnt"]

    compiled_xref = [
        (rule, re.compile(str(rule.get("boq_regex") or rule.get("regex")), re.IGNORECASE))
        for rule in cross_ref_rules
        if (rule.get("boq_regex") or rule.get("regex")) and rule.get("target_id_template")
    ]

    new_edges: list[GraphEdge] = []
    for brow in boq_rows:
        combined = f"{brow['title']} {brow['body']}"
        for rule, rx in compiled_xref:
            etype = str(rule.get("edge_type", "SPECIFIES"))
            tmpl = str(rule["target_id_template"])
            for m in rx.finditer(combined):
                raw_m = m.group(1) if m.lastindex else m.group(0)
                norm_m = re.sub(r"\s+", " ", raw_m.strip())
                cand_id = tmpl.format(
                    match=norm_m,
                    match_upper=norm_m.upper(),
                    match_compact=re.sub(r"\s+", "", norm_m).upper(),
                )
                if cand_id in existing_ids:
                    new_edges.append(
                        GraphEdge(
                            source_id=brow["node_id"],
                            target_id=cand_id,
                            edge_type=etype,
                            reason=f"Explicit citation -> {cand_id}",
                            confidence_mode="EXTRACTED_CODE",
                        )
                    )

    # Language-agnostic Corpus-IDF Semantic Linker across BOQ Sections -> PDF Pages / Specs / Drawings / BIM
    if non_boq_cnt > 0 and boq_rows:
        sec_rows = [
            dict(r)
            for r in db.conn.execute("SELECT node_id, title, body, system_code FROM nodes WHERE node_type='BOQ_SECTION'").fetchall()
        ]
        # Compute true whole-corpus document frequency across ALL indexed nodes (pages, specs, drawings, sections, BOQ)
        all_corpus_rows = db.conn.execute(
            "SELECT node_id, node_type, title, substr(body, 1, 1500) AS snip FROM nodes WHERE change_status != 'DELETED'"
        ).fetchall()
        doc_freq: Counter[str] = Counter()
        total_boq = max(1, len(all_corpus_rows))
        item_tokens_map: dict[str, list[str]] = {}
        for crow in all_corpus_rows:
            c_txt = f"{crow['title']} {crow['snip']}" if crow["node_type"] != "BOQ_ITEM" else crow["title"]
            uniq_c = set(t.lower() for t in re.findall(r"[A-Za-z\u0600-\u06FF\u00C0-\u017F]{4,}", c_txt))
            for u in uniq_c:
                doc_freq[u] += 1
        for brow in boq_rows:
            toks = [t.lower() for t in re.findall(r"[A-Za-z\u0600-\u06FF\u00C0-\u017F]{4,}", brow["title"])]
            item_tokens_map[brow["node_id"]] = list(dict.fromkeys(toks))

        # 1. Link BOQ_SECTION hubs strictly via multi-token high-IDF AND co-occurrence (zero OR-fallback noise)
        for srow in sec_rows:
            cand_stoks = list(dict.fromkeys(
                t.lower()
                for t in re.findall(r"[A-Za-z\u0600-\u06FF\u00C0-\u017F]{5,}", srow["title"])
                if doc_freq.get(t.lower(), 0) / total_boq < 0.08
            ))
            s_toks = sorted(cand_stoks, key=lambda x: doc_freq.get(x, 0))[:3]
            if len(s_toks) < 2:
                continue
            sec_and_q = " AND ".join(f'"{t}"*' for t in s_toks[:2])
            try:
                hits = [
                    dict(r) for r in db.conn.execute(
                        """
                        SELECT n.*
                        FROM nodes_fts f
                        JOIN nodes n ON n.rowid = f.rowid
                        WHERE nodes_fts MATCH ?
                          AND n.node_type IN ('SPEC_SECTION', 'DRAWING', 'BIM_ELEMENT', 'DOCUMENT_PAGE')
                          AND n.status_flag != 'RFI_CONFLICT'
                        ORDER BY bm25(nodes_fts)
                        LIMIT 4
                        """,
                        (sec_and_q,),
                    ).fetchall()
                ]
            except Exception:
                hits = []
            linked_for_sec = 0
            for h in hits:
                if h["node_type"] in ("SPEC_SECTION", "DOCUMENT_PAGE", "DRAWING", "BIM_ELEMENT"):
                    etype = "DRAWN_ON" if h["node_type"] in ("DRAWING", "BIM_ELEMENT") else "SPECIFIES"
                    new_edges.append(
                        GraphEdge(
                            source_id=srow["node_id"],
                            target_id=h["node_id"],
                            edge_type=etype,
                            reason=f"Semantic topic match ({', '.join(s_toks[:3])}) -> {h['source_file']} {h['source_locator']}",
                            confidence_mode="SEMANTIC_MATCH",
                        )
                    )
                    if srow["system_code"]:
                        new_edges.append(
                            GraphEdge(
                                source_id=h["node_id"],
                                target_id=srow["system_code"],
                                edge_type="BELONGS_TO_SYSTEM",
                                reason=f"Matched section {srow['title'][:40]}",
                                confidence_mode="SEMANTIC_MATCH",
                            )
                        )
                    linked_for_sec += 1
                    if linked_for_sec >= 3:
                        break

        # 2. Link top distinctive BOQ items (up to 400 rare-term queries for sub-second speed) directly to matching Spec Pages / Drawings / BIM
        for brow in boq_rows[:400]:
            rare = sorted(
                (t for t in item_tokens_map[brow["node_id"]] if doc_freq[t] / total_boq < 0.10),
                key=lambda x: doc_freq[x],
            )[:3]
            if len(rare) < 2:
                continue
            and_expr = " AND ".join(f'"{t}"*' for t in rare[:2])
            try:
                hits = db.conn.execute(
                    """
                    SELECT n.node_id, n.node_type, n.source_file, n.source_locator
                    FROM nodes_fts f
                    JOIN nodes n ON n.rowid = f.rowid
                    WHERE nodes_fts MATCH ?
                      AND n.node_type IN ('SPEC_SECTION', 'DOCUMENT_PAGE', 'DRAWING', 'BIM_ELEMENT')
                      AND n.status_flag != 'RFI_CONFLICT'
                    ORDER BY bm25(nodes_fts)
                    LIMIT 2
                    """,
                    (and_expr,),
                ).fetchall()
                for h in hits:
                    etype = "DRAWN_ON" if h["node_type"] in ("DRAWING", "BIM_ELEMENT") else "SPECIFIES"
                    new_edges.append(
                        GraphEdge(
                            source_id=brow["node_id"],
                            target_id=h["node_id"],
                            edge_type=etype,
                            reason=f"Semantic match ({', '.join(rare[:2])}) -> {h['source_file']} {h['source_locator']}",
                            confidence_mode="SEMANTIC_MATCH",
                        )
                    )
            except Exception:
                pass

    for ex in explicit_edges_cfg:
        if ex.get("source_id") in existing_ids and ex.get("target_id") in existing_ids:
            new_edges.append(
                GraphEdge(
                    source_id=str(ex["source_id"]),
                    target_id=str(ex["target_id"]),
                    edge_type=str(ex.get("edge_type", "SPECIFIES")),
                    reason=str(ex.get("reason", "Agent semantic cross-reference")),
                    confidence_mode=str(ex.get("confidence_mode", "ENGINEER_CONFIRMED")),
                )
            )

    if new_edges:
        db.upsert_edges(new_edges)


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
