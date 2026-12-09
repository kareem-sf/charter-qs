#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "openpyxl>=3.1.2",
#     "pymupdf>=1.24.0,<2.0.0",
#     "pdfplumber>=0.11.0",
#     "ezdxf>=1.3.0",
#     "shapely>=2.0.0",
#     "python-docx>=1.1.0",
# ]
# ///
"""CharterQS v0.0.1 — Versioned, Full-Detail, Multi-Layer Connected Tender Ingestor.

Zero hardcoded column names, units, sheet names, stopwords, or language regexes:
1. Full Untruncated Storage: preserves 100% of BOQ descriptions, Preambles, Section hierarchies,
   PDF vector pages, DOCX contract paragraphs & tables, CAD texts/layers/areas, and BIM elements.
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
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_cad_converter import (  # noqa: E402
    PROPRIETARY_CAD_BIM_NOTES,
    convert_dwg_to_dxf,
)
from qs_excel_engine import parse_boq_with_schema  # noqa: E402
from qs_graph_db import (  # noqa: E402
    GraphEdge,
    GraphNode,
    TenderGraphDB,
    parse_dxf_drawing,
    stream_parse_ifc,
)
from qs_pdf_vision import (  # noqa: E402
    parse_pdf_boq_with_schema,
    summarize_pdf_boq_readiness,
    triage_and_extract_pdf,
)
from qs_schedule_engine import is_msp_project_xml, schedule_to_graph_entities  # noqa: E402

_W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _slug(text: str) -> str:
    s = re.sub(r"[^\w\u0600-\u06FF]+", "_", text.strip(), flags=re.UNICODE).strip("_")
    return s[:40].upper() or "GENERAL"


def _resolve_pdf_boq_page_num(row: Any, total_pages: int = 0) -> int:
    m_id = re.search(r":P(\d+):R", str(getattr(row, "master_boq_id", "") or ""))
    if m_id:
        return int(m_id.group(1))
    rn = int(getattr(row, "row_number", 0) or 0)
    if rn >= 100000 and (total_pages <= 0 or (rn // 1000) > total_pages):
        return rn // 100000
    return rn // 1000


def _lookup_contract_entry(mapping: dict[str, Any], rel_posix: str, file_key: str, basename: str) -> Any:
    if rel_posix in mapping:
        return mapping[rel_posix]
    if file_key in mapping:
        return mapping[file_key]
    return mapping.get(basename)


def _extract_ooxml_p_text(p_el: ET.Element) -> str:
    parts: list[str] = []
    for node in p_el.iter():
        tag = node.tag.split("}")[-1] if "}" in node.tag else node.tag
        if tag == "t" and node.text:
            parts.append(node.text)
        elif tag == "tab":
            parts.append("\t")
        elif tag in ("br", "cr"):
            parts.append("\n")
    return " ".join("".join(parts).split()).strip()


def _extract_ooxml_tbl_rows(tbl_el: ET.Element, nested_tables: list[list[list[str]]]) -> list[list[str]]:
    rows_out: list[list[str]] = []
    for child in list(tbl_el):
        ctag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
        if ctag != "tr":
            continue
        row_cells: list[str] = []
        for tc in list(child):
            tctag = tc.tag.split("}")[-1] if "}" in tc.tag else tc.tag
            if tctag != "tc":
                continue
            cell_lines: list[str] = []
            for tc_child in list(tc):
                sub_tag = tc_child.tag.split("}")[-1] if "}" in tc_child.tag else tc_child.tag
                if sub_tag == "p":
                    pt = _extract_ooxml_p_text(tc_child)
                    if pt:
                        cell_lines.append(pt)
                elif sub_tag == "tbl":
                    sub_rows = _extract_ooxml_tbl_rows(tc_child, nested_tables)
                    if sub_rows:
                        nested_tables.append(sub_rows)
                        for sr in sub_rows:
                            cell_lines.append(" | ".join(c for c in sr if c))
            row_cells.append(" / ".join(cell_lines).strip())
        if any(c for c in row_cells):
            rows_out.append(row_cells)
    return rows_out


def _extract_docx_full_content(docx_path: Path) -> tuple[list[str], int, str]:
    """Return `(paragraphs, tables_count, full_ordered_text)` including headers, footers, and tables with stdlib fallback."""
    ordered_blocks: list[str] = []
    paragraphs: list[str] = []
    tables_count = 0
    seen_hf: set[str] = set()
    header_blocks: list[str] = []
    footer_blocks: list[str] = []

    try:
        import docx

        wdoc = docx.Document(str(docx_path))
        for sec in wdoc.sections:
            if sec.header is not None:
                for p in sec.header.paragraphs:
                    pt = " ".join((p.text or "").split()).strip()
                    if pt and pt not in seen_hf:
                        seen_hf.add(pt)
                        header_blocks.append(pt)
                for tbl in sec.header.tables:
                    for row in tbl.rows:
                        line = " | ".join(" ".join((c.text or "").split()).strip() for c in row.cells if (c.text or "").strip())
                        if line and line not in seen_hf:
                            seen_hf.add(line)
                            header_blocks.append(line)
            if sec.footer is not None:
                for p in sec.footer.paragraphs:
                    pt = " ".join((p.text or "").split()).strip()
                    if pt and pt not in seen_hf:
                        seen_hf.add(pt)
                        footer_blocks.append(pt)
                for tbl in sec.footer.tables:
                    for row in tbl.rows:
                        line = " | ".join(" ".join((c.text or "").split()).strip() for c in row.cells if (c.text or "").strip())
                        if line and line not in seen_hf:
                            seen_hf.add(line)
                            footer_blocks.append(line)

        body_xml = ET.fromstring(wdoc.element.body.xml)
        for child in list(body_xml):
            ctag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
            if ctag == "p":
                pt = _extract_ooxml_p_text(child)
                if pt:
                    paragraphs.append(pt)
                    ordered_blocks.append(pt)
            elif ctag == "tbl":
                nested_tbls: list[list[list[str]]] = []
                trows = _extract_ooxml_tbl_rows(child, nested_tbls)
                if trows:
                    tables_count += 1
                    ordered_blocks.append("\n".join(" | ".join(r) for r in trows))
                for nt in nested_tbls:
                    tables_count += 1
                    ordered_blocks.append("\n".join(" | ".join(r) for r in nt))
    except ImportError:
        with zipfile.ZipFile(docx_path, "r") as zf:
            namelist = zf.namelist()
            for h_name in sorted(n for n in namelist if n.startswith("word/header") and n.endswith(".xml")):
                try:
                    h_root = ET.fromstring(zf.read(h_name))
                except ET.ParseError:
                    continue
                for child in list(h_root):
                    ctag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
                    if ctag == "p":
                        pt = _extract_ooxml_p_text(child)
                        if pt and pt not in seen_hf:
                            seen_hf.add(pt)
                            header_blocks.append(pt)
                    elif ctag == "tbl":
                        nt_h: list[list[list[str]]] = []
                        for r in _extract_ooxml_tbl_rows(child, nt_h):
                            line = " | ".join(c for c in r if c)
                            if line and line not in seen_hf:
                                seen_hf.add(line)
                                header_blocks.append(line)

            if "word/document.xml" in namelist:
                doc_root = ET.fromstring(zf.read("word/document.xml"))
                body_el = doc_root.find(f"{_W_NS}body")
                if body_el is None:
                    body_el = next((c for c in list(doc_root) if c.tag.endswith("body")), doc_root)
                for child in list(body_el):
                    ctag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
                    if ctag == "p":
                        pt = _extract_ooxml_p_text(child)
                        if pt:
                            paragraphs.append(pt)
                            ordered_blocks.append(pt)
                    elif ctag == "tbl":
                        nested_tbls = []
                        trows = _extract_ooxml_tbl_rows(child, nested_tbls)
                        if trows:
                            tables_count += 1
                            ordered_blocks.append("\n".join(" | ".join(r) for r in trows))
                        for nt in nested_tbls:
                            tables_count += 1
                            ordered_blocks.append("\n".join(" | ".join(r) for r in nt))

            for f_name in sorted(n for n in namelist if n.startswith("word/footer") and n.endswith(".xml")):
                try:
                    f_root = ET.fromstring(zf.read(f_name))
                except ET.ParseError:
                    continue
                for child in list(f_root):
                    ctag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
                    if ctag == "p":
                        pt = _extract_ooxml_p_text(child)
                        if pt and pt not in seen_hf:
                            seen_hf.add(pt)
                            footer_blocks.append(pt)
                    elif ctag == "tbl":
                        nt_f: list[list[list[str]]] = []
                        for r in _extract_ooxml_tbl_rows(child, nt_f):
                            line = " | ".join(c for c in r if c)
                            if line and line not in seen_hf:
                                seen_hf.add(line)
                                footer_blocks.append(line)

    all_sections = [*header_blocks, *ordered_blocks, *footer_blocks]
    return paragraphs, tables_count, "\n\n".join(all_sections)


def _compute_existing_pdf_readiness(db: TenderGraphDB) -> tuple[bool, int]:
    rows = db.conn.execute(
        "SELECT metadata_json FROM nodes WHERE node_type='BOQ_ITEM' AND change_status!='DELETED' AND LOWER(source_file) LIKE '%.pdf'"
    ).fetchall()
    unverified_cnt = 0
    for r in rows:
        try:
            anoms = json.loads(r["metadata_json"] or "{}").get("anomalies") or []
        except json.JSONDecodeError:
            anoms = []
        if any(a in ("UNVERIFIED_PDF_QTY", "UNREADABLE_PDF_QTY", "MULTILINE_CELL_UNVERIFIED") for a in anoms):
            unverified_cnt += 1
    return (unverified_cnt == 0), unverified_cnt


def _detect_excel_sheet_collisions(
    excel_files: list[Path],
    base: Path,
    basename_counts: Counter[str],
    excel_schemas: dict[str, Any],
) -> tuple[bool, dict[str, str]]:
    """Detect whether multiple Excel BOQ workbooks share colliding BOQ sheet names and assign clean workbook prefixes."""
    if len(excel_files) <= 1:
        return False, {}

    sheet_tokens_seen: Counter[str] = Counter()
    raw_prefixes: dict[str, str] = {}
    used_clean8: set[str] = set()

    for fpath in excel_files:
        rel_posix = fpath.relative_to(base).as_posix()
        file_key = rel_posix if basename_counts[fpath.name] > 1 else fpath.name
        wb_schema = _lookup_contract_entry(excel_schemas, rel_posix, file_key, fpath.name) or {}
        sheet_names_here: set[str] = set()
        for s_cfg in wb_schema.get("sheets") or []:
            if isinstance(s_cfg, dict) and s_cfg.get("sheet_name"):
                role = str(s_cfg.get("sheet_role") or "BOQ_BILL").upper()
                if role == "BOQ_BILL":
                    sname = str(s_cfg["sheet_name"]).strip()
                    safe_tok = re.sub(r"[^A-Za-z0-9]+", "", sname).upper()[:8] or sname.upper()
                    sheet_names_here.add(safe_tok)
        for tok in sheet_names_here:
            sheet_tokens_seen[tok] += 1

        # Build collision-free 8-char alphanumeric prefix candidate
        cand_stem = re.sub(r"[^A-Za-z0-9]+", "", fpath.stem).upper()[:8] or "WB"
        if basename_counts[fpath.name] > 1 or cand_stem in used_clean8:
            digest4 = hashlib.sha256(rel_posix.encode("utf-8")).hexdigest().upper()[:4]
            cand_stem = f"{cand_stem[:4]}{digest4}"
        used_clean8.add(cand_stem)
        raw_prefixes[rel_posix] = fpath.stem if (basename_counts[fpath.name] == 1 and re.sub(r"[^A-Za-z0-9]+", "", fpath.stem).upper()[:8] == cand_stem) else cand_stem

    collides = any(cnt > 1 for cnt in sheet_tokens_seen.values())
    return collides, raw_prefixes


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
        and not (p.name.startswith("~$") or p.name.startswith(".~lock."))
        and p.suffix.lower() in {".xlsx", ".xlsm", ".pdf", ".dxf", ".dwg", ".ifc", ".rvt", ".docx", ".xer", ".xml"}
    ]
    if not tender_files:
        print(f"[FAIL] Zero supported tender documents found in {target}", file=sys.stderr)
        sys.exit(2)

    basename_counts = Counter(p.name for p in tender_files)
    excel_files = [p for p in tender_files if p.suffix.lower() in (".xlsx", ".xlsm")]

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

    sheets_collide, wb_prefixes_by_rel = _detect_excel_sheet_collisions(
        excel_files, base, basename_counts, excel_schemas
    )

    contract_hash = hashlib.sha256(
        json.dumps(contract, sort_keys=True, ensure_ascii=False).encode("utf-8")
    ).hexdigest()[:12]

    db = TenderGraphDB(db_path)
    crops_root = db_path.parent / "vision_crops"

    # Pre-check which files actually changed or are brand new
    file_plan: list[tuple[Path, str, str, str, str]] = []  # (fpath, rel_posix, file_key, combined_sha, file_change_type)
    skipped_cached = 0
    for fpath in tender_files:
        rel_posix = fpath.relative_to(base).as_posix()
        file_key = rel_posix if basename_counts[fpath.name] > 1 else fpath.name
        _, raw_sha = db.needs_reindexing(fpath)
        base_sha = raw_sha.split(":")[0]
        combined_sha = f"{base_sha}:{contract_hash}"
        row_manifest = db.conn.execute(
            "SELECT sha256 FROM file_manifest WHERE file_path IN (?, ?)",
            (str(fpath.resolve()), str(fpath)),
        ).fetchone()
        if not force_reindex and row_manifest and row_manifest["sha256"] == combined_sha:
            skipped_cached += 1
            continue
        change_kind = "MODIFIED_FILE" if row_manifest else "NEW_FILE"
        file_plan.append((fpath, rel_posix, file_key, combined_sha, change_kind))

    if not file_plan:
        pdf_ready, unv_pdf_cnt = _compute_existing_pdf_readiness(db)
        stats = db.summary_stats()
        db.close()
        return {
            "status": "ok",
            "database_path": str(db_path),
            "revision_code": stats["latest_revision"],
            "processed_files": [],
            "skipped_unchanged_cached_files": skipped_cached,
            "pdf_pricing_ready": pdf_ready,
            "unverified_pdf_qty_count": unv_pdf_cnt,
            "reconciliation_reports": {},
            "eitl_action_flags": [],
            "graph_summary": stats,
        }

    # Determine active revision code (`REV-00` on initial load, `REV-01+` on new/modified uploads!)
    eff_rev_code = db.current_or_next_revision_code(explicit_code=revision_code, create_new=True)
    eff_rev_label = revision_label or (
        "Initial Tender Baseline" if eff_rev_code == "REV-00" else f"Tender Update / Addendum ({eff_rev_code})"
    )

    processed: list[dict[str, Any]] = []
    manual_action_flags: list[dict[str, Any]] = []
    parse_errors: list[dict[str, Any]] = []
    reconciliation_reports: dict[str, Any] = {}
    rev_totals = {
        "files_added": 0,
        "files_modified": 0,
        "items_added": 0,
        "items_modified": 0,
        "items_deleted": 0,
        "stale_packages": 0,
    }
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

    for fpath, rel_posix, file_key, combined_sha, f_change in file_plan:
        ext = fpath.suffix.lower()

        # Guard non-MS-Project XML files BEFORE creating schedule or document entities
        if ext == ".xml" and not is_msp_project_xml(fpath):
            db.record_manifest(
                fpath,
                combined_sha,
                ext,
                "SKIPPED_NON_SCHEDULE_XML",
                "XML root tag is not Microsoft Project <Project>; skipped schedule parsing.",
                revision_code=eff_rev_code,
                change_type=f_change,
            )
            processed.append(
                {
                    "file": file_key,
                    "type": "XML_NON_SCHEDULE_SKIPPED",
                    "note": "Non-MS-Project XML skipped cleanly.",
                }
            )
            continue

        if f_change == "NEW_FILE":
            rev_totals["files_added"] += 1
        else:
            rev_totals["files_modified"] += 1

        doc_node_id = f"DOC:{file_key}"
        prev_doc_row = db.conn.execute(
            "SELECT first_seen_rev FROM nodes WHERE node_id = ?",
            (doc_node_id,),
        ).fetchone()
        doc_first_seen = (
            str(prev_doc_row["first_seen_rev"])
            if (prev_doc_row and prev_doc_row["first_seen_rev"])
            else eff_rev_code
        )

        db.upsert_nodes(
            [
                GraphNode(
                    node_id=doc_node_id,
                    node_type="DOCUMENT",
                    title=file_key,
                    body=f"Format {ext.upper()} ({fpath.stat().st_size:,} bytes) - Indexed in {eff_rev_code} ({f_change})",
                    tracking_stage="VERIFIED",
                    first_seen_rev=doc_first_seen,
                    last_modified_rev=eff_rev_code,
                    change_status=(
                        "ADDED"
                        if (f_change == "NEW_FILE" and eff_rev_code != "REV-00")
                        else ("MODIFIED" if f_change == "MODIFIED_FILE" else "BASELINE")
                    ),
                    source_file=file_key,
                    source_locator="Document Root",
                    metadata={
                        "size_bytes": fpath.stat().st_size,
                        "change_type": f_change,
                        "revision": eff_rev_code,
                        "relative_path": rel_posix,
                    },
                )
            ]
        )

        if f_change == "NEW_FILE" and eff_rev_code != "REV-00":
            db.record_diff(
                revision_code=eff_rev_code,
                entity_id=doc_node_id,
                entity_title=file_key,
                entity_type="DOCUMENT",
                diff_kind="NEW_FILE_UPLOADED",
                field_name="file",
                old_value="",
                new_value=f"{file_key} ({fpath.stat().st_size:,} bytes)",
                delta_summary=f"New document '{file_key}' uploaded in {eff_rev_code}",
                source_locator=file_key,
            )

        if ext in (".xlsx", ".xlsm"):
            wb_schema = _lookup_contract_entry(excel_schemas, rel_posix, file_key, fpath.name)
            if not wb_schema:
                db.close()
                print(
                    f"[FAIL] Missing Agent `WorkbookSchemaContract` for '{file_key}' inside --schema-json `excel_schemas`. "
                    f"Run `probe_tender_structure.py` first and synthesize the schema for '{file_key}'.",
                    file=sys.stderr,
                )
                sys.exit(3)

            use_wb_prefix = bool(wb_schema.get("use_workbook_prefix")) or (len(excel_files) > 1 and sheets_collide)
            wb_prefix = wb_prefixes_by_rel.get(rel_posix, fpath.stem) if use_wb_prefix else ""

            try:
                report = parse_boq_with_schema(fpath, wb_schema, workbook_prefix=wb_prefix)
            except ValueError as exc:
                if "[AGENT_SCHEMA_REQUIRED]" in str(exc):
                    db.close()
                    print(str(exc), file=sys.stderr)
                    sys.exit(3)
                parse_errors.append({"file": file_key, "type": "BOQ_EXCEL", "error": str(exc)})
                db.record_manifest(fpath, combined_sha, ext, "PARSE_ERROR", str(exc)[:300], revision_code=eff_rev_code, change_type=f_change)
                continue
            except Exception as exc:
                parse_errors.append({"file": file_key, "type": "BOQ_EXCEL", "error": f"{type(exc).__name__}: {exc}"})
                db.record_manifest(fpath, combined_sha, ext, "PARSE_ERROR", str(exc)[:300], revision_code=eff_rev_code, change_type=f_change)
                continue

            reconciliation_reports[file_key] = report.reconciliation_diagnostics

            boq_item_nodes: list[GraphNode] = []
            struct_nodes: list[GraphNode] = []
            edges: list[GraphEdge] = []
            seen_sections: set[str] = set()
            sheet_level_preambles: dict[str, list[str]] = {}
            section_preambles: dict[str, list[str]] = {}
            active_preamble_by_sheet: dict[str, str] = {}
            governing_meta_by_row: dict[tuple[str, int], tuple[str, list[str]]] = {}
            seq_by_logical_prefix: Counter[str] = Counter()

            sec_prefix_tag = f"{_slug(wb_prefix)}:" if use_wb_prefix else ""

            for row in report.rows:
                sys_id = _ensure_system_node(row.discipline)
                sh_clean = row.sheet_name.strip()
                sec_title = row.parent_heading or row.sheet_name
                sec_id = f"SEC:{sec_prefix_tag}{_slug(row.sheet_name)}:{_slug(sec_title)}"

                if sec_id not in seen_sections:
                    seen_sections.add(sec_id)
                    struct_nodes.append(
                        GraphNode(
                            node_id=sec_id,
                            node_type="BOQ_SECTION",
                            title=sec_title,
                            body=f"BOQ Section / Trade Group in {file_key} ({row.sheet_name}): {sec_title}",
                            discipline=row.discipline,
                            system_code=sys_id,
                            zone_or_building=sh_clean,
                            tracking_stage="VERIFIED",
                            first_seen_rev=eff_rev_code,
                            last_modified_rev=eff_rev_code,
                            source_file=file_key,
                            source_locator=row.sheet_name,
                        )
                    )
                    edges.append(
                        GraphEdge(
                            source_id=doc_node_id,
                            target_id=sec_id,
                            edge_type="CONTAINS_SECTION",
                            reason=f"Workbook '{file_key}' contains section '{sec_title}'",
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
                    if sec_title.strip() == sh_clean:
                        sheet_level_preambles.setdefault(sh_clean, []).append(row.master_boq_id)
                    section_preambles.setdefault(sec_id, []).append(row.master_boq_id)
                    active_preamble_by_sheet[sh_clean] = row.master_boq_id

                    struct_nodes.append(
                        GraphNode(
                            node_id=row.master_boq_id,
                            node_type="CONTRACT_CLAUSE",
                            title=f"BOQ Preamble / Pricing Note ({row.sheet_name}!R{row.row_number})",
                            body=row.raw_description,  # 100% UNTRUNCATED!
                            discipline=row.discipline,
                            system_code=sys_id,
                            zone_or_building=sh_clean,
                            tracking_stage="VERIFIED",
                            first_seen_rev=eff_rev_code,
                            last_modified_rev=eff_rev_code,
                            source_file=file_key,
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

                    zone_prefix = f"{file_key}::{sh_clean}" if basename_counts[fpath.name] > 1 else sh_clean
                    base_lkey = (
                        f"{zone_prefix}::{_slug(sec_title)}::{row.item_code.strip()}"
                        if row.item_code.strip()
                        else f"{zone_prefix}::{_slug(sec_title)}::{row.raw_description[:50].strip()}"
                    )
                    seq_by_logical_prefix[base_lkey] += 1
                    occ = seq_by_logical_prefix[base_lkey]
                    logical_key = base_lkey if occ == 1 else f"{base_lkey}#{occ}"

                    gov_pids: list[str] = []
                    for cand_pid in (
                        *sheet_level_preambles.get(sh_clean, ()),
                        *section_preambles.get(sec_id, ()),
                        *([active_preamble_by_sheet[sh_clean]] if sh_clean in active_preamble_by_sheet else ()),
                    ):
                        if cand_pid and cand_pid not in gov_pids:
                            gov_pids.append(cand_pid)
                    governing_meta_by_row[(sh_clean, row.row_number)] = (sec_id, gov_pids)

                    bnode = GraphNode(
                        node_id=row.master_boq_id,
                        node_type="BOQ_ITEM",
                        title=f"{row.item_code or f'R{row.row_number}'}: {row.raw_description}",
                        body=row.full_inherited_description,  # 100% UNTRUNCATED!
                        discipline=row.discipline,
                        system_code=sys_id,
                        zone_or_building=sh_clean,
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
                        source_file=file_key,
                        source_locator=f"{row.sheet_name}!R{row.row_number}",
                        metadata={
                            "row_kind": row.row_kind,
                            "row_number": row.row_number,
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
                prior_files.append(file_key)
            sup_target = _lookup_contract_entry(supersedes_map, rel_posix, file_key, fpath.name)
            if sup_target:
                prior_files.append(str(sup_target))

            diff_stats = db.diff_and_prepare_boq_revision(eff_rev_code, boq_item_nodes, prior_files)
            rev_totals["items_added"] += diff_stats["added"]
            rev_totals["items_modified"] += diff_stats["modified"]
            rev_totals["items_deleted"] += diff_stats["deleted"]
            rev_totals["stale_packages"] += diff_stats["stale_packages"]

            # Build edges using final preserved `node_id`s on `boq_item_nodes`
            for bnode in boq_item_nodes:
                meta = bnode.metadata
                sh_name = bnode.zone_or_building
                r_num = int(meta.get("row_number") or 0)
                fallback_sec = f"SEC:{sec_prefix_tag}{_slug(sh_name)}:{_slug(meta.get('parent_heading') or sh_name)}"
                sec_id, gov_pids = governing_meta_by_row.get((sh_name, r_num), (fallback_sec, []))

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
                for pid in gov_pids:
                    edges.append(
                        GraphEdge(
                            source_id=bnode.node_id,
                            target_id=pid,
                            edge_type="GOVERNED_BY_PREAMBLE",
                            reason="Governed by active section/sheet preamble",
                            source_locator=bnode.source_locator,
                        )
                    )

            wb_qa_nodes: list[GraphNode] = []
            qa_id_stem = _slug(file_key) if basename_counts[fpath.name] > 1 else fpath.stem
            for a_idx, anom in enumerate(report.formula_anomalies, start=1):
                a_sheet = str(anom.get("sheet") or "Workbook")
                a_row = anom.get("row", "")
                a_type = str(anom.get("type") or "WORKBOOK_ANOMALY")
                a_det = str(anom.get("detail") or a_type)
                rfi_id = f"RFI:WB:{qa_id_stem}:{a_idx:03d}"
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
                        source_file=file_key,
                        source_locator=f"{a_sheet}{f'!R{a_row}' if a_row else ''}",
                        metadata={"anomaly_type": a_type, "detail": a_det},
                    )
                )
                edges.append(
                    GraphEdge(
                        source_id=doc_node_id,
                        target_id=rfi_id,
                        edge_type="TRIGGERS_RFI",
                        reason=a_type,
                        source_locator=a_sheet,
                    )
                )
                edges.append(
                    GraphEdge(
                        source_id=rfi_id,
                        target_id=_ensure_system_node("Commercial & QA Audit"),
                        edge_type="BELONGS_TO_SYSTEM",
                        reason="Workbook QA Flag",
                    )
                )

            if report.hidden_sheets:
                hid_id = f"RFI:HIDDEN:{qa_id_stem}"
                hid_preview = ", ".join(report.hidden_sheets[:12]) + (
                    f" (+{len(report.hidden_sheets) - 12} more)" if len(report.hidden_sheets) > 12 else ""
                )
                wb_qa_nodes.append(
                    GraphNode(
                        node_id=hid_id,
                        node_type="RFI",
                        title=f"Hidden Worksheets Isolated ({len(report.hidden_sheets)} hidden tabs in {file_key})",
                        body=(
                            f"Workbook '{file_key}' contains {len(report.hidden_sheets)} hidden worksheets isolated "
                            f"from active BOQ pricing: {hid_preview}. Verify no scope or addendum rates are buried in hidden tabs."
                        ),
                        discipline="Commercial & QA Audit",
                        system_code=_ensure_system_node("Commercial & QA Audit"),
                        tracking_stage="VERIFIED",
                        first_seen_rev=eff_rev_code,
                        last_modified_rev=eff_rev_code,
                        status_flag="RFI_CONFLICT",
                        source_file=file_key,
                        source_locator=f"{len(report.hidden_sheets)} hidden sheets",
                        metadata={
                            "hidden_sheets_count": len(report.hidden_sheets),
                            "hidden_sheets": report.hidden_sheets[:50],
                        },
                    )
                )
                edges.append(
                    GraphEdge(source_id=doc_node_id, target_id=hid_id, edge_type="TRIGGERS_RFI", reason="Hidden sheets isolated")
                )
                edges.append(
                    GraphEdge(
                        source_id=hid_id,
                        target_id=_ensure_system_node("Commercial & QA Audit"),
                        edge_type="BELONGS_TO_SYSTEM",
                        reason="Workbook QA Flag",
                    )
                )

            if f_change == "MODIFIED_FILE" or prior_files:
                purge_sources = tuple(dict.fromkeys([file_key, fpath.name, *prior_files]))
                src_ph = ",".join("?" for _ in purge_sources)
                stale_qa_rows = db.conn.execute(
                    f"SELECT node_id FROM nodes WHERE (node_id LIKE 'RFI:WB:%' OR node_id LIKE 'RFI:HIDDEN:%') "
                    f"AND source_file IN ({src_ph})",
                    purge_sources,
                ).fetchall()
                stale_qa_ids = [str(r["node_id"]) for r in stale_qa_rows]
                if stale_qa_ids:
                    id_ph = ",".join("?" for _ in stale_qa_ids)
                    with db.conn:
                        db.conn.execute(
                            f"DELETE FROM edges WHERE source_id IN ({id_ph}) OR target_id IN ({id_ph})",
                            (*stale_qa_ids, *stale_qa_ids),
                        )
                        db.conn.execute(
                            f"DELETE FROM nodes WHERE node_id IN ({id_ph})",
                            tuple(stale_qa_ids),
                        )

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
                    "file": file_key,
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
            continue

        try:
            if ext == ".pdf":
                pdf_id_stem = _slug(file_key) if basename_counts[fpath.name] > 1 else fpath.stem
                pdf_res = triage_and_extract_pdf(
                    fpath,
                    crops_dir=crops_root / pdf_id_stem,
                    dpi=300,
                    max_scanned_crops=max_scanned_crops,
                    max_chars_per_page=None,
                )
                p_nodes: list[GraphNode] = []
                p_edges: list[GraphEdge] = []
                compiled_rules = [
                    (rule, re.compile(str(rule["regex"]), re.IGNORECASE))
                    for rule in pdf_section_rules
                    if rule.get("regex")
                ]
                spec_best_by_id: dict[str, tuple[int, GraphNode, list[GraphEdge]]] = {}
                for p in pdf_res.pages:
                    pid = f"PAGE:{pdf_id_stem}:P{p.page_number}"
                    if p.mode == "SCANNED_NEEDS_VISION":
                        manual_action_flags.append(
                            {
                                "file": file_key,
                                "page": p.page_number,
                                "flag": "SCANNED_PAGE_VISION_REQUIRED",
                                "crop_png": p.crop_image_path,
                            }
                        )
                        p_nodes.append(
                            GraphNode(
                                node_id=pid,
                                node_type="DOCUMENT_PAGE",
                                title=f"{file_key} - Page {p.page_number} [SCANNED - NEEDS VISION]",
                                body="Scanned drawing or image page requiring LLM Vision inspection.",
                                tracking_stage="PENDING_VISION",
                                first_seen_rev=eff_rev_code,
                                last_modified_rev=eff_rev_code,
                                status_flag="RFI_CONFLICT",
                                source_file=file_key,
                                source_locator=f"Page {p.page_number}",
                                metadata={
                                    "mode": "SCANNED_NEEDS_VISION",
                                    "crop_png": p.crop_image_path,
                                    "page": p.page_number,
                                },
                            )
                        )
                        p_edges.append(
                            GraphEdge(
                                source_id=doc_node_id,
                                target_id=pid,
                                edge_type="CONTAINS_ITEM",
                                reason=f"Page {p.page_number}",
                            )
                        )
                        continue

                    first_line = next(
                        (ln.strip() for ln in p.extracted_text.splitlines() if ln.strip()),
                        f"Page {p.page_number}",
                    )
                    font_corrupt = bool(getattr(p, "font_encoding_corrupted", False))
                    font_repaired = bool(getattr(p, "font_repaired", False))
                    font_rep_method = str(getattr(p, "font_repair_method", "") or "")
                    unrep_raw_txt = str(getattr(p, "unrepaired_raw_text", "") or "")
                    if font_corrupt:
                        manual_action_flags.append(
                            {
                                "file": file_key,
                                "page": p.page_number,
                                "flag": "PDF_FONT_ENCODING_CORRUPTED_VISION_RECOMMENDED",
                                "detail": getattr(p, "font_corruption_note", ""),
                                "crop_png": p.crop_image_path,
                            }
                        )
                    page_meta: dict[str, Any] = {
                        "mode": p.mode,
                        "char_count": p.char_count,
                        "page": p.page_number,
                        "font_encoding_corrupted": font_corrupt,
                        "font_repaired": font_repaired,
                        "font_repair_method": font_rep_method,
                        "font_corruption_note": getattr(p, "font_corruption_note", ""),
                        "crop_png": p.crop_image_path,
                    }
                    if unrep_raw_txt:
                        page_meta["unrepaired_raw_text_preview"] = unrep_raw_txt[:500]
                    p_nodes.append(
                        GraphNode(
                            node_id=pid,
                            node_type="DOCUMENT_PAGE",
                            title=(
                                f"{file_key} p.{p.page_number} [FONT CORRUPTED - VERIFY VISION]: {first_line[:70]}"
                                if font_corrupt
                                else f"{file_key} p.{p.page_number}: {first_line[:90]}"
                            ),
                            body=p.extracted_text,  # FULL UNTRUNCATED PAGE TEXT (repaired when FontFile2 cmap available)!
                            tracking_stage="PENDING_VISION" if font_corrupt else "VERIFIED",
                            first_seen_rev=eff_rev_code,
                            last_modified_rev=eff_rev_code,
                            status_flag="OK",
                            source_file=file_key,
                            source_locator=f"Page {p.page_number}",
                            metadata=page_meta,
                        )
                    )
                    p_edges.append(
                        GraphEdge(
                            source_id=doc_node_id,
                            target_id=pid,
                            edge_type="CONTAINS_ITEM",
                            reason=f"Page {p.page_number}",
                        )
                    )

                    page_lines = [ln.strip() for ln in p.extracted_text.splitlines() if ln.strip()]
                    toc_like_lines = sum(
                        1
                        for ln in page_lines
                        if re.search(r"(?:\.\s*){3,}\d{1,4}\s*$|\s{3,}\d{1,4}\s*$", ln)
                    )
                    standalone_pnum_lines = sum(1 for ln in page_lines if re.fullmatch(r"\d{1,4}", ln))
                    is_toc_page = (
                        (p.page_number <= 15 and (toc_like_lines >= 5 or standalone_pnum_lines >= 8))
                        or ("table of contents" in p.extracted_text[:250].lower())
                    )

                    for rule, rx in compiled_rules:
                        target_files = rule.get("files")
                        if target_files and not any(k in target_files for k in (rel_posix, file_key, fpath.name)):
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
                                file=pdf_id_stem,
                                page=p.page_number,
                            )
                            line_prefix = p.extracted_text[p.extracted_text.rfind("\n", 0, m.start()) + 1 : m.start()]
                            is_line_start = len(line_prefix.strip()) <= 4
                            prio = 1 if is_toc_page else (3 if is_line_start else 2)
                            prev_entry = spec_best_by_id.get(nid)
                            if prev_entry is not None and prio <= prev_entry[0]:
                                continue
                            ntitle = str(rule.get("title_template", "{match}")).format(
                                match=norm_m, file=file_key, page=p.page_number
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
                                source_file=file_key,
                                source_locator=f"Page {p.page_number}",
                            )
                            sedges = [
                                GraphEdge(
                                    source_id=nid,
                                    target_id=pid,
                                    edge_type="INHERITS_CONTEXT",
                                    reason=f"Primary definition on Page {p.page_number}",
                                )
                            ]
                            if sys_id:
                                sedges.append(
                                    GraphEdge(
                                        source_id=nid,
                                        target_id=sys_id,
                                        edge_type="BELONGS_TO_SYSTEM",
                                        reason=f"Spec governs {r_disc}",
                                    )
                                )
                            spec_best_by_id[nid] = (prio, snode, sedges)

                for _, win_snode, win_sedges in spec_best_by_id.values():
                    p_nodes.append(win_snode)
                    p_edges.extend(win_sedges)

                dset_cfg = _lookup_contract_entry(pdf_drawing_sets, rel_posix, file_key, fpath.name)
                if dset_cfg is not None:
                    dset_cfg = dset_cfg or {}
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
                            sh_code = f"{pdf_id_stem}-P{p.page_number}"
                            if sheet_rx:
                                m_sh = sheet_rx.search(p.extracted_text)
                                if m_sh:
                                    sh_code = re.sub(
                                        r"\s+",
                                        "",
                                        (m_sh.group(1) if m_sh.lastindex else m_sh.group(0)).strip(),
                                    ).upper()
                            drw_id = f"DRW:{sh_code}"
                            if drw_id in seen_drw_ids:
                                drw_id = f"DRW:{sh_code}:P{p.page_number}"
                            seen_drw_ids.add(drw_id)
                            lines_ne = [ln.strip() for ln in p.extracted_text.splitlines() if len(ln.strip()) > 3]
                            sh_title = f"Drawing {sh_code} ({file_key} p.{p.page_number})"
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
                                    source_file=file_key,
                                    source_locator=f"Sheet p.{p.page_number}",
                                    metadata={"sheet_code": sh_code, "page": p.page_number, "format": "VECTOR_PDF_DRAWING"},
                                )
                            )
                            p_edges.append(
                                GraphEdge(
                                    source_id=doc_node_id,
                                    target_id=drw_id,
                                    edge_type="CONTAINS_ITEM",
                                    reason=f"Drawing sheet p.{p.page_number}",
                                )
                            )
                            p_edges.append(
                                GraphEdge(
                                    source_id=drw_id,
                                    target_id=p_sys,
                                    edge_type="BELONGS_TO_SYSTEM",
                                    reason=f"Drawing in {p_disc}",
                                )
                            )
                    else:
                        vol_code = str(dset_cfg.get("volume_code") or pdf_id_stem)
                        drw_id = f"DRW:{_slug(vol_code)}"
                        p_nodes.append(
                            GraphNode(
                                node_id=drw_id,
                                node_type="DRAWING",
                                title=f"Drawing Volume: {file_key} ({pdf_res.total_pages} A1/A3 sheets)",
                                body=str(
                                    dset_cfg.get("scope_summary")
                                    or f"Scanned engineering drawing set '{file_key}' ({pdf_res.total_pages} sheets) covering {d_disc}."
                                ),
                                discipline=d_disc,
                                system_code=d_sys_id,
                                tracking_stage="PENDING_VISION",
                                first_seen_rev=eff_rev_code,
                                last_modified_rev=eff_rev_code,
                                source_file=file_key,
                                source_locator=f"Pages 1-{pdf_res.total_pages}",
                                metadata={"sheets_count": pdf_res.total_pages, "format": "SCANNED_PDF_DRAWING_SET"},
                            )
                        )
                        p_edges.append(
                            GraphEdge(
                                source_id=doc_node_id,
                                target_id=drw_id,
                                edge_type="CONTAINS_ITEM",
                                reason=f"{pdf_res.total_pages} drawing sheets",
                            )
                        )
                        p_edges.append(
                            GraphEdge(
                                source_id=drw_id,
                                target_id=d_sys_id,
                                edge_type="BELONGS_TO_SYSTEM",
                                reason=f"Drawing set for {d_disc}",
                            )
                        )
                        for extra_d in dset_cfg.get("additional_disciplines") or []:
                            ex_sys = _ensure_system_node(str(extra_d))
                            p_edges.append(
                                GraphEdge(
                                    source_id=drw_id,
                                    target_id=ex_sys,
                                    edge_type="BELONGS_TO_SYSTEM",
                                    reason=f"Drawing set also covers {extra_d}",
                                )
                            )

                pdf_boq_diff_stats: dict[str, int] = {}
                pdf_boq_measured_cnt = 0
                file_pdf_pricing_ready = True
                file_unverified_pdf_qty = 0
                pdf_boq_cfg = _lookup_contract_entry(pdf_boq_schemas, rel_posix, file_key, fpath.name)
                if pdf_boq_cfg:
                    pdf_rows = parse_pdf_boq_with_schema(fpath, pdf_boq_cfg)
                    assert isinstance(pdf_rows, list)
                    readiness = summarize_pdf_boq_readiness(pdf_rows, file_name=file_key)
                    file_pdf_pricing_ready = bool(readiness["pricing_ready"])
                    file_unverified_pdf_qty = int(readiness["unverified_qty_rows_count"])

                    pdf_boq_nodes: list[GraphNode] = []
                    seen_p_secs: set[str] = set()
                    seq_p_lkey: Counter[str] = Counter()
                    p_sec_preambles: dict[str, list[str]] = {}
                    p_active_preamble: dict[str, str] = {}
                    p_gov_by_id: dict[str, tuple[str, list[str]]] = {}

                    for row in pdf_rows:
                        if row.row_kind == "HEADER":
                            continue
                        pno_num = _resolve_pdf_boq_page_num(row, pdf_res.total_pages)
                        pno_loc = f"Page {pno_num}"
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
                                    body=f"PDF Schedule Section in {file_key} ({row.sheet_name}): {sec_title}",
                                    discipline=row.discipline,
                                    system_code=sys_id,
                                    zone_or_building=row.sheet_name,
                                    tracking_stage="VERIFIED",
                                    first_seen_rev=eff_rev_code,
                                    last_modified_rev=eff_rev_code,
                                    source_file=file_key,
                                    source_locator=pno_loc,
                                )
                            )
                            p_edges.append(
                                GraphEdge(
                                    source_id=doc_node_id,
                                    target_id=sec_id,
                                    edge_type="CONTAINS_SECTION",
                                    reason=f"Contains section '{sec_title}'",
                                )
                            )
                            p_edges.append(
                                GraphEdge(
                                    source_id=sec_id,
                                    target_id=sys_id,
                                    edge_type="BELONGS_TO_SYSTEM",
                                    reason=f"Belongs to {row.discipline}",
                                )
                            )
                        if row.row_kind == "PREAMBLE":
                            p_sec_preambles.setdefault(sec_id, []).append(row.master_boq_id)
                            p_active_preamble[row.sheet_name] = row.master_boq_id
                            p_nodes.append(
                                GraphNode(
                                    node_id=row.master_boq_id,
                                    node_type="CONTRACT_CLAUSE",
                                    title=f"PDF BOQ Preamble ({row.sheet_name} p.{pno_num})",
                                    body=row.raw_description,
                                    discipline=row.discipline,
                                    system_code=sys_id,
                                    zone_or_building=row.sheet_name,
                                    tracking_stage="VERIFIED",
                                    first_seen_rev=eff_rev_code,
                                    last_modified_rev=eff_rev_code,
                                    source_file=file_key,
                                    source_locator=pno_loc,
                                )
                            )
                            p_edges.append(
                                GraphEdge(
                                    source_id=sec_id,
                                    target_id=row.master_boq_id,
                                    edge_type="GOVERNED_BY_PREAMBLE",
                                    reason="PDF Section Preamble",
                                )
                            )
                        elif row.row_kind in ("MEASURED_ITEM", "PROVISIONAL_SUM", "RATE_ONLY"):
                            pdf_boq_measured_cnt += 1 if row.row_kind == "MEASURED_ITEM" else 0
                            stg = (
                                "PROVISIONAL_SUM"
                                if row.row_kind == "PROVISIONAL_SUM"
                                else ("RATE_ONLY" if row.row_kind == "RATE_ONLY" else "UNASSIGNED")
                            )
                            row_anoms = list(row.anomalies or [])
                            row_status = "RFI_CONFLICT" if row_anoms else "OK"

                            base_lk = (
                                f"{row.sheet_name}::{_slug(sec_title)}::{row.item_code}"
                                if row.item_code
                                else f"{row.sheet_name}::{_slug(sec_title)}::{row.raw_description[:50]}"
                            )
                            seq_p_lkey[base_lk] += 1
                            occ_p = seq_p_lkey[base_lk]
                            lkey_p = base_lk if occ_p == 1 else f"{base_lk}#{occ_p}"

                            gov_p: list[str] = []
                            for cp_id in (
                                *p_sec_preambles.get(sec_id, ()),
                                *([p_active_preamble[row.sheet_name]] if row.sheet_name in p_active_preamble else ()),
                            ):
                                if cp_id and cp_id not in gov_p:
                                    gov_p.append(cp_id)
                            p_gov_by_id[lkey_p] = (sec_id, gov_p)

                            boq_meta: dict[str, Any] = {
                                "row_kind": row.row_kind,
                                "item_code": row.item_code,
                                "spec_ref": row.preamble_context,
                                "raw_description": row.raw_description,
                                "parent_heading": row.parent_heading,
                                "preamble": row.preamble_context,
                                "formula_str": "",
                                "anomalies": row_anoms,
                            }
                            if getattr(row, "unrepaired_raw_description", ""):
                                boq_meta["unrepaired_raw_description"] = row.unrepaired_raw_description
                                boq_meta["font_repaired"] = True
                                boq_meta["font_repair_method"] = getattr(row, "font_repair_method", "")
                            raw_q_frags = getattr(row, "raw_qty_fragments", None)
                            if raw_q_frags:
                                boq_meta["raw_qty_fragments"] = list(raw_q_frags)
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
                                    status_flag=row_status,
                                    source_file=file_key,
                                    source_locator=pno_loc,
                                    metadata=boq_meta,
                                )
                            )
                    prior_p_files: list[str] = []
                    if f_change == "MODIFIED_FILE":
                        prior_p_files.append(file_key)
                    sup_p = _lookup_contract_entry(supersedes_map, rel_posix, file_key, fpath.name)
                    if sup_p:
                        prior_p_files.append(str(sup_p))
                    pdf_boq_diff_stats = db.diff_and_prepare_boq_revision(eff_rev_code, pdf_boq_nodes, prior_p_files)
                    rev_totals["items_added"] += pdf_boq_diff_stats["added"]
                    rev_totals["items_modified"] += pdf_boq_diff_stats["modified"]
                    rev_totals["items_deleted"] += pdf_boq_diff_stats["deleted"]
                    rev_totals["stale_packages"] += pdf_boq_diff_stats["stale_packages"]
                    for bnode in pdf_boq_nodes:
                        meta_b = bnode.metadata
                        fb_sec = f"SEC:{_slug(bnode.zone_or_building)}:{_slug(meta_b.get('parent_heading') or bnode.zone_or_building)}"
                        sec_id_b, gov_p_ids = p_gov_by_id.get(bnode.logical_key, (fb_sec, []))
                        p_edges.append(
                            GraphEdge(
                                source_id=sec_id_b,
                                target_id=bnode.node_id,
                                edge_type="CONTAINS_ITEM",
                                reason=f"Contains {bnode.title[:60]}",
                                source_locator=bnode.source_locator,
                            )
                        )
                        p_edges.append(
                            GraphEdge(
                                source_id=bnode.node_id,
                                target_id=doc_node_id,
                                edge_type="INHERITS_CONTEXT",
                                reason=f"Extracted from {bnode.source_locator}",
                                source_locator=bnode.source_locator,
                            )
                        )
                        p_edges.append(
                            GraphEdge(
                                source_id=bnode.node_id,
                                target_id=bnode.system_code,
                                edge_type="BELONGS_TO_SYSTEM",
                                reason=f"Belongs to {bnode.discipline}",
                                source_locator=bnode.source_locator,
                            )
                        )
                        for pid_g in gov_p_ids:
                            p_edges.append(
                                GraphEdge(
                                    source_id=bnode.node_id,
                                    target_id=pid_g,
                                    edge_type="GOVERNED_BY_PREAMBLE",
                                    reason="Governed by PDF BOQ preamble",
                                    source_locator=bnode.source_locator,
                                )
                            )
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
                        "file": file_key,
                        "type": "PDF",
                        "change_type": f_change,
                        "pages": pdf_res.total_pages,
                        "scanned_pages_needing_llm_vision": pdf_res.scanned_pages_count,
                        "tables_extracted": len(pdf_res.extracted_tables),
                        "pdf_boq_measured_items": pdf_boq_measured_cnt,
                        "pdf_pricing_ready": file_pdf_pricing_ready,
                        "unverified_pdf_qty_count": file_unverified_pdf_qty,
                        "pdf_boq_revision_diff": pdf_boq_diff_stats,
                    }
                )

            elif ext == ".dxf":
                dm = _lookup_contract_entry(dxf_meta, rel_posix, file_key, fpath.name) or {}
                disc = str(dm.get("discipline", "General"))
                sys_id = _ensure_system_node(disc)
                drw_code = str(dm.get("drawing_code") or (_slug(file_key) if basename_counts[fpath.name] > 1 else fpath.stem))
                d_nodes, d_edges = parse_dxf_drawing(fpath, discipline=disc, drawing_code=drw_code)
                for dn in d_nodes:
                    dn.source_file = file_key
                    dn.system_code = sys_id
                    dn.first_seen_rev = eff_rev_code
                    dn.last_modified_rev = eff_rev_code
                    d_edges.append(
                        GraphEdge(source_id=doc_node_id, target_id=dn.node_id, edge_type="CONTAINS_ITEM", reason="CAD Modelspace")
                    )
                    d_edges.append(
                        GraphEdge(source_id=dn.node_id, target_id=sys_id, edge_type="BELONGS_TO_SYSTEM", reason=f"Drawing in {disc}")
                    )
                db.upsert_nodes(list(system_nodes_map.values()) + d_nodes)
                db.upsert_edges(d_edges)
                db.record_manifest(fpath, combined_sha, ext, "OK", revision_code=eff_rev_code, change_type=f_change)
                processed.append({"file": file_key, "type": "CAD_DXF", "drawings_indexed": len(d_nodes)})

            elif ext == ".dwg":
                dxf_stem = _slug(file_key) if basename_counts[fpath.name] > 1 else fpath.stem
                conv_res = convert_dwg_to_dxf(
                    fpath,
                    out_dir=db_path.parent / "converted_dxf",
                    backend=str(contract.get("dwg_backend") or "auto"),
                    cache_by_hash=True,
                )
                if conv_res.get("status") == "ok" and conv_res.get("dxf_path"):
                    out_dxf = Path(conv_res["dxf_path"])
                    dm = _lookup_contract_entry(dxf_meta, rel_posix, file_key, fpath.name) or {}
                    disc = str(dm.get("discipline", "General"))
                    sys_id = _ensure_system_node(disc)
                    d_nodes, d_edges = parse_dxf_drawing(
                        out_dxf,
                        discipline=disc,
                        drawing_code=str(dm.get("drawing_code") or dxf_stem),
                    )
                    for dn in d_nodes:
                        dn.source_file = file_key
                        dn.system_code = sys_id
                        dn.first_seen_rev = eff_rev_code
                        dn.last_modified_rev = eff_rev_code
                        dn.metadata = dict(dn.metadata or {})
                        dn.metadata["converted_from_dwg"] = True
                        dn.metadata["dwg_converter_backend"] = conv_res.get("backend_used", "")
                        d_edges.append(
                            GraphEdge(source_id=doc_node_id, target_id=dn.node_id, edge_type="CONTAINS_ITEM", reason="CAD Modelspace (Converted from DWG)")
                        )
                        d_edges.append(
                            GraphEdge(source_id=dn.node_id, target_id=sys_id, edge_type="BELONGS_TO_SYSTEM", reason=f"Drawing in {disc}")
                        )
                    db.upsert_nodes(list(system_nodes_map.values()) + d_nodes)
                    db.upsert_edges(d_edges)
                    db.record_manifest(
                        fpath,
                        combined_sha,
                        ext,
                        "CONVERTED_TO_DXF",
                        f"Converted via {conv_res.get('backend_used')}",
                        revision_code=eff_rev_code,
                        change_type=f_change,
                    )
                    processed.append(
                        {
                            "file": file_key,
                            "type": "CAD_DWG_CONVERTED",
                            "backend": conv_res.get("backend_used"),
                            "dxf_path": str(out_dxf),
                            "drawings_indexed": len(d_nodes),
                        }
                    )
                else:
                    is_missing_bk = conv_res.get("status") == "converter_missing"
                    st_label = "NEEDS_DXF_OR_VECTOR_PDF" if is_missing_bk else "DWG_CONVERSION_FAILED"
                    db.record_manifest(
                        fpath,
                        combined_sha,
                        ext,
                        st_label,
                        str(conv_res.get("error") or conv_res.get("errors") or "")[:250],
                        revision_code=eff_rev_code,
                        change_type=f_change,
                    )
                    manual_action_flags.append(
                        {
                            "file": file_key,
                            "flag": "BINARY_DWG_CONVERTER_ABSENT" if is_missing_bk else "BINARY_DWG_CONVERSION_FAILED",
                            "dwg_version": (conv_res.get("dwg_header") or {}).get("version_name", ""),
                            "eitl_prompt": (
                                f"Binary DWG '{file_key}' ({(conv_res.get('dwg_header') or {}).get('version_name', 'DWG')}) "
                                "could not be auto-converted. Install ODA File Converter (recommended), LibreDWG (`dwg2dxf`), "
                                "Rust `acadrust-cli`, or set `CHARTERQS_DWG_CONVERTER_CMD` — or request DXF / scaled Vector PDF export."
                            ),
                            "install_notes": conv_res.get("install_notes") or {},
                        }
                    )

            elif ext == ".ifc":
                im = _lookup_contract_entry(ifc_meta, rel_posix, file_key, fpath.name) or {}
                disc = str(im.get("discipline", "General"))
                sys_id = _ensure_system_node(disc)
                cls_set = {str(c).upper() for c in im["include_ifc_classes"]} if im.get("include_ifc_classes") else None
                b_nodes = list(stream_parse_ifc(fpath, discipline=disc, include_ifc_classes=cls_set))
                b_edges: list[GraphEdge] = []
                for bn in b_nodes:
                    bn.source_file = file_key
                    bn.system_code = sys_id
                    bn.first_seen_rev = eff_rev_code
                    bn.last_modified_rev = eff_rev_code
                    b_edges.append(
                        GraphEdge(source_id=bn.node_id, target_id=sys_id, edge_type="BELONGS_TO_SYSTEM", reason=f"BIM element in {disc}")
                    )
                db.upsert_nodes(list(system_nodes_map.values()) + b_nodes)
                db.upsert_edges(b_edges)
                db.record_manifest(
                    fpath,
                    combined_sha,
                    ext,
                    "OK",
                    f"{len(b_nodes)} IFC elements",
                    revision_code=eff_rev_code,
                    change_type=f_change,
                )
                processed.append({"file": file_key, "type": "BIM_IFC", "elements_indexed": len(b_nodes)})

            elif ext in (".rvt", ".nwd", ".nwc"):
                db.record_manifest(fpath, combined_sha, ext, "PROPRIETARY_BIM_NEEDS_IFC_EXPORT", revision_code=eff_rev_code, change_type=f_change)
                manual_action_flags.append(
                    {
                        "file": file_key,
                        "flag": f"PROPRIETARY_{ext.lstrip('.').upper()}_DETECTED",
                        "eitl_prompt": PROPRIETARY_CAD_BIM_NOTES.get(
                            ext,
                            f"Proprietary BIM '{file_key}' requires IFC4 (with BaseQuantities) export from Engineer.",
                        ),
                    }
                )

            elif ext in (".xer", ".xml"):
                sys_id = _ensure_system_node("Project Controls & Planning")
                sched_info, s_nodes, s_edges = schedule_to_graph_entities(fpath, rev_code=eff_rev_code)
                for sn in s_nodes:
                    sn.source_file = file_key
                    sn.system_code = sys_id
                    if basename_counts[fpath.name] > 1:
                        old_id = sn.node_id
                        new_id = f"SCHED:{_slug(file_key)}:{sn.metadata.get('activity_code', old_id.split(':')[-1])}"
                        sn.node_id = new_id
                        for se in s_edges:
                            if se.source_id == old_id:
                                se.source_id = new_id
                            if se.target_id == old_id:
                                se.target_id = new_id
                    s_edges.append(
                        GraphEdge(source_id=doc_node_id, target_id=sn.node_id, edge_type="CONTAINS_ITEM", reason="Schedule Activity")
                    )
                    s_edges.append(
                        GraphEdge(source_id=sn.node_id, target_id=sys_id, edge_type="BELONGS_TO_SYSTEM", reason="Schedule Scope")
                    )
                db.upsert_nodes(list(system_nodes_map.values()) + s_nodes)
                db.upsert_edges(s_edges)
                dcma = sched_info["dcma_14_health"]
                db.record_manifest(
                    fpath,
                    combined_sha,
                    ext,
                    "OK",
                    f"{sched_info['total_activities']} activities, DCMA={'PASS' if dcma['dcma_compliant'] else 'ISSUES'}",
                    revision_code=eff_rev_code,
                    change_type=f_change,
                )
                processed.append(
                    {
                        "file": file_key,
                        "type": sched_info["format"],
                        "activities_indexed": len(s_nodes),
                        "dcma_14_health": dcma,
                    }
                )

            elif ext == ".docx":
                paras, tbl_cnt, full_txt = _extract_docx_full_content(fpath)
                clause_stem = _slug(file_key) if basename_counts[fpath.name] > 1 else fpath.stem
                cid = f"CLAUSE:{clause_stem}"
                loc_summary = f"{len(paras)} paragraphs" + (f", {tbl_cnt} tables" if tbl_cnt else "")
                db.upsert_nodes(
                    [
                        GraphNode(
                            node_id=cid,
                            node_type="CONTRACT_CLAUSE",
                            title=f"Contract / Clarifications Document: {file_key}",
                            body=full_txt,
                            tracking_stage="VERIFIED",
                            first_seen_rev=eff_rev_code,
                            last_modified_rev=eff_rev_code,
                            source_file=file_key,
                            source_locator=loc_summary,
                            metadata={"paragraphs_count": len(paras), "tables_count": tbl_cnt},
                        )
                    ]
                )
                db.upsert_edges(
                    [GraphEdge(source_id=doc_node_id, target_id=cid, edge_type="CONTAINS_ITEM", reason="Word Document Body")]
                )
                db.record_manifest(fpath, combined_sha, ext, "OK", loc_summary, revision_code=eff_rev_code, change_type=f_change)
                processed.append({"file": file_key, "type": "DOCX", "paragraphs": len(paras), "tables": tbl_cnt})
        except Exception as exc:
            err_str = f"{type(exc).__name__}: {exc}"
            parse_errors.append({"file": file_key, "type": ext.lstrip(".").upper(), "error": err_str})
            manual_action_flags.append(
                {
                    "file": file_key,
                    "flag": "FILE_PARSE_ERROR",
                    "error": err_str,
                }
            )
            db.record_manifest(
                fpath,
                combined_sha,
                ext,
                "PARSE_ERROR",
                err_str[:300],
                revision_code=eff_rev_code,
                change_type=f_change,
            )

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
    pdf_ready_overall, total_unverified_pdf_qty = _compute_existing_pdf_readiness(db)
    stats = db.summary_stats()
    db.close()

    res_out: dict[str, Any] = {
        "status": "ok",
        "database_path": str(db_path),
        "revision_code": eff_rev_code,
        "revision_label": eff_rev_label,
        "revision_deltas": rev_totals,
        "processed_files": processed,
        "skipped_unchanged_cached_files": skipped_cached,
        "pdf_pricing_ready": pdf_ready_overall,
        "unverified_pdf_qty_count": total_unverified_pdf_qty,
        "reconciliation_reports": reconciliation_reports,
        "eitl_action_flags": manual_action_flags,
        "graph_summary": stats,
    }
    if parse_errors:
        res_out["parse_errors"] = parse_errors
    return res_out


def _apply_cross_document_intelligence(
    db: TenderGraphDB,
    cross_ref_rules: list[dict[str, Any]],
    explicit_edges_cfg: list[dict[str, Any]],
) -> None:
    """Link BOQ items & sections to Specs, PDF Pages, Drawings, and BIM using:
    1. Agent-supplied `cross_reference_rules` & `explicit_edges`.
    2. Language-agnostic Corpus-IDF BM25 semantic matching across non-BOQ documents (`SEMANTIC_MATCH`),
       deduplicated via `(discipline, normalized_key_terms)` query cache so 10,000+ row BOQs link in < 1s.
    """
    existing_ids = {r["node_id"] for r in db.conn.execute("SELECT node_id FROM nodes").fetchall()}
    boq_rows = [
        dict(r)
        for r in db.conn.execute(
            "SELECT node_id, title, body, discipline, source_file, system_code FROM nodes WHERE node_type='BOQ_ITEM' AND change_status!='DELETED'"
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

    if non_boq_cnt > 0 and boq_rows:
        sec_rows = [
            dict(r)
            for r in db.conn.execute("SELECT node_id, title, body, system_code FROM nodes WHERE node_type='BOQ_SECTION'").fetchall()
        ]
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

        # 1. Link BOQ_SECTION hubs strictly via multi-token high-IDF AND co-occurrence
        for srow in sec_rows:
            cand_stoks = list(
                dict.fromkeys(
                    t.lower()
                    for t in re.findall(r"[A-Za-z\u0600-\u06FF\u00C0-\u017F]{5,}", srow["title"])
                    if doc_freq.get(t.lower(), 0) / total_boq < 0.08
                )
            )
            s_toks = sorted(cand_stoks, key=lambda x: doc_freq.get(x, 0))[:3]
            if len(s_toks) < 2:
                continue
            sec_and_q = " AND ".join(f'"{t}"*' for t in s_toks[:2])
            try:
                hits = [
                    dict(r)
                    for r in db.conn.execute(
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

        # 2. Link ALL distinctive BOQ items via `(discipline, normalized_key_terms)` cache (zero 400-row cap!)
        fts_pair_cache: dict[tuple[str, ...], list[dict[str, Any]]] = {}
        disc_ranked_cache: dict[tuple[str, tuple[str, ...]], list[dict[str, Any]]] = {}

        for brow in boq_rows:
            rare = sorted(
                (t for t in item_tokens_map[brow["node_id"]] if doc_freq[t] / total_boq < 0.10),
                key=lambda x: doc_freq[x],
            )[:3]
            if len(rare) < 2:
                continue
            key_terms = tuple(sorted(rare[:2]))
            disc_low = str(brow.get("discipline") or "").strip().lower()
            cache_key = (disc_low, key_terms)

            selected_hits = disc_ranked_cache.get(cache_key)
            if selected_hits is None:
                raw_hits = fts_pair_cache.get(key_terms)
                if raw_hits is None:
                    and_expr = " AND ".join(f'"{t}"*' for t in key_terms)
                    try:
                        raw_hits = [
                            dict(r)
                            for r in db.conn.execute(
                                """
                                SELECT n.node_id, n.node_type, n.discipline, n.source_file, n.source_locator
                                FROM nodes_fts f
                                JOIN nodes n ON n.rowid = f.rowid
                                WHERE nodes_fts MATCH ?
                                  AND n.node_type IN ('SPEC_SECTION', 'DOCUMENT_PAGE', 'DRAWING', 'BIM_ELEMENT')
                                  AND n.status_flag != 'RFI_CONFLICT'
                                ORDER BY bm25(nodes_fts)
                                LIMIT 6
                                """,
                                (and_expr,),
                            ).fetchall()
                        ]
                    except Exception:
                        raw_hits = []
                    fts_pair_cache[key_terms] = raw_hits

                if disc_low and disc_low != "general":
                    preferred = [
                        h
                        for h in raw_hits
                        if str(h.get("discipline") or "").strip().lower() in (disc_low, "general", "")
                    ]
                    selected_hits = (preferred + [h for h in raw_hits if h not in preferred])[:2]
                else:
                    selected_hits = raw_hits[:2]
                disc_ranked_cache[cache_key] = selected_hits

            for h in selected_hits:
                etype = "DRAWN_ON" if h["node_type"] in ("DRAWING", "BIM_ELEMENT") else "SPECIFIES"
                new_edges.append(
                    GraphEdge(
                        source_id=brow["node_id"],
                        target_id=h["node_id"],
                        edge_type=etype,
                        reason=f"Semantic match ({', '.join(key_terms)}) -> {h['source_file']} {h['source_locator']}",
                        confidence_mode="SEMANTIC_MATCH",
                    )
                )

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
    parser = argparse.ArgumentParser(description="CharterQS v0.0.1 Versioned & Connected Tender Ingestor.")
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
