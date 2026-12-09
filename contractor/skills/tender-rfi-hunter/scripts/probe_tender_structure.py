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
"""CharterQS v0.0.1 Pass-1 Structural Probe — Zero-Hardcode X-Ray across All Tender Formats.

Inspects Excel (.xlsx/.xlsm), PDF (.pdf), CAD (.dxf/.dwg), BIM (.ifc/.rvt), Word (.docx), and Primavera (.xer)
/ MS Project (.xml) without any hardcoded column names, units, sheet names, or language regexes, producing a
compact JSON X-ray so the host LLM Agent can synthesize a project-specific `TenderIngestionContract` /
`WorkbookSchemaContract`.
"""

from __future__ import annotations

import argparse
import json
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
    detect_dwg_backends,
    inspect_dwg_header,
    probe_vector_pdf_drawings,
)
from qs_excel_engine import probe_workbook_structure  # noqa: E402
from qs_graph_db import compute_file_sha256, probe_dxf_structure, probe_ifc_structure  # noqa: E402
from qs_pdf_vision import probe_pdf_structure  # noqa: E402
from qs_schedule_engine import is_msp_project_xml, probe_schedule_structure  # noqa: E402

SUPPORTED_EXTS = {".xlsx", ".xlsm", ".pdf", ".dxf", ".dwg", ".ifc", ".rvt", ".nwd", ".nwc", ".docx", ".xer", ".xml"}
PHOTO_EXTS = {".heic", ".heif", ".jpg", ".jpeg", ".png", ".webp", ".tif", ".tiff"}
LEGACY_OFFICE_EXTS = {".doc", ".xls", ".ppt"}
_W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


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


def _extract_docx_stdlib_ooxml(docx_path: Path) -> dict[str, Any]:
    """Pure-stdlib OOXML extractor reading headers, body paragraphs, tables, and footers in reading order."""
    paragraphs: list[str] = []
    tables: list[list[list[str]]] = []
    headers_footers: list[str] = []
    seen_hf: set[str] = set()

    with zipfile.ZipFile(docx_path, "r") as zf:
        namelist = zf.namelist()
        header_parts = sorted(n for n in namelist if n.startswith("word/header") and n.endswith(".xml"))
        footer_parts = sorted(n for n in namelist if n.startswith("word/footer") and n.endswith(".xml"))

        for hf_name in [*header_parts, *footer_parts]:
            try:
                hf_root = ET.fromstring(zf.read(hf_name))
            except ET.ParseError:
                continue
            for child in list(hf_root):
                ctag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
                if ctag == "p":
                    pt = _extract_ooxml_p_text(child)
                    if pt and pt not in seen_hf:
                        seen_hf.add(pt)
                        headers_footers.append(pt)
                elif ctag == "tbl":
                    nested: list[list[list[str]]] = []
                    trows = _extract_ooxml_tbl_rows(child, nested)
                    for r in trows:
                        line = " | ".join(c for c in r if c)
                        if line and line not in seen_hf:
                            seen_hf.add(line)
                            headers_footers.append(line)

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
                elif ctag == "tbl":
                    nested_tbls: list[list[list[str]]] = []
                    trows = _extract_ooxml_tbl_rows(child, nested_tbls)
                    if trows:
                        tables.append(trows)
                    tables.extend(nested_tbls)

    return {
        "paragraphs": paragraphs,
        "tables": tables,
        "headers_footers": headers_footers,
        "engine": "stdlib_ooxml",
    }


def extract_docx_structure(docx_path: Path) -> dict[str, Any]:
    """Extract paragraphs, tables (including FIDIC Contract Data tables), and headers/footers with stdlib fallback."""
    try:
        import docx  # noqa: F401

        wdoc = docx.Document(str(docx_path))
        paragraphs: list[str] = []
        tables: list[list[list[str]]] = []
        headers_footers: list[str] = []
        seen_hf: set[str] = set()

        for sec in wdoc.sections:
            for container in (sec.header, sec.footer):
                if container is None:
                    continue
                for p in container.paragraphs:
                    pt = " ".join((p.text or "").split()).strip()
                    if pt and pt not in seen_hf:
                        seen_hf.add(pt)
                        headers_footers.append(pt)
                for tbl in container.tables:
                    for row in tbl.rows:
                        vals = [" ".join((c.text or "").split()).strip() for c in row.cells]
                        line = " | ".join(v for v in vals if v)
                        if line and line not in seen_hf:
                            seen_hf.add(line)
                            headers_footers.append(line)

        body_xml = ET.fromstring(wdoc.element.body.xml)
        for child in list(body_xml):
            ctag = child.tag.split("}")[-1] if "}" in child.tag else child.tag
            if ctag == "p":
                pt = _extract_ooxml_p_text(child)
                if pt:
                    paragraphs.append(pt)
            elif ctag == "tbl":
                nested_tbls: list[list[list[str]]] = []
                trows = _extract_ooxml_tbl_rows(child, nested_tbls)
                if trows:
                    tables.append(trows)
                tables.extend(nested_tbls)

        return {
            "paragraphs": paragraphs,
            "tables": tables,
            "headers_footers": headers_footers,
            "engine": "python_docx",
        }
    except ImportError:
        return _extract_docx_stdlib_ooxml(docx_path)


def probe_target(target: Path) -> dict[str, Any]:
    if not target.exists():
        print(f"[FAIL] Path not found: {target}", file=sys.stderr)
        sys.exit(2)

    raw_files = [target] if target.is_file() else sorted(p for p in target.rglob("*") if p.is_file())
    base = target if target.is_dir() else target.parent
    visible_all_files = [
        p
        for p in raw_files
        if not any(part.startswith(("_", ".")) for part in p.relative_to(base).parts)
        and not (p.name.startswith("~$") or p.name.startswith(".~lock."))
    ]
    files = [p for p in visible_all_files if p.suffix.lower() in SUPPORTED_EXTS]
    photo_files = [p for p in visible_all_files if p.suffix.lower() in PHOTO_EXTS]
    legacy_office_files = [p for p in visible_all_files if p.suffix.lower() in LEGACY_OFFICE_EXTS]

    empty_inquiry_folders: list[str] = []
    if target.is_dir():
        for d in sorted(p for p in target.rglob("*") if p.is_dir()):
            rel_d = d.relative_to(base)
            if any(part.startswith(("_", ".")) for part in rel_d.parts):
                continue
            try:
                if not any(d.iterdir()):
                    empty_inquiry_folders.append(rel_d.as_posix())
            except OSError:
                pass

    if not files and not photo_files and not legacy_office_files:
        print(f"[FAIL] Zero supported tender files found in: {target}", file=sys.stderr)
        sys.exit(2)

    basename_counts = Counter(p.name for p in files)

    inventory: list[dict[str, Any]] = []
    workbooks: dict[str, Any] = {}
    pdfs: dict[str, Any] = {}
    cad_drawings: dict[str, Any] = {}
    bim_models: dict[str, Any] = {}
    word_docs: dict[str, Any] = {}
    schedules: dict[str, Any] = {}
    binary_alerts: list[dict[str, str]] = []
    skipped_non_schedule_xml: list[dict[str, str]] = []
    probe_errors: list[dict[str, str]] = []

    for f in files:
        ext = f.suffix.lower()
        rel_posix = f.relative_to(base).as_posix()
        file_key = rel_posix if basename_counts[f.name] > 1 else f.name

        try:
            stat = f.stat()
            sha = compute_file_sha256(f)
        except OSError as exc:
            probe_errors.append({"file": file_key, "format": ext.lstrip(".").upper(), "error": str(exc)})
            continue

        if ext == ".xml" and not is_msp_project_xml(f):
            skipped_non_schedule_xml.append(
                {
                    "file_name": file_key,
                    "relative_path": rel_posix,
                    "reason": "XML root tag is not Microsoft Project <Project>; skipped schedule probing.",
                }
            )
            inventory.append(
                {
                    "file_name": f.name,
                    "schema_key": file_key,
                    "relative_path": str(f.relative_to(base)),
                    "format": "XML_NON_SCHEDULE",
                    "size_bytes": stat.st_size,
                    "sha256_prefix": sha[:16],
                }
            )
            continue

        inventory.append(
            {
                "file_name": f.name,
                "schema_key": file_key,
                "relative_path": str(f.relative_to(base)),
                "format": ext.lstrip(".").upper(),
                "size_bytes": stat.st_size,
                "sha256_prefix": sha[:16],
            }
        )

        try:
            if ext in (".xlsx", ".xlsm"):
                workbooks[file_key] = probe_workbook_structure(f)
            elif ext == ".pdf":
                pdf_info = probe_pdf_structure(f)
                try:
                    vec_info = probe_vector_pdf_drawings(f, max_pages=10)
                    if vec_info.get("has_embedded_ocg_layers") or vec_info.get("vector_qto_eligible_pages", 0) > 0:
                        pdf_info["vector_drawing_summary"] = {
                            "vector_qto_eligible_pages": vec_info.get("vector_qto_eligible_pages", 0),
                            "has_embedded_ocg_layers": vec_info.get("has_embedded_ocg_layers", False),
                            "embedded_ocg_layers": (vec_info.get("embedded_ocg_layers") or [])[:30],
                            "detected_scale_candidates_advisory_only": vec_info.get("detected_scale_candidates_advisory_only", []),
                        }
                except Exception:
                    pass
                pdfs[file_key] = pdf_info
            elif ext == ".dxf":
                cad_drawings[file_key] = probe_dxf_structure(f)
            elif ext == ".ifc":
                bim_models[file_key] = probe_ifc_structure(f)
            elif ext == ".docx":
                d_info = extract_docx_structure(f)
                paras = d_info["paragraphs"]
                tbls = d_info["tables"]
                hf_lines = d_info["headers_footers"]
                word_docs[file_key] = {
                    "paragraphs_count": len(paras),
                    "tables_count": len(tbls),
                    "headers_footers_count": len(hf_lines),
                    "preview_paragraphs": paras[:15],
                    "preview_headers_footers": hf_lines[:10],
                    "preview_tables": [
                        {
                            "table_index": t_i + 1,
                            "rows_count": len(tbl),
                            "cols_count": max((len(r) for r in tbl), default=0),
                            "sample_rows": tbl[:15],
                        }
                        for t_i, tbl in enumerate(tbls[:12])
                    ],
                    "engine": d_info["engine"],
                }
            elif ext in (".xer", ".xml"):
                schedules[file_key] = probe_schedule_structure(f)
            elif ext == ".dwg":
                dwg_hdr = inspect_dwg_header(f)
                dwg_bk = detect_dwg_backends()
                binary_alerts.append(
                    {
                        "file_name": file_key,
                        "format": ".DWG",
                        "dwg_version": dwg_hdr.get("version_name", ""),
                        "dwg_version_code": dwg_hdr.get("version_code", ""),
                        "can_auto_convert_to_dxf": dwg_bk["has_converter"],
                        "recommended_backend": dwg_bk["recommended_backend"] or "",
                        "note": PROPRIETARY_CAD_BIM_NOTES[".dwg"],
                    }
                )
            elif ext in (".rvt", ".nwd", ".nwc"):
                binary_alerts.append(
                    {
                        "file_name": file_key,
                        "format": ext.upper(),
                        "can_auto_convert_to_dxf": False,
                        "note": PROPRIETARY_CAD_BIM_NOTES.get(ext, "Proprietary BIM format; export to IFC4 with BaseQuantities."),
                    }
                )
        except Exception as exc:
            err_msg = f"{type(exc).__name__}: {exc}"
            probe_errors.append({"file": file_key, "format": ext.lstrip(".").upper(), "error": err_msg})
            err_payload = {"file_name": file_key, "parse_error": err_msg}
            if ext in (".xlsx", ".xlsm"):
                workbooks[file_key] = err_payload
            elif ext == ".pdf":
                pdfs[file_key] = err_payload
            elif ext == ".dxf":
                cad_drawings[file_key] = err_payload
            elif ext == ".ifc":
                bim_models[file_key] = err_payload
            elif ext == ".docx":
                word_docs[file_key] = err_payload
            elif ext in (".xer", ".xml"):
                schedules[file_key] = err_payload

    site_photos_summary: dict[str, Any] = {}
    if photo_files:
        by_ext = Counter(p.suffix.lower() for p in photo_files)
        by_folder = Counter(p.relative_to(base).parent.as_posix() for p in photo_files)
        site_photos_summary = {
            "total_photos": len(photo_files),
            "by_extension": dict(by_ext),
            "by_folder": dict(by_folder),
            "sample_files": [p.relative_to(base).as_posix() for p in photo_files[:12]],
            "note": (
                "Site visit / existing-condition photos detected. Inspect representative photos via Vision "
                "(convert .heic via pillow-heif if needed) to verify demolition/strip-out, existing MEP, "
                "facade, and site access constraints before pricing."
            ),
        }

    legacy_office_docs = [
        {
            "file_name": p.name,
            "relative_path": p.relative_to(base).as_posix(),
            "format": p.suffix.upper(),
            "size_bytes": p.stat().st_size,
            "note": "Legacy binary Office format (.doc/.xls/.ppt); convert via LibreOffice to .docx/.xlsx if content is required.",
        }
        for p in legacy_office_files
    ]

    project_maturity_signals = {
        "has_boq_workbook": bool(workbooks),
        "has_pdf_docs": bool(pdfs),
        "has_cad_or_bim": bool(cad_drawings or bim_models or any(a["format"] in (".DWG", ".RVT", ".NWD", ".NWC") for a in binary_alerts)),
        "has_schedule": bool(schedules),
        "has_word_contract_or_spec": bool(word_docs),
        "has_site_photos": bool(photo_files),
        "empty_inquiry_folders_count": len(empty_inquiry_folders),
        "concept_or_no_boq_inquiry_detected": bool((not workbooks) and (pdfs or photo_files)),
    }

    out_payload: dict[str, Any] = {
        "status": "ok",
        "target": str(target),
        "files_count": len(files),
        "total_discovered_assets_count": len(files) + len(photo_files) + len(legacy_office_files),
        "files_inventory": inventory,
        "workbooks": workbooks,
        "pdfs": pdfs,
        "cad_drawings": cad_drawings,
        "bim_models": bim_models,
        "word_docs": word_docs,
        "schedules": schedules,
        "proprietary_binary_alerts": binary_alerts,
        "site_photos_summary": site_photos_summary,
        "legacy_office_docs": legacy_office_docs,
        "empty_inquiry_folders": empty_inquiry_folders[:40],
        "project_maturity_signals": project_maturity_signals,
    }
    if skipped_non_schedule_xml:
        out_payload["skipped_non_schedule_xml"] = skipped_non_schedule_xml
    if probe_errors:
        out_payload["probe_errors"] = probe_errors
    out_payload["agent_next_step"] = (
        "Inspect this structural X-ray (including site_photos_summary, empty_inquiry_folders, hybrid_visual_pages, "
        "and project_maturity_signals) in the project's native language. Run Stage-0 Dynamic EITL Intake for any "
        "missing Role, Design/Pricing Maturity, Scope of Work & Battery Limits, Responsibility Matrix (DOR), or "
        "LOA/Contract Basis (strictly one question per turn), then proceed to Pass-2 execution."
    )
    return out_payload


def main() -> None:
    parser = argparse.ArgumentParser(description="Pass-1 Zero-Hardcode Structural Probe for tender folders/files.")
    parser.add_argument("--input", required=True, help="Tender folder or file path")
    parser.add_argument("--out", help="Optional output JSON path")
    args = parser.parse_args()

    res = probe_target(Path(args.input))
    out_txt = json.dumps(res, ensure_ascii=False, indent=2, default=str)
    if args.out:
        out_p = Path(args.out)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(out_txt, encoding="utf-8")
        print(json.dumps({"status": "ok", "probe_json": str(out_p), "files_count": res["files_count"]}, indent=2))
    else:
        print(out_txt)


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
