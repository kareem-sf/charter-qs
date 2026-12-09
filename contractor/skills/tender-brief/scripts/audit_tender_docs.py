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
"""CharterQS v0.0.1 Zero-Hardcode Tender Document Completeness Auditor, Schedule DCMA-14 Auditor & Missing-Annex Verifier.

- Runs pure structural inventory & scanned-page detection across the tender folder WITHOUT mutating `--input`
  (only exports PNG crops when `--crops-dir` is explicitly provided).
- Audits Primavera P6 `.xer` AND Microsoft Project `.xml` schedules (`is_msp_project_xml`) with DCMA-14 metrics.
- If `--schema-json` is provided, executes `parse_boq_with_schema` and verifies Agent-identified
  `referenced_documents_to_verify` per individual filename (Zero hardcoded annex regexes).
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from collections import Counter
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_cad_converter import (  # noqa: E402
    PROPRIETARY_CAD_BIM_NOTES,
    detect_dwg_backends,
    inspect_dwg_header,
)
from qs_excel_engine import parse_boq_with_schema, probe_workbook_structure  # noqa: E402
from qs_pdf_vision import triage_and_extract_pdf  # noqa: E402
from qs_schedule_engine import is_msp_project_xml, probe_schedule_structure  # noqa: E402

_GENERIC_DOC_WORDS: frozenset[str] = frozenset(
    {
        "report",
        "reports",
        "appendix",
        "annex",
        "attachment",
        "document",
        "documents",
        "volume",
        "vol",
        "section",
        "part",
        "schedule",
        "schedules",
        "file",
        "tender",
        "project",
        "drawing",
        "drawings",
        "specification",
        "specifications",
        "spec",
        "specs",
        "conditions",
        "contract",
        "summary",
        "general",
        "manual",
        "plan",
        "list",
        "data",
        "table",
        "sheet",
        "تقرير",
        "ملحق",
        "مرفق",
        "مستند",
        "وثيقة",
        "شروط",
        "عقد",
        "مخططات",
        "مواصفات",
        "عامة",
        "ملخص",
    }
)


def _tokenize_words(text: str) -> list[str]:
    return re.findall(r"[a-z0-9\u0600-\u06FF]+", text.lower())


def _token_matches_stem_words(token: str, stem_words: list[str]) -> bool:
    tok_words = _tokenize_words(token)
    if not tok_words or not stem_words:
        return False
    for tw in tok_words:
        if not any(sw == tw or (len(tw) >= 4 and sw.startswith(tw)) for sw in stem_words):
            return False
    return True


def _referenced_doc_present_in_files(
    match_tokens: list[str],
    files: list[Path],
    base: Path,
    match_mode: str = "",
) -> bool:
    clean_tokens = [t.strip().lower() for t in match_tokens if t and t.strip()]
    if not clean_tokens:
        return True

    specific_tokens = [
        t for t in clean_tokens if any(w not in _GENERIC_DOC_WORDS for w in _tokenize_words(t))
    ]
    mode = (match_mode or "").strip().lower()

    for f in files:
        rel_stem = f.relative_to(base).with_suffix("").as_posix()
        stem_words = _tokenize_words(f"{f.stem} {rel_stem}")
        if not stem_words:
            continue

        if mode == "any":
            pool = specific_tokens or clean_tokens
            if any(_token_matches_stem_words(t, stem_words) for t in pool):
                return True
        elif mode == "all" or len(specific_tokens) <= 1:
            if all(_token_matches_stem_words(t, stem_words) for t in clean_tokens):
                return True
        elif len(specific_tokens) == 2:
            if all(_token_matches_stem_words(t, stem_words) for t in specific_tokens):
                return True
        else:
            hits = sum(1 for t in specific_tokens if _token_matches_stem_words(t, stem_words))
            if hits >= 2:
                return True

    return False


def audit_folder(
    target: Path,
    schema_contract: dict[str, Any] | None = None,
    crops_dir: Path | None = None,
) -> dict[str, Any]:
    if not target.exists():
        print(f"[FAIL] Path not found: {target}", file=sys.stderr)
        sys.exit(2)

    raw_files = [target] if target.is_file() else sorted(p for p in target.rglob("*") if p.is_file())
    base = target if target.is_dir() else target.parent
    files = [
        f
        for f in raw_files
        if not any(part.startswith(("_", ".")) for part in f.relative_to(base).parts)
        and not (f.name.startswith("~$") or f.name.startswith(".~lock."))
    ]
    basename_counts = Counter(f.name for f in files)

    excel_schemas = (schema_contract or {}).get("excel_schemas") or {}
    agent_referenced_docs: list[Any] = (schema_contract or {}).get("referenced_documents_to_verify") or []

    inventory: list[dict[str, Any]] = []
    scanned_alerts: list[dict[str, Any]] = []
    schedule_audits: list[dict[str, Any]] = []
    photo_files: list[Path] = []
    legacy_office_files: list[Path] = []
    photo_exts = {".heic", ".heif", ".jpg", ".jpeg", ".png", ".webp", ".tif", ".tiff"}
    legacy_exts = {".doc", ".xls", ".ppt"}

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

    for f in files:
        ext = f.suffix.lower()
        rel_posix = f.relative_to(base).as_posix()
        file_key = rel_posix if basename_counts[f.name] > 1 else f.name

        if ext in (".xlsx", ".xlsm"):
            wb_schema = excel_schemas.get(rel_posix) or excel_schemas.get(file_key) or excel_schemas.get(f.name)
            if wb_schema:
                rep = parse_boq_with_schema(f, wb_schema)
                inventory.append(
                    {
                        "file": file_key,
                        "category": "BOQ_SPREADSHEET",
                        "mode": "SCHEMA_BOUND_AUDITED",
                        "visible_sheets": rep.visible_sheets,
                        "hidden_sheets": rep.hidden_sheets,
                        "measured_items": rep.measured_items_count,
                        "provisional_sums": rep.provisional_sums_count,
                        "rate_only_items": rep.rate_only_count,
                        "math_anomalies": len(rep.formula_anomalies),
                        "reconciliation": rep.reconciliation_diagnostics,
                    }
                )
            else:
                probe = probe_workbook_structure(f)
                inventory.append(
                    {
                        "file": file_key,
                        "category": "BOQ_SPREADSHEET",
                        "mode": "STRUCTURAL_PROBE_ONLY",
                        "total_sheets": probe["total_sheets"],
                        "sheets_summary": [
                            {
                                "sheet_name": s["sheet_name"],
                                "state": s["sheet_state"],
                                "non_empty_rows": s["non_empty_rows_count"],
                                "formula_errors": len(s["formula_errors"]),
                            }
                            for s in probe["sheets"]
                        ],
                    }
                )
        elif ext == ".pdf":
            if crops_dir is not None:
                safe_sub = re.sub(r"[^\w\u0600-\u06FF]+", "_", file_key).strip("_") if basename_counts[f.name] > 1 else f.stem
                pres = triage_and_extract_pdf(f, crops_dir=crops_dir / safe_sub)
                crop_by_page = {int(c["page"]): c for c in pres.scanned_crops_for_llm_vision if "page" in c}
            else:
                # Never mutate user's `--input` directory with `_vision_crops` when `--crops-dir` is omitted!
                pres = triage_and_extract_pdf(f, crops_dir=None, max_scanned_crops=0)
                crop_by_page = {}

            if pres.scanned_pages_count > 0:
                for p_info in pres.pages:
                    if p_info.mode != "SCANNED_NEEDS_VISION":
                        continue
                    if p_info.page_number in crop_by_page:
                        scanned_alerts.append({"file": file_key, **crop_by_page[p_info.page_number]})
                    else:
                        scanned_alerts.append(
                            {
                                "file": file_key,
                                "page": p_info.page_number,
                                "char_count": p_info.char_count,
                                "mode": "SCANNED_NEEDS_VISION",
                                "image_path": "",
                            }
                        )
            inventory.append(
                {
                    "file": file_key,
                    "category": "PDF_DOCUMENT",
                    "pages": pres.total_pages,
                    "vector_pages": pres.vector_pages_count,
                    "scanned_pages": pres.scanned_pages_count,
                    "toc_entries": len(pres.toc_bookmarks),
                }
            )
        elif ext == ".xer" or (ext == ".xml" and is_msp_project_xml(f)):
            try:
                sched = probe_schedule_structure(f)
                sched_entry = {
                    "file": file_key,
                    "category": "SCHEDULE",
                    "format": sched["format"],
                    "project_code": sched["project_code"],
                    "project_start": sched["project_start"],
                    "project_finish": sched["project_finish"],
                    "total_activities": sched["total_activities"],
                    "milestones_count": sched["milestones_count"],
                    "critical_activities_count": sched["critical_activities_count"],
                    "dcma_14_health": sched["dcma_14_health"],
                    "size_bytes": f.stat().st_size,
                }
                inventory.append(sched_entry)
                schedule_audits.append(sched_entry)
            except Exception as exc:
                inventory.append(
                    {
                        "file": file_key,
                        "category": "SCHEDULE",
                        "parse_error": str(exc),
                        "size_bytes": f.stat().st_size,
                    }
                )
        elif ext == ".dwg":
            hdr = inspect_dwg_header(f)
            bk = detect_dwg_backends()
            inventory.append(
                {
                    "file": file_key,
                    "category": "DWG_DRAWING",
                    "dwg_version": hdr.get("version_name", ""),
                    "auto_converter_available": bk["has_converter"],
                    "recommended_backend": bk["recommended_backend"] or "",
                    "note": PROPRIETARY_CAD_BIM_NOTES[".dwg"],
                    "size_bytes": f.stat().st_size,
                }
            )
        elif ext in (".rvt", ".nwd", ".nwc"):
            inventory.append(
                {
                    "file": file_key,
                    "category": f"BIM_{ext.lstrip('.').upper()}",
                    "note": PROPRIETARY_CAD_BIM_NOTES[ext],
                    "size_bytes": f.stat().st_size,
                }
            )
        elif ext in (".dxf", ".ifc", ".docx"):
            inventory.append(
                {
                    "file": file_key,
                    "category": ext.lstrip(".").upper(),
                    "size_bytes": f.stat().st_size,
                }
            )
        elif ext in photo_exts:
            photo_files.append(f)
        elif ext in legacy_exts:
            legacy_office_files.append(f)

    if photo_files:
        by_ext = Counter(p.suffix.lower() for p in photo_files)
        by_folder = Counter(p.relative_to(base).parent.as_posix() for p in photo_files)
        inventory.append(
            {
                "file": f"{len(photo_files)} site photo(s)",
                "category": "SITE_PHOTOS",
                "total_photos": len(photo_files),
                "by_extension": dict(by_ext),
                "by_folder": dict(by_folder),
                "sample_files": [p.relative_to(base).as_posix() for p in photo_files[:10]],
            }
        )
    for lf in legacy_office_files:
        inventory.append(
            {
                "file": lf.relative_to(base).as_posix(),
                "category": f"LEGACY_{lf.suffix.lstrip('.').upper()}",
                "size_bytes": lf.stat().st_size,
                "note": "Legacy binary Office file; convert via LibreOffice if needed.",
            }
        )

    if not inventory:
        print("[FAIL] Zero tender documents detected in target path.", file=sys.stderr)
        sys.exit(2)

    missing_docs: list[str] = []
    for entry in agent_referenced_docs:
        match_mode = ""
        if isinstance(entry, dict):
            label = str(entry.get("document_name") or "").strip()
            match_tokens = [str(t).lower() for t in (entry.get("file_match_tokens") or []) if str(t).strip()]
            match_mode = str(entry.get("match_mode") or "")
        else:
            label = str(entry).strip()
            raw_words = [w for w in _tokenize_words(label) if len(w) >= 3]
            spec_words = [w for w in raw_words if w not in _GENERIC_DOC_WORDS]
            match_tokens = spec_words if spec_words else raw_words
        if label and match_tokens and not _referenced_doc_present_in_files(match_tokens, files, base, match_mode=match_mode):
            missing_docs.append(label)

    out: dict[str, Any] = {
        "status": "ok",
        "files_inventoried": len(inventory),
        "inventory": inventory,
        "schedule_audits": schedule_audits,
        "empty_inquiry_folders": empty_inquiry_folders[:40],
        "potentially_missing_referenced_documents": missing_docs,
        "scanned_pages_requiring_llm_vision": scanned_alerts,
        "next_eitl_gate": (
            "Present inventory (including site photos, empty inquiry folders, schedule DCMA-14 health, scanned-page flags, "
            "and missing-document alerts) and run Stage-0 Scope/Battery Limits, Responsibility Matrix (DOR), and LOA/Contract Basis Intake."
        ),
    }
    return out


def main() -> None:
    parser = argparse.ArgumentParser(description="Zero-Hardcode Tender Document Completeness Auditor.")
    parser.add_argument("--input", required=True, help="Folder or file path")
    parser.add_argument("--schema-json", help="Optional Agent-synthesized TenderIngestionContract JSON")
    parser.add_argument(
        "--crops-dir",
        default=None,
        help="Optional directory to export scanned PDF page PNG crops (default: None; never mutates --input)",
    )
    args = parser.parse_args()

    contract = None
    if args.schema_json:
        sp = Path(args.schema_json)
        if not sp.exists():
            print(f"[FAIL] Schema JSON not found: {sp}", file=sys.stderr)
            sys.exit(2)
        contract = json.loads(sp.read_text(encoding="utf-8-sig"))
    print(
        json.dumps(
            audit_folder(
                Path(args.input),
                contract,
                crops_dir=Path(args.crops_dir) if args.crops_dir else None,
            ),
            ensure_ascii=False,
            indent=2,
        )
    )


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
