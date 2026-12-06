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
"""CharterQS v2.0 Zero-Hardcode Tender Document Completeness Auditor & Missing-Annex Verifier.

- Runs pure structural inventory & scanned-page crop detection across the tender folder.
- If `--schema-json` is provided, executes `parse_boq_with_schema` and verifies Agent-identified
  `referenced_documents_to_verify` against the actual files present in the folder (Zero hardcoded annex regexes).
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_excel_engine import parse_boq_with_schema, probe_workbook_structure  # noqa: E402
from qs_pdf_vision import triage_and_extract_pdf  # noqa: E402


def audit_folder(target: Path, schema_contract: dict[str, Any] | None = None) -> dict[str, Any]:
    if not target.exists():
        print(f"[FAIL] Path not found: {target}", file=sys.stderr)
        sys.exit(2)

    raw_files = [target] if target.is_file() else sorted(p for p in target.rglob("*") if p.is_file())
    base = target if target.is_dir() else target.parent
    files: list[Path] = []
    # Every file the audit does not inventory is listed with its reason; nothing is dropped silently.
    excluded_paths: list[dict[str, str]] = []
    for f in raw_files:
        rel = f.relative_to(base)
        if any(part.startswith(("_", ".")) for part in rel.parts):
            excluded_paths.append({"path": str(rel), "reason": "inside a '_' / '.' folder or a hidden file"})
        else:
            files.append(f)

    excel_schemas = (schema_contract or {}).get("excel_schemas") or {}
    agent_referenced_docs: list[Any] = (schema_contract or {}).get("referenced_documents_to_verify") or []

    inventory: list[dict[str, Any]] = []
    scanned_alerts: list[dict[str, Any]] = []

    for f in files:
        ext = f.suffix.lower()
        if ext in (".xlsx", ".xlsm", ".xls"):
            if f.name in excel_schemas:
                rep = parse_boq_with_schema(f, excel_schemas[f.name])
                inventory.append(
                    {
                        "file": f.name,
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
                        "file": f.name,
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
            pres = triage_and_extract_pdf(f)
            if pres.scanned_pages_count > 0:
                scanned_alerts.extend(
                    [{"file": f.name, **c} for c in pres.scanned_crops_for_llm_vision]
                )
            inventory.append(
                {
                    "file": f.name,
                    "category": "PDF_DOCUMENT",
                    "pages": pres.total_pages,
                    "vector_pages": pres.vector_pages_count,
                    "scanned_pages": pres.scanned_pages_count,
                    "toc_entries": len(pres.toc_bookmarks),
                }
            )
        elif ext in (".dxf", ".dwg", ".ifc", ".rvt", ".docx", ".xer", ".xml"):
            # .xml is listed by extension only: whether it is an MS Project schedule is decided by the probe.
            inventory.append({"file": f.name, "category": ext.lstrip(".").upper(), "size_bytes": f.stat().st_size})
        else:
            excluded_paths.append({"path": str(f.relative_to(base)), "reason": f"extension '{ext}' is not audited"})

    if not inventory:
        print("[FAIL] Zero tender documents detected in target path.", file=sys.stderr)
        sys.exit(2)

    # Referenced-document check: exact, case-insensitive substring tests of the agent-declared `file_match_tokens`
    # against each file name. No token is ever derived from the label by code: an entry without tokens is reported
    # as NO_MATCH_RULE (the agent must declare tokens or the Engineer confirms presence), never as found or missing.
    missing_docs: list[str] = []
    ref_checks: list[dict[str, Any]] = []
    names = [f.name for f in files]
    for entry in agent_referenced_docs:
        if isinstance(entry, dict):
            label = str(entry.get("document_name") or "").strip()
            match_tokens = [str(t).lower() for t in (entry.get("file_match_tokens") or []) if str(t).strip()]
        else:
            label, match_tokens = str(entry).strip(), []
        if not label:
            continue
        if not match_tokens:
            ref_checks.append({"document_name": label, "status": "NO_MATCH_RULE", "matched_files": []})
            continue
        matched = sorted(n for n in names if any(tok in n.lower() for tok in match_tokens))
        ref_checks.append({"document_name": label, "status": "FILE_NAME_MATCH" if matched else "NOT_FOUND",
                           "file_match_tokens": match_tokens, "matched_files": matched})
        if not matched:
            missing_docs.append(label)

    return {
        "status": "ok",
        "files_inventoried": len(inventory),
        "inventory": inventory,
        "excluded_paths": excluded_paths,
        "potentially_missing_referenced_documents": missing_docs,
        "referenced_document_checks": ref_checks,
        "scanned_pages_requiring_llm_vision": scanned_alerts,
        "next_eitl_gate": (
            "Present inventory, scanned-page flags, and missing-document alerts to Engineer first (EITL Gate 1)."
        ),
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Zero-Hardcode Tender Document Completeness Auditor.")
    parser.add_argument("--input", required=True, help="Folder or file path")
    parser.add_argument("--schema-json", help="Optional Agent-synthesized TenderIngestionContract JSON")
    args = parser.parse_args()

    contract = None
    if args.schema_json:
        contract = json.loads(Path(args.schema_json).read_text(encoding="utf-8-sig"))
    print(json.dumps(audit_folder(Path(args.input), contract), ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
