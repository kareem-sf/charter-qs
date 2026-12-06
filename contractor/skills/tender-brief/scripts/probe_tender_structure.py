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
"""CharterQS v2.0 Pass-1 Structural Probe — Zero-Hardcode X-Ray across All Tender Formats.

Inspects Excel (.xlsx/.xlsm), PDF (.pdf), CAD (.dxf/.dwg), BIM (.ifc/.rvt), Word (.docx), and Primavera (.xer)
without any hardcoded column names, units, sheet names, or language regexes, producing a compact JSON X-ray
so the host LLM Agent can synthesize a project-specific `TenderIngestionContract` / `WorkbookSchemaContract`.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_excel_engine import probe_workbook_structure  # noqa: E402
from qs_graph_db import compute_file_sha256, probe_dxf_structure, probe_ifc_structure  # noqa: E402
from qs_pdf_vision import probe_pdf_structure  # noqa: E402
from qs_qto_engine import dxf_unit_plausibility, measure_dxf_layers, summarize_ifc_qto  # noqa: E402
from qs_schedule_engine import probe_schedule_structure  # noqa: E402

SUPPORTED_EXTS = {".xlsx", ".xlsm", ".xls", ".pdf", ".dxf", ".dwg", ".ifc", ".rvt", ".docx", ".xer", ".xml"}


def _probe_dxf(f: Path) -> dict[str, Any]:
    """DXF X-ray: layers / blocks / texts plus measured layer quantities, extents and unit sanity (never crashes)."""
    out: dict[str, Any] = {"dxf_file": f.name}
    try:
        out.update(probe_dxf_structure(f))
    except Exception as exc:  # structurally damaged file: the QTO reader below retries in recover mode
        out["parse_note"] = f"strict DXF read failed: {exc}"
    try:
        m = measure_dxf_layers(f)
    except Exception as exc:
        out["qto_note"] = str(exc)
        return out
    busiest = sorted(m["layer_qto_summary"].items(), key=lambda kv: -kv[1]["entity_count"])[:40]
    out.update({
        "recovered_from_structure_errors": m["recovered_from_structure_errors"],
        "measurement_system": m["measurement_system"],
        "extents": m["extents"],
        "unit_plausibility_warnings": dxf_unit_plausibility(m),
        # Preview of the 40 busiest layers (display only; the reconciler measures every layer). Metric values are
        # null for a unitless drawing; raw_* values are in drawing units.
        "layer_qto_preview": {
            k: {x: v[x] for x in ("entity_count", "block_count", "open_linear_length", "closed_area",
                                  "closed_perimeter", "hatch_area", "raw_open_linear_length", "raw_closed_area",
                                  "raw_closed_perimeter", "raw_hatch_area")}
            for k, v in busiest
        },
        "layer_qto_preview_shows": f"{len(busiest)} of {len(m['layer_qto_summary'])} layers",
        "normalized_units": [m["normalized_unit_linear"], m["normalized_unit_area"]],
        "unmeasured_entities": m["unmeasured_entities"],
        "unexploded_inserts": m["unexploded_inserts"],
        "invalid_closed_shapes_by_layer": m["invalid_closed_shapes_by_layer"],
        "blocks_defined_not_inserted": m["blocks_defined_not_inserted"],
        # duplicated / unclosed outlines, open hatch boundaries, exploded block copies, blocks on unexpected layers
        "drawing_checks": m.get("drawing_checks", {}),
    })
    out.setdefault("block_counts", m["block_counts"])
    return out


def _probe_ifc(f: Path) -> dict[str, Any]:
    """IFC X-ray: class sample plus SI units, element counts, quantity sets and ambiguity (never crashes)."""
    out: dict[str, Any] = {"ifc_file": f.name}
    try:
        out.update(probe_ifc_structure(f))
        out.update(summarize_ifc_qto(f))
    except Exception as exc:
        out["parse_note"] = str(exc)
    return out


def probe_target(target: Path) -> dict[str, Any]:
    if not target.exists():
        print(f"[FAIL] Path not found: {target}", file=sys.stderr)
        sys.exit(2)

    raw_files = [target] if target.is_file() else sorted(p for p in target.rglob("*") if p.is_file())
    base = target if target.is_dir() else target.parent
    files: list[Path] = []
    excluded_paths: list[dict[str, str]] = []  # disclosed so a tender document is never dropped silently
    for p in raw_files:
        rel = p.relative_to(base)
        if any(part.startswith(("_", ".")) for part in rel.parts):
            excluded_paths.append({"path": str(rel), "reason": "inside a '_' or '.' folder/name (tool output or hidden)"})
        elif p.suffix.lower() not in SUPPORTED_EXTS:
            excluded_paths.append({"path": str(rel), "reason": f"unsupported extension '{p.suffix.lower()}'"})
        else:
            files.append(p)
    if not files:
        print(f"[FAIL] Zero supported tender files found in: {target}", file=sys.stderr)
        sys.exit(2)

    inventory: list[dict[str, Any]] = []
    workbooks: dict[str, Any] = {}
    pdfs: dict[str, Any] = {}
    cad_drawings: dict[str, Any] = {}
    bim_models: dict[str, Any] = {}
    word_docs: dict[str, Any] = {}
    schedules: dict[str, Any] = {}
    binary_alerts: list[dict[str, str]] = []

    for f in files:
        ext = f.suffix.lower()
        stat = f.stat()
        sha = compute_file_sha256(f)
        inventory.append(
            {
                "file_name": f.name,
                "relative_path": str(f.relative_to(base)),
                "format": ext.lstrip(".").upper(),
                "size_bytes": stat.st_size,
                "sha256_prefix": sha[:16],
            }
        )
        if ext in (".xlsx", ".xlsm", ".xls"):
            workbooks[f.name] = probe_workbook_structure(f)
        elif ext == ".pdf":
            pdfs[f.name] = probe_pdf_structure(f)
        elif ext == ".dxf":
            cad_drawings[f.name] = _probe_dxf(f)
        elif ext == ".ifc":
            bim_models[f.name] = _probe_ifc(f)
        elif ext == ".docx":
            import docx

            wdoc = docx.Document(str(f))
            paras = [p.text.strip() for p in wdoc.paragraphs if p.text.strip()]
            word_docs[f.name] = {
                "paragraphs_count": len(paras),
                "tables_count": len(wdoc.tables),
                "preview_paragraphs": paras[:15],  # preview only; paragraphs_count gives the full size
            }
        elif ext in (".xer", ".xml"):
            try:
                schedules[f.name] = probe_schedule_structure(f)
            except Exception as exc:
                schedules[f.name] = {"file_name": f.name, "parse_note": str(exc)}
        elif ext in (".dwg", ".rvt"):
            binary_alerts.append(
                {
                    "file_name": f.name,
                    "format": ext.upper(),
                    "note": "Proprietary binary CAD/BIM format; check converter availability or request DXF/IFC/PDF export via EITL.",
                }
            )

    return {
        "status": "ok",
        "target": str(target),
        "files_count": len(files),
        "excluded_paths": excluded_paths,
        "files_inventory": inventory,
        "workbooks": workbooks,
        "pdfs": pdfs,
        "cad_drawings": cad_drawings,
        "bim_models": bim_models,
        "word_docs": word_docs,
        "schedules": schedules,
        "proprietary_binary_alerts": binary_alerts,
        "agent_next_step": (
            "Inspect this structural X-ray with your LLM reasoning (in the project's native language/structure), "
            "ask the Engineer via EITL if any sheet role or column mapping is genuinely ambiguous, and synthesize "
            "a project-specific TenderIngestionContract / WorkbookSchemaContract JSON for Pass-2 execution."
        ),
    }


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
