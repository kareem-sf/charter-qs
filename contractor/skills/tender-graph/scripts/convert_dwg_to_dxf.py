#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "pymupdf>=1.24.0,<2.0.0",
#     "ezdxf>=1.3.0",
#     "shapely>=2.0.0",
# ]
# ///
"""CharterQS v0.0.1 Universal Multi-Backend CAD Drawing Converter (.dwg -> .dxf) & Vector PDF QTO CLI.

Reusable across ANY CharterQS workflow (QTO takeoff, Tender Graph ingestion, Tender Brief auditing, or standalone conversion):
- `--detect-backends`: List available `.dwg` -> `.dxf` backends (`ODAFileConverter`, `CHARTERQS_DWG_CONVERTER_CMD`, Rust `acadrust`, `LibreDWG`, `aspose.cad`) and install guidance.
- `--input <dwg_file_or_dir>` `--out-dir <dir>`: Convert one `.dwg` or recursively batch-convert a drawing folder to `.dxf` and optionally probe resulting DXF layers/blocks/`$INSUNITS`.
- `--probe-pdf <drawing.pdf>`: Run Pass-1 Vector PDF drawing X-ray (OCG layers, stroke colors, ISO/ANSI sheet sizes, advisory scale candidates).
- `--measure-pdf <drawing.pdf>` (`--scale <den>` OR `--cal-pt <pt> --cal-real <len>`): Run Pass-2 calibrated Vector PDF QTO.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_cad_converter import (  # noqa: E402
    batch_convert_dwgs,
    detect_dwg_backends,
    inspect_dwg_header,
    parse_vector_pdf_qto,
    probe_vector_pdf_drawings,
)
from qs_graph_db import probe_dxf_structure  # noqa: E402


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Universal multi-backend .dwg -> .dxf converter & calibrated Vector PDF QTO CLI."
    )
    parser.add_argument("--detect-backends", action="store_true", help="Detect installed DWG -> DXF converters and print install notes")
    parser.add_argument("--input", help="Input .dwg file or folder containing .dwg drawings")
    parser.add_argument("--out-dir", help="Output directory for converted .dxf files")
    parser.add_argument(
        "--backend",
        choices=["auto", "oda", "custom", "acadrust", "libredwg", "aspose"],
        default="auto",
        help="DWG converter backend (default: auto cascading discovery)",
    )
    parser.add_argument("--target-version", default="ACAD2018", help="Target DXF version for ODA backend (default: ACAD2018)")
    parser.add_argument("--probe-only", action="store_true", help="Inspect DWG binary headers & available backends without converting")
    parser.add_argument("--probe-dxf", action="store_true", help="Also probe each converted DXF for $INSUNITS, layers, and blocks")
    parser.add_argument("--probe-pdf", help="Run Pass-1 Vector PDF CAD drawing probe (OCG layers, colors, sheet size, advisory scales)")
    parser.add_argument("--measure-pdf", help="Run Pass-2 calibrated Vector PDF geometry QTO on a vector PDF drawing")
    parser.add_argument("--pages", help="Comma-separated 1-based page numbers for --measure-pdf (default: all pages)")
    parser.add_argument("--scale", help="Confirmed drawing scale denominator (e.g. 100 for 1:100)")
    parser.add_argument("--cal-pt", help="Two-point calibration: measured length in PDF points")
    parser.add_argument("--cal-real", help="Two-point calibration: known real-world length in --unit")
    parser.add_argument("--unit", default="m", choices=["m", "mm", "cm", "ft", "in"], help="Target output unit for --measure-pdf (default: m)")
    args = parser.parse_args()

    if args.detect_backends:
        print(json.dumps({"status": "ok", **detect_dwg_backends()}, ensure_ascii=False, indent=2))
        return

    if args.probe_pdf:
        res = probe_vector_pdf_drawings(Path(args.probe_pdf))
        print(json.dumps(res, ensure_ascii=False, indent=2))
        if res.get("status") != "ok":
            sys.exit(2)
        return

    if args.measure_pdf:
        pages_list = [int(x.strip()) for x in args.pages.split(",") if x.strip()] if args.pages else None
        cal = {"measured_pt": args.cal_pt, "real_length": args.cal_real} if (args.cal_pt or args.cal_real) else None
        try:
            res = parse_vector_pdf_qto(
                Path(args.measure_pdf),
                pages=pages_list,
                scale_denominator=args.scale,
                calibration=cal,
                target_unit=args.unit,
            )
        except (ValueError, FileNotFoundError, RuntimeError) as exc:
            print(f"[FAIL] {exc}", file=sys.stderr)
            sys.exit(3)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return

    if not args.input:
        parser.error("Provide --detect-backends, --input <dwg_or_dir>, --probe-pdf <pdf>, or --measure-pdf <pdf>.")

    src = Path(args.input)
    if not src.exists():
        print(f"[FAIL] Input path not found: {src}", file=sys.stderr)
        sys.exit(2)

    if args.probe_only:
        dwgs = [src] if src.is_file() else sorted(p for p in src.rglob("*") if p.is_file() and p.suffix.lower() == ".dwg")
        print(
            json.dumps(
                {
                    "status": "ok",
                    "dwg_files_found": len(dwgs),
                    "backends": detect_dwg_backends(),
                    "dwg_headers": [inspect_dwg_header(d) for d in dwgs],
                },
                ensure_ascii=False,
                indent=2,
            )
        )
        return

    if not args.out_dir:
        parser.error("--out-dir is required unless --probe-only is set.")

    res = batch_convert_dwgs(
        src,
        Path(args.out_dir),
        backend=args.backend,
        target_version=args.target_version,
    )
    if args.probe_dxf:
        for item in res.get("results") or []:
            if item.get("status") == "ok" and item.get("dxf_path"):
                item["dxf_probe"] = probe_dxf_structure(Path(item["dxf_path"]))
    print(json.dumps(res, ensure_ascii=False, indent=2))
    if res.get("status") not in ("ok", "partial"):
        sys.exit(3)


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
