#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2", "ezdxf>=1.3.0", "shapely>=2.0.0", "pymupdf>=1.24.0,<2.0.0"]
# ///
"""Deterministic CAD (.dxf/.dwg), BIM (.ifc) & Calibrated Vector PDF Quantity Take-Off Extractor & BOQ Reconciler.

Reads Agent/Engineer-confirmed `qto_rules` mapping CAD layers/blocks, BIM IFC classes/quantities, or
calibrated Vector PDF layers/stroke colors to `master_boq_id`s, computes exact `Decimal` quantities,
flags variances exceeding `tolerance_pct`, and writes a live formula-verified `QTO_vs_BOQ_Reconciliation.xlsx`.
"""

from __future__ import annotations

import argparse
import json
import os
import shutil
import sys
import tempfile
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_cad_converter import (  # noqa: E402
    convert_dwg_to_dxf,
    detect_dwg_backends,
    inspect_dwg_header,
    parse_vector_pdf_qto,
    probe_vector_pdf_drawings,
)
from qs_core_math import (  # noqa: E402
    excel_number_format,
    quantize_dec,
    resolve_currency_decimals,
    resolve_rate_decimals,
    to_decimal,
)
from qs_excel_engine import (  # noqa: E402
    FILL_ALERT,
    FILL_BEST,
    FILL_NAVY,
    FONT_FORMULA,
    FONT_HEADER,
    GRID_BORDER,
    auto_fit_columns,
    recalculate_and_verify_xlsx,
)
from qs_graph_db import (  # noqa: E402
    GraphEdge,
    GraphNode,
    TenderGraphDB,
    parse_dxf_drawing,
    probe_dxf_structure,
    probe_ifc_structure,
    stream_parse_ifc,
)

_CAD_METRIC_ALIASES: dict[str, tuple[str, str]] = {
    "closed_area": ("closed_area", "raw_closed_area"),
    "closed_polygon_area": ("closed_area", "raw_closed_area"),
    "area": ("closed_area", "raw_closed_area"),
    "raw_closed_area": ("raw_closed_area", "raw_closed_area"),
    "raw_closed_polygon_area": ("raw_closed_area", "raw_closed_area"),
    "open_linear_length": ("open_linear_length", "raw_open_linear_length"),
    "linear_length": ("open_linear_length", "raw_open_linear_length"),
    "length": ("open_linear_length", "raw_open_linear_length"),
    "raw_open_linear_length": ("raw_open_linear_length", "raw_open_linear_length"),
    "closed_perimeter": ("closed_perimeter", "raw_closed_perimeter"),
    "perimeter": ("closed_perimeter", "raw_closed_perimeter"),
    "raw_closed_perimeter": ("raw_closed_perimeter", "raw_closed_perimeter"),
    "block_count": ("block_count", "block_count"),
    "count": ("block_count", "block_count"),
    "entity_count": ("entity_count", "entity_count"),
}


def _append_row_safe_text(
    ws: Any,
    row_vals: list[Any],
    formula_cols: set[int] | frozenset[int] = frozenset(),
) -> int:
    ws.append(row_vals)
    r_idx = ws.max_row
    for c_idx, val in enumerate(row_vals, start=1):
        if c_idx not in formula_cols and isinstance(val, str) and val.startswith("="):
            ws.cell(r_idx, c_idx).data_type = "s"
    return r_idx


def _atomic_verify_and_save_workbook(wb: openpyxl.Workbook, out_xlsx: Path) -> dict[str, Any]:
    with tempfile.TemporaryDirectory() as tmp_dir:
        staged_xlsx = Path(tmp_dir) / out_xlsx.name
        wb.save(str(staged_xlsx))
        wb.close()
        recalc = recalculate_and_verify_xlsx(staged_xlsx)
        if recalc.get("status") != "ok":
            print(
                f"[FAIL] Formula verification failed on staged workbook '{out_xlsx.name}': {recalc}",
                file=sys.stderr,
            )
            sys.exit(3)
        out_xlsx.parent.mkdir(parents=True, exist_ok=True)
        tmp_commit = out_xlsx.parent / f".{out_xlsx.name}.{os.getpid()}.tmp"
        shutil.copy2(staged_xlsx, tmp_commit)
        os.replace(tmp_commit, out_xlsx)
    return recalc


_PDF_VECTOR_METRIC_ALIASES: dict[str, str] = {
    "closed_area": "closed_area",
    "area": "closed_area",
    "open_linear_length": "open_linear_length",
    "linear_length": "open_linear_length",
    "length": "open_linear_length",
    "closed_perimeter": "closed_perimeter",
    "perimeter": "closed_perimeter",
    "total_length": "total_length",
    "rect_count": "rect_count",
    "closed_loop_count": "closed_loop_count",
    "count": "entity_count",
    "entity_count": "entity_count",
}


def run_probe_only(
    dxf_paths: list[Path],
    ifc_paths: list[Path],
    dwg_paths: list[Path] | None = None,
    pdf_paths: list[Path] | None = None,
    dwg_backend: str = "auto",
) -> dict[str, Any]:
    dwg_list = list(dwg_paths or [])
    pdf_list = list(pdf_paths or [])
    pure_dxf_list: list[Path] = []
    for p in dxf_paths:
        if p.suffix.lower() == ".dwg":
            dwg_list.append(p)
        else:
            pure_dxf_list.append(p)

    for p in [*pure_dxf_list, *dwg_list, *ifc_paths, *pdf_list]:
        if not p.exists():
            print(f"[FAIL] QTO source file not found: {p}", file=sys.stderr)
            sys.exit(2)

    dxf_probes = [probe_dxf_structure(p) for p in pure_dxf_list]
    ifc_probes = [probe_ifc_structure(p) for p in ifc_paths]
    pdf_probes = [probe_vector_pdf_drawings(p) for p in pdf_list]

    dwg_probes: list[dict[str, Any]] = []
    if dwg_list:
        backends_info = detect_dwg_backends()
        for dp_file in dwg_list:
            hdr = inspect_dwg_header(dp_file)
            entry: dict[str, Any] = {
                "file_name": dp_file.name,
                "dwg_header": hdr,
                "converter_available": backends_info["has_converter"],
                "recommended_backend": backends_info["recommended_backend"],
            }
            if backends_info["has_converter"]:
                conv = convert_dwg_to_dxf(dp_file, backend=dwg_backend)
                entry["conversion"] = conv
                if conv.get("status") == "ok" and conv.get("dxf_path"):
                    d_pr = probe_dxf_structure(Path(conv["dxf_path"]))
                    d_pr["source_dwg"] = dp_file.name
                    d_pr["converted_via_backend"] = conv.get("backend_used")
                    entry["dxf_probe"] = d_pr
                    dxf_probes.append(d_pr)
            else:
                entry["install_notes"] = backends_info["install_notes"]
            dwg_probes.append(entry)

    if len(dxf_probes) == 1 and not ifc_probes and not dwg_probes and not pdf_probes:
        return {**dxf_probes[0], "status": "ok", "dxf_probes": dxf_probes, "dwg_probes": [], "ifc_probes": [], "pdf_probes": []}
    if len(ifc_probes) == 1 and not dxf_probes and not dwg_probes and not pdf_probes:
        return {**ifc_probes[0], "status": "ok", "dxf_probes": [], "dwg_probes": [], "ifc_probes": ifc_probes, "pdf_probes": []}
    if len(pdf_probes) == 1 and not dxf_probes and not dwg_probes and not ifc_probes:
        return {**pdf_probes[0], "status": "ok", "dxf_probes": [], "dwg_probes": [], "ifc_probes": [], "pdf_probes": pdf_probes}
    return {
        "status": "ok",
        "dxf_probes": dxf_probes,
        "dwg_probes": dwg_probes,
        "ifc_probes": ifc_probes,
        "pdf_probes": pdf_probes,
    }


def reconcile_qto(
    config_path: Path,
    out_xlsx: Path,
    db_path: Path | None = None,
    strict_sources: bool = False,
) -> dict[str, Any]:
    cfg = json.loads(config_path.read_text(encoding="utf-8-sig"))
    contract_type = str(cfg.get("contract_type") or "").upper()
    if contract_type not in ("REMEASURED", "LUMP_SUM"):
        print(
            "[FAIL] Zero-Assumption Gate: 'contract_type' must be confirmed by Engineer (REMEASURED | LUMP_SUM).",
            file=sys.stderr,
        )
        sys.exit(3)

    strict_flag = bool(strict_sources or cfg.get("strict_sources", False))
    tol_pct = to_decimal(cfg.get("tolerance_pct", "5.0"))
    if tol_pct is None or tol_pct < Decimal("0"):
        print(f"[FAIL] Invalid tolerance_pct: {cfg.get('tolerance_pct')!r}", file=sys.stderr)
        sys.exit(3)

    currency = str(cfg.get("currency") or "").strip()
    currency_dp = resolve_currency_decimals(currency or None, cfg.get("currency_decimals"))
    qty_dp = resolve_rate_decimals(2, cfg.get("qty_decimals"))
    qty_fmt = excel_number_format(qty_dp)
    ui_labels: dict[str, str] = cfg.get("ui_labels") or {}
    rtl = bool(cfg.get("rtl", False))

    raw_dxf_files = [Path(p) for p in (cfg.get("dxf_files") or [])]
    dwg_files = [Path(p) for p in (cfg.get("dwg_files") or [])]
    dxf_files: list[Path] = []
    for p in raw_dxf_files:
        if p.suffix.lower() == ".dwg":
            dwg_files.append(p)
        else:
            dxf_files.append(p)
    ifc_files = [Path(p) for p in (cfg.get("ifc_files") or [])]
    pdf_file_specs: list[dict[str, Any]] = []
    for p_entry in cfg.get("pdf_files") or []:
        if isinstance(p_entry, dict):
            pdf_file_specs.append(p_entry)
        elif isinstance(p_entry, str) and p_entry.strip():
            pdf_file_specs.append({"file": p_entry.strip()})

    for p in [*dxf_files, *dwg_files, *ifc_files, *[Path(str(ps.get("file") or "")) for ps in pdf_file_specs]]:
        if not p.exists():
            print(f"[FAIL] QTO source file not found: {p}", file=sys.stderr)
            sys.exit(2)

    dwg_conversions: list[dict[str, Any]] = []
    dwg_cache_dir = (db_path.parent / "converted_dxf") if db_path else (out_xlsx.parent / ".tender" / "converted_dxf")
    dwg_backend_req = str(cfg.get("dwg_backend") or "auto")
    for dwg_f in dwg_files:
        conv_res = convert_dwg_to_dxf(dwg_f, out_dir=dwg_cache_dir, backend=dwg_backend_req)
        dwg_conversions.append(conv_res)
        if conv_res.get("status") != "ok" or not conv_res.get("dxf_path"):
            print(
                f"[FAIL] [DWG_CONVERSION_FAILED] Could not convert '{dwg_f.name}' to DXF: "
                f"{json.dumps(conv_res, ensure_ascii=False)}",
                file=sys.stderr,
            )
            sys.exit(3)
        dxf_files.append(Path(conv_res["dxf_path"]))

    # Aggregate calibrated Vector PDF QTO across all configured vector PDF drawings
    pdf_vector_layers: dict[str, dict[str, Decimal]] = {}
    pdf_vector_colors: dict[str, dict[str, Decimal]] = {}
    pdf_vector_layer_colors: dict[str, dict[str, Decimal]] = {}
    pdf_vector_per_page: dict[int, dict[str, dict[str, Decimal]]] = {}
    pdf_vector_summaries: list[dict[str, Any]] = []
    for pspec in pdf_file_specs:
        pdf_f = Path(str(pspec.get("file") or ""))
        try:
            vres = parse_vector_pdf_qto(
                pdf_f,
                pages=pspec.get("pages"),
                scale_denominator=pspec.get("scale_denominator"),
                calibration=pspec.get("calibration"),
                target_unit=str(pspec.get("target_unit") or "m"),
                exclude_page_border_pct=float(pspec.get("exclude_page_border_pct", 92.0)),
            )
        except (ValueError, FileNotFoundError, RuntimeError) as exc:
            print(f"[FAIL] Vector PDF QTO error on '{pdf_f.name}': {exc}", file=sys.stderr)
            sys.exit(3)
        pdf_vector_summaries.append(
            {
                "file_name": vres["file_name"],
                "calibration_mode": vres["calibration_mode"],
                "target_unit": vres["target_unit"],
                "pages_evaluated": vres["pages_evaluated"],
                "scanned_or_empty_pages": vres["scanned_or_empty_pages"],
                "page_borders_excluded_count": vres["page_borders_excluded_count"],
                "engineering_notes": vres["engineering_notes"],
            }
        )
        for lyr, stats in (vres.get("by_layer") or {}).items():
            ent = pdf_vector_layers.setdefault(lyr, {k: Decimal("0") for k in stats})
            for k, val_s in stats.items():
                ent[k] = ent.get(k, Decimal("0")) + Decimal(str(val_s))
        for col_k, stats in (vres.get("by_color") or {}).items():
            ent = pdf_vector_colors.setdefault(col_k.upper(), {k: Decimal("0") for k in stats})
            for k, val_s in stats.items():
                ent[k] = ent.get(k, Decimal("0")) + Decimal(str(val_s))
        for lc_k, stats in (vres.get("by_layer_color") or {}).items():
            ent = pdf_vector_layer_colors.setdefault(lc_k, {k: Decimal("0") for k in stats})
            for k, val_s in stats.items():
                ent[k] = ent.get(k, Decimal("0")) + Decimal(str(val_s))
        for pg_s, lmap in (vres.get("per_page_by_layer") or {}).items():
            pg_i = int(pg_s)
            p_ent_map = pdf_vector_per_page.setdefault(pg_i, {})
            for lyr, stats in lmap.items():
                ent = p_ent_map.setdefault(lyr, {k: Decimal("0") for k in stats})
                for k, val_s in stats.items():
                    ent[k] = ent.get(k, Decimal("0")) + Decimal(str(val_s))

    pdf_layers_ci: dict[str, list[str]] = {}
    for lyr_ex in pdf_vector_layers:
        pdf_layers_ci.setdefault(lyr_ex.casefold(), []).append(lyr_ex)
    pdf_lc_ci: dict[str, list[str]] = {}
    for lc_ex in pdf_vector_layer_colors:
        pdf_lc_ci.setdefault(lc_ex.casefold(), []).append(lc_ex)

    mappings: list[dict[str, Any]] = cfg.get("mappings") or []
    if not mappings:
        print("[FAIL] No QTO mappings provided in configuration.", file=sys.stderr)
        sys.exit(2)

    # Aggregate CAD QTO across all DXF files (preserving exact keys + case-insensitive index + raw vs normalized metrics)
    cad_layers: dict[str, dict[str, Decimal]] = {}
    cad_layer_insunits: dict[str, list[dict[str, Any]]] = {}
    cad_blocks: dict[str, Decimal] = {}

    for df in dxf_files:
        d_nodes, _ = parse_dxf_drawing(df)
        meta = d_nodes[0].metadata
        ins_code = int(meta.get("insunits_code", 0) or 0)
        ins_name = str(meta.get("insunits_name", "Unitless"))
        ins_factor = to_decimal(meta.get("unit_scale_to_meters", 1)) or Decimal("1")

        for bname, bcnt in (meta.get("block_counts") or {}).items():
            cad_blocks[bname] = cad_blocks.get(bname, Decimal("0")) + Decimal(str(bcnt))

        for lyr, stats in (meta.get("layer_qto_summary") or {}).items():
            entry = cad_layers.setdefault(
                lyr,
                {
                    "open_linear_length": Decimal("0"),
                    "closed_area": Decimal("0"),
                    "closed_perimeter": Decimal("0"),
                    "raw_open_linear_length": Decimal("0"),
                    "raw_closed_area": Decimal("0"),
                    "raw_closed_perimeter": Decimal("0"),
                    "block_count": Decimal("0"),
                    "entity_count": Decimal("0"),
                },
            )
            for k in entry:
                fallback_k = k[4:] if k.startswith("raw_") and k not in stats else k
                entry[k] += Decimal(str(stats.get(k, stats.get(fallback_k, "0"))))
            cad_layer_insunits.setdefault(lyr, []).append(
                {
                    "dxf_file": df.name,
                    "insunits_code": ins_code,
                    "insunits_name": ins_name,
                    "insunits_to_m_factor": str(ins_factor),
                    "is_scaled": bool(ins_code != 0 and ins_factor != Decimal("1")),
                }
            )

    cad_layers_ci: dict[str, list[str]] = {}
    for lyr_exact in cad_layers:
        cad_layers_ci.setdefault(lyr_exact.casefold(), []).append(lyr_exact)

    cad_blocks_ci: dict[str, list[str]] = {}
    for blk_exact in cad_blocks:
        cad_blocks_ci.setdefault(blk_exact.casefold(), []).append(blk_exact)

    # Collect BIM IFC elements for exact-preferred + case-insensitive class / GlobalId / Name / quantity property matching
    ifc_elements: list[dict[str, Any]] = []
    for ifc_f in ifc_files:
        for bnode in stream_parse_ifc(ifc_f):
            icls = str(bnode.metadata.get("ifc_class") or "")
            guid = str(bnode.metadata.get("guid") or "")
            title = str(bnode.title or "")
            label = title.split(" - ", 1)[1].strip() if " - " in title else title.strip()
            name_parts = [seg.strip() for seg in label.split(" - ") if seg.strip()]
            primary_name = name_parts[0] if name_parts else label
            q_exact: dict[str, Decimal] = {}
            q_ci: dict[str, list[str]] = {}
            for qname, qobj in (bnode.metadata.get("quantities") or {}).items():
                qv = to_decimal(qobj.get("value"))
                if qv is not None:
                    q_exact[qname] = q_exact.get(qname, Decimal("0")) + qv
                    if qname not in q_ci.get(qname.casefold(), []):
                        q_ci.setdefault(qname.casefold(), []).append(qname)
            ifc_elements.append(
                {
                    "ifc_class": icls,
                    "guid": guid,
                    "label": label,
                    "primary_name": primary_name,
                    "name_parts": name_parts,
                    "quantities": q_exact,
                    "quantities_ci": q_ci,
                }
            )

    evaluated_rows: list[dict[str, Any]] = []
    missing_qto_sources: list[dict[str, Any]] = []
    double_scale_warnings: list[dict[str, Any]] = []

    for idx_m, mp in enumerate(mappings, start=2):
        mid = str(mp.get("master_boq_id") or f"UNBILLED-{idx_m}")
        icode = str(mp.get("item_code") or "")
        desc = str(mp.get("description") or "")
        unit = str(mp.get("unit") or "")

        raw_boq_q = mp.get("boq_quantity") if mp.get("boq_quantity") is not None else mp.get("boq_qty", "0")
        boq_q = to_decimal(raw_boq_q) if raw_boq_q is not None and str(raw_boq_q).strip() != "" else Decimal("0")
        if boq_q is None:
            print(f"[FAIL] Invalid boq_quantity for item '{mid}': {raw_boq_q!r}", file=sys.stderr)
            sys.exit(3)

        raw_src = str(mp.get("source_type") or mp.get("source_kind") or "CAD_LAYER").strip().upper()
        default_cad_metric = "closed_area"
        if raw_src == "DXF_AREA":
            src_kind = "CAD_LAYER"
            default_cad_metric = "closed_area"
        elif raw_src == "DXF_LENGTH":
            src_kind = "CAD_LAYER"
            default_cad_metric = "open_linear_length"
        elif raw_src == "DXF_PERIMETER":
            src_kind = "CAD_LAYER"
            default_cad_metric = "closed_perimeter"
        elif raw_src == "DXF_BLOCK_COUNT":
            src_kind = "CAD_BLOCK"
        elif raw_src == "IFC_QTY":
            src_kind = "IFC_QUANTITY"
        elif raw_src == "PDF_AREA":
            src_kind = "PDF_VECTOR_LAYER"
            default_cad_metric = "closed_area"
        elif raw_src == "PDF_LENGTH":
            src_kind = "PDF_VECTOR_LAYER"
            default_cad_metric = "open_linear_length"
        elif raw_src == "PDF_PERIMETER":
            src_kind = "PDF_VECTOR_LAYER"
            default_cad_metric = "closed_perimeter"
        elif raw_src == "PDF_TOTAL_LENGTH":
            src_kind = "PDF_VECTOR_LAYER"
            default_cad_metric = "total_length"
        elif raw_src == "PDF_COUNT":
            src_kind = "PDF_VECTOR_LAYER"
            default_cad_metric = "entity_count"
        else:
            src_kind = raw_src

        raw_scale = mp.get("unit_scale_factor", "1.0")
        scale = to_decimal(raw_scale) if raw_scale is not None else None
        if scale is None or scale <= Decimal("0"):
            print(f"[FAIL] Invalid or non-positive unit_scale_factor for item '{mid}': {raw_scale!r}", file=sys.stderr)
            sys.exit(3)

        use_raw_units = bool(mp.get("use_raw_drawing_units", False))
        qto_raw = Decimal("0")
        source_missing = False
        missing_reason = ""
        requested_source = ""

        if src_kind == "CAD_LAYER":
            lyr_req = str(mp.get("layer") or mp.get("layer_or_key") or "").strip()
            metric_req = str(mp.get("metric") or default_cad_metric).strip()
            metric_pair = _CAD_METRIC_ALIASES.get(metric_req.casefold())
            requested_source = f"DXF layer '{lyr_req}' ({metric_req})"
            if not metric_pair:
                print(f"[FAIL] Unsupported CAD_LAYER metric '{metric_req}' on item '{mid}'.", file=sys.stderr)
                sys.exit(3)
            eff_metric = metric_pair[1] if use_raw_units else metric_pair[0]

            matched_lyrs: list[str] = []
            if lyr_req in cad_layers:
                matched_lyrs = [lyr_req]
            elif lyr_req and lyr_req.casefold() in cad_layers_ci:
                matched_lyrs = cad_layers_ci[lyr_req.casefold()]

            if not matched_lyrs:
                source_missing = True
                missing_reason = f"DXF layer '{lyr_req}' not found in drawings {[d.name for d in dxf_files]}"
            else:
                qto_raw = sum((cad_layers[k][eff_metric] for k in matched_lyrs), Decimal("0"))
                if not use_raw_units and scale < Decimal("0.05"):
                    scaled_origins = [
                        info
                        for k in matched_lyrs
                        for info in cad_layer_insunits.get(k, [])
                        if info["is_scaled"]
                    ]
                    if scaled_origins:
                        first_orig = scaled_origins[0]
                        double_scale_warnings.append(
                            {
                                "master_boq_id": mid,
                                "item_code": icode,
                                "layer": matched_lyrs[0],
                                "dxf_file": first_orig["dxf_file"],
                                "insunits_code": first_orig["insunits_code"],
                                "insunits_name": first_orig["insunits_name"],
                                "insunits_to_m_factor": first_orig["insunits_to_m_factor"],
                                "rule_unit_scale_factor": str(scale),
                                "warning": (
                                    f"DXF '{first_orig['dxf_file']}' ($INSUNITS={first_orig['insunits_code']} "
                                    f"{first_orig['insunits_name']}) is already normalized to meters "
                                    f"(factor {first_orig['insunits_to_m_factor']}), while rule also applies "
                                    f"unit_scale_factor={scale} without 'use_raw_drawing_units': true."
                                ),
                            }
                        )

        elif src_kind == "CAD_BLOCK":
            b_req = str(mp.get("block_name") or mp.get("layer_or_key") or "").strip()
            requested_source = f"DXF block '{b_req}'"
            if b_req in cad_blocks:
                qto_raw = cad_blocks[b_req]
            elif b_req and b_req.casefold() in cad_blocks_ci:
                qto_raw = sum((cad_blocks[k] for k in cad_blocks_ci[b_req.casefold()]), Decimal("0"))
            else:
                source_missing = True
                missing_reason = f"DXF block '{b_req}' not found in drawings {[d.name for d in dxf_files]}"

        elif src_kind in ("IFC_QUANTITY", "IFC", "IFC_ELEMENT", "BIM_ELEMENT"):
            has_explicit_cls = mp.get("ifc_class") is not None and str(mp.get("ifc_class")).strip() != ""
            cls_req = str(mp.get("ifc_class") or mp.get("layer_or_key") or "").strip()
            guid_req = str(mp.get("global_id") or mp.get("guid") or "").strip()
            name_req = str(mp.get("name") or mp.get("element_name") or "").strip()
            name_sub_req = str(mp.get("name_contains") or "").strip()
            qprop_req = str(
                mp.get("quantity_name")
                or mp.get("property_name")
                or mp.get("metric")
                or (mp.get("layer_or_key") if has_explicit_cls else "")
                or "COUNT"
            ).strip()
            requested_source = (
                f"IFC class='{cls_req or '*'}' guid='{guid_req or '*'}' "
                f"name='{name_req or name_sub_req or '*'}' qty='{qprop_req}'"
            )

            if not cls_req and not guid_req and not name_req and not name_sub_req:
                source_missing = True
                missing_reason = "IFC rule specifies no ifc_class, global_id/guid, or name filter."
            else:
                candidates = list(ifc_elements)
                if cls_req:
                    exact_cls = [e for e in candidates if e["ifc_class"] == cls_req]
                    candidates = exact_cls if exact_cls else [
                        e for e in candidates if e["ifc_class"].casefold() == cls_req.casefold()
                    ]
                if guid_req and candidates:
                    exact_guid = [e for e in candidates if e["guid"] == guid_req]
                    candidates = exact_guid if exact_guid else [
                        e for e in candidates if e["guid"].casefold() == guid_req.casefold()
                    ]
                if name_req and candidates:
                    exact_nm = [
                        e for e in candidates
                        if e["primary_name"] == name_req or e["label"] == name_req or name_req in e["name_parts"]
                    ]
                    if exact_nm:
                        candidates = exact_nm
                    else:
                        nm_cf = name_req.casefold()
                        candidates = [
                            e for e in candidates
                            if e["primary_name"].casefold() == nm_cf
                            or e["label"].casefold() == nm_cf
                            or any(seg.casefold() == nm_cf for seg in e["name_parts"])
                        ]
                if name_sub_req and candidates:
                    exact_sub = [e for e in candidates if name_sub_req in e["label"]]
                    candidates = exact_sub if exact_sub else [
                        e for e in candidates if name_sub_req.casefold() in e["label"].casefold()
                    ]

                if not candidates:
                    source_missing = True
                    missing_reason = f"No matching IFC elements found for {requested_source} in {[f.name for f in ifc_files]}"
                elif qprop_req.casefold() == "count":
                    qto_raw = Decimal(len(candidates))
                else:
                    found_prop = False
                    prop_sum = Decimal("0")
                    q_cf = qprop_req.casefold()
                    for elem in candidates:
                        if qprop_req in elem["quantities"]:
                            prop_sum += elem["quantities"][qprop_req]
                            found_prop = True
                        elif q_cf in elem["quantities_ci"]:
                            for k_ex in elem["quantities_ci"][q_cf]:
                                prop_sum += elem["quantities"][k_ex]
                            found_prop = True
                    if not found_prop:
                        source_missing = True
                        missing_reason = f"IFC quantity property '{qprop_req}' not present on matched elements ({requested_source})"
                    else:
                        qto_raw = prop_sum
        elif src_kind == "PDF_VECTOR_LAYER":
            lyr_req = str(mp.get("layer") or mp.get("layer_or_key") or "").strip()
            col_req = str(mp.get("stroke_color") or mp.get("color") or "").strip().upper()
            pg_req = int(mp["page"]) if mp.get("page") is not None and str(mp.get("page")).strip() != "" else None
            metric_req = str(mp.get("metric") or default_cad_metric).strip()
            eff_pdf_metric = _PDF_VECTOR_METRIC_ALIASES.get(metric_req.casefold())
            requested_source = f"Vector PDF layer '{lyr_req}'" + (f" color '{col_req}'" if col_req else "") + (f" p.{pg_req}" if pg_req else "") + f" ({metric_req})"
            if not eff_pdf_metric:
                print(f"[FAIL] Unsupported PDF_VECTOR_LAYER metric '{metric_req}' on item '{mid}'.", file=sys.stderr)
                sys.exit(3)
            if col_req:
                lc_target = f"{lyr_req or '(UNLAYERED)'}|{col_req}"
                matched_lcs = [lc_target] if lc_target in pdf_vector_layer_colors else pdf_lc_ci.get(lc_target.casefold(), [])
                if not matched_lcs:
                    source_missing = True
                    missing_reason = f"Vector PDF layer+color '{lc_target}' not found in {[Path(str(s.get('file'))).name for s in pdf_file_specs]}"
                else:
                    qto_raw = sum((pdf_vector_layer_colors[k][eff_pdf_metric] for k in matched_lcs), Decimal("0"))
            elif pg_req is not None:
                p_map = pdf_vector_per_page.get(pg_req, {})
                matched_p = [k for k in p_map if k == lyr_req] or [k for k in p_map if k.casefold() == lyr_req.casefold()]
                if not matched_p:
                    source_missing = True
                    missing_reason = f"Vector PDF layer '{lyr_req}' not found on page {pg_req}"
                else:
                    qto_raw = sum((p_map[k][eff_pdf_metric] for k in matched_p), Decimal("0"))
            else:
                matched_lyrs = [lyr_req] if lyr_req in pdf_vector_layers else pdf_layers_ci.get(lyr_req.casefold(), [])
                if not matched_lyrs:
                    source_missing = True
                    missing_reason = f"Vector PDF layer '{lyr_req}' not found in {[Path(str(s.get('file'))).name for s in pdf_file_specs]}"
                else:
                    qto_raw = sum((pdf_vector_layers[k][eff_pdf_metric] for k in matched_lyrs), Decimal("0"))

        elif src_kind == "PDF_VECTOR_COLOR":
            col_req = str(mp.get("stroke_color") or mp.get("color") or mp.get("layer_or_key") or "").strip().upper()
            metric_req = str(mp.get("metric") or default_cad_metric).strip()
            eff_pdf_metric = _PDF_VECTOR_METRIC_ALIASES.get(metric_req.casefold())
            requested_source = f"Vector PDF color '{col_req}' ({metric_req})"
            if not eff_pdf_metric:
                print(f"[FAIL] Unsupported PDF_VECTOR_COLOR metric '{metric_req}' on item '{mid}'.", file=sys.stderr)
                sys.exit(3)
            if col_req not in pdf_vector_colors:
                source_missing = True
                missing_reason = f"Vector PDF stroke/fill color '{col_req}' not found in {[Path(str(s.get('file'))).name for s in pdf_file_specs]}"
            else:
                qto_raw = pdf_vector_colors[col_req][eff_pdf_metric]

        else:
            print(f"[FAIL] Unsupported QTO source_type '{src_kind}' on item '{mid}'.", file=sys.stderr)
            sys.exit(3)

        qto_q = quantize_dec(qto_raw * scale, qty_dp)
        boq_q_quant = quantize_dec(boq_q, qty_dp)
        diff_q = quantize_dec(qto_q - boq_q_quant, qty_dp)

        if source_missing:
            var_pct = Decimal("0.0") if boq_q_quant == Decimal("0") else Decimal("-100.0")
            status = "MISSING_QTO_SOURCE"
            action = f"MISSING QTO SOURCE: {missing_reason}"
            missing_qto_sources.append(
                {
                    "master_boq_id": mid,
                    "item_code": icode,
                    "source_type": src_kind,
                    "requested_source": requested_source,
                    "reason": missing_reason,
                }
            )
        elif boq_q_quant == Decimal("0") and qto_q != Decimal("0"):
            var_pct = Decimal("100.00")
            status = "UNMEASURED_IN_BOQ"
            action = "URGENT RFI: Drawn/modeled scope missing from Client BOQ!"
        else:
            if boq_q_quant == Decimal("0"):
                var_pct = Decimal("0.0")
            else:
                var_pct = ((diff_q / abs(boq_q_quant)) * Decimal("100")).quantize(
                    Decimal("0.1"), rounding=ROUND_HALF_UP
                )
            if abs(var_pct) <= tol_pct:
                status = "WITHIN_TOLERANCE"
                action = "Verified within tolerance"
            elif diff_q > Decimal("0"):
                status = "SIGNIFICANT_OVERRUN"
                action = (
                    "CRITICAL LUMP-SUM LOSS TRAP: Raise RFI / price full QTO!"
                    if contract_type == "LUMP_SUM"
                    else "Re-measured overrun opportunity (+Qty on IPC); check prelim recovery"
                )
            else:
                status = "SIGNIFICANT_UNDERRUN"
                action = (
                    "Lump-sum quantity cushion (verify drawings precedence)"
                    if contract_type == "LUMP_SUM"
                    else "Re-measured underrun risk: avoid loading fixed overheads here!"
                )

        evaluated_rows.append(
            {
                "row_idx": idx_m,
                "mid": mid,
                "icode": icode,
                "desc": desc,
                "unit": unit,
                "boq_q": boq_q_quant,
                "qto_q": qto_q,
                "var_pct": var_pct,
                "status": status,
                "action": action,
                "source_missing": source_missing,
            }
        )

    if strict_flag and missing_qto_sources:
        print(
            f"[FAIL] [MISSING_QTO_SOURCE] {len(missing_qto_sources)} QTO rule(s) reference missing CAD/BIM sources: "
            f"{json.dumps(missing_qto_sources, ensure_ascii=False)}",
            file=sys.stderr,
        )
        sys.exit(3)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = ui_labels.get("sheet_title", "QTO_vs_BOQ_Variance")[:31]
    headers = [
        ui_labels.get("col_master_id", "Master_BOQ_ID"),
        ui_labels.get("col_code", "Item Code"),
        ui_labels.get("col_desc", "Description"),
        ui_labels.get("col_unit", "Unit"),
        ui_labels.get("col_boq_qty", "Client BOQ Qty"),
        ui_labels.get("col_qto_qty", "Measured QTO Qty"),
        ui_labels.get("col_variance", "Net Variance"),
        ui_labels.get("col_variance_pct", "Variance %"),
        ui_labels.get("col_status", "Status Classification"),
        ui_labels.get("col_action", "Commercial Action / Risk"),
    ]
    _append_row_safe_text(ws, headers)
    for c in range(1, len(headers) + 1):
        cell = ws.cell(1, c)
        cell.font = FONT_HEADER
        cell.fill = FILL_NAVY
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    variance_alerts: list[dict[str, Any]] = []
    for row_d in evaluated_rows:
        r_idx = row_d["row_idx"]
        status = row_d["status"]
        _append_row_safe_text(
            ws,
            [
                row_d["mid"],
                row_d["icode"],
                row_d["desc"],
                row_d["unit"],
                row_d["boq_q"],
                row_d["qto_q"],
                f"=F{r_idx}-E{r_idx}",
                f"=IF(E{r_idx}=0,IF(F{r_idx}=0,0,1),G{r_idx}/ABS(E{r_idx}))",
                status,
                row_d["action"],
            ],
            formula_cols={7, 8},
        )
        for cc in range(1, len(headers) + 1):
            ws.cell(r_idx, cc).border = GRID_BORDER
        for cc in (5, 6, 7):
            ws.cell(r_idx, cc).number_format = qty_fmt
        ws.cell(r_idx, 8).number_format = "0.0%"
        ws.cell(r_idx, 7).font = FONT_FORMULA
        ws.cell(r_idx, 8).font = FONT_FORMULA

        if status != "WITHIN_TOLERANCE":
            ws.cell(r_idx, 9).fill = FILL_ALERT
            if row_d["source_missing"]:
                ws.cell(r_idx, 6).fill = FILL_ALERT
                ws.cell(r_idx, 10).fill = FILL_ALERT
            variance_alerts.append(
                {
                    "master_boq_id": row_d["mid"],
                    "item_code": row_d["icode"],
                    "boq_qty": str(row_d["boq_q"]),
                    "qto_qty": str(row_d["qto_q"]),
                    "variance_pct": str(row_d["var_pct"]),
                    "status": status,
                    "commercial_action": row_d["action"],
                }
            )
        else:
            ws.cell(r_idx, 9).fill = FILL_BEST

    auto_fit_columns(ws, rtl=rtl)
    recalc = _atomic_verify_and_save_workbook(wb, out_xlsx)

    if db_path and db_path.exists() and variance_alerts:
        db = TenderGraphDB(db_path)
        rfi_nodes: list[GraphNode] = []
        rfi_edges: list[GraphEdge] = []
        used_rfi_ids: set[str] = set()
        for al in variance_alerts:
            base_rid = f"RFI:QTO-{al['master_boq_id']}"
            rid = base_rid
            seq = 2
            while rid in used_rfi_ids:
                rid = f"{base_rid}-{seq}"
                seq += 1
            used_rfi_ids.add(rid)
            rfi_nodes.append(
                GraphNode(
                    node_id=rid,
                    node_type="RFI",
                    title=f"QTO Discrepancy ({al['status']}): {al['item_code']} ({al['qto_qty']} vs BOQ {al['boq_qty']})",
                    body=f"{al['commercial_action']} | Variance: {al['variance_pct']}%",
                    status_flag="RFI_CONFLICT",
                    tracking_stage="OPEN_RFI",
                    source_file=out_xlsx.name,
                    source_locator=al["master_boq_id"],
                )
            )
            rfi_edges.append(
                GraphEdge(
                    source_id=rid,
                    target_id=al["master_boq_id"],
                    edge_type="CONFLICTS_WITH",
                    reason=al["commercial_action"],
                )
            )
            with db.conn:
                db.conn.execute(
                    "UPDATE nodes SET status_flag = 'RFI_CONFLICT' WHERE node_id = ? AND node_type = 'BOQ_ITEM'",
                    (al["master_boq_id"],),
                )
        db.upsert_nodes(rfi_nodes)
        db.upsert_edges(rfi_edges)
        db.close()

    return {
        "status": "ok",
        "reconciliation_workbook": str(out_xlsx),
        "contract_type": contract_type,
        "currency": currency,
        "currency_decimals": currency_dp,
        "items_checked": len(mappings),
        "variance_alerts_count": len(variance_alerts),
        "variance_alerts": variance_alerts,
        "missing_qto_sources": missing_qto_sources,
        "double_scale_warnings": double_scale_warnings,
        "dwg_conversions": dwg_conversions,
        "pdf_vector_summaries": pdf_vector_summaries,
        "formula_verification": recalc,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Reconcile CAD (.dxf/.dwg), BIM (.ifc) & Vector PDF QTO against Client BOQ.")
    parser.add_argument("--probe-only", action="store_true", help="Run Pass-1 CAD/BIM/Vector-PDF structural probe only")
    parser.add_argument("--dxf", action="append", default=[], help="DXF (or DWG) drawing path for --probe-only (repeatable)")
    parser.add_argument("--dwg", action="append", default=[], help="AutoCAD DWG drawing path for --probe-only (repeatable)")
    parser.add_argument("--ifc", action="append", default=[], help="IFC model path for --probe-only (repeatable)")
    parser.add_argument("--pdf", action="append", default=[], help="Vector PDF drawing path for --probe-only (repeatable)")
    parser.add_argument("--dwg-backend", default="auto", choices=["auto", "oda", "custom", "acadrust", "libredwg", "aspose"], help="DWG converter backend")
    parser.add_argument("--config-json", help="Path to confirmed QTO mapping configuration JSON")
    parser.add_argument("--out", help="Output reconciliation .xlsx path")
    parser.add_argument("--db", help="Optional path to tender_graph.db")
    parser.add_argument("--strict-sources", action="store_true", help="Exit 3 if any mapped layer/block/IFC/PDF source is missing")
    args = parser.parse_args()

    if args.probe_only:
        if not args.dxf and not args.dwg and not args.ifc and not args.pdf:
            parser.error("--probe-only requires at least one --dxf, --dwg, --ifc, or --pdf file.")
        res_probe = run_probe_only(
            [Path(p) for p in args.dxf],
            [Path(p) for p in args.ifc],
            dwg_paths=[Path(p) for p in args.dwg],
            pdf_paths=[Path(p) for p in args.pdf],
            dwg_backend=args.dwg_backend,
        )
        print(json.dumps(res_probe, ensure_ascii=False, indent=2))
        return

    if not args.config_json or not args.out:
        parser.error("the following arguments are required: --config-json, --out (unless --probe-only is set)")

    res = reconcile_qto(
        Path(args.config_json),
        Path(args.out),
        Path(args.db) if args.db else None,
        strict_sources=args.strict_sources,
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
