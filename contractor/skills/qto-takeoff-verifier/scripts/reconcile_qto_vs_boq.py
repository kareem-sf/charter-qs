#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2", "ezdxf>=1.3.0", "shapely>=2.0.0"]
# ///
"""Deterministic CAD (.dxf) & BIM (.ifc) Quantity Take-Off Extractor & Client BOQ Variance Reconciler.

Reads Agent/Engineer-confirmed `qto_rules` mapping CAD layers/blocks or IFC classes/quantities
to `master_boq_id`s, computes exact `Decimal` quantities, flags variances exceeding `tolerance_pct`,
and writes a live formula-verified `QTO_vs_BOQ_Reconciliation.xlsx` + Graph RFI flags.
"""

from __future__ import annotations

import argparse
import json
import sys
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_excel_engine import (  # noqa: E402
    FILL_ALERT,
    FILL_BEST,
    FILL_NAVY,
    FONT_FORMULA,
    FONT_FORMULA_BOLD,
    FONT_HEADER,
    FONT_INPUT,
    auto_fit_columns,
    recalculate_and_verify_xlsx,
    to_decimal,
)
from qs_graph_db import GraphEdge, GraphNode, TenderGraphDB, parse_dxf_drawing, stream_parse_ifc  # noqa: E402


def reconcile_qto(config_path: Path, out_xlsx: Path, db_path: Path | None = None) -> dict[str, Any]:
    cfg = json.loads(config_path.read_text(encoding="utf-8-sig"))
    contract_type = str(cfg.get("contract_type") or "").upper()
    if contract_type not in ("REMEASURED", "LUMP_SUM"):
        print("[FAIL] Zero-Assumption Gate: 'contract_type' must be confirmed by Engineer (REMEASURED | LUMP_SUM).", file=sys.stderr)
        sys.exit(3)

    tol_pct = to_decimal(cfg.get("tolerance_pct", "5.0")) or Decimal("5.0")
    dxf_files = [Path(p) for p in (cfg.get("dxf_files") or [])]
    ifc_files = [Path(p) for p in (cfg.get("ifc_files") or [])]
    mappings: list[dict[str, Any]] = cfg.get("mappings") or []
    if not mappings:
        print("[FAIL] No QTO mappings provided in configuration.", file=sys.stderr)
        sys.exit(2)

    # Aggregate CAD QTO across all DXF files
    cad_layers: dict[str, dict[str, Decimal]] = {}
    cad_blocks: dict[str, Decimal] = {}
    for df in dxf_files:
        d_nodes, _ = parse_dxf_drawing(df)
        meta = d_nodes[0].metadata
        for bname, bcnt in (meta.get("block_counts") or {}).items():
            cad_blocks[bname] = cad_blocks.get(bname, Decimal("0")) + Decimal(str(bcnt))
        for lyr, stats in (meta.get("layer_qto_summary") or {}).items():
            entry = cad_layers.setdefault(lyr, {
                "open_linear_length": Decimal("0"),
                "closed_area": Decimal("0"),
                "closed_perimeter": Decimal("0"),
                "block_count": Decimal("0"),
                "entity_count": Decimal("0"),
            })
            for k in entry:
                entry[k] += Decimal(str(stats.get(k, "0")))

    # Aggregate BIM IFC QTO across all IFC files
    ifc_totals: dict[tuple[str, str], Decimal] = {}  # (IFC_CLASS_UPPER, qty_prop_or_COUNT) -> sum
    for ifc_f in ifc_files:
        for bnode in stream_parse_ifc(ifc_f):
            icls = str(bnode.metadata.get("ifc_class", "")).upper()
            ifc_totals[(icls, "COUNT")] = ifc_totals.get((icls, "COUNT"), Decimal("0")) + Decimal("1")
            for qname, qobj in (bnode.metadata.get("quantities") or {}).items():
                qv = to_decimal(qobj.get("value"))
                if qv is not None:
                    ifc_totals[(icls, qname.upper())] = ifc_totals.get((icls, qname.upper()), Decimal("0")) + qv

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "QTO_vs_BOQ_Variance"
    headers = [
        "Master_BOQ_ID", "Item Code", "Description", "Unit",
        "Client BOQ Qty", "Measured QTO Qty", "Net Variance", "Variance %",
        "Status Classification", "Commercial Action / Risk",
    ]
    ws.append(headers)
    for c in range(1, len(headers) + 1):
        cell = ws.cell(1, c)
        cell.font = FONT_HEADER
        cell.fill = FILL_NAVY
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    variance_alerts: list[dict[str, Any]] = []
    r_idx = 1

    for mp in mappings:
        r_idx += 1
        mid = str(mp.get("master_boq_id") or f"UNBILLED-{r_idx}")
        icode = str(mp.get("item_code") or "")
        desc = str(mp.get("description") or "")
        unit = str(mp.get("unit") or "")
        boq_q = to_decimal(mp.get("boq_quantity")) or Decimal("0")
        src_kind = str(mp.get("source_type") or "CAD_LAYER").upper()
        scale = to_decimal(mp.get("unit_scale_factor", "1.0")) or Decimal("1.0")

        qto_raw = Decimal("0")
        if src_kind == "CAD_LAYER":
            lyr_name = str(mp.get("layer") or "")
            metric = str(mp.get("metric") or "closed_area")
            qto_raw = cad_layers.get(lyr_name, {}).get(metric, Decimal("0"))
        elif src_kind == "CAD_BLOCK":
            b_name = str(mp.get("block_name") or "")
            qto_raw = cad_blocks.get(b_name, Decimal("0"))
        elif src_kind == "IFC_QUANTITY":
            icls = str(mp.get("ifc_class") or "").upper()
            qprop = str(mp.get("quantity_name") or "COUNT").upper()
            qto_raw = ifc_totals.get((icls, qprop), Decimal("0"))

        qto_q = (qto_raw * scale).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        diff_q = (qto_q - boq_q).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

        if boq_q == Decimal("0") and qto_q > Decimal("0"):
            var_pct = Decimal("100.00")
            status = "UNMEASURED_IN_BOQ"
            action = "URGENT RFI: Drawn/modeled scope missing from Client BOQ!"
        else:
            var_pct = ((diff_q / boq_q) * Decimal("100")).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP) if boq_q != Decimal("0") else Decimal("0.0")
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

        ws.append([
            mid, icode, desc, unit,
            float(boq_q), float(qto_q),
            f"=F{r_idx}-E{r_idx}",
            f"=IF(E{r_idx}=0,1,G{r_idx}/E{r_idx})",
            status, action,
        ])
        for cc in (5, 6, 7):
            ws.cell(r_idx, cc).number_format = "#,##0.00"
        ws.cell(r_idx, 8).number_format = "0.0%"
        ws.cell(r_idx, 7).font = FONT_FORMULA
        ws.cell(r_idx, 8).font = FONT_FORMULA

        if status != "WITHIN_TOLERANCE":
            ws.cell(r_idx, 9).fill = FILL_ALERT
            variance_alerts.append({
                "master_boq_id": mid,
                "item_code": icode,
                "boq_qty": str(boq_q),
                "qto_qty": str(qto_q),
                "variance_pct": str(var_pct),
                "status": status,
                "commercial_action": action,
            })
        else:
            ws.cell(r_idx, 9).fill = FILL_BEST

    auto_fit_columns(ws)
    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_xlsx))
    recalc = recalculate_and_verify_xlsx(out_xlsx)

    if db_path and db_path.exists() and variance_alerts:
        db = TenderGraphDB(db_path)
        rfi_nodes = []
        rfi_edges = []
        for idx_a, al in enumerate(variance_alerts, 1):
            rid = f"RFI:QTO-{idx_a:03d}"
            rfi_nodes.append(GraphNode(
                node_id=rid,
                node_type="RFI",
                title=f"QTO Discrepancy ({al['status']}): {al['item_code']} ({al['qto_qty']} vs BOQ {al['boq_qty']})",
                body=f"{al['commercial_action']} | Variance: {al['variance_pct']}%",
                status_flag="RFI_CONFLICT",
                tracking_stage="OPEN_RFI",
                source_file=out_xlsx.name,
                source_locator=al["master_boq_id"],
            ))
            rfi_edges.append(GraphEdge(source_id=rid, target_id=al["master_boq_id"], edge_type="CONFLICTS_WITH", reason=al["commercial_action"]))
        db.upsert_nodes(rfi_nodes)
        db.upsert_edges(rfi_edges)
        db.close()

    return {
        "status": "ok",
        "reconciliation_workbook": str(out_xlsx),
        "contract_type": contract_type,
        "items_checked": len(mappings),
        "variance_alerts_count": len(variance_alerts),
        "variance_alerts": variance_alerts,
        "formula_verification": recalc,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Reconcile CAD/BIM QTO against Client BOQ.")
    parser.add_argument("--config-json", required=True)
    parser.add_argument("--out", required=True)
    parser.add_argument("--db", help="Optional path to tender_graph.db")
    args = parser.parse_args()
    print(json.dumps(reconcile_qto(Path(args.config_json), Path(args.out), Path(args.db) if args.db else None), ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
