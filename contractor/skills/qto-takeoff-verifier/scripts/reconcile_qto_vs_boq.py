#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2", "ezdxf>=1.3.0", "shapely>=2.0.0"]
# ///
"""Deterministic CAD (.dxf) & BIM (.ifc) Quantity Take-Off Extractor & Client BOQ Variance Reconciler.

Reads Agent/Engineer-confirmed `qto_rules` mapping CAD layers/blocks or IFC classes/quantities
to `master_boq_id`s, computes exact `Decimal` quantities, flags variances exceeding `tolerance_pct`,
and writes a live formula-verified `QTO_vs_BOQ_Reconciliation.xlsx` + Graph RFI flags.

Quantities are normalised before comparison: DXF lengths / areas to metres via $INSUNITS (or the
Engineer-confirmed `confirmed_insunits`), IFC quantities to SI via the model's own IfcUnitAssignment.
When the model cannot answer a mapping (missing layer / class, geometry-only IFC, partial or ambiguous
quantity sets, implausible units, exploded blocks, unreadable file) the row gets an EITL status instead
of a fabricated variance.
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
    FONT_HEADER,
    auto_fit_columns,
    recalculate_and_verify_xlsx,
    to_decimal,
)
from qs_graph_db import _DXF_INSUNITS_MAP, GraphEdge, GraphNode, TenderGraphDB  # noqa: E402
from qs_qto_engine import dxf_unit_plausibility, extract_ifc_qto, measure_dxf_layers  # noqa: E402

CAD_METRICS = ("open_linear_length", "closed_area", "closed_perimeter", "hatch_area", "block_count", "entity_count")
# Statuses that are NOT a measured variance: the model cannot answer the mapping yet, the Engineer decides.
EITL_STATUSES = {
    "NO_MODEL_SOURCE": "Mapped layer / block / IFC class does not exist in the supplied files. Confirm the mapping with the Engineer.",
    "NOT_MEASURABLE": "The IFC class exists but none of its elements carries this quantity (geometry-only export). Request an IFC export with base quantities, or measure manually.",
    "PARTIAL_MODEL_COVERAGE": "Only some model elements carry this quantity, so the total is incomplete. Request complete quantity sets or confirm the scope subset.",
    "AMBIGUOUS_QUANTITY_SET": "The quantity name appears in several quantity sets with different values. Ask the Engineer which set governs and map it as 'QSET.Quantity'.",
    "UNIT_CHECK_REQUIRED": "The drawing / model unit is unitless or physically implausible. Ask the Engineer to confirm the unit ('confirmed_insunits' for DXF) before comparing.",
    "POSSIBLE_EXPLODED_BLOCK": "The block is defined in the drawing but never inserted: its instances may have been exploded into loose geometry. Count manually or request the un-exploded drawing.",
    "UNREADABLE_SOURCE": "A mapped source file could not be read. Request a clean re-export.",
}


def _as_list(v: Any) -> list[str]:
    if v is None:
        return []
    return [str(x) for x in v] if isinstance(v, (list, tuple)) else [str(v)]


def _aggregate_cad(dxf_entries: list[Any]) -> dict[str, Any]:
    """Measure every DXF once; layer quantities in metres via $INSUNITS or the Engineer's `confirmed_insunits`."""
    layers: dict[str, dict[str, Decimal]] = {}
    blocks: dict[str, Decimal] = {}
    defined_unused: set[str] = set()
    unit_issues: dict[str, list[str]] = {}
    unreadable: dict[str, str] = {}
    layer_files: dict[str, set[str]] = {}
    for entry in dxf_entries:
        path = Path(entry["path"] if isinstance(entry, dict) else entry)
        confirmed = entry.get("confirmed_insunits") if isinstance(entry, dict) else None
        try:
            meta = measure_dxf_layers(path)
        except Exception as exc:  # noqa: BLE001 - reported per mapping, never a silent zero
            unreadable[path.name] = str(exc)[:240]
            continue
        scale: Decimal | None = Decimal(str(meta["unit_scale_to_meters"])) if meta["insunits_code"] else None
        if confirmed is not None:
            code = int(confirmed)
            if code == 0 or code not in _DXF_INSUNITS_MAP:
                print(f"[FAIL] confirmed_insunits={confirmed} for {path.name} is not a known DXF length unit code.", file=sys.stderr)
                sys.exit(2)
            scale = _DXF_INSUNITS_MAP[code][1]
        else:
            warn = dxf_unit_plausibility(meta)
            if warn:
                unit_issues[path.name] = warn
        for b, n in meta["block_counts"].items():
            blocks[b] = blocks.get(b, Decimal(0)) + Decimal(n)
        defined_unused.update(meta["blocks_defined_not_inserted"])
        lin = scale if scale is not None else Decimal(1)
        for lyr, st in meta["layer_qto_summary"].items():
            e = layers.setdefault(lyr, {m: Decimal(0) for m in CAD_METRICS})
            layer_files.setdefault(lyr, set()).add(path.name)
            e["block_count"] += Decimal(st["block_count"])
            e["entity_count"] += Decimal(st["entity_count"])
            for m in ("open_linear_length", "closed_perimeter"):
                e[m] += Decimal(st[f"raw_{m}"]) * lin
            for m in ("closed_area", "hatch_area"):
                e[m] += Decimal(st[f"raw_{m}"]) * lin * lin
    return {
        "layers": layers,
        "blocks": blocks,
        "defined_unused": defined_unused - set(blocks),
        "unit_issues": unit_issues,
        "unreadable": unreadable,
        "layer_files": layer_files,
    }


def _aggregate_ifc(ifc_files: list[Path]) -> dict[str, Any]:
    agg: dict[str, Any] = {"totals": {}, "qset_totals": {}, "carriers": {}, "counts": {}, "ambiguous": {},
                           "unreadable": {}, "unit_issues": {}}
    for f in ifc_files:
        try:
            q = extract_ifc_qto(f)
        except Exception as exc:  # noqa: BLE001
            agg["unreadable"][f.name] = str(exc)[:240]
            continue
        for key in ("totals", "qset_totals"):
            for k, v in q[key].items():
                agg[key][k] = agg[key].get(k, Decimal(0)) + v
        for k, v in q["carriers"].items():
            agg["carriers"][k] = agg["carriers"].get(k, 0) + v
        for k, v in q["element_counts"].items():
            agg["counts"][k] = agg["counts"].get(k, 0) + v
        for k, v in q["ambiguous"].items():
            agg["ambiguous"].setdefault(k, set()).update(v)
        if q["unit_plausibility"]:
            agg["unit_issues"][f.name] = q["unit_plausibility"]
    return agg


def _measure_mapping(mp: dict[str, Any], cad: dict[str, Any], bim: dict[str, Any]) -> tuple[Decimal, str | None, str]:
    """Return (quantity before unit_scale_factor, EITL status or None, evidence) for one mapping."""
    kind = str(mp.get("source_type") or "CAD_LAYER").upper()
    if kind == "CAD_LAYER":
        names = _as_list(mp.get("layer"))
        metric = str(mp.get("metric") or "closed_area")
        if metric not in CAD_METRICS:
            print(f"[FAIL] Unknown CAD metric '{metric}'. Use one of {CAD_METRICS}.", file=sys.stderr)
            sys.exit(2)
        present = [n for n in names if n in cad["layers"]]
        if not present:
            return Decimal(0), ("UNREADABLE_SOURCE" if cad["unreadable"] else "NO_MODEL_SOURCE"), f"layers {names} not found"
        qty = sum((cad["layers"][n][metric] for n in present), Decimal(0))
        files = set().union(*(cad["layer_files"][n] for n in present))
        flagged = sorted(files & set(cad["unit_issues"]))
        if metric not in ("block_count", "entity_count") and flagged:
            return qty, "UNIT_CHECK_REQUIRED", " ".join(w for f in flagged for w in cad["unit_issues"][f])[:400]
        return qty, None, f"{metric} on layers {present}"
    if kind == "CAD_BLOCK":
        names = _as_list(mp.get("block_name"))
        qty = sum((cad["blocks"].get(n, Decimal(0)) for n in names), Decimal(0))
        if qty == 0 and any(n in cad["defined_unused"] for n in names):
            return qty, "POSSIBLE_EXPLODED_BLOCK", f"blocks {names} defined but never inserted"
        if qty == 0 and cad["unreadable"]:
            return qty, "UNREADABLE_SOURCE", f"unreadable: {sorted(cad['unreadable'])}"
        return qty, None, f"INSERT count of {names}"
    if kind == "IFC_QUANTITY":
        classes = [c.upper() for c in _as_list(mp.get("ifc_class"))]
        qname = str(mp.get("quantity_name") or "COUNT").upper()
        n_elems = sum(bim["counts"].get(c, 0) for c in classes)
        if n_elems == 0:
            return Decimal(0), ("UNREADABLE_SOURCE" if bim["unreadable"] else "NO_MODEL_SOURCE"), f"no {classes} in the model"
        if qname == "COUNT":
            return Decimal(n_elems), None, f"{n_elems} occurrences of {classes}"
        if bim["unit_issues"]:
            return Decimal(0), "UNIT_CHECK_REQUIRED", " ".join(w for ws in bim["unit_issues"].values() for w in ws)[:400]
        amb = [bim["ambiguous"][(c, qname)] for c in classes if (c, qname) in bim["ambiguous"]]
        if amb:
            return Decimal(0), "AMBIGUOUS_QUANTITY_SET", f"{qname} differs between {sorted(set().union(*amb))}"
        table = bim["qset_totals"] if "." in qname else bim["totals"]
        carriers = sum(bim["carriers"].get((c, qname), 0) for c in classes)
        qty = sum((table.get((c, qname), Decimal(0)) for c in classes), Decimal(0))
        if carriers == 0:
            return qty, "NOT_MEASURABLE", f"{n_elems} {classes} elements, none carries {qname}"
        if carriers < n_elems:
            return qty, "PARTIAL_MODEL_COVERAGE", f"{qname} on {carriers} of {n_elems} {classes} elements"
        return qty, None, f"{qname} (SI) summed over {carriers} {classes} elements"
    print(f"[FAIL] Unknown source_type '{kind}' (CAD_LAYER | CAD_BLOCK | IFC_QUANTITY).", file=sys.stderr)
    sys.exit(2)


def reconcile_qto(config_path: Path, out_xlsx: Path, db_path: Path | None = None) -> dict[str, Any]:
    cfg = json.loads(config_path.read_text(encoding="utf-8-sig"))
    contract_type = str(cfg.get("contract_type") or "").upper()
    if contract_type not in ("REMEASURED", "LUMP_SUM"):
        print("[FAIL] Zero-Assumption Gate: 'contract_type' must be confirmed by Engineer (REMEASURED | LUMP_SUM).", file=sys.stderr)
        sys.exit(3)

    tol_in = to_decimal(cfg.get("tolerance_pct", "5.0"))
    tol_pct = tol_in if tol_in is not None and tol_in >= 0 else Decimal("5.0")  # an explicit 0 % stays 0 %
    mappings: list[dict[str, Any]] = cfg.get("mappings") or []
    if not mappings:
        print("[FAIL] No QTO mappings provided in configuration.", file=sys.stderr)
        sys.exit(2)

    cad = _aggregate_cad(list(cfg.get("dxf_files") or []))
    bim = _aggregate_ifc([Path(p) for p in (cfg.get("ifc_files") or [])])

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "QTO_vs_BOQ_Variance"
    headers = [
        "Master_BOQ_ID", "Item Code", "Description", "Unit",
        "Client BOQ Qty", "Measured QTO Qty", "Net Variance", "Variance %",
        "Status Classification", "Commercial Action / Risk", "Measurement Evidence",
    ]
    ws.append(headers)
    for c in range(1, len(headers) + 1):
        cell = ws.cell(1, c)
        cell.font = FONT_HEADER
        cell.fill = FILL_NAVY
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    variance_alerts: list[dict[str, Any]] = []
    line_items: list[dict[str, str]] = []
    r_idx = 1

    for mp in mappings:
        r_idx += 1
        mid = str(mp.get("master_boq_id") or f"UNBILLED-{r_idx}")
        icode = str(mp.get("item_code") or "")
        desc = str(mp.get("description") or "")
        unit = str(mp.get("unit") or "")
        boq_q = to_decimal(mp.get("boq_quantity")) or Decimal("0")
        scale_in = to_decimal(mp.get("unit_scale_factor", "1.0"))
        scale = scale_in if scale_in is not None else Decimal("1.0")

        qto_raw, eitl_status, evidence = _measure_mapping(mp, cad, bim)
        qto_q = (qto_raw * scale).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        diff_q = (qto_q - boq_q).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

        if eitl_status == "PARTIAL_MODEL_COVERAGE" and boq_q == Decimal("0") and qto_q > Decimal("0"):
            # Even a partial model total proves the scope exists: the missing BOQ item is the bigger risk.
            var_pct = Decimal("100.00")
            status = "UNMEASURED_IN_BOQ"
            action = "URGENT RFI: Drawn/modeled scope missing from Client BOQ! (model total is a lower bound: partial quantity coverage)"
        elif eitl_status:
            var_pct = Decimal("0.0")
            status = eitl_status
            action = f"EITL: {EITL_STATUSES[eitl_status]}"
        elif boq_q == Decimal("0") and qto_q > Decimal("0"):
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
            status, action, evidence,
        ])
        for cc in (5, 6, 7):
            ws.cell(r_idx, cc).number_format = "#,##0.00"
        ws.cell(r_idx, 8).number_format = "0.0%"
        ws.cell(r_idx, 7).font = FONT_FORMULA
        ws.cell(r_idx, 8).font = FONT_FORMULA

        line_items.append({"master_boq_id": mid, "boq_qty": str(boq_q), "qto_qty": str(qto_q), "status": status,
                           "evidence": evidence})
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
                "evidence": evidence,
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
                body=f"{al['commercial_action']} | Variance: {al['variance_pct']}% | Evidence: {al['evidence']}",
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
        "eitl_items_count": sum(1 for a in variance_alerts if a["status"] in EITL_STATUSES),
        "variance_alerts": variance_alerts,
        "line_items": line_items,
        "unreadable_sources": {**cad["unreadable"], **bim["unreadable"]},
        "unit_warnings": {**cad["unit_issues"], **bim["unit_issues"]},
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
