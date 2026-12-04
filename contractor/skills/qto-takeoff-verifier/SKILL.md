---
name: qto-takeoff-verifier
description: Deterministic CAD DXF and BIM IFC quantity take-off extractor and Client BOQ discrepancy verifier. Use when checking drawing or 3D model quantities against Client BOQ items, hunting unmeasured scope on drawings, or evaluating lump-sum vs re-measured quantity overrun and underrun risks.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# CAD & BIM Quantity Take-Off (QTO) Verifier

Extracts exact geometric quantities from CAD drawings (`.dxf` open lines, polylines, arcs, circles, closed areas, and block counts) and BIM models (`.ifc` `IfcElementQuantity` volumes, areas, lengths, weights, and counts) and reconciles them deterministically against Client BOQ quantities.

## Constitutional Gate (Zero Assumptions)

Read `references/qto-reconciliation-rules.md` before interpreting variances:
1. Confirm the contract measurement basis (`REMEASURED` vs `LUMP_SUM`) and drawing unit scale factor (e.g. `mm` `0.001` vs `m` `1.0`) with the Engineer via a single EITL question if not explicitly stated in the contract.
2. Never invent layer-to-BOQ mappings; inspect layers/classes via `probe_tender_structure.py` first and confirm ambiguous layer roles with the Engineer.

## Workflow

1. Inspect CAD layers, blocks, and IFC quantity sets using `TenderGraphDB` or `probe_tender_structure.py`.
2. Prepare the confirmed mapping JSON (`contract_type`, `tolerance_pct`, `dxf_files`, `ifc_files`, `mappings`).
3. Run `scripts/reconcile_qto_vs_boq.py --config-json <qto.json> --out QTO_vs_BOQ_Reconciliation.xlsx --db .tender/tender_graph.db`.
4. Review flagged `SIGNIFICANT_OVERRUN`, `SIGNIFICANT_UNDERRUN`, and `UNMEASURED_IN_BOQ` items and route Client clarifications to `tender-rfi-hunter`.
