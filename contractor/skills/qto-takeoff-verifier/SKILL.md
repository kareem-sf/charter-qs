---
name: qto-takeoff-verifier
description: "Deterministic CAD DXF, AutoCAD floor plans, and BIM IFC geometric quantity take-off (QTO) extractor and Client BOQ discrepancy verifier. Measure polylines, pipe lengths, room closed areas, arcs, block counts, and 3D model volumes, then reconcile drawing or model quantities against contract bill quantities to catch unmeasured scope and lump-sum overrun or underrun variances. حصر الكميات الهندسي من لوحات الأوتوكاد والمخططات ونماذج البيم ومطابقة الكميات مع المقايسة. تقيس المساحات والأطوال والأحجام وتكشف فروقات الحصر والبنود غير المدرجة ومخاطر المقطوعية مقابل إعادة القياس."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# CAD & BIM Quantity Take-Off (QTO) Verifier (حصر الكميات الهندسي ومطابقة المقايسة)

Extracts exact geometric quantities from CAD drawings (`.dxf` open lines, polylines, arcs, circles, closed areas, and block counts) and BIM models (`.ifc` `IfcElementQuantity` volumes, areas, lengths, weights, and counts) and reconciles them deterministically against Client BOQ quantities.

## Constitutional Gate (Zero Assumptions)

Read `references/qto-reconciliation-rules.md` before interpreting variances:
1. Confirm the contract measurement basis (`REMEASURED` vs `LUMP_SUM`) with the Engineer via a single EITL question if it is not stated in the contract.
2. Units are never guessed. DXF quantities are converted to metres from the drawing's own `$INSUNITS`; IFC quantities to SI from the model's own `IfcUnitAssignment`. If the probe reports a unitless drawing or a unit plausibility warning, ask the Engineer and pass the answer as `confirmed_insunits` on that DXF entry. `unit_scale_factor` only converts the measured SI quantity into the BOQ unit (e.g. m3 to tonnes); never use it to fix drawing units.
3. Every EITL status (`NO_MODEL_SOURCE`, `NOT_MEASURABLE`, `PARTIAL_MODEL_COVERAGE`, `AMBIGUOUS_QUANTITY_SET`, `UNIT_CHECK_REQUIRED`, `POSSIBLE_EXPLODED_BLOCK`, `UNREADABLE_SOURCE`) means the model cannot answer the item yet: ask the Engineer one question at a time; never report it as a variance.
4. Never invent layer-to-BOQ mappings; inspect layers/classes via `probe_tender_structure.py` first and confirm ambiguous layer roles with the Engineer.

## Workflow

1. Inspect CAD layers, blocks, and IFC quantity sets using `TenderGraphDB` or `probe_tender_structure.py`.
2. Prepare the confirmed mapping JSON (`contract_type`, `tolerance_pct`, `dxf_files`, `ifc_files`, `mappings`).
3. Run `scripts/reconcile_qto_vs_boq.py --config-json <qto.json> --out QTO_vs_BOQ_Reconciliation.xlsx --db .tender/tender_graph.db`.
4. Review flagged `SIGNIFICANT_OVERRUN`, `SIGNIFICANT_UNDERRUN`, and `UNMEASURED_IN_BOQ` items and route Client clarifications to `tender-rfi-hunter`.
