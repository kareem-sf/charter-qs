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
2. Units are never guessed. DXF quantities are converted to metres from the drawing's own `$INSUNITS`; IFC quantities are converted to SI from the model's own `IfcUnitAssignment`. If the probe reports a unitless drawing (R12 files have no `$INSUNITS`) or a unit plausibility warning (e.g. metre geometry tagged as inches, millimetre values declared as metres), ask the Engineer and pass the answer as `confirmed_insunits` on that DXF entry. `unit_scale_factor` is only for converting the measured SI quantity into the BOQ unit (for example m3 to tonnes); never use it to fix drawing units.
3. Never invent layer-to-BOQ mappings; inspect layers, hatches, blocks, IFC classes and quantity sets via `probe_tender_structure.py` first and confirm ambiguous roles with the Engineer.

## Workflow

1. Run `probe_tender_structure.py` on the drawings and models. Read `layer_qto_preview`, `extents`, `unit_plausibility_warnings`, `unmeasured_entities`, `unexploded_inserts` and `blocks_defined_not_inserted` for DXF, and `project_units`, `quantity_sets_by_class`, `ambiguous_quantity_names` and `classes_without_any_quantity_set` for IFC.
2. Prepare the confirmed mapping JSON (`contract_type`, `tolerance_pct`, `dxf_files`, `ifc_files`, `mappings`):
   - `dxf_files`: paths, or `{"path": ..., "confirmed_insunits": 6}` when the Engineer confirmed the unit.
   - `CAD_LAYER`: `layer` (one name or a list) and `metric` (`open_linear_length`, `closed_area`, `closed_perimeter`, `hatch_area`, `block_count`, `entity_count`).
   - `CAD_BLOCK`: `block_name` (one name or a list).
   - `IFC_QUANTITY`: `ifc_class` (one class or a list, e.g. `IfcWall` + `IfcWallStandardCase`) and `quantity_name` (`COUNT`, `NetVolume`, or set-qualified `BaseQuantities.NetVolume` when the name is ambiguous).
3. Run `scripts/reconcile_qto_vs_boq.py --config-json <qto.json> --out QTO_vs_BOQ_Reconciliation.xlsx --db .tender/tender_graph.db`.
4. Review `SIGNIFICANT_OVERRUN`, `SIGNIFICANT_UNDERRUN` and `UNMEASURED_IN_BOQ` items and route Client clarifications to `tender-rfi-hunter`.
5. Every EITL status (`NO_MODEL_SOURCE`, `NOT_MEASURABLE`, `PARTIAL_MODEL_COVERAGE`, `AMBIGUOUS_QUANTITY_SET`, `UNIT_CHECK_REQUIRED`, `POSSIBLE_EXPLODED_BLOCK`, `UNREADABLE_SOURCE`) means the model cannot answer the item yet: ask the Engineer one question at a time; never report it as a quantity variance.
