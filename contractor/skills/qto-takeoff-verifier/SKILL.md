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

## Strict Rule (no default, no guess, no probability)

Every value that changes a quantity, a variance or a status is a Fact: cited from a document
(`{"value", "source": {"type": "document", "file", "locator"}}`) or confirmed by the Engineer
(`{"type": "engineer", "question", "answer", "confirmed_at"}`). The script reads them through `qs_eitl.FactBook`;
a missing Fact exits `3` with a `NEEDS_ENGINEER` envelope. Ask its `ask_now` question only (one per turn, in the
Engineer's language), record the answer as an engineer-sourced Fact, and re-run. Search the tender documents first:
never ask what the documents already state.

## Facts the reconciler needs

Read `references/qto-reconciliation-rules.md` for the full config contract.
1. `contract_type` (`REMEASURED` | `LUMP_SUM`, cite the contract clause) and `tolerance_pct` (the variance limit;
   cite the procedure or ask). Neither has a default. Questions are ranked by impact: document conflicts, then the
   drawing / model unit and BOQ unit conversions, then BOQ quantities and the tolerance. `contract_type` is asked
   only when a measured variance exceeds the tolerance (it changes nothing otherwise).
2. Per mapping: `mapping_source` (who confirmed that this layer / block / IFC class measures this BOQ item),
   `boq_quantity` (cite the BOQ file, sheet and row; `0` only when the Engineer confirms the item is not billed)
   and `unit_scale_factor` unless the BOQ unit is the measured SI unit itself (m, m2, m3, kg, nr).
   `source_type`, `layer` / `metric`, `block_name`, `ifc_class` / `quantity_name` are required (no defaults).
3. A DXF with no stated unit (`$INSUNITS` 0, absent or unknown) needs `confirmed_insunits`. An IFC whose
   `IfcUnitAssignment` omits a unit type that a mapped quantity uses needs `confirmed_unit_scale_to_si.<TYPE>`.
4. A quantity name that has different values in several quantity sets needs `quantity_set`; the envelope lists the
   candidate sets with their totals.
5. `ifc_files[].length_unit_check`: when the declared length unit contradicts the model's own magnitudes (storey
   heights, extrusion depths, length quantities) the run stops with `UNIT_CHECK_REQUIRED` and the evidence; answer
   `DECLARED` or the true scale to metres (never applied silently). The options are only definitional units (SI prefixes
   of the metre, international inch / foot / yard / mile) or a unit a document states (a length unit defined in the
   IFC, or `ifc_files[].documented_length_units` you cite); any other scale needs the Engineer as source.
   `ifc_files[].type_occurrence_resolution.<CLASS>.<SET.NAME>` (`OCCURRENCE` | `TYPE`): a quantity whose element value
   and type value differ is a `DOCUMENT_CONFLICT`, not summed until decided; the options carry the total under each
   reading and the probe inventory keeps it (`conflicted_quantities`). `mappings[].drawing_check`: when a mapped layer /
   block has duplicated closed outlines, unclosed outlines, hatches with an open boundary or crossing loops, or exploded
   block copies, the envelope offers each cited reading with its quantity (for example `INSERTS_ONLY` vs
   `INSERTS_AND_EXPLODED_COPIES`). Open outlines are listed with their actual end gap: each distinct gap is a reading
   (`CLOSE_OUTLINES_WITH_GAP_UP_TO:<gap>`), or cite / confirm `outline_closing_tolerance` (drawing units). A hatch
   boundary that stores several loops is measured loop by loop; holes follow the hatch style the file states.
   Pending questions come with a `PROVISIONAL_RESULT` (every line the files already measure) in `findings_so_far`.
6. Optional `plausibility_envelopes` (`dxf_extent_m`, `ifc_median_length_m`, each `[min, max]` in metres) are Facts
   too. Without them no plausibility judgement is made. With them, a file outside the envelope only gets a unit
   question in the output; its quantities are never changed or blocked.

## Workflow

1. Run `probe_tender_structure.py` and read the DXF `layer_qto_preview` (with raw drawing-unit values), `extents`,
   `unexploded_inserts`, `blocks_defined_not_inserted`, `drawing_checks` (duplicate / unclosed outlines, open hatch
   boundaries, exploded block copies, blocks on unexpected layers) and the IFC `unit_check`, `type_occurrence_conflicts`, `quantity_sets_by_class`,
   `ambiguous_quantity_names`, `missing_unit_types`, `classes_without_any_quantity_set`.
2. Propose each layer / class to BOQ item binding to the Engineer (or cite where a document defines it); never invent
   one.
3. Write the config JSON with the Facts above and run
   `scripts/reconcile_qto_vs_boq.py --config-json <qto.json> --out QTO_vs_BOQ_Reconciliation.xlsx --db .tender/tender_graph.db`.
4. On exit `3`, ask `ask_now`, add the Fact and re-run. On exit `0`, review `SIGNIFICANT_OVERRUN`,
   `SIGNIFICANT_UNDERRUN` and `UNMEASURED_IN_BOQ` rows and any `unit_questions`, and route Client clarifications to
   `tender-rfi-hunter`. The workbook has a `Provenance` sheet listing every Fact used.

## Gotchas

- EITL statuses (`NO_MODEL_SOURCE`, `NOT_MEASURABLE`, `PARTIAL_MODEL_COVERAGE`, `POSSIBLE_EXPLODED_BLOCK`,
  `UNREADABLE_SOURCE`) are not variances: the measured quantity is blank, never a fabricated `0`.
- Quantities and percentages are exact `Decimal`s; nothing is rounded. The workbook only formats them for display.
- `unit_scale_factor` converts the measured SI quantity into the BOQ unit. Never use it to fix a drawing unit.
