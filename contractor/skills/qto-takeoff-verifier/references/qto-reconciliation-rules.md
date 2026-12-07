# CAD & BIM QTO vs. Client BOQ Reconciliation Rules

## Commercial Treatment by Contract Type

1. **Re-Measured Contract (FIDIC Red Book / Unit-Price):**
   - **QTO > Client BOQ (Under-measured in BOQ):** Potential quantity overrun during IPC measurement; avoid underpricing fixed preliminaries inside the rate, or price strategically if Engineer confirms scope certainty.
   - **QTO < Client BOQ (Over-measured in BOQ):** Fixed unit-rate overhead embedded in this item may not be fully recovered when actual site quantities measure lower.
2. **Lump-Sum Contract (FIDIC Yellow/Silver Book / Fixed-Price):**
   - **QTO > Client BOQ (Under-measured in BOQ):** High commercial loss risk if Drawings/Specs take precedence over BOQ quantities. Must raise urgent Client RFI before submission or include missing quantity cost per Engineer instruction.
   - **Unmeasured Scope on Drawings/BIM (`UNMEASURED_IN_BOQ`):** Immediate RFI + Risk Register entry.

## Units (read before confirming any drawing unit)

- Units are never guessed and never rescaled by hand. DXF quantities are converted to metres from the drawing's own `$INSUNITS`; IFC quantities are converted to SI from the model's own `IfcUnitAssignment`.
- A drawing with no stated unit (R12 files have no `$INSUNITS`) has no metric quantities: the probe shows `raw_*` values in drawing units and the reconciler asks for `{"path": ..., "confirmed_insunits": {"value": <code>, "source": {...}}}` in `dxf_files` (4 = mm, 5 = cm, 6 = m, 1 = in, 2 = ft). A stated unit can also be overridden this way, with a cited reason.
- An IFC whose `IfcUnitAssignment` omits a unit type that a mapped quantity uses is asked as `{"path": ..., "confirmed_unit_scale_to_si": {"LENGTHUNIT": {"value": "0.001", "source": {...}}}}`. The type is never read as scale 1.
- `unit_scale_factor` on a mapping only converts the measured SI quantity into the BOQ unit (for example m3 of steel to tonnes). It is required as a Fact whenever the BOQ unit is not the measured SI unit itself.
- Plausibility envelopes (`plausibility_envelopes.dxf_extent_m`, `plausibility_envelopes.ifc_median_length_m`) are optional Facts. They only add a unit question to the affected rows.

## Config Contract

```json
{"contract_type": {"value": "LUMP_SUM", "source": {...}},
 "tolerance_pct": {"value": "<cited or confirmed>", "source": {...}},
 "dxf_files": ["plan.dxf", {"path": "old_r12.dxf", "confirmed_insunits": {"value": 6, "source": {...}}}],
 "ifc_files": ["model.ifc"],
 "mappings": [{"master_boq_id": "BOQ:03.10", "item_code": "03.10", "description": "...", "unit": "m2",
               "boq_quantity": {"value": "300", "source": {"type": "document", "file": "BOQ.xlsx", "locator": "Bill 3, row 41"}},
               "mapping_source": {"type": "engineer", "question": "...", "answer": "...", "confirmed_at": "..."},
               "source_type": "CAD_LAYER", "layer": "S-SLAB", "metric": "closed_area"}]}
```

## Mapping Contract

- `CAD_LAYER`: `layer` (one name or a list) and `metric` (`open_linear_length`, `closed_area`, `closed_perimeter`, `hatch_area`, `block_count`, `entity_count`).
- `CAD_BLOCK`: `block_name` (one name or a list).
- `IFC_QUANTITY`: `ifc_class` (one class or a list, e.g. `IfcWall` + `IfcWallStandardCase`) and `quantity_name` (`COUNT`, `NetVolume`, or set-qualified `BaseQuantities.NetVolume`). An ambiguous bare name is asked as `quantity_set`.
- The output JSON lists every row in `line_items` with its measurement evidence, unit basis and unit questions; the workbook carries the same text and a `Provenance` sheet.

## Measurement Basis

- DXF: `open_linear_length` sums LINE, ARC, open LWPOLYLINE / POLYLINE (2D with bulges, 3D), partial ELLIPSE and open SPLINE. `closed_area` / `closed_perimeter` sum closed LWPOLYLINE / POLYLINE, CIRCLE, full ELLIPSE and closed SPLINE. `hatch_area` is the net HATCH area under the even-odd rule (holes subtracted, islands added back) and is kept separate so a hatched room is never counted twice. Blocks (INSERT and MINSERT arrays) are exploded with layer `0` inheriting the insert layer. DIMENSION, TEXT and other annotation is excluded.
- IFC: `IfcElementQuantity` values (occurrence sets override type-level sets of the same name) converted to SI with the model's own units.

## EITL Statuses (not variances; the measured quantity is left blank)

| Status | Meaning | Engineer question |
| --- | --- | --- |
| `NO_MODEL_SOURCE` | Mapped layer, block or IFC class is absent | Is the mapping right, or is the scope missing from the model? |
| `NOT_MEASURABLE` | IFC class present but carries no such quantity (geometry-only export) | Re-export with base quantities, or measure manually? |
| `PARTIAL_MODEL_COVERAGE` | Only some elements carry the quantity | Request complete quantity sets, or accept the subset? |
| `POSSIBLE_EXPLODED_BLOCK` | Block defined but never inserted | Count manually, or request the un-exploded drawing? |
| `UNREADABLE_SOURCE` | File could not be read even in recover mode | Request a clean re-export. |

When the BOQ quantity is zero and the model shows scope, `UNMEASURED_IN_BOQ` is raised even if coverage is partial (the model total is then a lower bound).
