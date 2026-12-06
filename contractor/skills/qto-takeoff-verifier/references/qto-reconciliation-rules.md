# CAD & BIM QTO vs. Client BOQ Reconciliation Rules

## Commercial Treatment by Contract Type

1. **Re-Measured Contract (FIDIC Red Book / Unit-Price):**
   - **QTO > Client BOQ (Under-measured in BOQ):** Potential quantity overrun during IPC measurement; avoid underpricing fixed preliminaries inside the rate, or price strategically if Engineer confirms scope certainty.
   - **QTO < Client BOQ (Over-measured in BOQ):** Fixed unit-rate overhead embedded in this item may not be fully recovered when actual site quantities measure lower.
2. **Lump-Sum Contract (FIDIC Yellow/Silver Book / Fixed-Price):**
   - **QTO > Client BOQ (Under-measured in BOQ):** High commercial loss risk if Drawings/Specs take precedence over BOQ quantities. Must raise urgent Client RFI before submission or include missing quantity cost per Engineer instruction.
   - **Unmeasured Scope on Drawings/BIM (`UNMEASURED_IN_BOQ`):** Immediate RFI + Risk Register entry.

## Units (read before confirming any drawing unit)

- Units are never guessed and never rescaled by hand. DXF quantities are converted to metres from the drawing's own `$INSUNITS`; IFC quantities are converted to SI from the model's own `IfcUnitAssignment`. The "drawing unit scale factor" the Engineer confirms is therefore NOT entered as `unit_scale_factor` (that would scale twice).
- If the probe reports a unitless drawing (R12 files have no `$INSUNITS`) or a `unit_plausibility_warnings` entry (e.g. metre geometry tagged as inches), ask the Engineer for the real unit and pass it as `{"path": ..., "confirmed_insunits": <code>}` in `dxf_files` (4 = mm, 5 = cm, 6 = m, 1 = in, 2 = ft).
- `unit_scale_factor` on a mapping only converts the measured SI quantity into the BOQ unit (for example m3 of steel to tonnes).

## Mapping Contract

- `CAD_LAYER`: `layer` (one name or a list) and `metric` (`open_linear_length`, `closed_area`, `closed_perimeter`, `hatch_area`, `block_count`, `entity_count`).
- `CAD_BLOCK`: `block_name` (one name or a list).
- `IFC_QUANTITY`: `ifc_class` (one class or a list, e.g. `IfcWall` + `IfcWallStandardCase`) and `quantity_name` (`COUNT`, `NetVolume`, or set-qualified `BaseQuantities.NetVolume` when the name is ambiguous).
- Before mapping, read the probe's DXF `layer_qto_preview`, `extents`, `unexploded_inserts`, `blocks_defined_not_inserted` and IFC `quantity_sets_by_class`, `ambiguous_quantity_names`, `classes_without_any_quantity_set`.
- The output JSON lists every row in `line_items` with its measurement evidence; the workbook carries the same text in the `Measurement Evidence` column.

## Measurement Basis

- DXF: `open_linear_length` sums LINE, ARC, open LWPOLYLINE / POLYLINE (2D with bulges, 3D), partial ELLIPSE and open SPLINE. `closed_area` / `closed_perimeter` sum closed LWPOLYLINE / POLYLINE, CIRCLE, full ELLIPSE and closed SPLINE. `hatch_area` is the net HATCH area under the even-odd rule (holes subtracted, islands added back) and is kept separate so a hatched room is never counted twice. Blocks (INSERT and MINSERT arrays) are exploded with layer `0` inheriting the insert layer. DIMENSION, TEXT and other annotation is excluded.
- IFC: `IfcElementQuantity` values (occurrence sets override type-level sets of the same name) converted to SI with the model's own units.

## EITL Statuses (not variances)

| Status | Meaning | Engineer question |
| --- | --- | --- |
| `NO_MODEL_SOURCE` | Mapped layer, block or IFC class is absent | Is the mapping right, or is the scope missing from the model? |
| `NOT_MEASURABLE` | IFC class present but carries no such quantity (geometry-only export) | Re-export with base quantities, or measure manually? |
| `PARTIAL_MODEL_COVERAGE` | Only some elements carry the quantity | Request complete quantity sets, or accept the subset? |
| `AMBIGUOUS_QUANTITY_SET` | Same quantity name, different values in different sets | Which quantity set governs? |
| `UNIT_CHECK_REQUIRED` | Unitless drawing or physically implausible unit | What is the drawing / model unit? |
| `POSSIBLE_EXPLODED_BLOCK` | Block defined but never inserted | Count manually, or request the un-exploded drawing? |
| `UNREADABLE_SOURCE` | File could not be read even in recover mode | Request a clean re-export. |

When the BOQ quantity is zero and the model shows scope, `UNMEASURED_IN_BOQ` is raised even if coverage is partial (the model total is then a lower bound).
