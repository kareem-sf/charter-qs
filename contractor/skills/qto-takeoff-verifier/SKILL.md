---
name: qto-takeoff-verifier
description: Deterministic CAD DXF, AutoCAD floor plans, and BIM IFC geometric quantity take-off (QTO) extractor and Client BOQ discrepancy verifier. Measure polylines, pipe lengths, room closed areas, arcs, block counts, and 3D model volumes, then reconcile drawing or model quantities against contract bill quantities to catch unmeasured scope and lump-sum overrun or underrun variances. حصر الكميات الهندسي من لوحات الأوتوكاد والمخططات ونماذج البيم ومطابقة الكميات مع المقايسة. تقيس المساحات والأطوال والأحجام وتكشف فروقات الحصر والبنود غير المدرجة ومخاطر المقطوعية مقابل إعادة القياس.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Antigravity, Claude Code/Cowork/Web, ChatGPT/Codex, Gemini CLI/Web, Cursor, Windsurf, Copilot, and OpenCode (Python 3.11+; Web Sandbox fallback via web/charterqs_web_kernel.py).
metadata:
  author: Kareem Safwat
  version: 0.0.1
  domain: quantity-surveying
  role: contractor
---

# CAD & BIM Quantity Take-Off (QTO) Verifier (حصر الكميات الهندسي ومطابقة المقايسة)

Extracts deterministic geometric quantities from CAD `.dxf` drawings (`LINE`, `ARC`, `CIRCLE`, `ELLIPSE`, `SPLINE`, open/closed `LWPOLYLINE` with bulge arcs, `POLYLINE`, `HATCH`, and nested `INSERT`/`MINSERT` blocks), AutoCAD `.dwg` drawings (via automatic multi-backend `.dwg -> .dxf` conversion), BIM `.ifc` models (`IfcElementQuantity` + property/type sets), and calibrated Vector `.pdf` CAD drawings (via PyMuPDF OCG layers, stroke colors, 16-segment Bezier subdivision, and exact `Decimal` scaling), then reconciles them against Client BOQ quantities.

## Harness Path & Runner Resolution

- Resolve `<SKILL_DIR>` to the directory containing this `SKILL.md` (never assume the current working directory is `<SKILL_DIR>`).
- Resolve `<WORK_DIR>` to the user's active project/tender workspace and keep transient probes, schemas, and `.tender/tender_graph.db` inside `<WORK_DIR>/.tender/`.
- Resolve `<PY>` to `uv run --no-project python` when `uv` is on `PATH`, otherwise `python3` (or `python` on Windows). In air-gapped Web Code Interpreters without the full repo, run `python3 charterqs.pyz` or `python3 web/charterqs_web_kernel.py`.
- Respond in the Engineer's native language (wrapping Arabic or mixed Arabic/English output in `<div dir="auto">` with Arabic-leading lines). Ask **one EITL question per turn** using the harness question tool when available or plain `A / B / C` options.

## Steps

1. **Optional Standalone DWG -> DXF Conversion or Backend Check (`convert_dwg_to_dxf.py`):**
   Use anytime a tender supplies AutoCAD `.dwg` files (reusable across QTO, Tender Graph, and Brief workflows):
   ```bash
   <PY> "<SKILL_DIR>/scripts/convert_dwg_to_dxf.py" --detect-backends
   <PY> "<SKILL_DIR>/scripts/convert_dwg_to_dxf.py" --input "<drawings_folder_or_file.dwg>" --out-dir "<WORK_DIR>/.tender/converted_dxf" --probe-dxf
   ```
   Supported auto-discovered `.dwg -> .dxf` backends (in priority order): `ODA File Converter` (`ODAFileConverter` / `CHARTERQS_ODA_BIN`, highest R12-R2026+ fidelity), custom CLI (`CHARTERQS_DWG_CONVERTER_CMD`), Rust `acadrust-cli` / `dwgdxf`, GNU `LibreDWG` (`dwg2dxf`), and optional Python `aspose.cad`.

2. **Pass 1 - Probe CAD (`.dxf`/`.dwg`), BIM (`.ifc`) & Vector `.pdf` Drawings:**
   Read `references/qto-reconciliation-rules.md` for all format caveats, `$INSUNITS` rules, and Fit-to-Page calibration warnings:
   ```bash
   <PY> "<SKILL_DIR>/scripts/reconcile_qto_vs_boq.py" --probe-only --dxf "<drawing.dxf>" --dwg "<drawing.dwg>" --ifc "<model.ifc>" --pdf "<plan_vector.pdf>"
   ```
   Confirm `contract_type` (`LUMP_SUM` vs `REMEASURED`), `tolerance_pct`, vector PDF scale or two-point calibration (never auto-apply title-block scales!), and any ambiguous layer-to-BOQ mapping with the Engineer via one EITL question.

3. **Pass 2 - Reconcile QTO Against Client BOQ (`reconcile_qto_vs_boq.py`):**
   Save `<WORK_DIR>/.tender/qto_config.json` (remember: keep `"unit_scale_factor": "1.0"` whenever DXF `"already_normalized_to_meters"` is `true`!):
   ```json
   {
     "contract_type": "LUMP_SUM",
     "tolerance_pct": "5.0",
     "dxf_files": ["<WORK_DIR>/A-101.dxf"],
     "dwg_files": ["<WORK_DIR>/M-201.dwg"],
     "ifc_files": ["<WORK_DIR>/Model.ifc"],
     "pdf_files": [
       {
         "file": "<WORK_DIR>/S-101_Vector.pdf",
         "pages": [1],
         "scale_denominator": "100",
         "target_unit": "m"
       }
     ],
     "mappings": [
       {
         "master_boq_id": "BOQ-BILL_01_ARCHITECTURAL-R0004",
         "item_code": "01.01",
         "description": "600x600mm acoustic ceiling tiles",
         "unit": "m2",
         "boq_quantity": "120.00",
         "source_type": "CAD_LAYER",
         "layer": "A-CLNG",
         "metric": "closed_area",
         "unit_scale_factor": "1.0"
       },
       {
         "master_boq_id": "BOQ-BILL_02_STRUCTURAL-R0009",
         "item_code": "02.04",
         "description": "RC Slab area from calibrated Vector PDF",
         "unit": "m2",
         "boq_quantity": "450.00",
         "source_type": "PDF_VECTOR_LAYER",
         "layer": "S-SLAB",
         "metric": "closed_area"
       }
     ]
   }
   ```
   Supported `source_type` values: `CAD_LAYER` (`layer` + `metric`: `closed_area`, `open_linear_length`, `closed_perimeter`), `CAD_BLOCK` (`block_name`), `IFC_QUANTITY` (`ifc_class` / `global_id` / `name` + `quantity_name`), `PDF_VECTOR_LAYER` (`layer` + optional `stroke_color` / `page` + `metric`: `closed_area`, `open_linear_length`, `closed_perimeter`, `total_length`, `rect_count`, `entity_count`), and `PDF_VECTOR_COLOR` (`stroke_color` hex `#RRGGBB` + `metric`, ideal for flattened CAD PDFs without OCG layers). Shorthands `DXF_AREA`, `DXF_LENGTH`, `DXF_PERIMETER`, `DXF_BLOCK_COUNT`, `IFC_QTY`, `PDF_AREA`, `PDF_LENGTH`, `PDF_PERIMETER`, `PDF_TOTAL_LENGTH`, `PDF_COUNT` are also accepted.
   Run:
   ```bash
   <PY> "<SKILL_DIR>/scripts/reconcile_qto_vs_boq.py" --config-json "<WORK_DIR>/.tender/qto_config.json" --out "<WORK_DIR>/QTO_vs_BOQ_Reconciliation.xlsx" --db "<WORK_DIR>/.tender/tender_graph.db"
   ```

## Gotchas

- **Zero-Assumption Vector PDF Calibration:** `pdf_files` exits `3` (`[CALIBRATION_REQUIRED]`) unless the Engineer explicitly confirms `scale_denominator` (e.g. `"100"` for `1:100`) OR two-point `calibration: {"measured_pt": "...", "real_length": "..."}`. Always warn the Engineer about "Fit-to-Page" print-scale distortion (e.g. A1 shrunk onto A3) and prefer two-point calibration against a known grid dimension when unsure.
- **Scanned/Raster PDFs & Proprietary BIM (`.rvt`/`.nwd`):** Scanned PDFs (`vector_qto_eligible: false`) cannot be measured geometrically via vector paths; `.rvt` / `.nwd` models cannot be converted offline by open-source Python alone and must be exported to `.ifc` (with "Export base quantities" enabled) from Revit or via Autodesk APS.
- **Missing Sources & Double-Scaling:** Non-existent mapped layers/blocks/IFC/PDF keys are flagged `MISSING_QTO_SOURCE` (never silently reported as `0.00` valid takeoff). Check `missing_qto_sources`, `double_scale_warnings`, `dwg_conversions`, and `pdf_vector_summaries` in JSON output.
