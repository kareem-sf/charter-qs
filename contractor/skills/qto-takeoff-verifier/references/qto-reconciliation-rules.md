# CAD, BIM & Vector PDF QTO Reconciliation Rules & Engineering Notes

## 1. Supported Drawing & Model Formats (Honest Capabilities & Notes)

| Format | Native Python QTO? | How CharterQS Handles It | Important Engineering Notes |
| :--- | :--- | :--- | :--- |
| **`.dxf` (AutoCAD DXF)** | **Yes (100% Native)** | Full geometric parsing (`LINE`, `ARC`, `CIRCLE`, `ELLIPSE`, `SPLINE`, bulge `LWPOLYLINE`, `POLYLINE`, `HATCH`, nested `INSERT`/`MINSERT` blocks) via `ezdxf` + pure-stdlib ASCII DXF fallback. | Check `$INSUNITS` before applying `unit_scale_factor` (see Section 2 below). |
| **`.dwg` (AutoCAD DWG)** | **Auto-Converted -> `.dxf`** | `convert_dwg_to_dxf.py` / `qs_cad_converter.py` auto-discovers installed converters (`ODA File Converter`, `CHARTERQS_DWG_CONVERTER_CMD`, Rust `acadrust-cli` / `dwgdxf`, GNU `LibreDWG` `dwg2dxf`, optional `aspose.cad`) with content-hashed caching. | Pure-stdlib DWG binary header inspection (`AC1015`..`AC1032`) works even with zero converters installed. For R2013-R2026+ DWGs, **ODA File Converter** gives highest hatch/block fidelity; if no converter is installed, export `.dwg -> .dxf` (ASCII R2010/R2018) from AutoCAD/BricsCAD/ODA GUI. |
| **`.ifc` (OpenBIM STEP-21)** | **Yes (100% Native)** | Streams `IfcElementQuantity`, `IFCRELDEFINESBYPROPERTIES`, `IFCRELDEFINESBYTYPE`, and `IFCUNITASSIGNMENT` (`MILLI`, `CENTI`, `FOOT`, `INCH`) into normalized SI quantities (`m`, `m2`, `m3`). | Ensure the BIM author enabled **"Export base quantities"** when exporting from Revit/ArchiCAD/Tekla. |
| **Vector `.pdf` (CAD-Plotted PDF)** | **Yes (Calibrated Python)** | `PyMuPDF` (`page.get_drawings()` + `doc.get_ocgs()`) measures lengths, perimeters, closed areas (16-segment Bezier subdivision + `shapely`/Shoelace), and counts grouped by **OCG Layer** and/or **Stroke/Fill Hex Color**. | Requires explicit Engineer-confirmed `scale_denominator` OR two-point `calibration` (see Section 3). CAD block/symbol names are usually lost in PDF plots; prefer `.dxf`/`.dwg` for exact block counts. |
| **Scanned/Raster `.pdf` / Images** | **No Geometric Vector QTO** | `probe_vector_pdf_drawings` flags `vector_qto_eligible: false`; `qs-pdf` exports `300 DPI` PNG crops for Vision table/schedule reading (`verify-math`). | Never attempt vector path measurement on scanned raster drawings; request source `.dxf`/`.dwg` or confirm takeoff with the Engineer. |
| **`.rvt` (Revit) / `.nwd` / `.nwc`** | **Not Offline in Python** | Explicitly surfaced in `probe_tender_structure.py` and `audit_tender_docs.py` with actionable export guidance (never silently dropped). | Proprietary closed binary databases cannot be converted offline by open-source Python alone. Export `.rvt -> .ifc` (IFC4 + BaseQuantities) from Revit or Autodesk Platform Services (APS). |

---

## 2. DXF `$INSUNITS` & Double-Scaling Prevention

1. Always run `reconcile_qto_vs_boq.py --probe-only --dxf <file.dxf>` (or `--dwg <file.dwg>`) first and inspect `"insunits_code"`, `"insunits_name"`, `"unit_scale_to_meters"`, and `"already_normalized_to_meters"`.
2. When `"already_normalized_to_meters": true` (`insunits_code != 0`, e.g., `4 = Millimeters`, `6 = Meters`), `closed_area` and `open_linear_length` are **already normalized to meters (`m2` / `m`)**. Keep `"unit_scale_factor": "1.0"` (do NOT pass `0.001` or `1e-6`, unless you explicitly set `"use_raw_drawing_units": true`).
3. Only pass `"unit_scale_factor": "0.001"` (linear mm->m) or `"0.000001"` (area mm2->m2) when `"insunits_code": 0` (`"already_normalized_to_meters": false`, unitless CAD drawing drawn in millimeters).

---

## 3. Vector PDF Calibration & Fit-to-Page Distortion Safeguard

1. **Zero-Assumption Calibration Gate:** Title-block scale strings reported by Pass-1 `probe` (`detected_scale_candidates_advisory_only`, e.g., `1:100`) are **advisory only** and are NEVER auto-applied. The Engineer must confirm one of:
   - **Nominal Scale Mode:** `"scale_denominator": "100"` (for `1:100`, where `1 pt = 0.0254/72 * 100 m` exactly in `Decimal`), OR
   - **Two-Point Reference Calibration Mode (Recommended whenever print scale is uncertain):** `"calibration": {"measured_pt": "170.0787", "real_length": "6.0"}` measured against a known grid bay or room dimension line.
2. **Fit-to-Page Warning:** If a consultant plotted an A1 drawing using "Fit to Page" onto A3 paper, the printed title block still says `1:100` while the actual geometric scale is `~1:141.4` (causing a 2x error in area!). Always check `"sheet_size_guess"` in the Pass-1 probe (e.g., A3 sheet carrying an A1 title block) and use two-point `calibration` when mismatch is suspected.
3. **Flattened CAD PDFs (No OCG Layers):** If `"has_embedded_ocg_layers": false`, use `"source_type": "PDF_VECTOR_COLOR"` with `"stroke_color": "#RRGGBB"` from the probe's `"stroke_fill_colors_counts"`, or `"source_type": "PDF_VECTOR_LAYER"` with `"layer": "(UNLAYERED)"` + `"stroke_color"`.
4. **Page Border Exclusion:** By default `exclude_page_border_pct = 92.0` excludes giant sheet frames covering `>= 92%` of the page area from room area sums.

---

## 4. Installing Optional `.dwg -> .dxf` Converter Backends

Run `convert_dwg_to_dxf.py --detect-backends` to check what is available locally:
- **Best Fidelity (Recommended, AutoCAD R12-R2026+):** Install free **ODA File Converter** (`https://www.opendesign.com/guestfiles/oda_file_converter`) and ensure `ODAFileConverter` is on `PATH` or set `CHARTERQS_ODA_BIN=/path/to/ODAFileConverter`. On headless Linux, CharterQS automatically wraps ODA with `xvfb-run -a` (or `QT_QPA_PLATFORM=offscreen`).
- **100% FOSS CLI (`LibreDWG`):** Install `dwg2dxf` (GNU GPLv3) on `PATH` or set `CHARTERQS_DWG2DXF_BIN=/path/to/dwg2dxf`. Best on R14-R2010 DWGs; verify complex hatches/blocks on R2018+ DWGs.
- **Rust / Custom Enterprise CLI:** Install a Rust `acadrust`-based CLI (`acadrust-cli` / `dwgdxf`) on `PATH`, or configure **any** converter via `CHARTERQS_DWG_CONVERTER_CMD="my_converter {input} {output}"`.

---

## 5. Commercial Treatment (`LUMP_SUM` vs `REMEASURED`)

- `LUMP_SUM` with `QTO > BOQ` (`SIGNIFICANT_OVERRUN`) or `UNMEASURED_IN_BOQ`: urgent pre-bid RFI + lump-sum cost risk allowance.
- `REMEASURED` with `QTO > BOQ`: potential IPC remeasurement upside (log as confidential `INTERNAL_NOTE`).
- `REMEASURED` with `QTO < BOQ` (`SIGNIFICANT_UNDERRUN`): avoid loading fixed overheads/preliminaries onto over-measured BOQ items.
