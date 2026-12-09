# Tender PDF Triage, PDF-Only BOQ Parsing, Vector CAD Drawings & Vision Math Verification

1. Run `probe` or `triage` first on every PDF; read `VECTOR_TEXT` pages directly without wasting Vision tokens.
2. Open ONLY `scanned_crops_for_llm_vision` PNGs (`300 DPI`) with the host Vision tool.
3. For PDF-only Schedules of Quantities, synthesize a 0-based `PDFBOQSchemaContract` (`references/schema-contract-spec.md`) and run `parse-boq`, inspecting `pricing_ready` and `unverified_qty_rows`.
4. After visually transcribing any numeric quote/table, run `verify-math` immediately -- exit code `3` catches any misread digit or supplier arithmetic error.
5. **Calibrated Vector PDF Drawing QTO:** When a PDF contains CAD-plotted vector drawings (floor plans, MEP layouts, structural slabs), run `convert_dwg_to_dxf.py --probe-pdf "<drawing.pdf>"` to inspect ISO/ANSI sheet size, embedded OCG layers, stroke colors, and advisory scale text. Always confirm `scale_denominator` or two-point `calibration` (`measured_pt` vs `real_length` to guard against Fit-to-Page print scaling) with the Engineer before running `--measure-pdf` or `qto-takeoff-verifier`. Scanned raster PDFs (`vector_qto_eligible: false`) are never eligible for vector geometry takeoff.
