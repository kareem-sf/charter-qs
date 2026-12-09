---
name: qs-pdf
description: Construction and Quantity Surveying specialized PDF engine for triaging large multi-hundred-page tender PDFs, extracting ruled schedules and tables, splitting or merging specs and contracts, exporting 300-DPI scanned image PDF page PNG crops for Vision reading, and running Post-Vision Decimal OCR math verification on transcribed supplier quote tables. محرك فحص وقراءة ملفات بي دي إف الضخمة واستخراج الجداول وفرز الصفحات الممسوحة ضوئياً. يصدّر صوراً عالية الدقة للقراءة البصرية ويتحقق حسابياً من أرقام عروض الأسعار المصورة بعد التفريغ.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Antigravity, Claude Code/Cowork/Web, ChatGPT/Codex, Gemini CLI/Web, Cursor, Windsurf, Copilot, and OpenCode (Python 3.11+; Web Sandbox fallback via web/charterqs_web_kernel.py).
metadata:
  author: Kareem Safwat
  version: 0.0.1
  domain: quantity-surveying
  role: contractor
  shared_roles: contractor,consultant,subcontractor,client
---

# Construction PDF, Schedule & Vision-Verification Engine (محرك فحص ملفات بي دي إف والصفحات المصورة)

Streams 700+ page mixed vector/scanned tender PDFs (with automatic `pymupdf` -> `pypdf` -> `pdfplumber` -> `pdftotext`/`pdftoppm` fallback), parses PDF-only Schedules of Quantities via 0-based schema binding, exports `300 DPI` crops for scanned pages, and runs deterministic `Decimal` OCR math verification.

## Harness Path & Runner Resolution

- Resolve `<SKILL_DIR>` to the directory containing this `SKILL.md` (never assume the current working directory is `<SKILL_DIR>`).
- Resolve `<WORK_DIR>` to the user's active project/tender workspace and keep transient probes, schemas, and `.tender/tender_graph.db` inside `<WORK_DIR>/.tender/`.
- Resolve `<PY>` to `uv run --no-project python` when `uv` is on `PATH`, otherwise `python3` (or `python` on Windows). In air-gapped Web Code Interpreters without the full repo, run `python3 charterqs.pyz` or `python3 web/charterqs_web_kernel.py`.
- Respond in the Engineer's native language (wrapping Arabic or mixed Arabic/English output in `<div dir="auto">` with Arabic-leading lines). Ask **one EITL question per turn** using the harness question tool when available or plain `A / B / C` options.

## Steps

Read `references/tender-pdf-workflows.md`:

1. **Structural PDF Probe or Full Page Triage & 300-DPI Crop Export:**
   ```bash
   <PY> "<SKILL_DIR>/scripts/pdf_triage_and_crop.py" probe --pdf "<document.pdf>"
   <PY> "<SKILL_DIR>/scripts/pdf_triage_and_crop.py" triage --pdf "<document.pdf>" --crops-dir "<WORK_DIR>/.tender/crops" --dpi 300 --extract-tables
   ```

2. **Schema-Bound PDF BOQ Extraction & Clean Excel BOQ Export (For PDF-Only Schedules of Quantities):**
   ```bash
   <PY> "<SKILL_DIR>/scripts/pdf_triage_and_crop.py" parse-boq --pdf "<SOQ.pdf>" --schema-json "<WORK_DIR>/.tender/pdf_boq_schema.json"
   <PY> "<SKILL_DIR>/scripts/export_pdf_boq_to_xlsx.py" --pdf "<SOQ.pdf>" --schema-json "<WORK_DIR>/.tender/pdf_boq_schema.json" --out "<WORK_DIR>/Clean_BOQ_From_PDF.xlsx"
   ```
   When broken PDF Type0 `ToUnicode` CMaps are detected, CharterQS automatically repairs them in memory from embedded TrueType `FontFile2` `cmap`/`post` tables, stores the clean repaired text as primary descriptions, and preserves the original text in `unrepaired_raw_description` (and in the Excel `Font_Repair_Audit` tab). For PDFs whose broken fonts lack embedded `FontFile2` tables, check `font_repair_summary.corrupted_pages_after_repair`, inspect the exported `300 DPI` Vision crops, and pass `--ocr-repair-json <overrides.json>` to inject verified Vision/OCR corrections while preserving raw provenance.

3. **Mandatory Post-Vision Decimal Math Trap (`verify-math`):**
   Save transcribed scanned quote rows to `<WORK_DIR>/.tender/ocr_quote.json`:
   ```json
   {
     "currency": "SAR",
     "tolerance": "0.05",
     "printed_subtotal": "11400.00",
     "printed_vat": "1710.00",
     "printed_grand_total": "13110.00",
     "items": [
       { "description": "Item 01.01 Acoustic Ceiling", "quantity": "120", "unit_rate": "95.00", "amount": "11400.00" }
     ]
   }
   ```
   Execute:
   ```bash
   <PY> "<SKILL_DIR>/scripts/pdf_triage_and_crop.py" verify-math --json-file "<WORK_DIR>/.tender/ocr_quote.json"
   ```

## Gotchas

- `verify-math` fails closed (`exit 3`) on empty items, missing qty/rate, multi-line concatenated numbers, unparseable totals, or extension/total mismatches. Never guess blurred digits; confirm with the Engineer via EITL.
- **Vector PDF CAD Drawings vs. Scanned PDFs:** For CAD-plotted vector `.pdf` drawings needing geometric length/area takeoff (OCG layers or stroke colors with Engineer-confirmed scale or two-point calibration), run `<PY> "<SKILL_DIR>/scripts/convert_dwg_to_dxf.py" --probe-pdf "<drawing.pdf>"` (or hand off to `qto-takeoff-verifier`). Scanned/raster PDFs (`vector_qto_eligible: false`) cannot be measured geometrically and require Vision table reading or source `.dxf`/`.dwg` files.
