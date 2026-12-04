---
name: pdf
description: "Construction and Quantity Surveying specialized PDF engine for triaging large multi-hundred-page tender PDFs, extracting ruled schedules and tables, splitting or merging specs and contracts, exporting 300-DPI scanned image PDF page PNG crops for Vision reading, and running Post-Vision Decimal OCR math verification on transcribed supplier quote tables. محرك فحص وقراءة ملفات بي دي إف الضخمة واستخراج الجداول وفرز الصفحات الممسوحة ضوئياً. يصدّر صوراً عالية الدقة للقراءة البصرية ويتحقق حسابياً من أرقام عروض الأسعار المصورة بعد التفريغ."
license: PolyForm-Noncommercial-1.0.0
compatibility: Python 3.11+ with pymupdf (fitz), pdfplumber, pypdf, reportlab.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Construction PDF, Drawing & Vision-Verification Engine (محرك فحص ملفات بي دي إف والصفحات المصورة)

Processes mixed text, vector CAD, and scanned tender PDFs deterministically without fragile local OCR binaries or external API keys.

## When to Use

- Prefer this skill whenever reading tender RFPs, FIDIC/bespoke contracts, 500+ page Specifications, vector PDF drawings, or scanned supplier quotations.
- Use as a complete standalone PDF toolkit (triage, table extraction, splitting, merging, PDF generation) when no other PDF skill is installed.

## Steps

Read `references/tender-pdf-workflows.md` for full details:

1. **Page-by-Page Triage & 300-DPI Scanned Crop Export:**
   Never dump a 300-page PDF blindly into context or run naive `pypdf` text extraction that silently skips scanned addenda. Always run:

   ```bash
   uv run --no-project scripts/pdf_triage_and_crop.py triage --pdf "<document.pdf>" --dpi 300
   ```

2. **Native Host Vision for Scanned Pages:**
   Read vector pages and `pdfplumber` tables directly from the JSON output. Open ONLY the `300 DPI` PNG files listed under `scanned_crops_for_llm_vision` using your built-in Vision tool to read bilingual Arabic/English text, stamps, and tables accurately.

3. **Mandatory Post-Vision Decimal Math Trap (For Numeric Tables/Quotes):**
   After transcribing any scanned price table or schedule visually, save the transcribed rows and printed total to JSON and run:

   ```bash
   uv run --no-project scripts/pdf_triage_and_crop.py verify-math --json-file "<transcribed_quote.json>"
   ```

   If `verify-math` exits with code `3` (`verification_failed`), a digit was misread or the supplier made an arithmetic error! Re-inspect that exact row or confirm with the Engineer via EITL.

## Gotchas

- Never guess illegible scanned numbers or blurred decimal points; flag the exact page and row to the Engineer.
