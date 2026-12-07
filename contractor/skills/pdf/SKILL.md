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

   Comparisons are exact. A rounding rule (`amount_rounding_decimals` + `amount_rounding_mode`), a `tolerance`, the printed `currency_tokens` or the `decimal_comma_mode` change the verdict, so each is given only as a Fact (`{"value","source"}` cited to the quote or confirmed by the Engineer); a bare value stops the run with a `NEEDS_ENGINEER` question. A number whose decimal mark is ambiguous (for example `10.005`) is reported as unparseable until `decimal_comma_mode` is a Fact.

   Exit `3` is always a `NEEDS_ENGINEER` envelope: a missing Fact, or a verification that did not pass (the result is attached as `verification`), with one question per disagreeing line (printed amount vs quantity x rate, both shown), total or unreadable line. Re-inspect that exact row first; ask the Engineer only what the page cannot settle.

   The triage (and the tender-graph probe and ingest) also reports `text_overlay_findings`: text hidden under an opaque box painted after it, a different value pasted on top of it (`OVERLAY_TEXT_REPLACES_COVERED_TEXT`), and two different texts printed at the same place. A different visible value is a DOCUMENT_CONFLICT question showing the covered and the visible text.

## Gotchas

- Never guess illegible scanned numbers or blurred decimal points; flag the exact page and row to the Engineer.
