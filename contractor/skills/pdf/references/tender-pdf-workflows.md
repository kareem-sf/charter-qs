# Tender PDF Triage & Vision Verification Workflow

1. Run `pdf_triage_and_crop.py triage --pdf <file.pdf>` first on every PDF.
2. Read `VECTOR_TEXT` pages and extracted `pdfplumber` tables directly from JSON output without wasting context tokens on page images.
3. For any page flagged `SCANNED_NEEDS_VISION`, open the generated `300 DPI` PNG crop using the host agent's native Vision tool.
4. Whenever transcribing numeric quote or schedule tables from scanned images, immediately run `pdf_triage_and_crop.py verify-math --json-file <transcribed.json>` to confirm `Qty * Rate == Line Amount` and `Sum(Lines) == Printed Total` exactly. Any rounding rule, tolerance, currency token or decimal-mark convention is passed only as a sourced Fact.
5. If a digit is blurred or math verification fails, crop closer or ask the Engineer (EITL) rather than guessing.
