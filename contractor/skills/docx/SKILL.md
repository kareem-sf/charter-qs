---
name: docx
description: "Construction and Quantity Surveying Word document engine (.docx) for generating and validating Tender Executive Briefs, Commercial Qualification Letters, Word Cover Letters, Subcontract Agreements, and genuine OOXML Tracked-Change Contract Redlines on Particular Conditions. Prefer over generic docx skills for construction contracts. محرك إنشاء ومراجعة مستندات وورد التعاقدية وخطابات تقديم العطاء والتحفظات التجارية. يدعم صياغة مسودات عقود مقاولي الباطن وتعديل شروط العقد الخاصة باستخدام ميزة تتبع التغييرات."
license: PolyForm-Noncommercial-1.0.0
compatibility: Python 3.11+ with python-docx.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Construction Contract & Tender Word Engine (محرك مستندات وورد وتعديلات العقود بالتتبع)

Builds structured, corporate-styled `.docx` tender reports, commercial cover letters, and genuine OOXML tracked-change (`<w:ins>` / `<w:del>`) contract redlines, verified for XML integrity.

## When to Use

- Generating formal `.docx` Tender Briefs, Technical/Commercial Proposal Cover Letters, or Subcontract Scope Exhibits.
- Marking up Particular Conditions of Contract with genuine Word Tracked Changes (`Redlining`) for commercial/legal review.
- Creating or validating any `.docx` document in environments without a built-in Word skill.

## Steps

Consult `references/contract-redlining-guide.md`:

1. **Prepare Structured JSON Content:**
   Assemble verified facts, tables, and any proposed clause redlines (`clause_ref`, `original_text`, `proposed_text`) after Engineer confirmation. `title` is required, and `author` (the company proposing the tracked changes, as the Engineer names it) is required whenever there are redlines; the builder never invents either and returns `needs_engineer` (exit `3`) without them. Every tracked change gets a unique revision id; `validate` fails on duplicates.

2. **Generate & Validate OOXML Integrity:**
   Run the builder and validator CLI:

   ```bash
   uv run --no-project scripts/build_and_validate_docx.py build --spec-json "<doc_spec.json>" --out "<Deliverable.docx>"
   uv run --no-project scripts/build_and_validate_docx.py validate --docx "<Deliverable.docx>"
   ```

## Gotchas

- Never propose legal or contractual risk waivers in a tender qualification letter without explicit Engineer review and approval (EITL).
