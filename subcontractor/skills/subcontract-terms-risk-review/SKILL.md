---
name: subcontract-terms-risk-review
description: "Subcontract terms and conditions risk reviewer for specialist subcontractors. Use when reading a main contractor subcontract order, agreement, preliminaries bill or conditions (PDF, Word or text) to find pay-when-paid or pay-when-certified clauses, back-to-back retention, set-off and contra charges, liquidated damages, bonds, deemed inclusions, no-claim clauses, warranty and defects periods, and topics the document is silent on, each with a verbatim cited excerpt. مراجعة شروط عقد مقاول الباطن وأمر التكليف لاكتشاف شرط الدفع عند القبض وحجز الضمان المرتبط بالعقد الرئيسي والخصومات وغرامات التأخير والضمانات البنكية وبنود عدم المطالبة وفترة الصيانة والمواضيع المسكوت عنها مع اقتباس موثق."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Subcontract Terms Risk Review (مراجعة شروط عقد مقاول الباطن)

Segments a subcontract document into numbered clauses using its own numbering layout, then builds a cited risk register from a risk taxonomy that you write for this document. The script never decides what a clause means; it finds and quotes. You decide severity and the commercial response with the Engineer.

## Two-Pass Workflow

1. **Pass 1, Probe.** Run `scripts/review_subcontract_terms.py --input <subcontract.pdf|.docx|.txt> --probe`.
   - Output: every clause label found, its page, its `label_x` (left position of the label), and a `label_x_histogram`.
   - PDFs are read in content-stream order, so two-column pages and table rows stay together. Running headers and footers repeated at the same position on half or more of the pages are removed.
2. **Agent Brain, `RiskTaxonomyContract`.** From the probe and your own reading of the text, write:
   - `clause_label_x_positions` (the numbering margins from the histogram) or `clause_label_max_x`, so a quantity "1" in a price column or a wrapped "12 years" is not a clause.
   - optional `clause_id_pattern`, `clause_prefix`, `page_ranges` (for example only the preliminaries bill), `ignore_line_patterns` (repeated table headers; never a pattern that also matches clause labels).
   - `duration_unit_tokens` in the document's language.
   - `risk_topics[]`: `topic`, `severity`, `severity_if_absent`, `match_any` (short phrases copied from this document's wording), optional `clause_ids`, and `why` (the commercial consequence).
   - Include topics you expect but cannot see (retention, liquidated damages, set-off, bonds, payment period). If they are absent the register says `NOT_FOUND`, which is itself a finding.
3. **Pass 2, Register.** Run `scripts/review_subcontract_terms.py --input <file> --schema-json <taxonomy.json> --out-xlsx Subcontract_Risk_Register.xlsx`.
   - Without a contract the script exits with code 4 (`AGENT_SCHEMA_REQUIRED`).

## Reviewing the Result

- Re-run the probe and fix the contract if a hit lands on the wrong clause. Typical causes are a wrong label margin on a two-column page or an ignore pattern that removed real clause labels.
- Each register row has a verbatim excerpt, any percentages, durations and amounts found in that clause, and a citation such as `[Subcontract.pdf - Page 11 - Clause 2]`.
- Ask the returned `eitl_next_question` (qualify, request written confirmation, or accept) one topic at a time.
- Feed confirmed retention, payment periods and conditional payment clauses into `../subcontract-payment-application/SKILL.md`, and price deemed inclusions in `../trade-quotation-builder/SKILL.md`.
