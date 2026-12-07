---
name: pte-and-boq-auditor
description: "Pre-publication unpriced tender bill and BOQ hygiene auditor, hidden IPC or backup cost tab sanitizer, confidential engineer PTE rate-leak remover, and duplicate item-code detector. Use before sending or publishing draft unpriced BOQs to bidders to strip hidden sheets, purge leaked internal consultant prices, and catch duplicate codes. تدقيق ومراجعة المقايسة الفارغة قبل الطرح والنشر للمقاولين. تفحص الشيتات المخفية ومستخلصات المشاريع السابقة، وتمسح تسريب أسعار التقدير الاسترشادي السرية وتكشف تكرار أرقام البنود."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Pre-Publication BOQ Hygiene & PTE Leak Auditor (تدقيق المقايسة قبل الطرح وكشف الشيتات المخفية)

Audits unpriced tender BOQs before release to contractors: hidden and veryHidden sheets, hidden rows, leaked Pre-Tender
Estimate (`PTE`) rates and amounts, confidential cell comments and defined names that point at removed sheets.

## Facts and the Engineer (EITL, strict)

- Every value that changes a number or a decision is a Fact: `{"value": ..., "source": {"type": "document", "file", "locator"}}`
  read from the documents, or `{"value": ..., "source": {"type": "engineer", "question", "answer", "confirmed_at"}}` confirmed
  in chat. A bare value is refused. Line records (items, bids, certificates, changes) carry their own `source`.
- The engines hold no defaults. A rule the contract does not use is recorded as `{"value": "not_applied", "source": ...}`.
- Probe and extract first; never ask what a document already states. Exit code `3` prints a `NEEDS_ENGINEER` envelope:
  ask only its `ask_now` question, in the Engineer's language (`question_en` / `question_ar`), with options only from
  the documents. Record the answer as an engineer Fact and re-run. Never answer it yourself.
- Outputs carry `provenance` (JSON) and a `Provenance` sheet listing each Fact used and its source.

## Decisions the Engineer owns

- The audit itself needs no decision. Sanitizing does: every hidden sheet needs a recorded `hidden_sheet_decisions`
  Fact (`{"<sheet>": "remove" | "keep"}`), a `strip_cell_comments` Fact when comments exist, and a
  `clear_bound_rate_and_amount_values` Fact when the rate / amount columns hold values (percentage-rate BoQs publish the
  estimate rates on purpose; never clear them by habit). Pass them with `--facts-json`. The auditor refuses to remove a sheet that a kept formula still reads.

## Workflow

1. Probe the workbook structure and prepare the `WorkbookSchemaContract` JSON.
2. Run `scripts/audit_unpriced_boq_and_pte.py --boq <Draft_BOQ.xlsx> --schema-json <schema.json>` and report the findings.
3. To issue a clean copy, add `--export-clean-unpriced Sanitized_Unpriced_BOQ.xlsx --facts-json <decisions.json>`; on exit
   `3` ask the `ask_now` question (one sheet decision list at a time).
4. Re-audit the sanitized file: `publication_ready_as_is` must be `true`. Resolve `duplicate_section_item_codes`,
   `formulas_reading_hidden_sheets` and `EXCEL_FORMULA_ERROR` alerts before publication.
