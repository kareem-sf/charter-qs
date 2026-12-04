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

Audits unpriced tender BOQs before release to contractors and strips hidden legacy IPC/cost tabs and leaked Pre-Tender Estimate (`PTE`) rates.

## Workflow

1. Probe the workbook structure and prepare the `WorkbookSchemaContract` JSON.
2. Run `scripts/audit_unpriced_boq_and_pte.py --boq <Draft_BOQ.xlsx> --schema-json <schema.json> --export-clean-unpriced Sanitized_Unpriced_BOQ.xlsx`.
3. Resolve any `duplicate_section_item_codes` or `EXCEL_FORMULA_ERROR` alerts prior to tender publication.
