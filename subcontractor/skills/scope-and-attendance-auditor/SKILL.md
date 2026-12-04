---
name: scope-and-attendance-auditor
description: "Main Contractor RFQ attendance matrix, site facilities obligations, and back-to-back commercial trap auditor for specialist trade subcontractors. Use when checking who pays for scaffolding, cranes, craneage, hoisting, temporary power, water, builders work, storage, waste removal, and testing in a received inquiry, or spotting ambiguous quantities before pricing. مراجعة وتدقيق شروط التسهيلات والسقالات والخدمات الموقعية في طلب عرض السعر الوارد لمقاول الباطن. تكشف التزامات الأوناش والكهرباء المؤقتة ورفع المخلفات والاختبارات والكميات المبهمة قبل التسعير."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Subcontractor Scope & Attendance Auditor (تدقيق شروط التسهيلات والسقالات لمقاول الباطن)

Extracts every attendance obligation allocated to the Subcontractor inside a Main Contractor `RFQ_*.xlsx` workbook so zero site overheads (scaffolding, cranes, power, testing) go unpriced.

## Workflow

1. Run `scripts/audit_main_contractor_rfq.py --rfq <MainContractor_RFQ.xlsx>`.
2. Review `subcontractor_cost_obligations_in_attendance` with the Estimation Engineer via EITL before locking Supply + Install rates.
