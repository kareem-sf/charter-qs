---
name: scope-and-attendance-auditor
description: Main Contractor RFQ attendance matrix and commercial risk auditor for specialist trade subcontractors. Use when reviewing received RFQ Excel packages to identify subcontractor-allocated site attendance costs and ambiguous quantities.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Subcontractor Scope & Attendance Auditor

Extracts every attendance obligation allocated to the Subcontractor inside a Main Contractor `RFQ_*.xlsx` workbook so zero site overheads (scaffolding, cranes, power, testing) go unpriced.

## Workflow

1. Run `scripts/audit_main_contractor_rfq.py --rfq <MainContractor_RFQ.xlsx>`.
2. Review `subcontractor_cost_obligations_in_attendance` with the Estimation Engineer via EITL before locking Supply + Install rates.
