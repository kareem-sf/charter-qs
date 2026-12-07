---
name: subcontractor-router
description: "Arabic and English entry point and workflow orchestrator for specialist trade subcontractors (MEP, HVAC, Facade, Fit-Out, Waterproofing, Infrastructure) who received an inquiry or subcontract from a general or main contractor and need step-by-step guidance from subcontract terms review and attendance audit to a compliant priced offer and monthly payment applications. مرشد وموجه مقاول الباطن التخصصي في أعمال الكهروميكانيك والتكييف والواجهات والتشطيبات والعزل. يحدد دليل خطوات العمل من مراجعة شروط العقد وطلب التسعير الوارد من المقاول الرئيسي حتى عرض السعر والمستخلصات الشهرية."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Specialist Trade Subcontractor Router (مرشد مقاول الباطن التخصصي)

Guides MEP, Facade, Fit-Out, Waterproofing, and Infrastructure specialist subcontractors from Main Contractor inquiry receipt to priced offer, and then through monthly payment applications.

## EITL Constitution (applies to every stage)

- Probe the received files first. Never ask a question whose answer is written in the inquiry or the subcontract.
- One A/B/C question per turn, in the Engineer's language. Never ask the Engineer to run commands or edit JSON.
- Every margin, VAT basis, retention, payment period and status filter comes from a cited document `[File - Page/Sheet/Row]` or an explicit Engineer confirmation. Nothing is defaulted.
- Every engine reads values only as Facts (`{"value", "source"}`, a cited document or a recorded Engineer answer). When one is missing it exits 3 with a `NEEDS_ENGINEER` envelope: ask its `ask_now` only, then re-run. Keyword hits in the terms review are proposals until the Engineer confirms them.
- All arithmetic runs in the bundled scripts (Decimal plus live Excel formulas reconciled in LibreOffice), never in prose.

## Stage Routing

Read `references/subcontract-risk-rules.md` before pricing, then route by what the Engineer has in hand:

| Stage | Trigger | Skill |
|---|---|---|
| 1. Terms review | Subcontract order, agreement, conditions or preliminaries bill received | `../subcontract-terms-risk-review/SKILL.md` |
| 2. Attendance and scope audit | Main Contractor RFQ workbook or PDF schedule of attendances received | `../scope-and-attendance-auditor/SKILL.md` |
| 3. Pricing and RFQ filling | Attendance audit settled, dry costs available | `../trade-quotation-builder/SKILL.md` |
| 4. Interim payment | Subcontract awarded, monthly valuation due | `../subcontract-payment-application/SKILL.md` |

Stages 1 and 2 can run in either order; both must be settled before stage 3. If the Engineer brings a delay or disruption claim against the Main Contractor, hand over to the `claims-router` skill of the Claims pack.
