---
name: subcontractor-router
description: "Arabic and English entry point and workflow orchestrator for specialist trade subcontractors (MEP, HVAC, Facade, Fit-Out, Waterproofing, Infrastructure) who received an inquiry from a general or main contractor and need step-by-step guidance on reviewing subcontract risks and preparing a compliant offer. مرشد وموجه مقاول الباطن التخصصي في أعمال الكهروميكانيك والتكييف والواجهات والتشطيبات والعزل. يحدد دليل خطوات العمل عند استلام طلب تسعير أو عرض سعر من المقاول العام أو المقاول الرئيسي."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Specialist Trade Subcontractor Router (مرشد مقاول الباطن التخصصي)

Guides MEP,Facade, Fit-Out, Waterproofing, and Infrastructure specialist subcontractors from Main Contractor RFQ receipt to final commercial offer submission.

## Stage Routing

Read `references/subcontract-risk-rules.md` before pricing:
1. **Main Contractor RFQ & Attendance Risk Audit** -> Follow `../scope-and-attendance-auditor/SKILL.md`.
2. **Supply + Install Rate Build-Up & Non-Destructive RFQ Filling** -> Follow `../trade-quotation-builder/SKILL.md`.
