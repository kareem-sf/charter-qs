---
name: supplier-router
description: "Arabic and English entry point for material suppliers, manufacturers and distributors answering a contractor's or employer's RFQ: pricing a quotation from the price list, unit conversions, delivery terms, lead times and validity, contract price escalation formulas, and delivery dates driven by the project programme. Routes to the supplier quotation builder, the index-linked price adjustment calculator and the delivery schedule planner under the EITL constitution. مرشد الموردين والمصنعين للرد على طلبات التسعير وتسعير عروض المواد وشروط التسليم ومدد التوريد وصلاحية العرض ومعادلات تعديل الأسعار ومواعيد التوريد من البرنامج الزمني."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Supplier & Manufacturer Router (مرشد الموردين والمصنعين)

Guides a material supplier, manufacturer or distributor from an incoming RFQ to a cited quotation, a contract price
adjustment and a delivery plan. Read `references/supplier-workflow.md` first.

## EITL Constitution (applies to every stage)

- Read the RFQ, the price list, the datasheets and the programme first. Never ask for a price, a unit, a dosage, a lead
  time, a validity date or a delivery term that is written in those documents.
- One A/B/C question per turn, in the Engineer's language. Never ask the Engineer to run commands or edit JSON.
- Every value that can change a number or a decision is a Fact: `{"value", "source"}` cited `[File - Page/Sheet/Row]`
  or recorded from the Engineer. There is no default lead time, validity, tax base, rounding, delivery term or index.
- When two documents state different values for the same fact, record both under `statements` (shared `{"statements": [...], "ruling": {...}}` shape); a ruling records the statements
  it decided (`ruling.decided`, and `decided: {printed, computed}` for a printed-figure ruling - the envelope's
  `record_ruling_as` says what to copy) and is not applied once those change: the engine shows both and
  asks (DOCUMENT_CONFLICT). A printed total that the cited inputs do not give is also asked, never accepted silently.
- Rounding or a tax base seen in printed figures is not a rule. Ask, or cite the clause that states it.
- Every engine exits 3 with a `NEEDS_ENGINEER` envelope when a fact is missing: ask its `ask_now` only, record the
  answer as an engineer Fact, re-run.

## Stage Routing

| Stage | Trigger | Skill |
|---|---|---|
| 1. Quotation | An RFQ or schedule to price from the price list | `../supplier-quote-builder/SKILL.md` |
| 2. Price adjustment | A contract escalation clause and published indices to apply | `../price-escalation-calculator/SKILL.md` |
| 3. Delivery | A P6 `.xer` or MS Project `.xml` programme and lead times | `../delivery-schedule-from-programme/SKILL.md` |

Specialist trade subcontractors who supply and install arrive at `subcontractor-router` instead. Contractors levelling
several supplier quotations use `bid-leveler` in the contractor pack.
