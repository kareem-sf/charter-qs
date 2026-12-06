---
name: claims-router
description: "Arabic and English entry point for construction claims and disputes work by contractors, subcontractors and claims consultants: extension of time entitlement, delay events, prolongation and disruption money, and contractual notices. Routes to Primavera P6 time impact analysis, head office overhead and prolongation quantum, and notice time-bar tracking under the EITL constitution. مرشد المطالبات والنزاعات في عقود المقاولات لطلبات تمديد المدة وأحداث التأخير والتعويض المالي عن الإطالة والإخطارات التعاقدية."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Claims & Disputes Router (مرشد المطالبات والنزاعات)

Guides a contractor, subcontractor or claims consultant from the first delay event to a cited extension of time and money claim.

## EITL Constitution (applies to every stage)

- Read the contract and the programme first. Never ask for a notice period, a calendar, a rate or a date that is written in the documents.
- One A/B/C question per turn, in the Engineer's language. Never ask the Engineer to run commands or edit JSON.
- Every period, percentage, cost and event date carries a citation `[File - Page/Clause]` or an explicit Engineer confirmation. There is no default notice period, no default HOOH formula, and no default delay analysis method.
- Every engine reads values only as Facts (`{"value", "source"}`, a cited document or a recorded Engineer answer). When one is missing it exits 3 with a `NEEDS_ENGINEER` envelope: ask its `ask_now` only, then re-run.
- All dates, floats and money are computed by the bundled scripts (calendar-aware CPM, Decimal arithmetic, live Excel formulas reconciled in LibreOffice), never in prose.
- CharterQS prepares and checks claim material. Entitlement, causation and concurrency are judgements for the Engineer and, where needed, legal counsel.

## Stage Routing

Read `references/claims-workflow.md` first.

| Stage | Trigger | Skill |
|---|---|---|
| 1. Notices and time bars | An event happened, or a deadline may already have passed | `../notice-time-bar-tracker/SKILL.md` |
| 2. Time: extension of time | A Primavera P6 `.xer` programme and delay events to model | `../delay-analysis-tia/SKILL.md` |
| 3. Money: quantum | Delay days are established and cost records exist | `../delay-quantum/SKILL.md` |

Run stage 1 on day one of any event: a missed condition-precedent notice can extinguish the whole claim regardless of its merit. Subcontractors arrive here from the `subcontractor-router` skill.
