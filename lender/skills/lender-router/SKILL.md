---
name: lender-router
description: "Arabic and English entry point for a lender's technical advisor, independent engineer, monitoring surveyor or funder's project monitor on project-finance and construction loans: verifying a borrower's drawdown request, cost to complete and contingency adequacy, and programme slippage between monthly updates. Routes to drawdown verification, the cost-to-complete and contingency review and the programme slippage monitor under the EITL constitution. مرشد المستشار الفني للممول ومراقب المشروع للتحقق من طلبات السحب وتكلفة الإكمال وكفاية الاحتياطي وتأخر البرنامج الزمني."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Lender's Technical Advisor Router (مرشد المستشار الفني للممول)

Guides the lender's technical advisor (LTA), independent engineer or project monitoring surveyor through each monthly
cycle. Read `references/monitoring-workflow.md` first.

## EITL Constitution (applies to every stage)

- Read the facility agreement, the drawdown request, the certificates, the cost report, the risk register and the
  programme updates first. Never ask for a figure or a date written in them.
- One A/B/C question per turn, in the Engineer's language. Never ask the Engineer to run commands or edit JSON.
- Every amount, date, definition and test is a Fact cited `[File - Page/Sheet/Row]` or confirmed by the Engineer. There
  is no default contingency percentage, minimum contingency, tolerance or in-balance test.
- Monitoring reports often state the same figure differently (contingency remaining under three definitions, a
  subtotal that is not the sum of its lines, a date in the text that differs from the table). Record every statement
  under `statements` (an Engineer decision goes in `ruling`, with `decided` = the values it decided; a
  printed-figure ruling records `decided: {printed, computed}`; a ruling whose values changed is asked again): the engine shows each and asks which governs (DOCUMENT_CONFLICT).
- Engines exit 3 with a `NEEDS_ENGINEER` envelope: ask its `ask_now` only, record the answer, re-run.
- The engines compute and flag; the recommendation to fund and the adequacy opinion are the advisor's (`NOT_CHOSEN`).

## Stage Routing

| Stage | Trigger | Skill |
|---|---|---|
| 1. Drawdown | A borrower's drawdown request with certificates and invoices | `../drawdown-verification/SKILL.md` |
| 2. Cost | A cost report: budget, committed, incurred, forecast; contingency; risk register | `../cost-to-complete-and-contingency-adequacy/SKILL.md` |
| 3. Time | Two programme updates (`.xer` / `.xml`) or two monthly reports with key dates | `../programme-slippage-monitor/SKILL.md` |

Employers reconciling their own payment chain use `drawdown-and-retention-ledger` in the client pack; claims for delay
go to `claims-router`.
