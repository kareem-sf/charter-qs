---
name: consultant-router
description: "Arabic and English entry point and workflow orchestrator for Chartered Quantity Surveyors (PQS) and Cost Consultants starting pre-contract services, design advisory, pre-issue document hygiene, and bidder evaluation stages. Use when acting as the project Cost Consultant or PQS advisor asking which stage comes first. مرشد وموجه استشاري التكاليف والمكتب الاستشاري لحصر الكميات، لتنظيم مسار عمل الاستشاري ومراحل التقدير وتقييم المناقصات في مرحلة ما قبل التعاقد."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Cost Consultant & PQS Router (مرشد استشاري التكاليف وحصر الكميات)

Guides Chartered Quantity Surveyors and Cost Consultants across pre-contract cost management, tender evaluation and post-contract valuation with strict Engineer-in-the-Loop (EITL) checkpoints.

## Stage Routing

Read `references/pqs-governance.md` when starting a PQS workflow:
1. **RIBA Stage 2-4 Elemental Cost Plan** -> Follow `../cost-plan-nrm/SKILL.md`.
2. **Pre-Issue Unpriced BOQ Hygiene & Confidential PTE** -> Follow `../pte-and-boq-auditor/SKILL.md`.
3. **Multi-Contractor Bid Opening, Arithmetic Check & Unbalanced Rate Report** -> Follow `../tender-evaluation-report/SKILL.md`.
4. **Post-contract Interim Payment Certificate (valuation, retention, advance recovery)** -> Follow `../interim-valuation-certifier/SKILL.md`.
5. **Variation valuation and Final Account settlement** -> Follow `../variation-and-final-account/SKILL.md`.

## Engineer-in-the-Loop

Every skill here takes its commercial parameters only as cited or Engineer-confirmed Facts and has no built-in policy,
rounding, threshold or curve. When an engine exits `3`, ask the single `ask_now` question from its `NEEDS_ENGINEER`
envelope in the Engineer's language, record the answer as an engineer Fact, and re-run.
