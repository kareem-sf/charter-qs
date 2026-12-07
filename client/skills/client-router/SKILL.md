---
name: client-router
description: "Arabic and English entry point and governance roadmap orchestrator for Project Owners, Employers, Employer Representatives, and Real-Estate Developers overseeing capital investment planning and executive contract sign-off. Use when acting on the client or owner side deciding which developer workflow to start. مرشد وموجه المالك ورب العمل والمطور العقاري وصاحب المشروع، لتنظيم مسار الحوكمة وإدارة الميزانيات والعقود وقرارات التطوير."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Employer & Developer Commercial Router (مرشد المالك والمطور العقاري)

Guides Owners, Employers, and Development Managers across project CapEx budgeting, funding drawdown schedules, contract award sign-off, change control and payment ledgers.

## Stage Routing

Read `references/employer-governance.md` when starting:
1. **Development CapEx Budget & Funding Drawdown S-Curve** -> Follow `../capex-feasibility-cashflow/SKILL.md`.
2. **Board Contract Award Audit & Contingency Gate** -> Follow `../award-governance-gate/SKILL.md`.
3. **Post-award change orders, delegated authority, contingency drawdown and growth caps** -> Follow `../change-control-board/SKILL.md`.
4. **Certified vs paid ledger, retention held and released, lender or trustee draws** -> Follow `../drawdown-and-retention-ledger/SKILL.md`.

## Engineer-in-the-Loop

Every skill here takes its commercial parameters only as cited or Engineer-confirmed Facts and has no built-in policy,
rounding, threshold or curve. When an engine exits `3`, ask the single `ask_now` question from its `NEEDS_ENGINEER`
envelope in the Engineer's language, record the answer as an engineer Fact, and re-run.
