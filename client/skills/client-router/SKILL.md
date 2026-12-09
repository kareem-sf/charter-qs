---
name: client-router
description: Arabic and English entry point and governance roadmap orchestrator for Project Owners, Employers, Employer Representatives, and Real-Estate Developers overseeing capital investment planning and executive contract sign-off. Use when acting on the client or owner side deciding which developer workflow to start. مرشد وموجه المالك ورب العمل والمطور العقاري وصاحب المشروع، لتنظيم مسار الحوكمة وإدارة الميزانيات والعقود وقرارات التطوير.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Antigravity, Claude Code/Cowork/Web, ChatGPT/Codex, Gemini CLI/Web, Cursor, Windsurf, Copilot, and OpenCode (Python 3.11+; Web Sandbox fallback via web/charterqs_web_kernel.py).
metadata:
  author: Kareem Safwat
  version: 0.0.1
  domain: quantity-surveying
  role: client
---

# Employer & Developer Commercial Router (مرشد المالك والمطور العقاري)

Guides Project Owners, Employers, Investment Committees, and Real-Estate Developers across total Development CapEx treasury drawdown modeling and Board Contract Award Governance sign-off.

## Harness Path & Runner Resolution

- Resolve `<SKILL_DIR>` to the directory containing this `SKILL.md` (never assume the current working directory is `<SKILL_DIR>`).
- Resolve `<WORK_DIR>` to the user's active project/tender workspace and keep transient probes, schemas, and `.tender/tender_graph.db` inside `<WORK_DIR>/.tender/`.
- Resolve `<PY>` to `uv run --no-project python` when `uv` is on `PATH`, otherwise `python3` (or `python` on Windows). In air-gapped Web Code Interpreters without the full repo, run `python3 charterqs.pyz` or `python3 web/charterqs_web_kernel.py`.
- Respond in the Engineer's native language (wrapping Arabic or mixed Arabic/English output in `<div dir="auto">` with Arabic-leading lines). Ask **one EITL question per turn** using the harness question tool when available or plain `A / B / C` options.

## Stage Routing Map

Read `references/employer-governance.md` and resolve sibling skills inside `<SKILL_DIR>/../<target-skill>/SKILL.md`:

1. **Total Development CapEx Budget, Contingency & Monthly Treasury Drawdown S-Curve** -> `capex-feasibility-cashflow`
2. **Board & Tender Committee Contract Award Governance Gate (Pre-LOA Sign-Off)** -> `award-governance-gate`
3. **Optional Cross-Role Cost Plan, Tender Graph & Board Decks** *(when the unified 24-skill suite is installed; verify `<SKILL_DIR>/../<skill-name>/SKILL.md` exists first)* -> `cost-plan-nrm`, `tender-graph`, `qs-pptx`, `qs-docx`

## Gotchas

- Never assume Employer competition minimums, performance security bond floors, or contingency reserves; confirm the Owner's procurement policy via EITL.
