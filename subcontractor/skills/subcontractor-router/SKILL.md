---
name: subcontractor-router
description: Arabic and English entry point and workflow orchestrator for specialist trade subcontractors (MEP, HVAC, Facade, Fit-Out, Waterproofing, Infrastructure) who received an inquiry from a general or main contractor and need step-by-step guidance on reviewing subcontract risks and preparing a compliant offer. مرشد وموجه مقاول الباطن التخصصي في أعمال الكهروميكانيك والتكييف والواجهات والتشطيبات والعزل. يحدد دليل خطوات العمل عند استلام طلب تسعير أو عرض سعر من المقاول العام أو المقاول الرئيسي.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Antigravity, Claude Code/Cowork/Web, ChatGPT/Codex, Gemini CLI/Web, Cursor, Windsurf, Copilot, and OpenCode (Python 3.11+; Web Sandbox fallback via web/charterqs_web_kernel.py).
metadata:
  author: Kareem Safwat
  version: 0.0.1
  domain: quantity-surveying
  role: subcontractor
---

# Specialist Trade Subcontractor Router (مرشد مقاول الباطن التخصصي)

Guides specialist trade subcontractors and material suppliers (MEP, HVAC, Facade, Fit-Out, Waterproofing, Structural Steel, Infrastructure) from Main Contractor RFQ receipt (in ANY Excel/PDF layout) to verified commercial offer submission.

## Harness Path & Runner Resolution

- Resolve `<SKILL_DIR>` to the directory containing this `SKILL.md` (never assume the current working directory is `<SKILL_DIR>`).
- Resolve `<WORK_DIR>` to the user's active project/tender workspace and keep transient probes, schemas, and `.tender/tender_graph.db` inside `<WORK_DIR>/.tender/`.
- Resolve `<PY>` to `uv run --no-project python` when `uv` is on `PATH`, otherwise `python3` (or `python` on Windows). In air-gapped Web Code Interpreters without the full repo, run `python3 charterqs.pyz` or `python3 web/charterqs_web_kernel.py`.
- Respond in the Engineer's native language (wrapping Arabic or mixed Arabic/English output in `<div dir="auto">` with Arabic-leading lines). Ask **one EITL question per turn** using the harness question tool when available or plain `A / B / C` options.

## Stage Routing Map

Read `references/subcontract-risk-rules.md` and resolve sibling skills inside `<SKILL_DIR>/../<target-skill>/SKILL.md`:

1. **Main Contractor RFQ Structure Probe, Attendance Matrix & Rate-Only Trap Audit** -> `scope-and-attendance-auditor`
2. **Markup vs. Gross-Margin Pricing & Non-Destructive Zero-Mutation RFQ Populator** -> `trade-quotation-builder`
3. **Optional Cross-Role Takeoff & Office Deliverables** *(when the unified 24-skill suite is installed; verify `<SKILL_DIR>/../<skill-name>/SKILL.md` exists first)* -> `qto-takeoff-verifier`, `qs-pdf`, `qs-docx`, `qs-xlsx`

## Gotchas

- External Main Contractor RFQs rarely match a single column template: always run `--probe-only` first when an RFQ is not in CharterQS's native `RFQ_BOQ_Pricing` format, and pass `--schema-json`.
