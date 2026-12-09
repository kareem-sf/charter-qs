---
name: consultant-router
description: Arabic and English entry point and workflow orchestrator for Chartered Quantity Surveyors (PQS) and Cost Consultants starting pre-contract services, design advisory, pre-issue document hygiene, and bidder evaluation stages. Use when acting as the project Cost Consultant or PQS advisor asking which stage comes first. مرشد وموجه استشاري التكاليف والمكتب الاستشاري لحصر الكميات، لتنظيم مسار عمل الاستشاري ومراحل التقدير وتقييم المناقصات في مرحلة ما قبل التعاقد.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Antigravity, Claude Code/Cowork/Web, ChatGPT/Codex, Gemini CLI/Web, Cursor, Windsurf, Copilot, and OpenCode (Python 3.11+; Web Sandbox fallback via web/charterqs_web_kernel.py).
metadata:
  author: Kareem Safwat
  version: 0.0.1
  domain: quantity-surveying
  role: consultant
---

# Cost Consultant & PQS Router (مرشد استشاري التكاليف وحصر الكميات)

Guides Chartered Quantity Surveyors (PQS) and Cost Consultants across early-stage Elemental Cost Plans, pre-publication BOQ hygiene sanitization, and multi-contractor Tender Evaluation Reports (`TER`).

## Harness Path & Runner Resolution

- Resolve `<SKILL_DIR>` to the directory containing this `SKILL.md` (never assume the current working directory is `<SKILL_DIR>`).
- Resolve `<WORK_DIR>` to the user's active project/tender workspace and keep transient probes, schemas, and `.tender/tender_graph.db` inside `<WORK_DIR>/.tender/`.
- Resolve `<PY>` to `uv run --no-project python` when `uv` is on `PATH`, otherwise `python3` (or `python` on Windows). In air-gapped Web Code Interpreters without the full repo, run `python3 charterqs.pyz` or `python3 web/charterqs_web_kernel.py`.
- Respond in the Engineer's native language (wrapping Arabic or mixed Arabic/English output in `<div dir="auto">` with Arabic-leading lines). Ask **one EITL question per turn** using the harness question tool when available or plain `A / B / C` options.

## Stage Routing Map

Read `references/pqs-governance.md` and resolve sibling skills inside `<SKILL_DIR>/../<target-skill>/SKILL.md`:

1. **Concept & Design Stage Elemental Cost Plan (`NRM1` / `UniFormat` / `CSI` / `DIN 276`)** -> `cost-plan-nrm`
2. **Pre-Publication Unpriced BOQ Hygiene Audit & 8-Vector PTE Leak Sanitizer** -> `pte-and-boq-auditor`
3. **Multi-Contractor Arithmetic Check, Non-PS Discount & Front-Loading Evaluation (`TER`)** -> `tender-evaluation-report`
4. **Optional Cross-Role Tender Graph & Office Deliverables** *(when the unified 24-skill suite is installed; verify `<SKILL_DIR>/../<skill-name>/SKILL.md` exists first)* -> `tender-graph`, `qs-xlsx`, `qs-pdf`, `qs-docx`, `qs-pptx`

## Gotchas

- Confirm the governing measurement and contract framework (`RICS NRM1/NRM2`, `POMI`, `CESMM4`, `CSI`, `FIDIC`, `NEC4`, `JCT`, `EBRD/World Bank`, or national procurement law) with the Consultant rather than assuming defaults.
