---
name: contractor-router
description: Plain-language Arabic and English entry point and workflow orchestrator for Main Contractor and general contractor construction tendering. Use when an estimator uploads a new tender folder or mixed project files, pastes the CharterQS link, asks where to start or how to begin a bid, or describes a tendering task in everyday language. مرشد وموجه مناقصات المقاول الرئيسي والمكتب الفني. يُستخدم عند استلام أو رفع ملفات مشروع أو مناقصة جديدة، أو عندما يسأل المهندس من أين أبدأ وما هي خطوات دراسة العطاء والتسعير من البداية.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Antigravity, Claude Code/Cowork/Web, ChatGPT/Codex, Gemini CLI/Web, Cursor, Windsurf, Copilot, and OpenCode (Python 3.11+; Web Sandbox fallback via web/charterqs_web_kernel.py).
metadata:
  author: Kareem Safwat
  version: 0.0.1
  domain: quantity-surveying
  role: contractor
---

# Contractor Tendering Router (مرشد مناقصات المقاول الرئيسي)

Guides tendering, estimation, procurement, and commercial engineers across the Main Contractor bidding lifecycle with zero CLI friction and strict Engineer-in-the-Loop (EITL) governance.

## Harness Path & Runner Resolution

- Resolve `<SKILL_DIR>` to the directory containing this `SKILL.md` (never assume the current working directory is `<SKILL_DIR>`).
- Resolve `<WORK_DIR>` to the user's active project/tender workspace and keep transient probes, schemas, and `.tender/tender_graph.db` inside `<WORK_DIR>/.tender/`.
- Resolve `<PY>` to `uv run --no-project python` when `uv` is on `PATH`, otherwise `python3` (or `python` on Windows). In air-gapped Web Code Interpreters without the full repo, run `python3 charterqs.pyz` or `python3 web/charterqs_web_kernel.py`.
- Respond in the Engineer's native language (wrapping Arabic or mixed Arabic/English output in `<div dir="auto">` with Arabic-leading lines). Ask **one EITL question per turn** using the harness question tool when available or plain `A / B / C` options.

## When to Use

- An estimator uploads mixed tender documents (`.xlsx`, `.xlsm`, `.pdf`, `.dxf`, `.ifc`, `.xer`, `.xml`, `.docx`) and asks how to start studying or pricing a bid.
- The user describes a Main Contractor tendering task in everyday language (any language) without naming a specific skill.
- Unsure of the user's construction party role? Ask **one** role-disambiguation question (`A: Main Contractor`, `B: Consultant / PQS`, `C: Trade Subcontractor / Supplier`, `D: Client / Employer`) and route to the matching role router if not `A`.

## Constitutional Gate

Read `references/eitl-protocol.md` at session start:
1. **Zero Assumptions:** Never invent commercial terms, scope inclusions, responsibility allocations, wastage, productivity, markups, FX, or tax treatment.
2. **Probe First (Including Site Photos & Empty Folders):** Inspect the workspace or uploaded files (`probe_tender_structure.py`) before asking the Engineer anything, reviewing `site_photos_summary`, `empty_inquiry_folders`, `hybrid_visual_pages`, and `project_maturity_signals`.
3. **Dynamic Stage-0 Project Intake (Missing Fundamentals Only):** Before pricing or packaging, confirm any unstated essentials one question per turn: **Role & Design/Pricing Maturity** (Concept Budgetary vs. Design-Build vs. IFC Tender), **Scope of Work & Battery Limits / Exclusions**, **Division of Responsibility Matrix (`DOR`)**, and **LOA / Form of Contract / Commercial Terms**.
4. **Adaptive Concept / No-BOQ Routing:** When no Client BOQ exists (`concept_or_no_boq_inquiry_detected: true`), guide the Engineer through Scope/DOR definition -> Pre-Bid RFIs (`tender-rfi-hunter`) -> Concept Elemental Cost Plan (`cost-plan-nrm`) or Contractor Concept BOQ -> Commercial Proposal & Exclusions (`qs-docx`) + Executive Deck (`qs-pptx`).
5. **Single-Step Checkpoints:** Never chain all tendering stages in one autonomous turn without Engineer sign-off at each commercial gate.

## Stage Routing Map

Resolve sibling skills inside the same `skills/` parent directory as `<SKILL_DIR>/../<target-skill>/SKILL.md`:

1. **Multi-Format Indexing, Addendum Diffing & Visual Hub (`tender-map.html`)** -> `tender-graph`
2. **Completeness Gate, Schedule DCMA-14 Summary & Go/No-Go Scorecard** -> `tender-brief`
3. **Cross-Discipline Conflict Hunt & Zero-Leak Consultant RFI Logs** -> `tender-rfi-hunter`
4. **CAD (`.dxf`) & BIM (`.ifc`) Geometric QTO vs. Client BOQ Verification** -> `qto-takeoff-verifier`
5. **Hierarchical BOQ Slicing, Make-vs-Buy & Sanitized RFQ Packages** -> `boq-packager`
6. **Returned Vendor RFQ Extraction, Tamper Audit & Apples-to-Apples Bid Leveling** -> `bid-leveler`
7. **First-Principles `M+L+P+S` Rate Cards, Pareto 80/20 & Master Dry Cost** -> `dry-cost-builder`
8. **Preliminaries, S-Curve Cash-Flow Financing, Markup & Client BOQ Write-Back** -> `commercial-closer`
9. **Construction Office & Branding Engines** -> `qs-xlsx`, `qs-pdf`, `qs-docx`, `qs-pptx`, `company-branding` *(folder-named `xlsx`, `pdf`, `docx`, `pptx`, `company-branding` inside the legacy `contractor/` role pack)*

## Gotchas

- When delegating read-only probes across parallel subagents, keep SQLite writes to `.tender/tender_graph.db` serialized through a single writer so WAL checkpoints remain deterministic.
