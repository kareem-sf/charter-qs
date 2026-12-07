---
name: contractor-router
description: "Plain-language Arabic and English entry point and workflow orchestrator for Main Contractor and general contractor construction tendering. Use when an estimator uploads a new tender folder or mixed project files, pastes the CharterQS link, asks where to start or how to begin a bid, or describes a tendering task in everyday language. مرشد وموجه مناقصات المقاول الرئيسي والمكتب الفني. يُستخدم عند استلام أو رفع ملفات مشروع أو مناقصة جديدة، أو عندما يسأل المهندس من أين أبدأ وما هي خطوات دراسة العطاء والتسعير من البداية."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Contractor Tendering Router (مرشد مناقصات المقاول الرئيسي)

Guides tendering, estimation, and procurement engineers smoothly across the Main Contractor tendering lifecycle without requiring technical commands or CLI knowledge.

## When to Use

- The user uploads tender files (PDF, Excel BOQ, CAD DXF/DWG, BIM IFC, Word contract, or subcontractor quotes) and asks to study, review, or price a tender.
- The user speaks in plain Arabic or English construction terms without specifying a skill name.
- The user pastes the CharterQS GitHub URL into a web chat and asks the AI to apply it to their project.

## Constitutional Engineer-in-the-Loop (EITL) Rules

Read `references/eitl-protocol.md` when starting a new tender session. Apply these rules across every stage:

1. **Zero LLM Assumptions:** Never invent project facts, contract conditions, wastage rates, plug rates, or company capabilities. Every figure must trace to an exact document citation or an explicit Engineer confirmation.
2. **Silent Tech, Plain Construction Language:** Never ask the Engineer to run terminal commands, edit JSON files, or manage folders. Run Python scripts silently in the background and speak naturally in the Engineer's language (Arabic or English).
3. **One Question at a Time:** Ask only one focused checkpoint question per message with clear options (`A`, `B`, `C`), wait for the Engineer's answer, and build the next step on confirmed facts.

## Stage Routing Map

Check `.tender/tender_graph.db` if present in a local workspace, or inspect uploaded chat files directly:

1. **New Tender Intake & Go/No-Go Decision** -> Follow `../tender-brief/SKILL.md` (and index files via `../tender-graph/SKILL.md`).
2. **Visual Project Knowledge Base (`tender-map.html`)** -> Follow `../tender-graph/SKILL.md`.
3. **Cross-Document Discrepancies & Consultant RFIs** -> Follow `../tender-rfi-hunter/SKILL.md`.
4. **BOQ Slicing & Subcontractor/Supplier RFQ Packages** -> Follow `../boq-packager/SKILL.md`.
5. **Subcontractor & Supplier Quote Comparison (Bid Tab)** -> Follow `../bid-leveler/SKILL.md`.
6. **CAD & BIM Quantity Take-Off vs Client BOQ Verification** -> Follow `../qto-takeoff-verifier/SKILL.md`.
7. **First-Principles Rate Analysis & Dry Cost Sheet** -> Follow `../dry-cost-builder/SKILL.md`.
8. **Preliminaries, S-Curve Cash-Flow Financing, Markup & Client BOQ Write-Back** -> Follow `../commercial-closer/SKILL.md`.
9. **Standalone Office & Presentation Deliverables** -> Use specialized `../xlsx/SKILL.md`, `../pdf/SKILL.md`, `../docx/SKILL.md`, `../pptx/SKILL.md`, and `../company-branding/SKILL.md`.

## Steps

1. Inspect the workspace or uploaded files silently first.
2. Greet the Engineer briefly in their language, state exactly which files were detected, and recommend the right starting stage (or jump straight into the stage they requested).
3. Maintain `.tender/tender_graph.db` and refresh `tender-map.html` automatically whenever a stage locks new confirmed data.

## Gotchas

- A script that exits with code 3 (`status: NEEDS_ENGINEER`) is waiting for one Engineer answer: ask its `ask_now` question, store the answer as an engineer-sourced Fact (see `references/eitl-protocol.md`), and re-run. Never fill the gap with a typical value. Read `findings_so_far` first: the schedule, QTO and claims engines are non-blocking and return every flag they established and a `PROVISIONAL_RESULT` (pending values left blank) with the question; report those findings to the Engineer with the question, and leave PRESENTATION items (rounding, display) for last.
- Never chain all 5 tendering stages autonomously in a single turn without Engineer checkpoints. Construction tendering decisions carry real commercial liability and require EITL sign-off at each gate.
