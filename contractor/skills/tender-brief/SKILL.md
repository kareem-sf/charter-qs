---
name: tender-brief
description: Produce a fact-locked Main Contractor Tender Executive Brief, synopsis, and Go/No-Go bid decision matrix from RFP, ITT, FIDIC or bespoke contract conditions, BOQ, and drawings. Use when deciding whether to pursue or decline a bid, or summarizing submission deadlines, bid bond, performance guarantee, advance payment, retention, liquidated damages, delay penalties, and contract risks. إعداد ملخص تنفيذي لدراسة كراسة الشروط والمواصفات واتخاذ قرار دخول المناقصة أو الاعتذار عنها. يستخرج شروط التعاقد وموعد تقديم العطاء والضمان البنكي الابتدائي والنهائي والدفعة المقدمة وشروط الدفع وغرامات التأخير والمخاطر التعاقدية.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Antigravity, Claude Code/Cowork/Web, ChatGPT/Codex, Gemini CLI/Web, Cursor, Windsurf, Copilot, and OpenCode (Python 3.11+; Web Sandbox fallback via web/charterqs_web_kernel.py).
metadata:
  author: Kareem Safwat
  version: 0.0.1
  domain: quantity-surveying
  role: contractor
---

# Tender Brief & EITL Go/No-Go Adjudicator (ملخص كراسة الشروط وقرار دخول المناقصة)

Audits tender package completeness (without mutating read-only input folders), summarizes Primavera `.xer` and MS Project `.xml` DCMA-14 schedule health, extracts citation-locked contract facts, and executes a deterministic Go/No-Go scorecard.

## Harness Path & Runner Resolution

- Resolve `<SKILL_DIR>` to the directory containing this `SKILL.md` (never assume the current working directory is `<SKILL_DIR>`).
- Resolve `<WORK_DIR>` to the user's active project/tender workspace and keep transient probes, schemas, and `.tender/tender_graph.db` inside `<WORK_DIR>/.tender/`.
- Resolve `<PY>` to `uv run --no-project python` when `uv` is on `PATH`, otherwise `python3` (or `python` on Windows). In air-gapped Web Code Interpreters without the full repo, run `python3 charterqs.pyz` or `python3 web/charterqs_web_kernel.py`.
- Respond in the Engineer's native language (wrapping Arabic or mixed Arabic/English output in `<div dir="auto">` with Arabic-leading lines). Ask **one EITL question per turn** using the harness question tool when available or plain `A / B / C` options.

## Steps

1. **Pass 1 & Pass 2 - Probe, Index & Audit Completeness:**
   Read `references/schema-contract-spec.md`. Probe and index the tender, then run the completeness and schedule audit:
   ```bash
   <PY> "<SKILL_DIR>/scripts/probe_tender_structure.py" --input "<WORK_DIR>" --out "<WORK_DIR>/.tender/probe.json"
   <PY> "<SKILL_DIR>/scripts/ingest_tender.py" --input "<WORK_DIR>" --schema-json "<WORK_DIR>/.tender/tender_schema.json" --db "<WORK_DIR>/.tender/tender_graph.db" --json
   <PY> "<SKILL_DIR>/scripts/audit_tender_docs.py" --input "<WORK_DIR>" --schema-json "<WORK_DIR>/.tender/tender_schema.json" --crops-dir "<WORK_DIR>/.tender/vision_crops"
   ```
   Inspect any `scanned_pages_requiring_llm_vision` PNGs using Vision (see `qs-pdf`, or `pdf` in legacy `contractor/` role-pack installs).

2. **EITL Gate 1 - Document Completeness & Citation-Locked Brief:**
   Consult `references/contract-risk-checklist.md`. Present verified facts with `[File - Page/Clause/Row]` citations, mark unstated terms `[Not Stated in Uploaded Documents]`, list `potentially_missing_referenced_documents`, and ask **one question**: proceed on current documents or pause (`HOLD`)?

3. **EITL Gate 2 - Four-Gate Go/No-Go Interview (One Question Per Turn):**
   Consult `references/go-nogo-rubric.md` and collect the 4 Engineer answers one turn at a time.

4. **Deterministic Go/No-Go Scoring (`score_gonogo.py`):**
   Save `<WORK_DIR>/.tender/eitl_answers.json` using this exact JSON schema:
   ```json
   {
     "eitl_answers": {
       "eligibility_fit": "PASS",
       "bonding_and_cashflow": "TIGHT_FINANCING_COST",
       "bidding_time_capacity": "SUFFICIENT",
       "execution_and_client": "FAVORABLE"
     },
     "critical_docs_missing": false,
     "hold_insufficient_facts": false,
     "mitigation_conditions_required": true,
     "notes": ["Include 60-day payment lag financing cost in commercial closure."],
     "scoring_policy": {
       "go_min_score": 78,
       "conditional_min_score": 55
     }
   }
   ```
   Execute:
   ```bash
   <PY> "<SKILL_DIR>/scripts/score_gonogo.py" --input-json "<WORK_DIR>/.tender/eitl_answers.json" --db "<WORK_DIR>/.tender/tender_graph.db"
   ```

## Gotchas

- `score_gonogo.py` exits `3` if any of the 4 `eitl_answers` keys is missing or uses an invalid enum value; never fabricate contractor answers.
- `audit_tender_docs.py` inventories `.dwg` files with their binary AutoCAD version (`AC1015`-`AC1032`) and local converter readiness (`ODA` / `LibreDWG` / Rust / custom CLI), and surfaces explicit export notes for proprietary `.rvt`/`.nwd`/`.nwc` BIM files so drawings are never misreported as missing.
