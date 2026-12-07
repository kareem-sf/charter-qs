---
name: tender-brief
description: "Produce a fact-locked Main Contractor Tender Executive Brief, synopsis, and Go/No-Go bid decision matrix from RFP, ITT, FIDIC or bespoke contract conditions, BOQ, and drawings. Use when deciding whether to pursue or decline a bid, or summarizing submission deadlines, bid bond, performance guarantee, advance payment, retention, liquidated damages, delay penalties, and contract risks. إعداد ملخص تنفيذي لدراسة كراسة الشروط والمواصفات واتخاذ قرار دخول المناقصة أو الاعتذار عنها. يستخرج شروط التعاقد وموعد تقديم العطاء والضمان البنكي الابتدائي والنهائي والدفعة المقدمة وشروط الدفع وغرامات التأخير والمخاطر التعاقدية."
license: PolyForm-Noncommercial-1.0.0
compatibility: Python 3.11+ with openpyxl, pymupdf, pdfplumber, python-docx.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Tender Brief & EITL Go/No-Go Adjudicator (ملخص كراسة الشروط وقرار دخول المناقصة)

Probes any incoming tender structure without hardcoded template assumptions, verifies referenced annexes against agent-declared file-name tokens, extracts citation-locked contractual facts, audits the tender schedule against the assessment standard the Engineer confirms, and runs a fact-gated Go/No-Go decision.

## Strict Rule (no default, no guess, no probability)

Every value that changes a number or a decision is a Fact: cited from the documents (`{"type": "document", "file", "locator"}`) or confirmed by the Engineer (`{"type": "engineer", "question", "answer", "confirmed_at"}`). The scripts hold no weights, scores, thresholds, schedule limits or calendar hours of their own. When a Fact is missing they exit `3` with a `NEEDS_ENGINEER` envelope: search the documents first and cite the Fact; only if it is not written there, ask the Engineer `ask_now` (one question, their language, options only from the documents), record the answer as an engineer Fact, and re-run.

## When to Use

- Receiving a new Invitation to Tender (ITT) or RFP package in any language or document structure.
- Summarizing key tender dates, bond requirements, payment cycles, retention, liquidated damages, and contractual risks.
- Auditing the tender programme (`.xer` / MSPDI `.xml`) against a confirmed schedule assessment standard.
- Deciding `GO`, `CONDITIONAL GO`, `NO-GO`, or `HOLD` strictly from cited documents plus confirmed company policy and capacity.

## Steps

1. **Pass 1 & 2 - Structural Probe & Completeness Audit:**
   Run `probe_tender_structure.py` first to inspect all files, PDF front-matter/outlines, and Excel structures. Synthesize `tender_schema.json`, including `referenced_documents_to_verify` spotted in the ITT/BOQ text, each with the `file_match_tokens` you read in the documents, then run:

   ```bash
   uv run --no-project scripts/audit_tender_docs.py --input "<tender_path>" --schema-json ".tender/tender_schema.json"
   ```

   `referenced_document_checks` reports `FILE_NAME_MATCH` (with the matched files), `NOT_FOUND`, or `NO_MATCH_RULE` (you gave no tokens: declare them or ask). Inspect any `scanned_pages_requiring_llm_vision` crops visually using `../pdf/SKILL.md`.

2. **EITL Gate 1 - Document Completeness Checkpoint:**
   Show the Engineer the inventory and the referenced-document checks. Ask **one question**: proceed on the documents received (logging missing ones as open risks) or hold? Record the answer as the `hold_for_missing_documents` Fact.

3. **Citation-Locked Fact Sheet Playback:**
   Consult `references/contract-risk-checklist.md` for *what to look for* (it contains no values). Query `.tender/tender_graph.db` (indexed via `scripts/ingest_tender.py`) for contract clauses in the project's native language. Present only verified facts with `[File - Page/Clause/Sheet]`, marking unstated items as `[Not Stated in Uploaded Documents]`.

4. **Schedule Quality Audit (only when the tender includes a programme):**
   The probe reports threshold-free measurements only (open ends, leads, lags, relationship and constraint types, negative float, invalid dates, out-of-sequence progress, loops, dangling links, stored dates that contradict logic, calendars whose day length the file does not state, MS Project resource assignments, a data date before the project start, calendars whose work pattern contradicts the stated day / week length (`conversion_conflicts`, both values cited; a day-length conflict is asked as a `DOCUMENT_CONFLICT`), and links on summary tasks). For two programmes of the same project run `audit_schedule_health.py --schedule <later> --compare-with <earlier>` to list changed activities, recorded actuals, calendars and logic. Ask the Engineer which assessment standard applies, cite that standard for every threshold and definition (see `references/schedule-assessment-facts.md`), then run:

   ```bash
   uv run --no-project scripts/audit_schedule_health.py --schedule "<file.xer>" --config-json ".tender/schedule_facts.json" --language ar
   ```

   `overall` is `PASS`, `FAIL` or `NOT_ASSESSABLE` (loops, dangling links, truncated file, stored dates contradicting logic, or a check the file cannot measure). Report `NOT_ASSESSABLE` causes as findings; never fill them in. The audit is non-blocking: every check is measured with the facts known (a check whose limit is pending keeps `pass: null`), integrity issues no longer hide the counts, and a run without `--config-json` returns the questions with `findings_so_far` (integrity, `progress_integrity` flags) and a `PROVISIONAL_RESULT`. `progress_integrity` lists out-of-sequence progress (also against completed predecessors), actuals after the data date, remaining = original on started work, status / percent / remaining contradictions, a field or the project start stated twice, and calendar dates both working and non-working; a duplicated field the audit reads is asked as `file_conflicts.<TABLE|row|field>` with every cited value.

5. **EITL Gate 2 - Go/No-Go Interview:**
   Read `references/go-nogo-rubric.md`. The scorecard (criteria, options, points, hard blockers, conditions) and the verdict thresholds come from the company's bid policy document (cite it) or are confirmed once by the Engineer. Then ask the criteria **one question per turn**, using the options of the confirmed scorecard only.

6. **Deterministic Scoring & Engineer Sign-Off:**

   ```bash
   uv run --no-project scripts/score_gonogo.py --input-json "<gonogo_facts.json>" --db ".tender/tender_graph.db" --language ar
   ```

   Confirm the verdict with the Engineer before generating the final Executive Brief; quote the `provenance` ledger.

## Gotchas

- Every script exits `3` with `NEEDS_ENGINEER` when a Fact is missing; ask only `ask_now`, never invent placeholder answers, weights, thresholds or calendar hours.
- A schedule without `day_hr_cnt` and with unequal working days has no single day length: the audit asks for it per calendar instead of assuming one.
