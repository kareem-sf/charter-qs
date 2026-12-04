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

Probes any incoming tender structure without hardcoded template assumptions, verifies referenced annexes dynamically, extracts citation-locked contractual facts, and runs a one-question-at-a-time EITL Go/No-Go evaluation.

## When to Use

- Receiving a new Invitation to Tender (ITT) or RFP package in any language or document structure.
- Summarizing key tender dates, bond requirements, payment cycles, retention, liquidated damages, and contractual risks.
- Deciding `GO`, `CONDITIONAL GO`, `NO-GO`, or `HOLD` strictly from verified document citations plus confirmed company capacity.

## Steps

1. **Pass 1 & 2 - Structural Probe & Completeness Audit:**
   Run `probe_tender_structure.py` first to inspect all files, PDF front-matter/outlines, and Excel structures. Synthesize `tender_schema.json` (including `referenced_documents_to_verify` spotted in the ITT/BOQ text), then run:

   ```bash
   uv run --no-project scripts/audit_tender_docs.py --input "<tender_path>" --schema-json ".tender/tender_schema.json"
   ```

   Inspect any `scanned_pages_requiring_llm_vision` crops visually using `../pdf/SKILL.md`.

2. **EITL Gate 1 - Document Completeness Checkpoint:**
   Show the Engineer a concise inventory of detected files and `potentially_missing_referenced_documents`. Ask **one question**: proceed on available files (logging missing docs as open risks) or wait for uploads?

3. **Citation-Locked Fact Sheet Playback:**
   Consult `references/contract-risk-checklist.md`. Query `.tender/tender_graph.db` (indexed via `scripts/ingest_tender.py`) for contract clauses in the project's native language. Present only verified facts with `[File - Page/Clause/Sheet]`, marking unstated items as `[Not Stated in Uploaded Documents]`.

4. **EITL Gate 2 - One-Question-at-a-Time Go/No-Go Interview:**
   Consult `references/go-nogo-rubric.md`. Ask the 4 internal gates **one question per turn**:
   - `eligibility_fit` (`PASS` | `JV_REQUIRED` | `FAIL_DISQUALIFIER`)
   - `bonding_and_cashflow` (`STRONG` | `TIGHT_FINANCING_COST` | `BLOCKED`)
   - `bidding_time_capacity` (`SUFFICIENT` | `EXTENSION_NEEDED` | `IMPOSSIBLE`)
   - `execution_and_client` (`FAVORABLE` | `NEUTRAL_FIRST_TIME` | `HIGH_RISK`)

5. **Deterministic Scoring & Engineer Sign-Off:**

   ```bash
   uv run --no-project scripts/score_gonogo.py --input-json "<eitl_answers.json>" --db ".tender/tender_graph.db"
   ```

   Confirm the verdict with the Engineer before generating the final Executive Brief.

## Gotchas

- `score_gonogo.py` exits with code `3` if any EITL answer is missing; never invent placeholder contractor answers.
