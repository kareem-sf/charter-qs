---
name: subcontract-terms-risk-review
description: "Subcontract terms and conditions risk reviewer for specialist subcontractors. Use when reading a main contractor subcontract order, agreement, preliminaries bill or conditions (PDF, Word or text) to find pay-when-paid or pay-when-certified clauses, back-to-back retention, set-off and contra charges, liquidated damages, bonds, deemed inclusions, no-claim clauses, warranty and defects periods, and expected topics with no matching clause, each proposed with the verbatim clause text and citation for the Engineer to confirm or reject. مراجعة شروط عقد مقاول الباطن وأمر التكليف لاكتشاف شرط الدفع عند القبض وحجز الضمان المرتبط بالعقد الرئيسي والخصومات وغرامات التأخير والضمانات البنكية وبنود عدم المطالبة وفترة الصيانة والمواضيع التي لا يوجد لها بند مطابق، مع نص البند الحرفي والمرجع ليعتمدها المهندس أو يرفضها."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Subcontract Terms Risk Review (مراجعة شروط عقد مقاول الباطن)

Segments a subcontract document into numbered clauses using its own numbering layout, then builds a cited register of proposed risk flags from a risk taxonomy that you write for this document. The script never decides what a clause means. A keyword hit, or a keyword miss, is only a proposal: the Engineer confirms or rejects each flag.

## Two-Pass Workflow

1. **Pass 1, Probe.** Run `scripts/review_subcontract_terms.py --input <subcontract.pdf|.docx|.txt> --probe`.
   - `line_start_shapes`: the first token of each line with digits masked as `#` (for example `#.#` for `2.1`), with counts and an example. Use it to write the clause numbering pattern.
   - `repeated_line_candidates`: lines that repeat on more than one page with digits masked (for example `Page # of #`), with the pages count and `y0_counts` (the heights where they sit on a PDF page). Nothing is removed automatically.
   - Add `--clause-id-pattern <regex>` to see the clauses that pattern finds, their page, `label_x` and a `label_x_histogram`.
2. **Agent Brain, `RiskTaxonomyContract`.** From the probe and your own reading of the text, write:
   - `clause_id_pattern` (required; the document's own numbering, for example `^\d{1,3}(?:\.\d{1,3}){0,4}$`).
   - `strip_repeated_lines`: the running headers and footers to drop, as `{"masked_text": "Page # of #", "y0": [794, 803]}`. Give the heights so the same words in the body are kept. A footer that is not stripped is appended to the clause above it.
   - `clause_label_x_positions` (the numbering margins from the histogram) or `clause_label_max_x`, so a quantity "1" in a price column or a wrapped "12 years" is not a clause.
   - optional `clause_prefix`, `page_ranges` (for example only the preliminaries bill, or skipping an execution page), `ignore_line_patterns` (repeated table headers; never a pattern that also matches clause labels).
   - `duration_unit_tokens` in the document's language.
   - `risk_topics[]`: `topic`, `severity`, `severity_if_absent`, `match_any` (short phrases copied from this document's wording), optional `clause_ids`, and `why`. Severities are proposals.
   - Include topics you expect but cannot see (retention, liquidated damages, set-off, bonds, payment period). If no phrase matches, the register proposes `NO_MATCH`. That is not proof of silence; the Engineer confirms it.
3. **Pass 2, Register.** Run `scripts/review_subcontract_terms.py --input <file> --schema-json <taxonomy.json> --out-xlsx Subcontract_Risk_Register.xlsx`.
   - Without a contract, or without `clause_id_pattern`, the script exits with code 4 (`AGENT_SCHEMA_REQUIRED`).
   - Every row has `review_status` `PROPOSED_FOR_ENGINEER_REVIEW` until an `engineer_review[]` entry decides it: `{"topic", "clause" ("-" for NO_MATCH), "value": "CONFIRMED" | "REJECTED", "source": {"type": "engineer", ...}}`. A review with a document source is refused (exit 3): the decision is the Engineer's.

## Words, figures and the preamble

- Text before the first clause label (title block, drafting notes) is reviewed as clause `PREAMBLE`; a bracketed figure after number words ("five (10) business days") stays in its clause even when it wraps to the next line.
- Every "words (figures)" pair is read exactly (English or Arabic). A pair that disagrees is a DOCUMENT_CONFLICT question (exit 3) showing both cited readings. Resolve it with the contract's own rule as `words_figures_rule` (`words_govern` / `figures_govern`, cited to its clause) or with an Engineer ruling in `words_figures_rulings[]` (`{"clause", "words", "figures", "value", "source"}`). Ask the Main Contractor to correct the clause; never pick a reading yourself. `words_figures.discrepancies` lists every pair and how it was resolved.

## Reviewing the Result

- Re-run the probe and fix the contract if a hit lands on the wrong clause. Common causes are a wrong label margin on a two-column page, an ignore pattern that removed real clause labels, or a running line that was not stripped.
- Each row has the full verbatim `clause_text`, the percentages, durations and every number written in that clause (reading aids, never used in a calculation), the `basis` (`KEYWORD_MATCH` or `AGENT_CITED_CLAUSE_ID`) and a citation such as `[Subcontract.pdf - Page 11 - Clause 2]`.
- `status` is `PROPOSED_FOR_ENGINEER_REVIEW` while any row is undecided. Ask the returned `next_review_question` (one flag per turn), add the answer to `engineer_review[]`, and re-run. `status: ok` means every flag is decided; the `provenance` ledger and `Provenance` sheet list each decision.
- Feed confirmed retention, payment periods and conditional payment clauses into `../subcontract-payment-application/SKILL.md` as document Facts citing the clause, and price confirmed deemed inclusions in `../trade-quotation-builder/SKILL.md`.

## Round-4 behaviours (conflicts as facts, findings before questions)

- A bracketed figure stays with its words when the figure carries a sign ("(5%)"), when its bracket opened on the previous line, when a running header / footer sits between the words and the figure (page break), and in the figures-first form wrapped at the figure ("14 (fourteen) days"). A label that repeats (an exhibit or appendix numbering 1, 2, 3 again) opens a qualified numbering block (`B2/1`, or names from `numbering_block_names`) so appendix items never collide with clause numbers.

