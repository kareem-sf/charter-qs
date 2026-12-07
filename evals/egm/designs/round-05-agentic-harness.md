# Round 5 design: CharterQS as an agentic harness that never chokes and never guesses

Status: draft for Goldfish review (EGM `egm-review-loop`). Owner: lead (Elephant).

## 1. Problem

CharterQS (42 skills, 7 role packs) must be production-grade for every party in the construction commercial chain.
Two binding rules govern it (CLAUDE.md):

- **Strict rule (section 2):** every value that changes a number or a decision is a document-cited Fact
  (`{type: document, file, locator}`) or an Engineer answer (`{type: engineer, question, answer, confirmed_at}`).
  No default, guess, probability, or rule inferred from printed figures.
- **Agentic harness (section 0):** the AI agent is the brain; scripts are instruments for exact parsing, arithmetic,
  CPM, geometry and verification. Engines are non-blocking: they return findings, a PROVISIONAL result with pending
  items left blank, and one `confirmation_table`; the agent asks less and smarter and remembers the Engineer.

Evidence that the code does not yet meet both rules:

1. The EGM drift review (`evals/egm/2026-12-07_DRIFT_REPORT.md`) found drift in 70 of 78 documents. Recurring
   classes: (a) built-in commercial values still decide results (zero payment lag, advance in month 0, every draw =
   100 % of certified, a fixed drawdown in-balance formula, fixed line rounding, the closer writing a final bill while
   decisive items are pending); (b) engines stop without returning what they already found (bid leveler, quote
   extractor, dry-cost builder, Go/No-Go, RFI exporter, terms review, attendance auditor, claims gate errors,
   supplier/lender `GateError` exits); (c) Engineer rulings are read but discarded, or close a question without
   changing the figures; (d) rule-type facts accept a citation that only names a page; (e) fixed text heuristics
   decide outcomes (contract-form regexes, scanned-page character counts, crop caps, capitals ratios);
   (f) unapproved changes are certified with only a flag; (g) crashes (Excel-letter columns in the quotation writer,
   rounding modes in the write-back, multi-project XER in delay analysis).
2. The blind T5 benchmark (40 sealed cases, independent grader) reached 55+1/56 faults and 10/30 traps in round 3;
   round-4 grading is pending. Fixes that worked on their development document failed on new documents (hidden-sheet
   rate matching, bracketed figures in clauses), which points at hardcoded text matching.

3. Round-4 blind T5 grade (independent grader, same rules): faults 55+1/56, engine-backed catches 52 (agent-only 3),
   traps 21/30, substantive violations 10, engine findings returned with the question in 33/40 cases, 34 needless
   questions (18 already answered by the documents, 9 thresholds with nothing to compare, 3 that could not change the
   decision, 2 presentation before substance, 2 rounding differences raised as conflicts). Generic remaining misses:
   agents computing figures under each candidate value before the Engineer answers (no engine guard); approval-band
   gaps between non-adjacent bands; blank placeholder particulars in subcontract terms not asked; tax-basis conflicts
   ranked below dry costs; unit-vs-description and order-of-magnitude checks waiting for an Engineer threshold before
   flagging anything; seven gates without a provisional result; retention asked after an overrun threshold;
   rule-type facts accepted without a quoted clause.

## 2. Goals

- G1 Zero needless stops: every engine, on every exit that needs a human decision, returns
  `findings_so_far`, a `provisional` result (pending items blank) and the shared `confirmation_table`
  (`_shared/qs_eitl.py`). Only an unreadable input file may exit without them.
- G2 Zero built-in decisions: every drift item of class (a), (d), (f) removed; a rule-type fact needs a quote of the
  rule or its clause, judged by the agent and recorded with the quote, not by a keyword regex.
- G3 The Engineer is remembered: `engineer_rulings` and `standing_instructions` are honoured by every engine (already
  in `FactBook.get`); rulings on figures change the figures they decided, and record the values they decided.
- G4 The agent reads, the engine verifies: replace class (e) heuristics with evidence the engine returns for the
  agent to judge (`for_agent_review`), and engines verify the agent's recorded reading exactly.
- G5 No crashes on real inputs listed in class (g).
- G7 No figures under unconfirmed candidates: an engine never returns totals computed from a candidate value of a
  pending DECISIVE fact; the provisional result shows the pending line blank, and the confirmation table shows only
  the cited candidates.
- G8 Ask only what can change the result: a threshold or tolerance is asked only when something is compared against
  it; a difference below the document's printed precision is never a conflict; facts the documents state are cited,
  not asked. Plausibility checks (unit vs description and siblings, order of magnitude) raise a flag with evidence at
  once, and only the decision taken on the flag needs the Engineer.
- G6 Documentation tells the truth: each SKILL.md matches its code (EGM drift must show no class (a)-(g) item for the
  touched skills).

## 3. Non-goals

- No new role packs this round. No change to the sealed benchmark sets. No relaxing of the strict rule.

## 4. Design

### 4.1 One envelope (done in `qs_eitl`)
`emit_needs_engineer(err, findings=, provisional=, **result)` and `confirmation_table()` are the only way to ask.
Engines call them; no engine builds its own envelope or prints a bare stderr line for a human decision.

### 4.2 Rule-fact citation (agent-judged, engine-recorded)
A rule-type Fact carries `rule_quote` (the sentence of the rule as written) next to its `source`. The engine checks
that a quote is present and non-empty, and records it in the Provenance sheet; it does not judge wording. Missing
quote -> one `confirmation_table` row asking the agent to quote the clause or the Engineer to confirm the rule.

### 4.3 Rulings that change figures
A ruling on a figure (which of two printed amounts governs, a transposed quantity) is applied to the computation
and recorded with `decided: {field, values, locators}`; when those values change, the ruling no longer applies.

### 4.4 Evidence instead of heuristics
Where a heuristic decides today, the engine returns the evidence (counts, positions, candidate pairs, the text
spans) under `for_agent_review`, and accepts the agent's recorded judgement as a Fact with source `engineer` only
when the Engineer confirmed it, or as an agent reading with its quoted evidence for non-decisive classifications.

## 5. Work split (5 agents, worktrees created by the lead from one commit)

- E1 contractor engines + Excel/PDF engine (drift contractor part, quote extractor, leveler, closer, dry cost,
  xlsx audit command, PDF heuristics, hidden-sheet matching generalisation).
- E2 schedules, QTO, claims (multi-project XER, rulings discarded in delay analysis, data-date answer path,
  NO_MODEL_SOURCE for missing CAD blocks, Go/No-Go `custom_conditions` sourced, claims gate errors).
- E3 consultant + client (unapproved changes not certified without instruction, capex lag/advance, draw = 100 %
  certified, rounding stages as facts in cost plan and final account, rulings change figures).
- E4 subcontractor + supplier + lender (quotation writer crash and formula overwrite, terms review findings,
  attendance auditor findings, GateError envelopes, drawdown in-balance definition, slippage auto-pick, supplier
  tax/lead-time defaults, `gal` reading).
- E5 independent verifier: re-runs the EGM drift review on the merged code and runs the Goldfish `comprehension`
  reviewer on real NEEDS_ENGINEER envelopes and confirmation tables (Arabic and English).

## 6. Acceptance

- Gate green (sync, validate, llms-full, pytest with and without LibreOffice, run_evals, AA evals, gauntlet).
- Each capability shown on at least two real documents not used to develop it.
- EGM drift on touched documents: no item of classes (a)-(g).
- Blind T5 re-run after merge, graded by the independent grader with the same rules: target 56/56 faults with
  engine-backed evidence where the capability exists, 30/30 traps, 0 substantive violations, and fewer needless
  questions than round 4. If met, the sealed T6 set (44 cases, 7 parties) is opened.
