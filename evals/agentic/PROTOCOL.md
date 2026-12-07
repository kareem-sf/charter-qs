# CharterQS Agentic Evaluation Protocol (v1)

Evals here are performed by **agents acting as senior quantity surveyors**, not by scripts tuned to pass.
A scripted test can only confirm what its author already expected; an agent working a real tender
pack finds what nobody expected. Regression tests are still written afterwards, but only to lock in
a fix that an agentic eval already proved necessary.

## 1. Real data only
- Every case uses a **real, publicly published** construction document: a government/World Bank/MDB
  BOQ, a published Schedule of Quantities PDF, a public Primavera `.xer` / MS Project `.xml`, a
  buildingSMART / IfcOpenShell sample `.ifc`, a public `.dxf` drawing.
- Raw files are cached **outside the repo** in `/home/user/qs-corpus/<case-id>/` (third-party files are
  never committed). The repo stores only the manifest: source URL, retrieval date, SHA-256, licence
  note, and the ground truth.
- Each agent registers its files in `evals/agentic/corpus/<agent>.json`; the lead merges them into
  `evals/agentic/corpus.json`.

## 2. Ground truth must come from outside CharterQS
Acceptable oracles, strongest first:
1. A total/quantity **printed in the source document itself** (BOQ collection page, summary sheet,
   schedule header, IFC `IfcElementQuantity`).
2. An **independent tool**: LibreOffice headless recalculation, IfcOpenShell geometry, `ezdxf`
   measurement written separately from the skill, MPXJ / native P6 totals.
3. A **hand recomputation by the evaluating agent** in a scratch Python session written from scratch
   (never importing the skill under test), shown in the case log.
CharterQS output graded against CharterQS output is **not** ground truth.

## 3. Grading (per case)
Each case records: role, skill(s), tier, input SHA-256, the exact commands run, the oracle, observed
vs expected, verdict `PASS | FAIL | PARTIAL`, and root cause for every FAIL.
Score = PASS cases / all cases in the tier. Arithmetic tolerance is **0.00** in currency (penny-exact,
Decimal) unless the source itself rounds.

## 3a. The strict EITL rule is graded in every case
A case FAILS — whatever its arithmetic — if any number or decision in the output rests on a default, a guess,
an industry "typical" value, a heuristic pick, a similarity score or a probability instead of a cited document
Fact or an Engineer confirmation. Graders check the output's provenance ledger and also run each skill with
facts deliberately removed: the only correct behaviour is exit code 3 with a `NEEDS_ENGINEER` question that
asks for exactly the missing fact (one question, Engineer's language, options only from the documents).
A rule inferred from printed figures (reverse-engineered rounding, retention basis or thresholds) counts as an assumption, not a document Fact.

## 4. Difficulty tiers (ratchet)
| Tier | What makes it hard |
| :-- | :-- |
| T1 | One clean real BOQ / schedule / model, single language |
| T2 | Multi-sheet real BOQs with preambles, dittos, collections, provisional sums, daywork |
| T3 | PDF-only / scanned SoQ, bilingual Arabic-English, merged cells, broken carry-forwards |
| T4 | Full multi-format pack (BOQ + specs + XER + IFC + DXF) with addenda REV-00 -> REV-02 |
| T5 | Adversarial real packs: deliberately injected arithmetic errors, unit tampering, hidden tabs, leaked PTE rates, out-of-sequence schedule logic — injected by a different agent than the one grading |
| T6+ | Defined when T5 reaches 100%: larger packs, more languages, more formats, time-boxed runs |

**Ratchet rule:** when a tier scores 100% for a role, the next round must add cases from the next
tier (or harder cases in the same tier) — the bar never stays where it was passed.

## 5. Fixing rules
- Fix the **root cause generically** — never special-case a file name, sheet name, column letter,
  row number, or project string. The Zero-Hardcode rule in `AGENTS.md` applies to fixes too.
- After a fix, re-run the failing case AND the whole existing gate (`sync_skills.py --verify`,
  `validate_repo.py`, `pytest`, `artificial_analysis_extreme_evals.py`, `brutal_adversarial_gauntlet.py`).
- Canonical engines live in `_shared/`; vendored copies are refreshed with `python scripts/sync_skills.py`.
- Add a small synthetic regression test only for the behaviour the real case exposed.

## 6. Round logs
Each round writes `evals/agentic/rounds/round-NN/<agent>.md` and appends results to
`evals/agentic/scoreboard.json`.

## 7. Elephant-Goldfish Model (EGM) reviews
CharterQS uses Google's open-source [Elephant-Goldfish Model](https://github.com/google/elephant-goldfish-model)
(Apache-2.0; `claude plugin marketplace add google/elephant-goldfish-model && claude plugin install egm@egm`) for the
parts of evaluation that are about documents and design, alongside the sealed blind benchmark (which stays the
source of accuracy scores). The Elephant (lead, full context) drafts; Goldfish reviewers run in fresh contexts with
no conversation history. Artifacts go to `evals/egm/` (the `EGM artifact directory` line in CLAUDE.md).
- **Drift every round** (`egm-drift-report`): each SKILL.md, CLAUDE.md, README and llms.txt claim is checked against
  the code, plus the two CharterQS rules (STRICT RULE: no default/guess/probability; Agentic Harness: non-blocking,
  no needless stops, no hardcoded heuristics). A documented capability the code does not have is a defect.
- **Design review before each development round** (`egm-review-loop`): the round's design brief is reviewed by
  Goldfish reviewers (`design_critic`, `implementation_readiness`, `comprehension`, `zoom_out`) until two
  consecutive clean rounds (EGM's convergence rule) before agents implement it.
- **Engineer-facing clarity** (`comprehension` reviewer): NEEDS_ENGINEER envelopes, confirmation tables and the
  Arabic/English questions are read by a fresh reader; an unclear or needless question is a defect.
