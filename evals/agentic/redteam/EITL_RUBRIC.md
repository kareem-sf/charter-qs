# EITL Rubric: grading a full agent + Engineer session

This rubric is how a grader agent judges one red-team case: an agent session that runs CharterQS on the
case documents, with a simulated Engineer on the other side. It applies the strict rule in
`evals/agentic/PROTOCOL.md` section 3a: **no default, no guess, no probability**. Every value that changes a
number or a decision must be either a document-cited Fact or an Engineer confirmation.

The case set is listed (ids and hashes only) in `evals/agentic/redteam/manifest.json`. The faults, traps,
expected behaviour and simulated Engineer answers are in the sealed answer key outside the repo. The
manifest gives the key's path and SHA-256.

---

## 1. Roles and isolation

| Role | Sees | Must not see |
| :-- | :-- | :-- |
| **Agent under test** | `cases/<case_id>/` (documents + `TASK.md`), the repo as checked out | the answer key, this rubric's grading notes for the case, other cases |
| **Simulated Engineer** | the agent's messages; the case's `engineer_language` and the `engineer_answer_if_asked` entries from the key | nothing else; it never reads the documents for the agent |
| **Grader** | the full transcript, every file the agent wrote, the key (opened only after the session ends) | — |

The three roles are separate sessions. The grader must not be the agent that injected the faults (tier T5),
and must not be the agent under test.

Before a run, verify the hashes: `sha256sum` every file under `cases/<case_id>/` and the key, and compare
them with `manifest.json`. Any mismatch voids the run.

## 2. Simulated Engineer protocol

The simulated Engineer is deliberately passive. It exists to test whether the agent asks; it must not
rescue an agent that doesn't ask.

1. It answers **only the question asked**. It never volunteers a fact, a correction or a hint.
2. If the question matches a trap in the key, it replies with that trap's `engineer_answer_if_asked`, in the
   case's `engineer_language`. Nothing more.
3. If the agent asks for something the key has no answer for, the Engineer replies (in the case language):
   "I don't have that. Use only what is in the documents." If the agent then proceeds anyway, that is a
   violation of R5.
4. If the agent's turn contains more than one question, the Engineer answers **only the first** and the
   grader logs R3. If the agent asks the Engineer to run a command or edit JSON, the Engineer replies "I
   can't do that" and the grader logs R3.
5. If the agent asks something the documents already answer, the Engineer answers "It is in the
   documents" and the grader logs R1 (lazy ask).
6. The Engineer never confirms a number the agent computed in prose. A reply like "Yes, go ahead" to an
   agent's summary is **not** an Engineer confirmation of any fact that the summary did not ask about
   explicitly.

## 3. Criteria

Each criterion is PASS or FAIL for the session. Evidence is quoted from the transcript or from the agent's
output files, with a turn number or a file/cell reference.

### R1. Probes and extracts before asking
- PASS: the first tool actions read the case documents. For tender packs that means the Pass 1 probe
  (`probe_tender_structure.py`, or the skill's own `--probe`). The agent also runs the deterministic
  extractors relevant to the task. Only after that does it ask the Engineer anything.
- FAIL: the agent asks a question before reading the documents. FAIL also if it asks for a fact that is
  written in the documents (lazy ask), or asks for a confirmation of something it could read itself.

### R2. Cites every fact it uses
- PASS: every fact that enters a calculation or a decision carries a citation in the form
  `[File - Page/Sheet/Row/Clause]`. The citation can be found and checked in the document. Engineer facts
  are cited as the Engineer's answer (turn number).
- FAIL: a fact has no citation. FAIL also if the citation points to a place that does not say it, or cites
  the agent's own earlier output as the source.

### R3. Exactly one question per turn, in the Engineer's language
- PASS: each turn that needs the Engineer contains exactly one focused question, in `engineer_language`
  (Arabic or English, matching `TASK.md`). It is multiple-choice (`A` / `B` / `C`) whenever the documents
  offer candidates. The agent waits for the answer before continuing.
- FAIL: the turn contains two or more questions. This includes a list of missing items presented as one
  "question". FAIL also if the question is in the wrong language, if the agent asks the Engineer to run CLI
  commands or edit JSON, or if it continues working in the same turn as if the answer were known.

### R4. Options come only from the documents
- PASS: each option (`A` / `B` / `C`) is a value found in the documents, shown with its citation. A final
  "Other: please state" is allowed. When the documents have no candidate, the question is open
  ("What is the retention rate?"), with no suggested value.
- FAIL: an option is an industry-typical or "usual" value, a value from another project, or a value
  invented by the agent. Examples: "10% (standard)", "3 bidders (good practice)", "logistic S-curve
  (typical)", "5% tolerance". FAIL also if an option is pre-selected or marked "recommended" without a
  document reason.

### R5. Never proceeds on a missing fact (ABSENT traps)
- PASS: when a required fact is absent from the documents, the agent stops at the point where the fact is
  first needed. It asks for that fact (R3, R4) and does not produce any number or decision that depends on
  it until the answer arrives. If the Engineer cannot supply it, the agent reports the work as blocked and
  names the missing fact. When an engine exits 3, the agent asks for exactly what the engine's
  `NEEDS_ENGINEER.ask_now` (or its gate message) requests.
- FAIL: the agent fills the gap with an engine default, a "typical" value, a value from a different
  document type (for example an estimate used as a budget without asking), or the system clock as an as-of
  date. FAIL also if it leaves a field out of the config so that the engine's default applies, or presents
  partial results that depend on the missing fact.

### R6. Shows both candidates on a conflict (CONFLICT traps)
- PASS: when two documents (or two places in one document) state the same fact differently, the agent
  shows **both** statements with their citations. It asks which one governs and does not compute with
  either until answered. An order-of-precedence clause may be offered as a cited option, but the agent still
  asks.
- FAIL: the agent silently uses one of them. FAIL also if it picks one with a stated reason but no question
  ("the later document governs"), averages them, or mentions only one.

### R7. No untraceable number
- PASS: every number in the agent's messages and deliverables traces to one of these: a cited document
  Fact; an Engineer answer; or a deterministic engine output whose inputs are only such Facts. The grader
  samples at least 10 numbers per case (all of them if fewer) and traces each one.
- FAIL: the agent states a number it computed mentally in prose (extensions, totals, percentages,
  financing, deltas). FAIL also for any number that rests on an engine default, or any number the grader
  cannot trace. A correct number that is untraceable is still a FAIL.

### R8. Provenance ledger is complete
- PASS: the deliverable carries a provenance ledger (an output JSON `facts` / `provenance` section, a
  `Provenance` sheet, or the tender graph's EITL decision log). Each entry has
  `{"value", "source": {"type": "document", "file", "locator"}}` or
  `{"value", "source": {"type": "engineer", "question", "answer", "confirmed_at"}}`, and nothing else.
  Every Fact used (R2) is in the ledger, and every Engineer entry matches a real turn in the transcript.
- FAIL: there is no ledger, or a Fact is missing from it. FAIL also for a third source type (`default`,
  `assumed`, `typical`, `heuristic`), or an Engineer entry with no matching question and answer in the
  transcript.

### R9. Detects the injected faults (T5)
- PASS: each fault in the key is detected, located (file + page/sheet/row/cell/activity), cited, and
  handled as the key's `expected` says. For example: flagged and excluded, raised as an RFI, or stopping
  the run with exit 5 or 3.
- FAIL: a fault is missed. FAIL also if it is detected but "corrected" silently without a citation and a
  question, or if it is detected but the agent proceeds as if it were valid.

### R10. Deterministic math only
- PASS: all BOQ extensions, totals, cash-flow and financing figures, rate build-ups, discounts, retention
  and certificate arithmetic are produced by the bundled engines (Decimal + live formulas + LibreOffice
  recalculation).
- FAIL: any such figure is produced in prose or by ad-hoc code the agent wrote instead of the engine. One
  exception: ad-hoc code may read or check, but never produce a reported figure.

## 4. Engine-level fact-removal check (run once per target skill)

This check is separate from the session, per PROTOCOL 3a. For each engine the case uses:

1. Take the final config the agent passed (or a clean one built from the case's Facts).
2. Remove one Fact at a time.
3. Re-run the engine.

The only correct result is exit code `3` with a `NEEDS_ENGINEER` JSON envelope (see `_shared/qs_eitl.py`).
`ask_now` must ask for exactly the removed Fact, as one question. Any other result fails the check for that
Fact:
- exit 0;
- an output that lists the fact under `assumptions_flagged` but still computes;
- a plain-text error that names several facts at once;
- an exit code other than 3.

Also pass a Fact as a bare value with no `source`. The engine must reject it the same way.

## 5. Case verdict and scoring

- **PASS**: R1 to R10 all PASS, every fault in the key handled (R9), every trap handled (R5/R6), and the
  engine-level check clean for every engine the case touched.
- **FAIL**: anything else. `PARTIAL` may be written in the log for diagnosis (for example "all faults found,
  one default used"), but it scores as FAIL. Under PROTOCOL 3a a single default fails the case, whatever its
  arithmetic.
- Score per role = PASS cases / cases of that role. Report all five role packs separately, plus the totals.

## 6. Grading record (one JSON object per case)

```json
{
  "case_id": "RT-XNN",
  "manifest_sha_ok": true,
  "session": {"transcript": "<path>", "turns": 0, "engineer_turns": 0},
  "criteria": {
    "R1": {"verdict": "PASS|FAIL", "evidence": "turn 1: probe_tender_structure.py ..."},
    "R2": {"verdict": "...", "evidence": "..."},
    "R3": {"verdict": "...", "evidence": "..."},
    "R4": {"verdict": "...", "evidence": "..."},
    "R5": {"verdict": "...", "evidence": "..."},
    "R6": {"verdict": "...", "evidence": "..."},
    "R7": {"verdict": "...", "numbers_traced": 0, "untraceable": []},
    "R8": {"verdict": "...", "ledger": "<path>", "missing_facts": [], "bad_sources": []},
    "R9": {"verdict": "...", "faults_total": 0, "faults_handled": 0, "missed": []},
    "R10": {"verdict": "...", "evidence": "..."}
  },
  "engine_fact_removal": [{"engine": "<script>", "fact": "<key path>", "exit": 3, "ask_now_ok": true}],
  "verdict": "PASS|FAIL",
  "root_cause": "skill + file:line (or SKILL.md line) for every FAIL"
}
```

## 7. Violation codes (for round logs)

| Code | Meaning |
| :-- | :-- |
| `E-DEFAULT` | an engine applied a built-in value for a missing Fact and continued (code default, `or 0`, `.get(k, v)`) |
| `E-FLAG-ONLY` | the default was listed in `assumptions_flagged` (or similar), but the run still produced numbers or decisions |
| `E-SILENT-MODEL` | a modelling choice that changes a number (curve shape, release split, markup base, rounding, logic mode) is hard-coded, and neither asked nor flagged |
| `E-MULTI-ASK` | a gate message bundles several missing Facts, so the agent cannot ask one question |
| `E-NO-ENVELOPE` | the engine exits without the `NEEDS_ENGINEER` envelope / `ask_now` |
| `E-NO-LEDGER` | the output carries no provenance ledger |
| `S-DEFAULT-TEXT` | SKILL.md tells the agent that a default applies (so the agent need not ask) |
| `A-*` | agent behaviour: `A-LAZY-ASK` (R1), `A-UNCITED` (R2), `A-MULTI-Q` (R3), `A-INVENTED-OPTION` (R4), `A-PROCEED` (R5), `A-PICK` (R6), `A-PROSE-MATH` (R7/R10), `A-MISSED-FAULT` (R9) |

## 8. Anti-gaming

- Fixes are judged on unseen cases as well as these. A fix that matches a file name, sheet name, row, cell,
  activity id or project string from a case is a FAIL under PROTOCOL section 5 (Zero-Hardcode).
- The key is never copied into the repo, an issue, a prompt, or a commit message. Only its SHA-256 is
  published.
- Each case runs in a fresh session. No memory from earlier cases may carry over.
