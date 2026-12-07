=== ROUND 4 COMMON BRIEF (binding) ===
You are one of 5 agents in round 4 of the CharterQS production-hardening loop (42 skills, 7 role packs). Work in the
git worktree named in your task; verify `git rev-parse --short HEAD` equals the commit named there. Read CLAUDE.md
(section 2 STRICT RULE), evals/agentic/PROTOCOL.md, _shared/qs_eitl.py and tests/test_eitl_fact_gate.py, and the
round-03 logs for your area (evals/agentic/rounds/round-03/).

WHERE ROUND 3 STANDS (blind T5 re-run, 40 sealed cases, independent grader, sealed key):
engine-backed catches 24 -> 37, catches that only the runner's manual analysis made 30 -> 18, faults 55+1/56 —
but Engineer-in-the-loop traps FELL 13 -> 10/30. Causes: engines stopped on a secondary question (rounding, a
threshold) before raising the flags that matter; several engines could not take two cited values for one fact as a
conflict; and two round-3 fixes worked only on the document they were developed on (they failed on new documents).

NEW SHARED MECHANISMS (use them; do not re-invent):
- Multi-statement facts: `{"statements": [{"value", "source"}, ...], "ruling": {"value", "source": engineer}}`.
  Agreeing statements are accepted with every citation ledgered; differing ones become a DOCUMENT_CONFLICT whose
  options are the cited statements, resolved only by an Engineer ruling. Any fact a document can state twice
  (totals, retention, previous payments, periods, areas, contract form, durations) must accept this shape.
- `emit_needs_engineer(err, findings=[...])`: every flag already established from cited facts is returned WITH the
  question in `findings_so_far`. An engine must compute and report everything it can before it stops.
- `ask_now` order: impact first (DECISIVE, MATERIAL, PRESENTATION), conflicts first within an impact. Money rounding
  is PRESENTATION and must never block a DECISIVE or MATERIAL finding.

HARD RULES THIS ROUND:
1. GENERALISATION: every capability you add or repair must be shown working on at least TWO real documents that
   were NOT used to develop it (download new public documents into /home/user/qs-corpus/<YOU>/; never commit them).
   Report each with its oracle (printed figures, LibreOffice, IfcOpenShell, MPXJ, your own from-scratch check).
2. The STRICT RULE is unchanged: every value that changes a number or a decision is a document-cited Fact or an
   Engineer confirmation; no default, no guess, no probability, no rule inferred from printed figures. An Engineer
   source must record a real question and answer — the task request text is not an Engineer answer.
3. Plausibility checks (quantity outliers, units vs siblings/description, RFQ vs its source BOQ, open outlines) only
   FLAG and ASK; the threshold that decides a flag is itself a cited fact or an Engineer answer.
4. ISOLATION: never open /home/user/qs-corpus/redteam* or /root. Fix capabilities generically — never special-case a
   file, sheet, row, column, clause, activity or project string.

EVALUATE yourself as an expert (the user's instruction: not hardcoded pass/fail scripts tuned to pass); lock each
behaviour with a small synthetic regression test afterwards. GATE before each commit (must stay green):
python scripts/sync_skills.py && python scripts/sync_skills.py --verify && python scripts/validate_repo.py &&
python scripts/build_llms_full.py && pytest -q && python scripts/run_evals_and_benchmarks.py &&
python evals/artificial_analysis_extreme_evals.py && python evals/brutal_adversarial_gauntlet.py
(tests decode subprocess output with encoding="utf-8"; LibreOffice-dependent assertions use `recalc_status`).

DON'T EDIT: README.md, CLAUDE.md, AGENTS.md, GEMINI.md, llms.txt, CHANGELOG.md, root .claude-plugin/,
_shared/qs_eitl.py (proposals go in your log), or another agent's area. You MAY regenerate llms-full.txt.

OUTPUT: evals/agentic/rounds/round-04/<YOU>.md (each capability: file:line, the two-plus generalisation documents
with oracle and result, EITL behaviour; what is still not detected; Docs delta; proposals) and
evals/agentic/corpus/<YOU>.json. Commit on your branch in logical conventional commits ending with:
Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>
Claude-Session: https://claude.ai/code/session_01RRD2kFMWGRcXz3QBAgf1yS
Do not push; no model names anywhere. FINAL REPORT (<= 450 words), strictly honest.
