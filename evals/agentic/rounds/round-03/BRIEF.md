=== ROUND 3 COMMON BRIEF (binding) ===
You are one of 5 agents in round 3 of the CharterQS production-hardening loop (bilingual Arabic/English QS &
tendering skills for AI agents; 34 skills in 5 role packs). You work in the git worktree named in your task, on its
own branch; verify first that `git rev-parse --short HEAD` there is the commit named in your task. Read CLAUDE.md
(section 2 STRICT RULE, including the sentence on rules inferred from printed figures), evals/agentic/PROTOCOL.md,
_shared/qs_eitl.py (FactBook, Question.impact, DOCUMENT_CONFLICT-first `ask_now`) and the round-02 logs for your area.

WHERE ROUND 2 STANDS (blind T5 run, 40 sealed cases graded against a sealed key by an independent grader):
every injected fault was caught or partly caught (54+2/56), but only 24 catches were backed by an engine output and
30 came from the runner's own manual analysis; only 13/30 Engineer-in-the-loop traps passed. The goal of round 3 is
that CharterQS ITSELF detects, stops and asks — so the agent does not have to do the QS's thinking by hand.

THE STRICT RULE (unchanged, no exceptions): every value that can change a number or a decision is a document-cited
Fact or an Engineer confirmation. No default, no guess, no probability, and no rule inferred from printed figures.
Heuristics may only raise flags or propose document-cited candidates. When the documents contradict each other, the
engine shows both cited values and asks (DOCUMENT_CONFLICT). Every non-success exit that needs a human decision
must print the NEEDS_ENGINEER envelope (exit 3) — never a bare traceback, exit 2 or exit 4 without a question,
unless the input file is genuinely unreadable. Tag every Question with impact (DECISIVE / MATERIAL / PRESENTATION);
money rounding is PRESENTATION.

ISOLATION: do NOT open anything under /home/user/qs-corpus/redteam* or /root (sealed tests and keys). Develop and
evaluate on the real corpus in /home/user/qs-corpus/A1..A4 and on newly downloaded real public documents (store
them under /home/user/qs-corpus/<YOU>/, never in the repo). Fix capabilities GENERICALLY — never special-case a
file, sheet, row, column, activity, clause or project string.

EVALUATE YOURSELF as an expert (the user's instruction: not hardcoded pass/fail scripts tuned to pass): for every
capability you add, find or build a realistic real-document case, establish the oracle outside CharterQS (printed
figures, LibreOffice, IfcOpenShell, MPXJ, your own from-scratch recomputation), and show the engine flags / stops /
asks correctly — then lock it with a small synthetic regression test. Also act as the agent+Engineer pair: remove
facts one at a time and inject contradictions; the engine must ask the right single question first.

GATE before each commit (must stay green): python scripts/sync_skills.py && python scripts/sync_skills.py --verify &&
python scripts/validate_repo.py && python scripts/build_llms_full.py && pytest -q && python
scripts/run_evals_and_benchmarks.py && python evals/artificial_analysis_extreme_evals.py && python
evals/brutal_adversarial_gauntlet.py. Subprocess calls in tests decode with encoding="utf-8"; LibreOffice-dependent
assertions use the `recalc_status` fixture.

DON'T EDIT: README.md, CLAUDE.md, AGENTS.md, GEMINI.md, llms.txt, CHANGELOG.md, root .claude-plugin/ (except C4,
which registers new packs), _shared/qs_eitl.py (write proposals in your log), or areas owned by another agent.
You MAY regenerate llms-full.txt. Put wording for lead-owned files under "Docs delta" in your log.

OUTPUT: evals/agentic/rounds/round-03/<YOU>.md (capabilities added with file:line; each with its real-case evidence
and oracle; EITL behaviour tests; anything still not detected; Docs delta; next-round proposals) and
evals/agentic/corpus/<YOU>.json for new real cases. Commit on your branch in logical conventional commits ending with:
Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>
Claude-Session: https://claude.ai/code/session_01RRD2kFMWGRcXz3QBAgf1yS
Do not push; no model names anywhere. Use scratch files with a unique prefix.
FINAL REPORT (<= 450 words): branch, commits, capabilities added (one line each with evidence), still-undetected
items, Docs delta summary. Be strictly honest.
