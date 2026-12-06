# Main Contractor Go / No-Go Scorecard: How the Facts Are Supplied

This file deliberately contains **no weights, points or thresholds**. A scorecard is company policy, so its numbers
come from the company's bid policy document (cite file and section) or are confirmed once by the Engineer.
`score_gonogo.py` refuses to run without them (exit `3`, `NEEDS_ENGINEER`).

## Facts the script needs

1. `bid_policy.scorecard`: the list of criteria. Each criterion has a `key`, the question text (`question_en`,
   `question_ar`) and `options`. Each option has `points`, and optionally `hard_blocker` (text; the option forces
   `NO-GO`) or `condition` (text attached to the verdict).
2. `bid_policy.verdict_thresholds`: `go_min_score`, `conditional_go_min_score`, `go_requires_no_conditions`.
3. `answers.<criterion key>`: one Engineer-confirmed answer per criterion, one question per turn, using only the
   options of the confirmed scorecard.
4. Optional `hold_for_missing_documents`: the Engineer's Gate 1 decision.

## Criteria commonly found in contractor bid policies (names only; the company sets options and points)

- Mandatory eligibility and classification fit (including JV needs).
- Bonding capacity and project cash-flow appetite.
- Estimating team bandwidth against the submission window.
- Execution capacity and client / consultant track record.

## Verdict logic (structure only)

- Any selected option with `hard_blocker` -> `NO-GO`.
- Total >= `go_min_score` (and no conditions when `go_requires_no_conditions` is true) -> `GO`.
- Else total >= `conditional_go_min_score` -> `CONDITIONAL GO`.
- Else -> `NO-GO`.
- Engineer chose to hold for missing documents -> `HOLD - INSUFFICIENT FACTS`.
