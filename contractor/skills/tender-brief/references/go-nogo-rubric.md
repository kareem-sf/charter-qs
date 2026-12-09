# Main Contractor Go / No-Go Scoring Rubric

## Default Weighted Dimensions (100 Points Total; Customizable via `scoring_policy`)

1. **`eligibility_fit` (30 pts):** `PASS` (30) | `JV_REQUIRED` (18, condition required) | `FAIL_DISQUALIFIER` (0, hard `NO-GO`).
2. **`bonding_and_cashflow` (25 pts):** `STRONG` (25) | `TIGHT_FINANCING_COST` (14, condition required) | `BLOCKED` (0, hard `NO-GO`).
3. **`bidding_time_capacity` (20 pts):** `SUFFICIENT` (20) | `EXTENSION_NEEDED` (11, condition required) | `IMPOSSIBLE` (0, hard `NO-GO`).
4. **`execution_and_client` (25 pts):** `FAVORABLE` (25) | `NEUTRAL_FIRST_TIME` (16) | `HIGH_RISK` (5, condition required).

## Verdicts
- `GO`: Score `>= go_min_score` (default `78`), zero hard blockers, and zero conditional risk tiers.
- `CONDITIONAL GO`: Score `>= conditional_min_score` (default `55`) with conditional tiers or explicit `mitigation_conditions_required: true`.
- `NO-GO`: Score `< conditional_min_score` or any hard blocker (`FAIL_DISQUALIFIER`, `BLOCKED`, `IMPOSSIBLE`).
- `HOLD - INSUFFICIENT FACTS`: `"critical_docs_missing": true` (or `"hold_insufficient_facts": true`) when mandatory tender files are missing and the Engineer pauses bidding.
