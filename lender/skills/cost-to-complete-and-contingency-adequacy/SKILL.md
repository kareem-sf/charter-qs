---
name: cost-to-complete-and-contingency-adequacy
description: "Project monitor's cost-to-complete and contingency adequacy review: per cost line approved budget, committed, incurred or certified to date, cost to complete, estimate at completion and variance; re-adds every printed subtotal; remaining contingency under the facility's own definition against the risk register's exposures on one basis, a cited minimum contingency hold point and the funding gap. No built-in percentages. Use for monthly lender, funder or independent engineer monitoring reports. مراجعة تكلفة الإكمال وكفاية الاحتياطي مقابل سجل المخاطر والحد الأدنى المطلوب وفجوة التمويل في تقارير مراقبة المشروع للممول."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Cost to Complete and Contingency Adequacy (تكلفة الإكمال وكفاية الاحتياطي)

## The Fact Rule

Every budget, committed, incurred, cost-to-complete and forecast figure, the remaining contingency and its definition,
each risk exposure and its basis, the minimum contingency and the committed funding (with its unit multiplier, e.g. a
table in $1,000) is a Fact. There is no default contingency percentage and no adequacy threshold.

## Contract

`currency`, `currency_decimals`, `lines[]` (`code`, `name`, `budget`, `incurred`, optional `committed`, at least one
of `cost_to_complete` and `forecast_final`, optional `printed.remaining_budget` / `printed.variance`),
`printed_totals` (`budget`, `incurred`, `cost_to_complete`, `forecast_final`, `remaining_budget`, `variance`),
`contingency.remaining` (use `statements` for every figure the reports give), `contingency.definition`, optional
`contingency.budget_components[]` with `printed_total`, `risk_register[]` (`id`, `basis`, `exposure`),
`adequacy.exposure_basis`, optional `adequacy.minimum_contingency` and `printed_total_exposure`,
optional `funding.committed_funding` and `funding.multiplier`.

## What the engine detects

- A line whose printed forecast is not incurred + cost to complete; a printed subtotal that is not the sum of its
  lines; a printed contingency total that is not the sum of its components: each asked as a DOCUMENT_CONFLICT.
- Every printed total is re-added, committed and uncommitted included (`printed_totals`), and every printed subtotal
  (`printed_subtotals: [{label, lines: [codes], <column>: Fact}]`); an unknown printed column is refused, not skipped.
- Month-on-month movement (`previous_report`: label, lines by code, contingency_remaining): `Movement` sheet and flags
  `SPENT_MORE_THAN_PREVIOUS_COST_TO_COMPLETE`, `FORECAST_INCREASED`, `INCURRED_DECREASED`, `BUDGET_CHANGED`,
  `LINE_NEW_SINCE_PREVIOUS`, `LINE_REMOVED_SINCE_PREVIOUS`, `LINE_RENAMED_SINCE_PREVIOUS`, `CONTINGENCY_DRAWN_THIS_PERIOD`.
- `stated_rounding_unit` (only when the report says in words that its figures are rounded, e.g. "rounded to the
  first decimal ... totals may not equal line item sums"): subtotal, line and movement checks then accept the
  difference that rule allows (figures combined x half the unit) as `WITHIN_STATED_ROUNDING` and ask only beyond it.
  `previous_report.printed_totals` + `printed_movement` check a sentence such as "$41.9M was incurred this period".
- Several stated figures for remaining contingency: DOCUMENT_CONFLICT asked first, with every citation.
- A risk stated on a different basis from the test basis: asks for its exposure on the test basis.
- Flags: `LINE_FORECAST_OVER_BUDGET`, `COMMITTED_EXCEEDS_FORECAST`, `NEGATIVE_COST_TO_COMPLETE`,
  `CONTINGENCY_EXHAUSTED`, `CONTINGENCY_BELOW_RISK_EXPOSURE`, `CONTINGENCY_BELOW_REQUIRED_MINIMUM`, `FUNDING_GAP`.

## Workflow

1. Extract the cost table rows and the subtotal row, every contingency statement, the risk register and funding.
2. Run `scripts/assess_cost_to_complete.py --config-json <ctc.json> --out Cost_To_Complete.xlsx`.
3. Exit 3: ask `ask_now`. Exit 0: present totals, headroom, funding gap and flags; `adequacy_opinion` is the advisor's.
