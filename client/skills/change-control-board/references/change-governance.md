# Change Governance Rules

## Delegation of authority

List each role with its maximum single change (`max_single_change`) or `unlimited: true` for the highest body. The
required authority for a change is the lowest role whose limit covers the change's absolute value, raised by any
escalation rule that applies:

- `cumulative_exceeds_contingency`: the running total of approved and pending changes, in register order, exceeds the
  contingency approved at award.
- `changes_completion_date`: the change carries a non-zero `time_impact_days`.

## Contingency and growth caps

- The contingency is an amount or a percentage of the original contract sum, from the award resolution.
- Cumulative growth caps are often statutory (for example a cap on change orders as a percentage of the original
  contract price). Record any exclusions the statute allows; the engine reports headroom against the cap.

## Split change orders

Most policies forbid splitting related work into several change orders to stay under a delegated limit. The engine
groups approved changes by `scope_ref` and approver and flags groups that together exceed the approver's limit.

## Real-data lessons (round-01)

- One published municipal policy: up to 10,000 by the construction engineer, up to 20,000 by the city engineer, above that
  or beyond the award contingency by the board (the policy text says the contingency is "generally 8%", so the figure for
  each contract was confirmed from its award resolution), and a 15% statutory cumulative cap. These are that city's
  figures, quoted to show the structure; they are never a value to adopt for another employer.
- One real contract carried a single change order of 14.89% of the original price: board approval required, the
  contract's cited contingency exceeded, and only 1,534.87 of headroom left under that statute's 15% cap.
