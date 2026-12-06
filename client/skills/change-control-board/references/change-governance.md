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

- A published municipal policy: up to 10,000 by the construction engineer, up to 20,000 by the city engineer, above that
  or beyond the award contingency (generally 8%) by the board, and a 15% statutory cumulative cap.
- One real contract carried a single change order of 14.89% of the original price: board approval required, the
  generic 8% contingency exceeded, and only 1,534.87 of headroom left under the 15% cap.
