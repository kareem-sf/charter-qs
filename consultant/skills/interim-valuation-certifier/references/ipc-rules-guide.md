# Interim Payment Certificate Rules Guide

The certifier never carries a default payment rule. This guide explains what each input means so the agent can map the
contract wording correctly and ask the right single question when the wording is unclear.

Inputs that are easy to forget and are never filled in by the engine: the currency's rounding (`rounding.minor_unit_decimals`,
`rounding.mode`), whether VAT applies (`vat`: `not_applied` or `rate_pct`), whether there is an advance payment
(`advance_payment`: `not_applied` or the amount and recovery rule), and the quantity-overrun alert level (`overrun_alert_pct`,
the Engineer's figure or `not_applied`). A rule that does not apply is still a sourced answer, never a blank.

## 1. Certificate lines

| Line | Meaning |
| :-- | :-- |
| A | Original contract sum (Accepted Contract Amount / Original Contract Sum) |
| B | Net change by APPROVED change orders only. Pending changes are flagged, never added |
| C | Contract sum to date (A + B) |
| D | Gross valuation to date = measured work + change-order work + eligible materials on site + other additions |
| E | Retention held (after limit and releases) |
| F | Earned less retention (D - E) |
| G1 / G2 | Advance recovered to date / other deductions to date |
| G3 | Net cumulative certified |
| H | Less previous certificates (from the last issued certificate) |
| I | Amount due this certificate (may be negative or nil) |
| L | Balance to finish including retention (C - F) |

## 2. Retention

- `basis: incremental` deducts `rate_pct` of each certificate's own increase in retainable value and adds it to the previous
  retention held, each increment rounded to the currency minor unit. This reproduces public-agency practice where retention is
  accumulated certificate by certificate.
- `basis: cumulative` recomputes `rate_pct` of the retainable value to date on every certificate.
- `limit` caps retention. Wordings seen in contracts and their mapping (the percentages are those clauses' own, quoted as examples):
  - "not to exceed 5% of the Contract Price" -> `pct_of_contract_sum_to_date` or `pct_of_original_contract_sum`; ask which price
    the clause means when change orders exist.
  - FIDIC "Limit of Retention" stated as a percentage of the Accepted Contract Amount -> `pct_of_original_contract_sum`.
  - "retain 5% until the work is 50% complete" -> `pct_of_contract_sum_to_date` with value `rate x 50%` (for example 2.5).
- `materials_rate_pct` lets AIA G702 style contracts hold a different percentage on stored materials.
- `releases` list release events (`pct_of_retention` or a fixed `amount`), for example 50% at taking-over and the balance at the
  end of the defects notification period. Only enter a release once the triggering certificate exists.

## 3. Advance payment recovery

- `rate_on_excess_over_threshold`: recovered to date = rate x (interim value to date - threshold), capped at the advance.
- `rate_on_each_certificate_after_threshold`: once the interim value to date exceeds the threshold, each certificate recovers
  rate x that certificate's value (FIDIC 1999 Sub-Clause 14.2 wording); needs `previously_recovered`.
- `threshold_base_amount` is the base named by the clause (for FIDIC, Accepted Contract Amount less Provisional Sums).
- `full_recovery_by_pct` forces full recovery when the value to date reaches that percent of the base, if the contract says so.

## 4. Discrepancy handling

- `contractor_application` holds the Contractor's own summary lines; every difference is listed with its signed amount.
- `applied_cumulative_amount` per item exposes quantity keying or hidden-precision quantities: the register reports the
  quantity implied by the applied amount so the PQS can query the measurement record instead of silently accepting it.

## 5. Evidence from real certificates (round-01)

- Public pay applications reproduced penny-exact where quantities were printed at full precision; one-cent differences were
  traced to quantities printed at two decimals while the agency's system held more precision.
- A published certificate withheld 10% of earned value although its own clause capped retention at 5% of the Contract Price;
  the limit rule exposed the over-retention.
