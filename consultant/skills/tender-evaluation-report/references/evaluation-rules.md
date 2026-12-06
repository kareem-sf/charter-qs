# Tender Evaluation Rules Reference

## Arithmetic correction

- Most public and MDB Instructions to Bidders say the unit rate governs when rate x quantity differs from the stated line total,
  unless there is an obvious misplacement of the decimal point in the rate, in which case the line total governs and the rate is
  corrected. Some forms say the total governs. Enter the cited rule as `arithmetic_correction_rule`; never pick one silently.
- Words govern figures in the form of bid. Enter the amount in words as `opening_readout_total` when the two disagree and record
  the discrepancy in the report narrative.
- Percentage items (Mobilization, Maintenance of Traffic, insurance as a percent of the subtotal) are recomputed from each
  bidder's corrected measured subtotal; a stated figure that disagrees is logged as `PERCENTAGE_ITEM_RECOMPUTED`.
- Owner-fixed allowances (contingency allowance, provisional sums, fuel or asphalt price adjustment lines fixed by the Employer)
  are restored to the fixed figure and logged as `FIXED_ALLOWANCE_RESTORED`.

## Rounding convention

Some agencies extend and sum in an unrounded spreadsheet and only display cents; others round every extension. A one-cent
difference between the two is a convention, not an error. Choose `extension_rounding` from the tender's own sheets.

## Unbalanced and front-loaded bids

- With a PTE, compare each rate to the PTE rate (`unbalanced_rate_ratio_limit`, optional `unbalanced_low_ratio_limit`).
- Without a PTE, compare to the median of the other bidders' rates for the same line (`median_of_bidders`); with two bidders
  this is simply the other bidder.
- Front-loading compares the bidder's early-stage share of measured work with the PTE share, or with the median share of the
  other complete bidders when no PTE exists.
- End-of-job items priced far below the reference (for example final clean-up) are the mirror image of front-loading.
- Every limit above, and the list of early-stage items (`early_stage_item_ids`), is a Fact: cite the employer's evaluation
  criteria or record the Engineer's figure. A test with no sourced limit is entered as `not_applied` and reported as not
  tested; there is no customary ratio or percentage to fall back on.

## Real-data lessons (round-01)

- A published five-bidder resurfacing tabulation repeated one item code for two different items; merging by code lost a line.
- The same tabulation recomputed Mobilization and Maintenance of Traffic as 10% of each corrected subtotal and restored a
  fixed Contingency Allowance; only percentage and fixed bases reproduce the agency's corrected totals.
