# Final Account and Variation Valuation Rules

## Structure of the Final Account

| Line | Meaning |
| :-- | :-- |
| 1 | Original Contract Sum (Form of Agreement / Letter of Acceptance) |
| 2 | Provisional sums: expended (valued) amount less the sum omitted |
| 3 | Remeasurement: final quantity x contract rate less the contract amount, line by line |
| 4 | Agreed variations valued by the contract's method |
| 5 | Other agreed adjustments (fluctuations, agreed loss and expense) |
| 6 | Final Account Sum |
| 7, 8 | Pending and disputed variations at the PQS valuation |
| 9 | Anticipated Final Account |
| 10 to 13 | Retention still held, deductions such as liquidated damages, previous certificates, final balance |

Liquidated damages and other deductions reduce the payment, not the Final Account Sum.

## Valuation hierarchy (cite the governing clause)

Most standard forms value a variation in this order; confirm the actual clause (for example FIDIC 2017 Sub-Clause 12.3
and 13.3, JCT SBC 5.6 to 5.7, NEC compensation events) before binding `valuation_method`:

1. Similar work under similar conditions: `contract_rate` (bill rate).
2. Similar work under different conditions or quantities: `pro_rata` (bill rate adjusted by a cited percentage).
3. No similar work: `star_rate` (new rate from a cost build-up, audited against its components).
4. Work that cannot be measured: `dayworks` (prime cost plus the percentage additions in the contract's daywork schedule).
5. Quotations accepted before instruction: `lump_sum`.
6. Omitted work: `omission` (valued at contract rates, negative).

## Rounding

Each line is extended and rounded to the contract's minor unit, then summed. Published final pay applications often print
quantities to two decimals while the measurement book holds more; a one-cent difference per line follows. The engine
flags each line with the implied quantity; `stated_amount_when_given` binds the agency's line amount when that is proven.

## Real-data lessons (round-01)

- A municipal final pay application (Final Quantities) reconciled to the cent: original sum, remeasurement adjustment,
  approved change orders and final balance after previous certificates and retention held.
- A second final application (retention release) differed by one cent on one line whose printed quantity was rounded.
