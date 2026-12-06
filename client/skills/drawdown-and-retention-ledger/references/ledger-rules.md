# Payment Ledger Rules

## Certificate identities (AIA G702 lettering; map IPC lines to the same meaning)

| Line | Identity |
| :-- | :-- |
| C | Contract sum to date = original sum + approved change orders |
| D | Gross valuation (work completed and stored) to date |
| E | Retention held to date |
| F | Earned less retention = D - E |
| G | Previous certificates (net cumulative certified before this one) |
| H | Amount certified this time = F - other deductions to date - G |
| I | Balance to finish including retention = C - F |

## Chain rule

For consecutive certificates n-1 and n, G(n) must equal F(n-1) less the deductions to date on n-1. A missing certificate
breaks the chain check; the ledger reports the implied amount certified in the gap instead of guessing it.

## Retention limit

Forms differ: a percentage of the contract sum to date, of the original contract price, a fixed amount, or none.
Some forms withhold at a higher rate until the aggregate reaches the limit; the limit still caps the total held.

## Payments

A payment above the certified amount is an overpayment even when it is one cent; record it so the next certificate
or the final account recovers it.

## Real-data lessons (round-01)

- A municipal pay-application chain held across consecutive certificates; gaps were reported with the implied amount.
- A public building commission certificate withheld 10% (116,685.97) although its own clause limits retention to 5% of
  the contract price (73,554.63), and the trustee paid one cent more than certified.
