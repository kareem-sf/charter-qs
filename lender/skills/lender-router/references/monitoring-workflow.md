# Lender monitoring workflow (reference)

## Monthly cycle

1. **Drawdown request** (borrower) -> `drawdown-verification`: every request line is supported by a certified payment
   certificate (net amount due), a certified retention release or advance, cited invoices, or undrawn approved
   contingency. Certificates are recomputed from their own printed lines and chained to the previous certificate;
   certificates already funded (draw register) are flagged. Facility headroom and the in-balance test use the facility
   agreement's own definition.
2. **Cost report** -> `cost-to-complete-and-contingency-adequacy`: per line, forecast = incurred + cost to complete and
   variance = budget - forecast; printed subtotals are re-added. Remaining contingency is the figure under the
   facility's definition; risk exposures are compared on one basis only; a minimum contingency only if a document states
   it; funding gap = committed funding - forecast final cost.
3. **Programme** -> `programme-slippage-monitor`: key dates and float of the current update against the previous one
   and against contractual dates.

## Typical facts and where they are written

| Fact | Usual source |
|---|---|
| Commitment, availability period, conditions precedent, in-balance definition | Facility agreement |
| Drawn to date, certificates funded | Agent's statement, lender's draw register |
| Certificate lines (gross, retention, deductions, previous, net due) | Payment certificate / AIA G702 |
| Budget, committed, incurred, cost to complete, forecast | Borrower's or PMOC cost report |
| Remaining contingency and its definition | Monitoring report (state which table) |
| Risk exposure and its basis | Risk register |
| Minimum contingency | Funding agreement or the funder's risk assessment |
| Key dates and contractual dates | Programme updates, contract key-date schedule |

## Output

Each engine writes a workbook with live formulas reconciled in LibreOffice, a `Flags` sheet and a `Provenance` sheet.
