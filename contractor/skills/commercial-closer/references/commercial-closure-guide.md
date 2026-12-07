# Commercial Settlement, S-Curve Cash-Flow Financing & Client BOQ Write-Back

## Key Commercial Rules

1. **Every markup and finance term is a Fact:** site preliminaries, bond/insurance costs, advance payment % and its recovery, retention % with its limit and release schedule, payment certification delay, cost payment delay, cost of capital and interest method, risk contingency and its base, OH&P markup and its base, and the rounding rules. Each one is cited to the tender (`[File - Page/Clause]`) or confirmed by the Engineer / Commercial Manager. The script refuses bare values and stops (exit `3`) with one question.
2. **No built-in cash-flow shape:** the monthly progress profile is supplied as a list of percentages that adds up to exactly 100 (from the tender programme or the Engineer). There is no default S-curve, no default retention release split and no "paid in the month incurred" default.
3. **Provisional Sums:** a Client-fixed provisional sum is carried at its stated amount. Whether it flows through the cash-flow model is a Fact (`cashflow_terms.provisional_sums_in_cashflow`). Attendance or profit on provisional sums is priced only where the bill has its own line for it.
4. **Percentage lines:** a line whose quantity is a percentage of another amount is extended as qty × rate / 100 only when the document says so (`percentage_extension_rule`).
5. **Rounding is stated, not assumed:** the rate precision and mode, the amount rounding the client BOQ applies (or `NONE`), and the drift policy (`report_variance` or `absorb_by_rate_adjustment`) are Facts. The output always reports the exact commercial target, the sum of rounded extensions and the variance.
6. **Model definition:** the cash-flow conventions the script applies are listed in the output (`model_definition`) so the Engineer can check them against the contract.
7. **Non-Destructive Client BOQ Write-Back:** never alter Client item codes, descriptions, units, quantities, or `=ROUND(...)` / `=SUM(...)` formulas when populating `Client_BOQ_Final_Priced.xlsx`.
