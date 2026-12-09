# Commercial Settlement, S-Curve Financing & Client BOQ Write-Back

1. **Zero Assumed Commercial Terms:** Confirm `duration_months`, itemized `preliminaries` (`TIME_RELATED` vs `FIXED_ONCE`), `cashflow_terms` (`advance_payment_pct`, `retention_pct`, optional `retention_cap_pct`, `dlp_months`, `payment_lag_months`, `annual_cost_of_capital_pct`), `risk_contingency_pct`, and `ohp_markup_pct` via EITL.
2. **Provisional Sums Pass-Through:** Client-defined `PROVISIONAL_SUM` allowances pass through without indirect/OH&P markup inflation unless a separate attendance line exists in the BOQ.
3. **Minor-Unit Penny Reconciliation:** `Selling_BOQ_Schedule` reconciles rounded `ROUND(Qty * Selling_Rate, dp)` extensions across 0/2/3-decimal ISO-4217 currencies (`JPY`, `SAR`, `KWD`) and reports exact `rounding_variance`.
4. **Zero-Mutation Client BOQ Write-Back:** Writes ONLY into `rate_col` (and `amount_col` ONLY when the Client left `amount_col` formula-free), verifying `mutated_non_rate_cells_count == 0` across every worksheet in the workbook before atomic save.
