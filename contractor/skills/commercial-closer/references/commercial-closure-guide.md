# Commercial Settlement, S-Curve Cash-Flow Financing & Client BOQ Write-Back

## Key Commercial Rules

1. **Zero Assumed Markups or Finance Terms:** Site preliminaries, bond/insurance rates, advance payment %, retention %, payment certification delay, cost of capital %, risk contingency, and OH&P markup % must be confirmed explicitly by the Engineer / Commercial Manager.
2. **Provisional Sums Exclusion:** Never apply indirect/financing markup onto Client-fixed Provisional Sums unless the contract explicitly provides a separate attendance/profit line item for Provisional Sums.
3. **Penny-Exact Rounding Reconciliation:** Client BOQ workbooks compute `Amount = ROUND(Qty * Selling_Rate, 2)`. Always report both the exact theoretical commercial target and the sum of 2-decimal rounded extensions.
4. **Non-Destructive Client BOQ Write-Back:** Never alter Client item codes, descriptions, units, quantities, or `=ROUND(...)` / `=SUM(...)` formulas when populating `Client_BOQ_Final_Priced.xlsx`.
