# Quantity Surveying & Financial Spreadsheet Standards

1. **Color Coding Convention:**
   - **Blue Text (`#0000FF`) on Light Cream (`#FFFDF0`):** Hardcoded inputs (rates, wastage %, gang outputs, leveling loadings).
   - **Black Text (`#000000`):** Same-sheet live Excel formulas (`=E2*H2`, `=SUM(...)`).
   - **Green Text (`#008000`):** Cross-sheet formula links (`=Rate_Analysis_Cards!I14`).
   - **Light Red Fill (`#FDE8E8`):** Anomalies, unquoted plugged cells, or open RFI items.

2. **openpyxl Preservation Rules:**
   - Never open a workbook with `data_only=True` and call `.save()`, because `openpyxl` permanently overwrites all formulas with static cached values.
   - Number formats follow `brand/OUTPUTS.md` section 3.4 (money `#,##0.00;(#,##0.00);"-"`, percentages `0.00%` for markups and retention). Keep the source's precision: never round in a format what the calculation keeps, and round only where the contract says so, with a `ROUND()` formula.
   - Always run `recalc_and_validate_xlsx.py` after saving to verify zero `#REF!`, `#DIV/0!`, `#VALUE!`, or `#NAME?` errors.
