# Quantity Surveying & Financial Spreadsheet Standards

1. **Color Coding Convention:**
   - **Blue Text (`#0000FF`) on Light Cream (`#FFFDF0`):** Hardcoded inputs (rates, wastage %, gang outputs, leveling loadings).
   - **Black Text (`#000000`):** Same-sheet live Excel formulas (`=E2*H2`, `=SUM(...)`).
   - **Green Text (`#008000`):** Cross-sheet formula links (`=Rate_Analysis_Cards!I14`).
   - **Light Red Fill (`#FDE8E8`):** Anomalies, unquoted plugged cells, or open RFI items.

2. **openpyxl Preservation Rules:**
   - Never open a workbook with `data_only=True` and call `.save()`, because `openpyxl` permanently overwrites all formulas with static cached values.
   - Always format currency/quantity cells as `#,##0.00` and percentages as `0.0%`.
   - Always run `recalc_and_validate_xlsx.py` after saving to verify zero `#REF!`, `#DIV/0!`, `#VALUE!`, or `#NAME?` errors.
