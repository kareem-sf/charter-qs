# Quantity Surveying & Financial Spreadsheet Standards

1. **Financial Cell Color Convention:** Blue (`#0000FF`) on cream (`#FFFDF0`) = hardcoded inputs; Black (`#000000`) = same-sheet live formulas; Green (`#008000`) = cross-sheet formula links; Light Red (`#FDE8E8`) = anomalies/plugged rates.
2. **Never Save `data_only=True`:** Saving an `openpyxl` workbook opened with `data_only=True` wipes every formula. Always edit on `data_only=False` (preserving `keep_vba=True` on `.xlsm`).
3. **ISO-4217 Currency Formats:** Format `0`-decimal (`JPY` -> `#,##0`), `2`-decimal (`SAR`/`USD` -> `#,##0.00`), and `3`-decimal (`KWD`/`BHD`/`OMR`/`JOD` -> `#,##0.000`) consistently with `=ROUND(..., dp)`.
