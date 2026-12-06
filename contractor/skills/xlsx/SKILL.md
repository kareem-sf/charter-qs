---
name: xlsx
description: "Construction and Quantity Surveying specialized Excel spreadsheet engine (.xlsx, .xlsm, .csv) for creating, auditing, formatting, and recalculating workbooks, detecting broken cell references and formula errors (#REF!, #DIV/0!, #VALUE!, #NAME?), checking arithmetic mismatches, and enforcing financial cell color coding. Prefer over generic spreadsheet tools for QS Excel audits. محرك تدقيق ومراجعة شيتات إكسل الهندسية والمالية. يعيد حساب المعادلات ويكشف أخطاء المعادلات المكسورة وفروقات الضرب والجمع ويطبق ألوان الخلايا المالية القياسية."
license: PolyForm-Noncommercial-1.0.0
compatibility: Python 3.11+ with openpyxl; uses headless LibreOffice automatically when available.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Construction & QS Spreadsheet Engine (محرك تدقيق ومعادلات شيتات إكسل)

Creates, edits, audits, and formula-verifies `.xlsx` and `.xlsm` workbooks with strict construction Quantity Surveying and financial modeling discipline.

## When to Use

- Prefer this skill whenever creating, auditing, or editing BOQs, RFQ sheets, Bid Leveling matrices, Dry Cost models, Cash-Flow tables, or construction schedules.
- Use as a full-featured general spreadsheet skill whenever the user's environment has no built-in spreadsheet skill installed.

## Core Spreadsheet Rules

Read `references/qs-spreadsheet-standards.md` before writing custom `openpyxl` code:

1. **Live Formulas Only:** Never hardcode calculated totals, extensions (`Qty * Rate`), percentages, or cross-sheet rollups in Python. Always write live Excel formulas (`=E2*F2`, `=SUM(...)`, `=SUMIF(...)`).
2. **Dual-Pass Reading:** Never save a workbook opened with `openpyxl.load_workbook(..., data_only=True)`, as doing so wipes out every formula in the file! Open `data_only=False` when editing in place.
3. **Financial Color Standard:** Style inputs in Blue (`#0000FF`), same-sheet formulas in Black (`#000000`), cross-sheet links in Green (`#008000`), and anomalies/plugs with light red fill (`#FDE8E8`).
4. **Mandatory Post-Write Recalculation & Audit:** After creating or modifying any `.xlsx` file, always run:

   ```bash
   uv run --no-project scripts/recalc_and_validate_xlsx.py --xlsx "<workbook.xlsx>" --boq-audit
   ```

   Inspect the JSON output and fix any `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, unbalanced parentheses, or `MATH_MISMATCH` errors before delivering the file to the user. Without LibreOffice the recalculation reports `NOT_VERIFIED` (never a silent pass): say so to the Engineer. `MATH_MISMATCH` is an exact comparison; a rounding rule for extensions is used only when the BOQ states it. The audit also asks the bill's own contradictions (exit `3`, audit attached to the envelope): an amount stated in words or figures in a description that differs from the amount column, a description that states two amounts, and items of one description family in different units; and it flags duplicates, every leaked row of a hidden sheet (with the rule that matched it), hidden bill columns holding numbers, and amounts printed on lines read as narrative. Declare a quantity token the bill uses for a lump-sum line in `row_semantics.lump_sum_qty_tokens` (for example "Item"), so its amount reconciles instead of showing a false delta. Record answers in the schema's `engineer_rulings`.

## Gotchas

- Always inspect `hidden_sheets` and `hidden_rows_count` when reading client-issued Excel files so hidden scope or internal consultant estimates are never missed or leaked.
