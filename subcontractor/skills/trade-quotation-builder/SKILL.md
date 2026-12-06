---
name: trade-quotation-builder
description: "Specialist trade subcontractor Supply plus Install quotation builder, markup versus gross margin pricing calculator, VAT-inclusive or VAT-exclusive rate basis handler, and non-destructive Main Contractor RFQ Excel filler. Use when pricing supply and install trade rates, lump sums, provisional sums and percentage attendance lines, specifying proposed brands, and filling an unpriced main contractor RFQ spreadsheet of any layout without breaking IDs or formulas. إعداد عرض سعر مقاول باطن وبناء أسعار التوريد والتركيب مع حساب نسبة التحميل مقابل هامش الربح الإجمالي وأساس الضريبة شاملة أو غير شاملة. تقوم بتعبئة شيت طلب السعر الوارد من المقاول الرئيسي بأي تنسيق بالماركات المقترحة دون كسر المعادلات."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Specialist Trade Quotation Builder (إعداد عرض سعر مقاول باطن وتعبئة طلب السعر)

Computes Supply and Install selling rates from Engineer-confirmed dry costs and margin, then writes them into the Main Contractor's own RFQ workbook cell by cell. It never adds rows, never overwrites a Main Contractor formula, and reconciles every written amount through LibreOffice.

## Inputs (all Engineer-confirmed or cited, never defaulted)

- The same `RfqAuditContract` used by `../scope-and-attendance-auditor/SKILL.md` (pass it with `--schema-json`; a CharterQS native RFQ needs none).
- A quote JSON:
  - exactly one of `markup_pct` (sell = cost x (1 + m)) or `gross_margin_pct` (sell = cost / (1 - m)). A 20% gross margin is a 25% markup; never treat one as the other.
  - `rates_tax_basis`: `EXCLUSIVE` or `INCLUSIVE`. If the tender says rates include VAT, use `INCLUSIVE` with the cited `vat_pct`. Native CharterQS RFQs are `EXCLUSIVE`.
  - `items[]`: `line_key` (or `master_boq_id`), `supply_dry_cost`, `install_dry_cost`, `proposed_brand` for every MEASURED, LUMP_SUM and RATE_ONLY line.
  - `percentage_adjustments[]`: `line_key`, `pct`, `applies_to` (list of provisional sum line keys) for lines such as "allow for profit and attendance on the above sum".
  - Provisional sums are carried unchanged and never marked up.

## Workflow

1. Run the auditor first and settle its EITL question.
2. Confirm pricing basis, tax basis and each dry cost with the Engineer, one A/B/C question at a time.
3. Run `scripts/fill_subcontractor_rfq.py --rfq-in <Unpriced_RFQ.xlsx> --quote-json <quote.json> --schema-json <contract.json> --out Priced_Subcontractor_RFQ.xlsx`.
4. Read the JSON result:
   - exit 3: a gate failed (missing rate, unknown line key, both or neither margin field, formula in a rate cell, missing VAT % for an inclusive basis). Fix the input; never patch the workbook by hand.
   - exit 5: LibreOffice recalculation disagrees with the Decimal engine. Do not submit.
   - `formula_verification.status` must be `ok`; `total_quotation_excl_tax` (or `total_quotation_incl_tax` plus `total_quotation_excl_tax_equivalent`) is the figure to quote.
5. Report `rate_only_items_priced_not_extended` separately: these rates carry no quantity and are invisible in the total.
