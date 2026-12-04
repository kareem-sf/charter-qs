---
name: trade-quotation-builder
description: "Specialist trade subcontractor Supply plus Install quotation builder, markup versus gross margin pricing calculator, and non-destructive Main Contractor RFQ Excel filler. Use when pricing supply and install trade rates, specifying proposed brands, and filling an unpriced main contractor RFQ spreadsheet without breaking Master BOQ IDs or formulas. إعداد عرض سعر مقاول باطن وبناء أسعار التوريد والتركيب للباقة التخصصية مع حساب نسبة التحميل مقابل هامش الربح الإجمالي. تقوم بتعبئة شيت طلب السعر الوارد من المقاول الرئيسي بالماركات المقترحة دون كسر المعادلات."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Specialist Trade Quotation Builder (إعداد عرض سعر مقاول باطن وتعبئة طلب السعر)

Computes Supply and Install selling rates from confirmed factory/material, wastage, installation crew, and margin inputs, and fills the Main Contractor's exact `RFQ_*.xlsx` workbook non-destructively.

## Workflow

1. Confirm the pricing basis, exactly one of `markup_pct` (on cost: sell = cost × (1 + m)) or `gross_margin_pct` (on selling price: sell = cost ÷ (1 - m)), plus `supply_dry_cost`, `install_dry_cost`, and `proposed_brand` for every RFQ line via EITL. A 20% gross margin is a 25% markup; never treat one as the other.
2. Run `scripts/fill_subcontractor_rfq.py --rfq-in <Unpriced_RFQ.xlsx> --quote-json <quote.json> --out Priced_Subcontractor_RFQ.xlsx`.
