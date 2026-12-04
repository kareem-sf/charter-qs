---
name: bid-leveler
description: "Audit, normalize, and level asymmetric subcontractor and supplier quotes (Excel, vector PDF, or scanned PDF) against the BOQ with VAT stripping, foreign currency conversion, Approved Vendor List (AVL) checks, missing-item plug rates, delivery or scaffolding exclusion loadings, and live-formula Excel Bid Comparison Matrices (Bid Tab / CBA). Use when comparing vendor offers apples-to-apples. تفريغ ومقارنة عروض الأسعار المقدمة من مقاولي الباطن والموردين في مصفوفة المقارنة التجارية والفنية. تقوم بتوحيد العملات وفصل ضريبة القيمة المضافة وسد البنود الناقصة وتحميل الاستثناءات مثل السقالات ومراجعة قائمة الموردين المعتمدين."
license: PolyForm-Noncommercial-1.0.0
compatibility: Python 3.11+ with openpyxl, pymupdf, pdfplumber.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Bid Leveler (مصفوفة مقارنة وتسوية عروض الأسعار)

Converts inconsistent subcontractor and supplier quotations into a verified, apples-to-apples multi-sheet Excel Bid Comparison Matrix with live dynamic formulas.

## When to Use

- Comparing 2 or more subcontractor or supplier quotations for a trade package.
- Auditing supplier arithmetic (`Qty * Rate != Printed Amount`), stripping/normalizing VAT and currencies, and checking proposed brands against the Approved Vendor List (AVL).
- Pricing bidder exclusions (scaffolding, hoisting, delivery, testing, advance payment financing) and plugging unquoted lines safely.

## Steps

1. **Ingest & Audit Raw Quotations:**
   - For `.xlsx` quotes: inspect via `scripts/recalc_and_validate_xlsx.py --boq-audit`.
   - For `.pdf` quotes (vector or scanned): run `scripts/pdf_triage_and_crop.py triage --pdf "<quote.pdf>"`. If scanned pages exist, read the `300 DPI` PNG crops visually and immediately run `verify-math` to guarantee zero OCR digit errors!

2. **EITL Gate 1 - Line Alignment, Unit Conversion & Foreign Currency:**
   Read `references/leveling-adjustments-guide.md`. If a bidder quoted in an alternate unit (e.g., rolls, tons, or lumped multiple BOQ items) or foreign currency, ask the Engineer **one focused question** at a time to lock the exact conversion divisor (including wastage/overlap) and hedged exchange rate.

3. **EITL Gate 2 - Plug-Rate Rule & Commercial Qualification Loadings:**
   Present extracted technical compliance, AVL status, payment terms, and exclusions per bidder. Never invent financial loadings on your own. Ask the Engineer:
   - Which `plug_rate_strategy` to apply to unquoted/excluded bidder cells (`MAX_PEER` conservative default, `AVG_PEER`, or `CUSTOM` rate)?
   - What monetary loading (`confirmed_exclusions_loading` and `confirmed_financing_loading`) to add to bidders who excluded site attendance, testing, delivery, or demanded heavy advance payments?

4. **EITL Gate 3 - Winner Selection for Dry Cost Handoff:**
   Run `audit_and_level_bids.py` to compute true leveled totals and build the live-formula Excel matrix:

   ```bash
   uv run --no-project scripts/audit_and_level_bids.py --input-json "<leveling_config.json>" --out "<Bid_Comparison.xlsx>" --db ".tender/tender_graph.db"
   ```

   Show the `Raw` vs. `Leveled` ranking and any `Outlier (> +-25%)` rate alerts, then ask the Engineer which bidder (or split award) to lock into `tender_graph.db` for `dry-cost-builder`.

## Gotchas

- All totals and rankings in `Commercial_Leveling` must remain live `=SUM(...)` and `=Qty*Rate` Excel formulas so commercial managers can tweak loadings live during adjudication meetings.
