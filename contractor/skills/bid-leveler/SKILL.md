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
   - Returned `RFQ_*.xlsx` files: run `scripts/extract_returned_rfq_quotes.py --baseline-rfq <RFQ.xlsx> --vendor "<Name>=<returned.xlsx>" --package-code <WP> --out-json <quotes.json>`. It reads rates exactly as typed: a blank supply or install rate, a zero rate or text in a rate cell is flagged (`extraction_flags`), never read as `0`; changed units, quantities or descriptions are listed by exact comparison. It does not invent currency, FX or VAT.
   - `.pdf` quotes (vector or scanned): run `scripts/pdf_triage_and_crop.py triage --pdf "<quote.pdf>"`. For scanned pages read the 300-DPI crops and run `verify-math` (exact comparison; any rounding or tolerance must be a sourced Fact).

2. **Build the levelling config as Facts.** Every commercial input is `{"value", "source"}` cited to the bidder's quotation or the tender, or confirmed by the Engineer: `base_currency`, `plug_rate_strategy` (`MAX_PEER` | `AVG_PEER` | `CUSTOM`), and per bidder `currency`, `fx_to_base` (only when the currency differs from the base), `prices_include_vat` (+ `vat_rate_pct`), `confirmed_exclusions_loading`, `confirmed_financing_loading`, and `quote_units_match_boq` / `unit_conversion_divisor` when units differ. Optional: `outlier_flag_threshold_pct` (without it, outliers are reported as `NOT_EVALUATED`).

3. **Run and ask one question at a time:**

   ```bash
   uv run --no-project scripts/audit_and_level_bids.py --input-json "<leveling_config.json>" --out "<Bid_Comparison.xlsx>" --db ".tender/tender_graph.db" --language <ar|en>
   ```

   Exit `3` returns a `NEEDS_ENGINEER` envelope with one `ask_now` question (for example the FX rate of one bidder, or what a text entry such as "Incl." means for one line). Ask it, record the answer as a Fact and re-run. Never pick a strategy, rate or loading on the Engineer's behalf.

4. **Winner selection for the Dry Cost handoff:** show the `Raw` vs. `Leveled` ranking, the exact-compare flags (quantity changes, arithmetic differences, unit differences, plugged lines) and the `Provenance` sheet, then ask the Engineer which bidder (or split award) to lock into `tender_graph.db` for `dry-cost-builder`.

## Gotchas

- All totals and rankings in `Commercial_Leveling` must remain live `=SUM(...)` and `=Qty*Rate` Excel formulas so commercial managers can tweak loadings live during adjudication meetings.
