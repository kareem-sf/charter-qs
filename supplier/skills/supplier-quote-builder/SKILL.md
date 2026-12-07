---
name: supplier-quote-builder
description: "Material supplier and manufacturer quotation builder: prices the buyer's RFQ schedule from the supplier price list with exact definitional unit conversions (cubic yards to cubic metres, pounds to kilograms), cited product-data factors such as dosage per cubic yard, pack sizes, discounts, surcharges, sales tax, FX, quotation validity, lead times, Incoterms or UCC delivery responsibilities and price basis, and checks every printed total. Use when a supplier answers an RFQ or a buyer re-checks a supplier quote. تسعير عرض المورد أو المصنع مقابل طلب التسعير مع تحويل الوحدات بالثوابت التعريفية وشروط التسليم إنكوترمز ومدة التوريد وصلاحية العرض والضرائب وسعر الصرف."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Supplier Quotation Builder (تسعير عرض المورد)

Turns an RFQ and a price list into a priced quotation workbook with live formulas, a `Terms` sheet, `Flags` and
`Provenance`. Schema: `references/quotation-contract.md`.

## The Fact Rule

Every quantity, unit, price, factor, charge, tax rate and base, rounding step, date, lead time, delivery term,
responsibility, payment term, price basis and FX rate is a Fact: `{"value", "source"}` with a document source (`file`,
`locator`) or an engineer source (`question`, `answer`, `confirmed_at`). Exit 3 prints a `NEEDS_ENGINEER` envelope: look
for the fact in the documents and cite it; only if it is not written there, ask `ask_now` (one question, the Engineer's
language) and re-run.

## What the engine detects and asks by itself

- **Ambiguous unit symbols** (`Per Ton`, `oz`, `gal`) when a conversion is needed: asks which unit the document means.
- **Cross-dimension conversions** (volume to mass, length to mass): asks for a cited product-data factor.
- **A conversion factor that contradicts the definitional constant** (e.g. 1.31 for cubic metres to cubic yards):
  DOCUMENT_CONFLICT with both values.
- **Two documents giving different prices for one item** (`statements` list): DOCUMENT_CONFLICT, asked first.
- **Printed figures** (line quantity, tax, total): compared at the printed precision; a printed total whose label
  contradicts what it adds up to is flagged `PRINTED_TOTAL_LABEL_CONTRADICTS_FIGURE` and asked.
- **Tax base and tax rounding**: asked unless a clause states them (never reverse-engineered from a printed tax).
  `EACH_LINE` / `EACH_LINE_AND_CHARGE` compute and round the tax line by line when the document states line tax;
  `EACH_UNIT` rounds the tax per unit and multiplies by the quantity (vehicle / equipment quotes print it so);
  printed per-line tax (`lines[].printed_tax`) is checked.
- **Delivery term**: rule set (Incoterms 2020 / 2010, UCC, delivered to site), term and named place, then ALL the
  responsibilities (carriage, insurance, export / import clearance, unloading, risk point) as ONE cited matrix: when it is
  missing the engine asks one table question, offering the ICC rule's own allocation (cited to its articles) as an
  option; a confirmed allocation that varies the rule, or quotation wording (`quotation_wording`) that contradicts it,
  is flagged.
- **Working-day lead times**: counted on a cited working calendar (`calendars.<name>`: working weekdays, holidays with
  the period the list covers, counting rule); a count that runs past the holiday list is asked. Live `WORKDAY.INTL`.
- **Non-blocking**: a pending fact leaves its cells blank; the engine still writes `<out>_PROVISIONAL.xlsx` (a `Pending`
  sheet lists the questions) and returns `provisional`, `findings_so_far` and a `confirmation_table` (every pending
  item ranked by impact, for one confirmation turn). PRESENTATION items (rounding) wait in `held_back_presentation`.
- Flags: `VALIDITY_SHORTER_THAN_REQUIRED`, `LEAD_TIME_MISSES_REQUIRED_DATE`, `PRICE_NOT_FIRM`,
  `DELIVERY_TERM_DIFFERS_FROM_RFQ`, `DELIVERY_TERM_ALLOCATION_VARIES_RULE`,
  `QUOTATION_WORDING_CONTRADICTS_DELIVERY_ALLOCATION`, `ROUNDED_UP_TO_PACK`, `PRINTED_TOTAL_LABEL_CONTRADICTS_FIGURE`.

## Workflow

1. Probe the RFQ and price list (`probe_tender_structure.py` in the contractor pack for Excel and PDF), extract every
   line with its citation, and write the `SupplierQuotationContract`.
2. Run `scripts/build_supplier_quotation.py --config-json <quote.json> --out Supplier_Quotation.xlsx`.
3. On exit 3 ask `ask_now` only. On exit 0 check `formula_verification.status == "ok"` and present `flags`.
4. Exit 5 means LibreOffice disagreed with the Decimal engine: do not send the workbook.

A quotation that cites a terms page missing from the file (e.g. "terms on the following page") is a gap: ask for the
page rather than assuming the terms of an earlier quotation.
