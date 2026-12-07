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

Computes Supply and Install selling rates from sourced dry costs and margin, then writes them into the Main Contractor's own RFQ workbook cell by cell. It never adds rows, never overwrites a Main Contractor formula, and reconciles every written amount through LibreOffice.

## The Fact Rule

Every value that changes a rate or a total is a Fact: `{"value": ..., "source": {"type": "document", "file", "locator"}}` or `{"value": ..., "source": {"type": "engineer", "question", "answer", "confirmed_at"}}`. A bare value is refused. Nothing is defaulted: not the tax basis, not a dry cost of 0, not a provisional sum of 1 x 0, not the rounding.

## Inputs

- The same `RfqAuditContract` used by `../scope-and-attendance-auditor/SKILL.md` (pass it with `--schema-json`; a CharterQS native RFQ needs none). If rows with a blank or zero quantity exist, the contract states `pricing.blank_qty_kind` (cited) or lists them in `row_kind_overrides`; otherwise each such row is asked.
- A quote JSON, all Facts:
  - exactly one of `markup_pct` (sell = cost x (1 + m)) or `gross_margin_pct` (sell = cost / (1 - m)). A 20% gross margin is a 25% markup; never treat one as the other.
  - `rates_tax_basis`: `EXCLUSIVE` or `INCLUSIVE`, cited from the RFQ preamble or confirmed. The RFQ layout is never taken as the answer; the script shows its header cells as evidence to cite. `vat_pct` when `INCLUSIVE`.
  - `rounding.decimals` and `rounding.mode` (`ROUND_HALF_UP`, `ROUND_DOWN` or `ROUND_UP`).
  - `include_hidden_rows` only when the RFQ has hidden priced rows (asked by the script).
  - `items[]`: `line_key` (or `master_boq_id`), `supply_dry_cost`, `install_dry_cost`, optional `proposed_brand`, and one line-level `source` (the build-up or supplier quote) that covers the plain values on that line. A 0 dry cost must be stated, for example free-issue material.
  - `percentage_adjustments[]`: `line_key`, `pct` and `applies_to` (provisional sum line keys) for lines such as "allow for profit and attendance on the above sum".
  - `provisional_sums[]`: `line_key`, `amount` only when the RFQ computes the sum by formula or leaves it blank. Provisional sums are carried unchanged and never marked up.

## Workflow

1. Run the auditor first and settle its question.
2. Run `scripts/fill_subcontractor_rfq.py --rfq-in <Unpriced_RFQ.xlsx> --quote-json <quote.json> --schema-json <contract.json> --out Priced_Subcontractor_RFQ.xlsx`.
3. Read the result:
   - Exit 3 with `status: NEEDS_ENGINEER`: first look for the fact in the tender documents and cite it. If it is not written there, ask the Engineer `ask_now` only (one question, in their language), record the answer as an engineer Fact, and re-run.
   - Every human-decision stop is an envelope: no quote lines, both markup and margin, an unquoted RFQ line, a quote line the RFQ does not hold, a Main Contractor formula in a rate cell, a percentage line with unknown targets, a MEASURED row with no quantity, and rows the Main Contractor has HIDDEN (`include_hidden_rows`, true or false, from the Main Contractor's answer or the RFQ instructions). Never patch the workbook by hand.
   - Exit 4 (`AGENT_SCHEMA_REQUIRED` JSON): the RFQ layout needs a contract, or a contract column is neither a number nor an Excel letter (probe first).
   - Exit 5: LibreOffice recalculation disagrees with the Decimal engine. Do not submit.
4. `formula_verification.status` must be `ok`. Quote `total_quotation_excl_tax`, or `total_quotation_incl_tax` with `total_quotation_excl_tax_equivalent`. Attach the `provenance` ledger (also the `Provenance` sheet).
5. Report `rate_only_items_priced_not_extended` separately: these rates carry no quantity and are invisible in the total.

## Round-4 behaviours (conflicts as facts, findings before questions)

- Every missing fact is listed in one envelope ordered by impact (each unquoted, unclassified or unknown line, each formula rate cell, markup and margin both given, tax basis, rounding last); the run never stops at the first one.
- **Findings before questions, provisional result:** every flag the cited figures already show is computed first and returned in `findings_so_far` with the question; where possible the envelope also carries a `provisional` result (pending items left blank, never filled) and a `confirmation_table` (every pending item with its cited options; rounding and other PRESENTATION items are deferred until the rest is settled).
- **One fact stated twice:** any record value may be `{"statements": [{value, source}, ...], "ruling": {...}}`; agreeing statements are accepted with every citation, differing ones are a `DOCUMENT_CONFLICT` decided only by the Engineer.
- **Engineer sources:** record the request text under `task_request`; an engineer source whose question or answer is that text (or whose question is the answer) is refused and the fact is asked again.

