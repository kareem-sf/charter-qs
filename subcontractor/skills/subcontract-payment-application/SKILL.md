---
name: subcontract-payment-application
description: "Specialist subcontractor interim payment application and valuation builder. Use when preparing a monthly payment application to the main contractor: cumulative measured work, agreed versus pending variations, dayworks, materials on site, retention with limit and release, advance payment recovery, agreed versus disputed contra charges, VAT, due date, final date and pay-less notice deadline, with live Excel formulas reconciled in LibreOffice. إعداد طلب الدفعة الشهرية لمقاول الباطن (المستخلص) وتقييم الأعمال المنفذة والأوامر التغييرية المعتمدة والمعلقة والمواد بالموقع وحجز الضمان واسترداد الدفعة المقدمة والخصومات المتنازع عليها والضريبة وتواريخ الاستحقاق."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Subcontract Payment Application Builder (إعداد مستخلص مقاول الباطن)

Turns the priced subcontract, site measurements and the subcontract's payment terms into a cumulative interim application with a live-formula workbook.

## The Fact Rule

Every value is a Fact: `{"value", "source"}` with a document source (`file`, `locator`) or an engineer source (`question`, `answer`, `confirmed_at`). A schedule line (a measured item, a variation, a dayworks sheet) may carry one line-level `source` for its plain values. Nothing is defaulted: a 0 advance, a 0 % release, 0 % VAT, a variation's % complete and "no retention limit" are all stated Facts. A missing Fact stops the run with exit 3 and one question.

## Inputs: `PaymentApplicationContract` JSON

- `rounding.decimals` and `rounding.mode` (`ROUND_HALF_UP`, `ROUND_DOWN`, `ROUND_UP`), mirrored by `ROUND`, `ROUNDDOWN` or `ROUNDUP` in the workbook, and the stages `rounding.line_amounts` and `rounding.percentage_amounts` (`round` or `carry_unrounded`: is each line / each percentage amount rounded where it is computed?). Mode and stages are rules: cite the subcontract words, or ask; never deduce them from a printed figure. The gross valuation, retention held and amount due are always amounts in the currency unit.
- `application_no` (a label), and the Facts `application_date`, `subcontract_sum`, `previously_certified_net`, `vat_pct`.
- `measured_work[]`: `line_key`, `description`, `unit`, `rate` with `contract_qty` and `cum_qty`, or `contract_amount` with `cum_pct` for lump sums. Over-measure (cum qty above contract qty) is flagged, not hidden. A line not yet measured is entered without `cum_qty` / `cum_pct` (optionally `"measurement_status": "NOT_YET_MEASURED"`): the script asks for exactly that line's measurement.
- `variations[]` with `value`, `cum_pct` and `status`, plus `include_variation_statuses`. Excluded variations are reported as value at risk.
- `dayworks[]` (`value`), `materials_on_site[]` (`delivered_to_site`, `incorporated`, `invoice_value`) with `mos_pct_allowed`.
- `retention`: `pct`, `applies_to` (subset of `MEASURED`, `VARIATIONS`, `DAYWORKS`, `MATERIALS_ON_SITE`), `limit_basis` (`PCT_OF_SUBCONTRACT_SUM`, `AMOUNT`, `LESSER_OF_PCT_AND_AMOUNT` or `NO_LIMIT`) with its limit, and `release_pct`.
- `advance_payment`: `amount` (0 if none, stated), `recovery_method` (`PROPORTIONAL_TO_COMPLETION` or `PCT_OF_GROSS_AFTER_THRESHOLD`) with its parameters.
- `contra_charges[]` with `amount` and `status`, plus `deduct_contra_statuses`. Disputed amounts are listed, never silently deducted.
- `payment_terms`: `due_date_days_after_application`, `final_date_days_after_due_date`, `pay_less_notice_days_before_final_date` (or `NOT_APPLICABLE`).
- `conditional_payment.applies` and, when true, `conditional_payment.upstream_certificate_status`.

## Workflow

1. Take rates from the priced RFQ produced by `../trade-quotation-builder/SKILL.md` and terms from the confirmed register of `../subcontract-terms-risk-review/SKILL.md`, citing the clause for each.
2. Run `scripts/build_payment_application.py --config-json <application.json> --out Payment_Application_No_<n>.xlsx`.
3. Exit 3 with `status: NEEDS_ENGINEER`: first look for the fact in the subcontract and cite it; only if it is not written there, ask the Engineer `ask_now` (one question), record the answer and re-run. Every exit 3 prints the envelope, including a record that cannot be read as written (for example a date that is not YYYY-MM-DD). Exit 5 means the LibreOffice recalculation of the workbook disagreed with the Decimal engine; do not issue.
4. Present `totals.amount_due_excl_vat`, `totals.amount_due_incl_vat`, `timeline.due_date`, `timeline.final_date_for_payment`, `timeline.pay_less_notice_deadline` and the `exposure` block (`amount_due_exposed` under a conditional payment clause, `retention_held_exposed`, `unagreed_variations_not_applied`, `disputed_contra_charges_not_deducted`), with the `provenance` ledger and any `warnings`.

Sheets: `Measured_Work`, `Variations`, `Dayworks`, `Materials_On_Site`, `Contra_Charges`, `Summary`, `Payment_Timeline`, `Provenance`. All totals are Excel formulas so the Main Contractor's QS can audit them.

## Round-4 behaviours (conflicts as facts, findings before questions)

- Rounding is PRESENTATION and is never asked before a fact that changes the amount due. Measured lines may carry `prev_qty`, `prev_amount`, `this_qty`, `this_amount`, `cum_amount`: their printed arithmetic is checked first (a transposed figure is a DOCUMENT_CONFLICT), and over-measured lines plus a provisional valuation are returned with any question.
- **Findings before questions, provisional result:** every flag the cited figures already show is computed first and returned in `findings_so_far` with the question; where possible the envelope also carries a `provisional` result (pending items left blank, never filled) and a `confirmation_table` (every pending item with its cited options; rounding and other PRESENTATION items are deferred until the rest is settled).
- **One fact stated twice:** any record value may be `{"statements": [{value, source}, ...], "ruling": {...}}`; agreeing statements are accepted with every citation, differing ones are a `DOCUMENT_CONFLICT` decided only by the Engineer.
- **Engineer sources:** record the request text under `task_request`; an engineer source whose question or answer is that text (or whose question is the answer) is refused and the fact is asked again.
- **Rulings are tied to what they decided:** an Engineer ruling on a document conflict records `decided` (the statement values, the readings shown, the previous-certificate figure or the change value); if the documents change, the ruling is not applied (`RULING_NOT_APPLIED`) and the conflict is asked again. Spreadsheet floats are read at 15 significant digits.
