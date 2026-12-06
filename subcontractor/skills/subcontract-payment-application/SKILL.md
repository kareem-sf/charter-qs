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

Turns the priced subcontract, site measurements and the subcontract's payment terms into a cumulative interim application with a live-formula workbook. Every percentage, period and status filter comes from a cited clause or an explicit Engineer confirmation. Nothing is defaulted: retention without a stated limit must say `no_limit: true`, and VAT must be stated even when it is zero.

## Inputs: `PaymentApplicationContract` JSON

- `application_no`, `application_date`, `subcontract_sum`, `previously_certified_net`, `vat_pct`, each with a citation field.
- `measured_work[]`: `line_key`, `description`, `unit`, `rate` with `contract_qty` and `cum_qty`, or `contract_amount` with `cum_pct` for lump sums. Over-measure (cum qty above contract qty) is flagged, not hidden.
- `variations[]` with `status`, plus `include_variation_statuses` (for example only `AGREED`). Excluded variations are reported as value at risk.
- `dayworks[]`, `materials_on_site[]` (`delivered_to_site`, `incorporated`, `invoice_value`) with `mos_pct_allowed` and its citation.
- `retention`: `pct`, `applies_to` (subset of `MEASURED`, `VARIATIONS`, `DAYWORKS`, `MATERIALS_ON_SITE`), one of `limit_pct_of_subcontract_sum`, `limit_amount` or `no_limit: true`, and `release_pct` once a release event is cited.
- `advance_payment` (optional): `amount`, `recovery_method` `PROPORTIONAL_TO_COMPLETION` or `PCT_OF_GROSS_AFTER_THRESHOLD` with its parameters.
- `contra_charges[]` with `status`, plus `deduct_contra_statuses`. Disputed amounts are listed, never silently deducted.
- `payment_terms`: `due_date_days_after_application`, `final_date_days_after_due_date`, optional `pay_less_notice_days_before_final_date`.
- `conditional_payment` (optional): `clause_citation`, `upstream_certificate_status` when the subcontract is pay-when-certified.

## Workflow

1. Take rates from the priced RFQ produced by `../trade-quotation-builder/SKILL.md` and terms from the register produced by `../subcontract-terms-risk-review/SKILL.md`.
2. Ask one A/B/C question for any missing term (for example the retention limit) before running.
3. Run `scripts/build_payment_application.py --config-json <application.json> --out Payment_Application_No_<n>.xlsx`.
4. Exit 3 means a Zero-Assumption gate failed and names the missing field. Exit 5 means the LibreOffice recalculation of the workbook disagreed with the Decimal engine; do not issue.
5. Present `totals.amount_due_excl_vat`, `totals.amount_due_incl_vat`, `timeline.due_date`, `timeline.final_date_for_payment`, `timeline.pay_less_notice_deadline` and the `exposure` block (`amount_due_exposed` under a conditional payment clause, `retention_held_exposed`, `unagreed_variations_not_applied`, `disputed_contra_charges_not_deducted`) with their citations, plus any `warnings`.

Sheets: `Measured_Work`, `Variations`, `Dayworks`, `Materials_On_Site`, `Contra_Charges`, `Summary`, `Payment_Timeline`. All totals are Excel formulas so the Main Contractor's QS can audit them.
