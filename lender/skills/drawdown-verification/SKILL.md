---
name: drawdown-verification
description: "Lender's technical advisor drawdown certificate check: reconciles a borrower's drawdown or utilisation request line by line against certified payment certificates (net amount due, recomputed from gross, retention and deductions and chained to the previous certificate), certificates already funded, retention release and advance payment certificates, soft-cost invoices, undrawn approved contingency, the undrawn facility commitment and the facility agreement's funds-sufficiency in-balance test. Use before the lender releases funds. تحقق المستشار الفني للممول من طلب السحب مقابل شهادات الدفع المعتمدة والفواتير والاحتياطي ورصيد التسهيل واختبار كفاية الأموال قبل صرف التمويل."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Drawdown Verification (التحقق من طلب السحب)

## The Fact Rule

Every request line amount and category, every printed certificate line, invoice amount, contingency figure, facility
commitment, amount drawn, draw register entry and in-balance figure is a Fact `{"value", "source"}`, cited or confirmed
by the Engineer. A certificate must state whether all its deductions were entered (`deductions_complete`): advance
recovery, liquidated damages or contra charges left out would overstate the net due.

## Contract

`currency`, `currency_decimals`, `facility.commitment`, `facility.drawn_to_date`,
`facility.certificates_funded_previously` (a JSON list), `request.number`, `request.lines[]` (`id`, `category`
HARD_COST | RETENTION_RELEASE | ADVANCE_PAYMENT | SOFT_COST | CONTINGENCY | OTHER, `amount`, `supported_by` ids),
`certificates[]` (`id`, `sequence`, `gross_to_date`, `retention_to_date`, `other_deductions_to_date[]`,
`deductions_complete`, `previous_certified`, `net_due`, optional `retention_released`, `advance_certified`),
`invoices[]`, `contingency.approved` / `drawn_to_date`, `in_balance.applies` and, when it applies, `definition`,
`cost_to_complete`, `undrawn_equity`, `other_committed_sources`.

## What the engine detects

- A certificate whose printed net due is not gross - retention - deductions - previous: asks which governs
  (DOCUMENT_CONFLICT with both values); `CHAIN_BREAK` and `CERTIFICATE_GAP` between certificates.
- `CERTIFICATE_ALREADY_FUNDED`, `CERTIFICATE_CITED_TWICE`, `LINE_EXCEEDS_SUPPORT` (e.g. gross requested instead of
  net), `LINE_BELOW_SUPPORT`, `LINE_WITHOUT_SUPPORT`, `CONTINGENCY_EXCEEDED`, `FACILITY_EXCEEDED`, `NOT_IN_BALANCE`.
- A certificate the draw register shows as funded no longer supports the line (its funded amount, or all of it, is
  excluded) - the flag changes the figure.
- Soft-cost invoices funded by earlier draws (`facility.invoices_funded_previously`: register entries with the amount
  funded): `INVOICE_ALREADY_FUNDED` / `INVOICE_PARTLY_FUNDED` (only the balance supports the line);
  `INVOICE_CITED_TWICE`; an invoice with the same vendor and number as another id (in the register or this request) is
  `POSSIBLE_DUPLICATE_INVOICE` and asked (`invoices[].same_as.<id>`), never merged by the engine.
- Non-blocking: supported amounts of every line whose support is known are returned in `provisional` with the question.
- Two documents stating different drawn-to-date figures (`statements`): DOCUMENT_CONFLICT, asked first.

## Workflow

1. Extract the request, each certificate's summary lines, the invoices and the facility terms with citations.
2. Run `scripts/verify_drawdown.py --config-json <drawdown.json> --out Drawdown_Verification.xlsx`.
3. Exit 3: ask `ask_now`. Exit 0: present the supported amount per line, the flags and
   `formula_verification.status == "ok"`. `recommendation` stays `NOT_CHOSEN`: the advisor certifies.
