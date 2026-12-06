---
name: variation-and-final-account
description: "Chartered PQS variation valuation and Final Account settlement engine. Values change orders by contract rate, pro-rata rate, star rate build-up, dayworks with percentage additions, lump sum or omission; remeasures provisional quantities; adjusts provisional sums to expenditure; and reconciles the agreed Final Account, anticipated final cost, contract growth and final payment balance against the contractor's statement. تقييم الأوامر التغييرية وتسوية الحساب الختامي للمشروع وإعادة قياس الكميات النهائية وتسوية المبالغ الاحتياطية والأعمال اليومية وحساب الرصيد النهائي المستحق للمقاول."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# PQS Variation Valuation & Final Account (تقييم التغييرات والحساب الختامي)

Turns the final measurement, the change-order register and the provisional-sum expenditure into an agreed Final Account
with live Excel formulas reconciled to a Decimal engine. Read `references/final-account-rules.md` before binding a schema.

## Constitutional Gate (EITL)

- Every fact carries a citation `[File - Page/Row]` or the Engineer's confirmation. Ask one A / B / C question at a time.
- Each variation needs `valuation_method` from the contract's variation clause (`contract_rate`, `pro_rata`, `star_rate`,
  `dayworks`, `lump_sum`, `omission`) and a `status` (`AGREED`, `PENDING`, `DISPUTED`, `REJECTED`). Only `AGREED` items enter
  the Final Account Sum; `PENDING` and `DISPUTED` items enter the Anticipated Final Account.
- `star_rate` requires a `rate_build_up`; `dayworks` requires prime costs with the contract's percentage additions and a
  signed daywork sheet reference; `pro_rata` requires `base_rate` and `rate_adjustment_pct`.
- Provisional sums need `expended_amount` (0 when unused). Missing or duplicated facts stop the run with exit `3`.
- `final_amount_basis`: `qty_x_rate` (default) or `stated_amount_when_given`, only when the measurement record proves the
  printed quantities are rounded (the engine shows the implied quantity in `FINAL_EXTENSION_DIFFERS`).

## Workflow

1. Probe the final measurement, change-order log and contractor's final statement; synthesize the Final Account JSON.
2. Run `scripts/build_final_account.py --config-json <final_account.json> --out Final_Account.xlsx`.
3. Review `final_account_sum`, `anticipated_final_account`, `contract_growth_pct`, `final_payment_balance`,
   `contractor_claim_gap`, every entry in `flags`, and `formula_reconciliation.status == "ok"`.
4. Send `PENDING` and `DISPUTED` variations, `CLAIMED_VS_VALUED` gaps and `VARIATION_WITHOUT_INSTRUCTION` items to the
   Engineer before the Final Account is signed.

## Output Workbook

`Final_Account_Summary` (lines 1 to 13, live formulas), `Remeasurement`, `Variations`, `Provisional_Sums`,
`Other_Adjustments` and `Flags`.
