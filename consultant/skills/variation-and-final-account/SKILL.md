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

## Facts and the Engineer (EITL, strict)

- Every value that changes a number or a decision is a Fact: `{"value": ..., "source": {"type": "document", "file", "locator"}}`
  read from the documents, or `{"value": ..., "source": {"type": "engineer", "question", "answer", "confirmed_at"}}` confirmed
  in chat. A bare value is refused. Line records (items, bids, certificates, changes) carry their own `source`.
- The engines hold no defaults. A rule the contract does not use is recorded as `{"value": "not_applied", "source": ...}`.
- Probe and extract first; never ask what a document already states. Exit code `3` prints a `NEEDS_ENGINEER` envelope:
  ask only its `ask_now` question, in the Engineer's language (`question_en` / `question_ar`), with options only from
  the documents. Record the answer as an engineer Fact and re-run. Never answer it yourself.
- Outputs carry `provenance` (JSON) and a `Provenance` sheet listing each Fact used and its source.

## Required Facts

- `rounding.*`, `contract.original_contract_sum`, and every record (`provisional_sums`, `remeasured_items`, `variations`,
  `other_adjustments`, final-payment `deductions`) cited.
- Each variation needs `valuation_method` from the contract's variation clause (`contract_rate`, `pro_rata`, `star_rate`,
  `dayworks`, `lump_sum`, `omission`) and a `status` (`AGREED`, `PENDING`, `DISPUTED`, `REJECTED`). Only `AGREED` items enter
  the Final Account Sum; `PENDING` and `DISPUTED` items enter the Anticipated Final Account.
- `star_rate` requires a `rate_build_up`; `dayworks` requires prime costs with the contract's percentage additions;
  `pro_rata` requires `base_rate` and `rate_adjustment_pct`. Provisional sums need `expended_amount` (0 when unused).
- `final_amount_basis`: `qty_x_rate` or `stated_amount_when_given` (only when the measurement record proves the printed
  quantities are rounded). It governs both `FINAL_EXTENSION_DIFFERS` and `CONTRACT_EXTENSION_DIFFERS` lines. No default.
- With `final_payment`: `previous_certificates_total` and `retention_still_held`.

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

## Round-4 behaviours (conflicts as facts, findings before questions)

- Remeasured `contract_qty x unit_rate` vs `contract_amount` and `final_qty x unit_rate` vs `stated_final_amount` are judged at the printed precision: within the quantity's own precision it is governed by `final_amount_basis`; beyond it (a transposed figure) it is a DECISIVE `DOCUMENT_CONFLICT`. `agreed_variations_summary` is checked against the agreed variations (`VARIATION_DOUBLE_COUNTED`), and an instruction valued twice is flagged.
- **Findings before questions, provisional result:** every flag the cited figures already show is computed first and returned in `findings_so_far` with the question; where possible the envelope also carries a `provisional` result (pending items left blank, never filled) and a `confirmation_table` (every pending item with its cited options; rounding and other PRESENTATION items are deferred until the rest is settled).
- **One fact stated twice:** any record value may be `{"statements": [{value, source}, ...], "ruling": {...}}`; agreeing statements are accepted with every citation, differing ones are a `DOCUMENT_CONFLICT` decided only by the Engineer.
- **Engineer sources:** record the request text under `task_request`; an engineer source whose question or answer is that text (or whose question is the answer) is refused and the fact is asked again.
- **Rulings are tied to what they decided:** an Engineer ruling on a document conflict records `decided` (the statement values, the readings shown, the previous-certificate figure or the change value); if the documents change, the ruling is not applied (`RULING_NOT_APPLIED`) and the conflict is asked again. Spreadsheet floats are read at 15 significant digits.
