---
name: interim-valuation-certifier
description: "Post-contract PQS interim payment certificate (IPC) and monthly valuation certifier: measured work, change-order and variation work, materials on site, retention with incremental or cumulative basis and limit of retention, retention release at taking-over, advance payment recovery per FIDIC 14.2 and 14.3, deductions, less previous certificates, negative or nil certificates, AIA G702 and G703 pay application checking with applied-versus-certified discrepancy register. اعتماد المستخلص الشهري وشهادة الدفع المرحلية: حساب الأعمال المنفذة المقاسة والأوامر التغييرية والمواد بالموقع وحجز ضمان الأعمال وحده الأقصى والإفراج عنه واسترداد الدفعة المقدمة وخصم المستخلصات السابقة ومطابقة مستخلص المقاول."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Interim Payment Certificate Valuation Certifier (اعتماد المستخلصات وشهادات الدفع المرحلية)

Values the Contractor's monthly application, applies the contract's own payment rules, and issues a penny-exact
certificate workbook whose live formulas are recalculated in LibreOffice and reconciled to the Decimal engine.

## Facts and the Engineer (EITL, strict)

- Every value that changes a number or a decision is a Fact: `{"value": ..., "source": {"type": "document", "file", "locator"}}`
  read from the documents, or `{"value": ..., "source": {"type": "engineer", "question", "answer", "confirmed_at"}}` confirmed
  in chat. A bare value is refused. Line records (items, bids, certificates, changes) carry their own `source`.
- The engines hold no defaults. A rule the contract does not use is recorded as `{"value": "not_applied", "source": ...}`.
- Probe and extract first; never ask what a document already states. Exit code `3` prints a `NEEDS_ENGINEER` envelope:
  ask only its `ask_now` question, in the Engineer's language (`question_en` / `question_ar`), with options only from
  the documents. Record the answer as an engineer Fact and re-run. Never answer it yourself.
- Outputs carry `provenance` (JSON) and a `Provenance` sheet listing each Fact used and its source.

## Required Facts (Contract Data / Particular Conditions, never assumed)

Read `references/ipc-rules-guide.md` first.
1. `rounding.minor_unit_decimals` and `rounding.mode` of the contract currency; `contract.original_contract_sum`. Rounding
   stages, each `round` or `carry_unrounded`: `rounding.line_amounts` (each quantity x rate line), `rounding.percentage_amounts`
   (retention, materials, advance recovery) and, when either carries, `rounding.subtotals` (lines D1..D4). Printed lines D,
   E, F, G3 and I are always amounts in the currency unit.
   Rounding mode and stages, retention rate / basis / limit and the advance rule are rule-type Facts: cite the clause that
   states them in words (or add a `quote`), or ask. A locator that points only at a certificate line or a printed figure
   is refused: a rule reverse-engineered from printed figures is not a document fact.
2. Retention `rate_pct`, `basis` (`incremental` or `cumulative`), `limit.type` (`none`, `fixed_amount`,
   `pct_of_contract_sum_to_date`, `pct_of_original_contract_sum`) and `limit.value`; `previous_retention_held` for the
   incremental basis; `materials_rate_pct` and `previous_materials_value` when materials on site are valued; releases.
3. `advance_payment`: `not_applied`, or the amount and recovery rule (`rate_on_excess_over_threshold` or
   `rate_on_each_certificate_after_threshold`, threshold base and percent, rate, `full_recovery_by_pct` or `not_applied`).
4. `vat`: `not_applied` or `rate_pct`. `overrun_alert_pct`: the Engineer's quantity-overrun alert level or `not_applied`.
5. `previous_certificates_total`, taken from the last issued certificate. Other additions state `retainable` true/false;
   materials on site state `eligible_pct`.
6. When the previous certificate is in the pack, add `previous_certificate` (`net_cumulative_certified`, optional
   `retention_held`, `retainable_value`, `advance_recovered_to_date`, and its `source`) and/or `previous_payments` (list of
   cited payments). A mismatch with this certificate's "less previous" figures is a DOCUMENT_CONFLICT question showing both
   cited values (often a certificate between them is missing). Once the Engineer rules, record the ruling as an engineer
   Fact on this certificate's figure; the mismatch is then reported in `previous_certificate_checks`.

## Workflow

1. Pass 1: probe the application (`.xlsx` or PDF) with the tender-graph probe or the `pdf` skill and read the G702 / IPC summary and
   continuation sheet. Map every line into the valuation contract (`measured_items`, `variation_items`, `change_orders`,
   `materials_on_site`, `other_additions`, `deductions`). Put the Contractor's own figures in `contractor_application` and
   `applied_cumulative_amount` so every difference is explained.
2. Pass 2: run `scripts/certify_interim_payment.py --config-json <ipc.json> --out IPC_Certificate.xlsx`.
3. Review before signing:
   - `application_discrepancies` and `item_discrepancies` (applied versus certified, with implied quantity hints).
   - `flags`: `QUANTITY_OVERRUN`, `NEGATIVE_PERIOD_VALUE`, `RETENTION_LIMIT_REACHED`, `VALUED_WORK_ON_UNAPPROVED_CHANGE`,
     `VARIATION_WITHOUT_CHANGE_ORDER`, `NEGATIVE_CERTIFICATE`, `UNAPPROVED_CHANGE_EXCLUDED_FROM_CONTRACT_SUM`.
   - `formula_reconciliation.status == "ok"` proves the workbook formulas equal the Decimal figures.
4. Never certify valued work on an unapproved change without the Engineer's explicit instruction. A negative amount due is a valid
   certificate (Employer recovers); state it plainly.

## Output Workbook

`IPC_Summary` (lines A to L), `Valuation_Items`, `Materials_On_Site`, `Retention_Workings` (live retention formula with limit),
and `Flags_and_Discrepancies`.

## Round-4 behaviours (conflicts as facts, findings before questions)

- **Document arithmetic at printed precision (no rounding rule needed):** each line's `qty x rate = amount` and `previous + current = cumulative` (give `current_qty` / `current_amount` and `applied_cumulative_amount` as printed); a difference larger than the printed precision is a DECISIVE `DOCUMENT_CONFLICT` showing every reading, including an adjacent-digit transposition; a smaller one is PRESENTATION. Resolve a quantity conflict by recording the Engineer's `cumulative_qty`, or `arithmetic_rulings.<check>`.
- `change_order_summary` {previous_period, this_period, net_change, source} is checked against the approved register (`CHANGE_ORDER_DOUBLE_COUNTED` when the difference equals a change order); `contractor_application` lines are checked for their own arithmetic and `gross_to_date` against the sum of the schedule lines.
- **Findings before questions, provisional result:** every flag the cited figures already show is computed first and returned in `findings_so_far` with the question; where possible the envelope also carries a `provisional` result (pending items left blank, never filled) and a `confirmation_table` (every pending item with its cited options; rounding and other PRESENTATION items are deferred until the rest is settled).
- **One fact stated twice:** any record value may be `{"statements": [{value, source}, ...], "ruling": {...}}`; agreeing statements are accepted with every citation, differing ones are a `DOCUMENT_CONFLICT` decided only by the Engineer.
- **Engineer sources:** record the request text under `task_request`; an engineer source whose question or answer is that text (or whose question is the answer) is refused and the fact is asked again.
- **Rulings are tied to what they decided:** an Engineer ruling on a document conflict records `decided` (the statement values, the readings shown, the previous-certificate figure or the change value); if the documents change, the ruling is not applied (`RULING_NOT_APPLIED`) and the conflict is asked again. Spreadsheet floats are read at 15 significant digits.
