---
name: drawdown-and-retention-ledger
description: "Employer, lender and bond-trustee payment ledger auditor across a sequence of certified payment applications. Re-checks each certificate's arithmetic, the previous-certificate chain, retainage against the contract limit, payments made against amounts certified, and funding draws against the certificates they fund. Use when reconciling what was certified, paid, held back and drawn. مطابقة سجل الدفعات والسحوبات لدى المالك أو الممول، والتحقق من تسلسل الشهادات المعتمدة والمبالغ المدفوعة فعلا ومحتجزات ضمان الأعمال وحدها الأقصى وطلبات السحب من التمويل."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Employer Payment, Drawdown & Retention Ledger (سجل الدفعات والسحوبات والمحتجزات)

Rebuilds the employer's view of a payment chain from the certificates themselves (AIA G702 style lines or an IPC summary)
and proves every link with live formulas reconciled in LibreOffice. Read `references/ledger-rules.md` first.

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

- `rounding.*`, `contract.original_contract_sum`, `retention_policy.limit.type` (`fixed_amount`,
  `pct_of_contract_sum_to_date`, `pct_of_original_contract_sum` or `none`) and `limit.value`, from the contract clause.
  A rule inferred from certificates is a candidate to confirm, not a Fact.
- Each certificate (cited) needs `sequence`, `contract_sum_to_date`, `gross_to_date`, `retention_to_date`,
  `other_deductions_to_date` (stated, 0 only when the certificate shows none), `previous_certified` and `amount_certified`.
- Payments and funding draws are entered only from cited bank, trustee or lender records.

## Workflow

1. Extract each certificate's summary lines; list payments and draws with their records.
2. Run `scripts/reconcile_payment_ledger.py --config-json <ledger.json> --out Payment_Ledger.xlsx`.
3. Review `flags`: `CERTIFICATE_ARITHMETIC`, `CHAIN_BREAK`, `CERTIFICATE_GAP`, `OVER_CERTIFIED`, `RETENTION_EXCEEDS_LIMIT`,
   `OVERPAYMENT`, `UNDERPAYMENT`, `UNPAID_CERTIFICATE`, `PAYMENT_WITHOUT_CERTIFICATE`, `DRAW_NOT_SUPPORTED`,
   `CONTRACT_SUM_EXCEEDS_BUDGET`; then `formula_reconciliation.status == "ok"`.
4. Report over-retention and overpayments to the Employer's Representative with the cited clause.

## Output Workbook

`Ledger_Summary`, `Certificate_Ledger` (recomputed amount, chain check, retention limit, paid), `Payments`, `Funding_Draws`, `Flags`.

## Round-4 behaviours (conflicts as facts, findings before questions)

- Every certificate value may be stated twice (summary line and its own schedule; this certificate's 'previous' and the previous certificate's net): give `statements`. Arithmetic, chain, retention-limit, overpayment and draw flags are computed on the exact printed figures before the rounding question and returned with it.
- **Findings before questions, provisional result:** every flag the cited figures already show is computed first and returned in `findings_so_far` with the question; where possible the envelope also carries a `provisional` result (pending items left blank, never filled) and a `confirmation_table` (every pending item with its cited options; rounding and other PRESENTATION items are deferred until the rest is settled).
- **One fact stated twice:** any record value may be `{"statements": [{value, source}, ...], "ruling": {...}}`; agreeing statements are accepted with every citation, differing ones are a `DOCUMENT_CONFLICT` decided only by the Engineer.
- **Engineer sources:** record the request text under `task_request`; an engineer source whose question or answer is that text (or whose question is the answer) is refused and the fact is asked again.
- **Rulings are tied to what they decided:** an Engineer ruling on a document conflict records `decided` (the statement values, the readings shown, the previous-certificate figure or the change value); if the documents change, the ruling is not applied (`RULING_NOT_APPLIED`) and the conflict is asked again. Spreadsheet floats are read at 15 significant digits.
