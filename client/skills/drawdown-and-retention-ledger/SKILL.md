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

## Constitutional Gate (EITL)

- Each certificate needs `sequence`, `contract_sum_to_date`, `gross_to_date`, `retention_to_date`, `previous_certified` and
  `amount_certified` cited `[File - Page/Line]`. Missing or duplicated facts stop the run with exit `3`.
- The retention limit (`fixed_amount`, `pct_of_contract_sum_to_date`, `pct_of_original_contract_sum` or `none`) comes from the
  contract clause, never from habit. A rule inferred from certificates must be labelled as inferred and confirmed.
- Payments and funding draws are only entered from bank, trustee or lender records. Ask one A / B / C question at a time.

## Workflow

1. Extract each certificate's summary lines; list payments and draws with their records.
2. Run `scripts/reconcile_payment_ledger.py --config-json <ledger.json> --out Payment_Ledger.xlsx`.
3. Review `flags`: `CERTIFICATE_ARITHMETIC`, `CHAIN_BREAK`, `CERTIFICATE_GAP`, `OVER_CERTIFIED`, `RETENTION_EXCEEDS_LIMIT`,
   `OVERPAYMENT`, `UNDERPAYMENT`, `UNPAID_CERTIFICATE`, `PAYMENT_WITHOUT_CERTIFICATE`, `DRAW_NOT_SUPPORTED`,
   `CONTRACT_SUM_EXCEEDS_BUDGET`; then `formula_reconciliation.status == "ok"`.
4. Report over-retention and overpayments to the Employer's Representative with the cited clause.

## Output Workbook

`Ledger_Summary`, `Certificate_Ledger` (recomputed amount, chain check, retention limit, paid), `Payments`, `Funding_Draws`, `Flags`.
