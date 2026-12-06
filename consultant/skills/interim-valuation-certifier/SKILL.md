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

## Constitutional Gate (Zero Assumed Payment Rules)

Read `references/ipc-rules-guide.md` first. Never assume a payment rule. Each of these must be cited
`[File - Page/Clause]` from the Contract Data / Particular Conditions or confirmed by the Engineer, one question at a time:
1. Retention `rate_pct`, `basis` (`incremental` on each certificate or `cumulative` on value to date), and `limit`
   (`none`, `fixed_amount`, `pct_of_contract_sum_to_date`, `pct_of_original_contract_sum`). Release events and percentages.
2. Advance payment amount and recovery rule (`rate_on_excess_over_threshold` or `rate_on_each_certificate_after_threshold`,
   threshold base and percent, amortisation rate, optional `full_recovery_by_pct`).
3. Materials-on-site eligibility percent, other additions (dayworks, price adjustment) and deductions (delay damages, contra charges).
4. Previous certificates total and previous retention held, taken from the last issued certificate, never re-derived from memory.
5. `rounding.minor_unit_decimals` and `rounding.mode` of the contract currency.

If a rule is missing the script exits with code `3` instead of guessing. Ask the Engineer one A / B / C question.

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
