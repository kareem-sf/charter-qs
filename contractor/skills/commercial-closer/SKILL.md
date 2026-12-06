---
name: commercial-closer
description: "Commercial tender settlement and bid closing: site preliminaries, site overheads, and general requirements build-up, contractor S-curve cash-flow financing interest calculator (advance, retention, payment lag, cost of capital), risk contingency and OH&P overhead profit margin spreader, and non-destructive Client Excel BOQ rate write-back. الإغلاق التجاري وتسوية العطاء النهائي لتحويل التكلفة المباشرة إلى أسعار بيع نهائية. تحسب المصاريف العمومية ومصاريف الموقع ومنحنى التدفق النقدي وتكلفة التمويل وهامش الربح والمخاطر، ثم تضخ الأسعار النهائية في مقايسة المالك دون تعديل المعادلات."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Commercial Closer & Client BOQ Write-Back (الإغلاق التجاري وضخ الأسعار في مقايسة المالك)

Converts confirmed `Dry Cost` into final commercial `Selling Rates` and populates the Client's native `.xlsx` BOQ workbook without mutating a single Client description, unit, quantity, or formula.

## Constitutional Gate (every commercial parameter is a Fact)

Read `references/commercial-closure-guide.md` first. Every input that moves the tender sum is a **Fact**: `{"value", "source"}` where the source is a tender document citation (`{"type":"document","file","locator"}`) or an Engineer confirmation (`{"type":"engineer","question","answer","confirmed_at"}`). A bare number is refused. There are no defaults: no S-curve shape, no retention release split, no OH&P base, no payment timing and no rounding rule is assumed.

The script reads the Facts in a fixed order and, when one is missing or unsourced, stops with exit code `3` and a `NEEDS_ENGINEER` envelope whose `ask_now` is **one** question. Ask that question (in the Engineer's language, `--language ar|en`), record the answer as a Fact, and run again. Order of questions:

1. `dry_cost_items` (table, cited to the Master Dry Cost Workbook), `duration_months`, `preliminaries` (table).
2. `risk_contingency_pct` (+ `risk_base`, and whether risk is a cash outflow), `ohp_markup_pct` (+ `ohp_base`), `markup_spread_method` (+ `discipline_markup_weights`).
3. `cashflow_terms`: `progress_profile_pct` (one % per month, adding to exactly 100), `cost_payment_lag_months`, `advance_payment_pct` (+ base, month, recovery % and start), `retention_pct` (+ limit and `retention_release_schedule`), `payment_lag_months`, `annual_cost_of_capital_pct` (+ `interest_method`).
4. `rate_rounding_decimals` / `rate_rounding_mode`, `amount_rounding_mode` (+ decimals), `rounding_drift_policy`.
5. Per-item and conditional Facts only when the data needs them: a row's `row_kind` / `quantity` / `dry_unit_rate`, a provisional sum's `dry_amount`, `percentage_extension_rule` for "%" lines, `provisional_sums_in_cashflow`, `preliminaries_outflow_profile`, `advance_unrecovered_balance_treatment`.

## Workflow

1. Export or assemble the confirmed Dry Cost items from `dry-cost-builder` and wrap each commercial input as a Fact.
2. Run `scripts/close_tender_and_writeback.py --config-json <closure.json> --out-settlement Commercial_Settlement_&_Cashflow.xlsx --client-boq <Original_BOQ.xlsx> --schema-json <schema.json> --out-priced-boq Client_BOQ_Final_Priced.xlsx --db .tender/tender_graph.db --language <ar|en>`.
3. On exit `3`, ask the single `ask_now` question and re-run. On exit `0`, verify `mutated_non_rate_cells_count == 0`, `formula_verification.status == "ok"`, read `rounding_variance` / `target_cover_surplus`, and show the Engineer the `Provenance` sheet (the `fact_ledger`) before executive sign-off.
