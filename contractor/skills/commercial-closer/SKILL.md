---
name: commercial-closer
description: Commercial tender settlement, site preliminaries build-up, S-curve cash-flow financing calculator, risk and markup spreader, and non-destructive Client Excel BOQ rate write-back. Use when converting Dry Cost into final Selling Rates, modeling advance payment and retention financing costs, or populating the Client original BOQ Excel file for tender submission.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Commercial Closer & Client BOQ Write-Back

Converts confirmed `Dry Cost` into final commercial `Selling Rates` and populates the Client's native `.xlsx` BOQ workbook without mutating a single Client description, unit, quantity, or formula.

## Constitutional Gate (Zero Assumed Commercial Parameters)

Read `references/commercial-closure-guide.md` first. Never assume any commercial parameter; confirm via one-question-at-a-time EITL checkpoints:
1. Project duration (`duration_months`) and itemized Site Preliminaries / Bonds / Insurances (`preliminaries`).
2. Cash-flow terms (`advance_payment_pct`, `retention_pct`, `payment_lag_months`, `annual_cost_of_capital_pct`).
3. Risk / Escalation reserve (`risk_contingency_pct`), Head-Office OH&P (`ohp_markup_pct`), and optional trade weights (`discipline_markup_weights`).

## Workflow

1. Export or assemble confirmed Dry Cost items from `dry-cost-builder`.
2. Run `scripts/close_tender_and_writeback.py --config-json <closure.json> --out-settlement Commercial_Settlement_&_Cashflow.xlsx --client-boq <Original_BOQ.xlsx> --schema-json <schema.json> --out-priced-boq Client_BOQ_Final_Priced.xlsx --db .tender/tender_graph.db`.
3. Verify `mutated_non_rate_cells_count == 0`, `formula_verification.status == "ok"`, and inspect `rounding_variance` before executive sign-off.
