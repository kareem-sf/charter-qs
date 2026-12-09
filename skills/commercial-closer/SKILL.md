---
name: commercial-closer
description: 'Commercial tender settlement and bid closing: site preliminaries, site overheads, and general requirements build-up, contractor S-curve cash-flow financing interest calculator (advance, retention, payment lag, cost of capital), risk contingency and OH&P overhead profit margin spreader, and non-destructive Client Excel BOQ rate write-back. الإغلاق التجاري وتسوية العطاء النهائي لتحويل التكلفة المباشرة إلى أسعار بيع نهائية. تحسب المصاريف العمومية ومصاريف الموقع ومنحنى التدفق النقدي وتكلفة التمويل وهامش الربح والمخاطر، ثم تضخ الأسعار النهائية في مقايسة المالك دون تعديل المعادلات.'
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Antigravity, Claude Code/Cowork/Web, ChatGPT/Codex, Gemini CLI/Web, Cursor, Windsurf, Copilot, and OpenCode (Python 3.11+; Web Sandbox fallback via web/charterqs_web_kernel.py).
metadata:
  author: Kareem Safwat
  version: 0.0.1
  domain: quantity-surveying
  role: contractor
---

# Commercial Closer & Client BOQ Write-Back (الإغلاق التجاري وضخ الأسعار في مقايسة المالك)

Builds the live-formula `Commercial_Settlement_and_Cashflow.xlsx` model (Site Preliminaries, Logistic S-Curve Cash-Flow & Net Financing Interest, differential OH&P/Risk spreading) and writes final Selling Rates non-destructively into the Client's `.xlsx`/`.xlsm` BOQ workbook.

## Harness Path & Runner Resolution

- Resolve `<SKILL_DIR>` to the directory containing this `SKILL.md` (never assume the current working directory is `<SKILL_DIR>`).
- Resolve `<WORK_DIR>` to the user's active project/tender workspace and keep transient probes, schemas, and `.tender/tender_graph.db` inside `<WORK_DIR>/.tender/`.
- Resolve `<PY>` to `uv run --no-project python` when `uv` is on `PATH`, otherwise `python3` (or `python` on Windows). In air-gapped Web Code Interpreters without the full repo, run `python3 charterqs.pyz` or `python3 web/charterqs_web_kernel.py`.
- Respond in the Engineer's native language (wrapping Arabic or mixed Arabic/English output in `<div dir="auto">` with Arabic-leading lines). Ask **one EITL question per turn** using the harness question tool when available or plain `A / B / C` options.

## Steps

1. **EITL Checkpoints - Preliminaries, Cash-Flow Financing & Markup:**
   Read `references/commercial-closure-guide.md` and `references/schema-contract-spec.md`. Confirm duration, itemized preliminaries, cash-flow terms, risk reserve, and OH&P markup one checkpoint at a time.

2. **Assemble `closure.json` & Execute Settlement + Client BOQ Write-Back:**
   ```json
   {
     "currency": "SAR",
     "duration_months": 12,
     "risk_contingency_pct": "3.0",
     "ohp_markup_pct": "8.0",
     "discipline_markup_weights": { "Architectural": "1.0", "MEP": "1.05" },
     "cashflow_terms": {
       "advance_payment_pct": "10.0",
       "retention_pct": "10.0",
       "retention_cap_pct": "5.0",
       "dlp_months": 12,
       "toc_retention_release_pct": "50.0",
       "payment_lag_months": 2,
       "annual_cost_of_capital_pct": "9.5"
     },
     "preliminaries": [
       { "code": "P-01", "description": "Project Manager & Site Supervision", "kind": "TIME_RELATED", "quantity": "12", "unit_rate": "45000.00" },
       { "code": "P-02", "description": "Performance Bond & CAR Insurance", "kind": "FIXED_ONCE", "quantity": "1", "unit_rate": "65000.00" }
     ],
     "dry_cost_items": [
       { "master_boq_id": "BOQ-BILL_01-R0004", "item_code": "01.01", "description": "Acoustic ceiling", "discipline": "Architectural", "row_kind": "MEASURED_ITEM", "unit": "m2", "quantity": "120", "dry_unit_rate": "115.83" },
       { "master_boq_id": "BOQ-BILL_01-R0006", "item_code": "01.03", "description": "Signage PS", "discipline": "Architectural", "row_kind": "PROVISIONAL_SUM", "unit": "PS", "quantity": "1", "provisional_sum_amount": "50000.00" }
     ]
   }
   ```
   Execute (always quote output paths and pass `--client-boq`, `--schema-json`, and `--out-priced-boq` together):
   ```bash
   <PY> "<SKILL_DIR>/scripts/close_tender_and_writeback.py" --config-json "<WORK_DIR>/.tender/closure.json" --out-settlement "<WORK_DIR>/Commercial_Settlement_and_Cashflow.xlsx" --client-boq "<Client_BOQ.xlsx>" --schema-json "<WORK_DIR>/.tender/boq_schema.json" --out-priced-boq "<WORK_DIR>/Client_BOQ_Final_Priced.xlsx" --db "<WORK_DIR>/.tender/tender_graph.db"
   ```

## Gotchas

- Passing only 1 or 2 of `--client-boq`, `--schema-json`, `--out-priced-boq` exits `2` immediately so write-back is never skipped silently.
- Verify `client_boq_writeback.mutated_non_rate_cells_count == 0` and `settlement_formula_verification.status == "ok"` before submission.
