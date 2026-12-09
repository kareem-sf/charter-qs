---
name: trade-quotation-builder
description: Specialist trade subcontractor Supply plus Install quotation builder, markup versus gross margin pricing calculator, and non-destructive Main Contractor RFQ Excel filler. Use when pricing supply and install trade rates, specifying proposed brands, and filling an unpriced main contractor RFQ spreadsheet without breaking Master BOQ IDs or formulas. إعداد عرض سعر مقاول باطن وبناء أسعار التوريد والتركيب للباقة التخصصية مع حساب نسبة التحميل مقابل هامش الربح الإجمالي. تقوم بتعبئة شيت طلب السعر الوارد من المقاول الرئيسي بالماركات المقترحة دون كسر المعادلات.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Antigravity, Claude Code/Cowork/Web, ChatGPT/Codex, Gemini CLI/Web, Cursor, Windsurf, Copilot, and OpenCode (Python 3.11+; Web Sandbox fallback via web/charterqs_web_kernel.py).
metadata:
  author: Kareem Safwat
  version: 0.0.1
  domain: quantity-surveying
  role: subcontractor
---

# Specialist Trade Quotation Builder (إعداد عرض سعر مقاول باطن وتعبئة طلب السعر)

Computes exact `Decimal` selling rates from confirmed dry costs using EITHER `markup_pct` (on cost: `Sell = Cost * (1 + m)`) OR `gross_margin_pct` (on selling price: `Sell = Cost / (1 - m)`), and populates ANY Main Contractor `.xlsx`/`.xlsm` RFQ workbook non-destructively with a cell-by-cell **Zero-Mutation Audit**.

## Harness Path & Runner Resolution

- Resolve `<SKILL_DIR>` to the directory containing this `SKILL.md` (never assume the current working directory is `<SKILL_DIR>`).
- Resolve `<WORK_DIR>` to the user's active project/tender workspace and keep transient probes, schemas, and `.tender/tender_graph.db` inside `<WORK_DIR>/.tender/`.
- Resolve `<PY>` to `uv run --no-project python` when `uv` is on `PATH`, otherwise `python3` (or `python` on Windows). In air-gapped Web Code Interpreters without the full repo, run `python3 charterqs.pyz` or `python3 web/charterqs_web_kernel.py`.
- Respond in the Engineer's native language (wrapping Arabic or mixed Arabic/English output in `<div dir="auto">` with Arabic-leading lines). Ask **one EITL question per turn** using the harness question tool when available or plain `A / B / C` options.

## Steps

Read `references/schema-contract-spec.md` (Section 4):

1. **Probe External RFQ Template (If Not Already Bound):**
   ```bash
   <PY> "<SKILL_DIR>/scripts/fill_subcontractor_rfq.py" --rfq-in "<Unpriced_RFQ.xlsx>" --probe-only
   ```
   Supports both **split Supply + Install** RFQs (`supply_rate_col` + `install_rate_col`) and **single combined Unit Rate** RFQs (`rate_col`), multi-sheet bills, and optional `brand_col`.

2. **EITL Checkpoint - Margin Basis & Item Dry Costs:**
   Confirm **exactly one** of `"markup_pct"` or `"gross_margin_pct"` (a `20%` gross margin equals a `25%` markup on cost -- never conflate them!), currency (`currency` / `currency_decimals`), and every line item's `supply_dry_cost`, `install_dry_cost` (or `unit_dry_cost`), and `proposed_brand`.

3. **Populate & Verify RFQ (`fill_subcontractor_rfq.py`):**
   Save `<WORK_DIR>/.tender/quote.json`:
   ```json
   {
     "currency": "SAR",
     "gross_margin_pct": "20.0",
     "items": [
       { "master_boq_id": "M1", "supply_dry_cost": "80.00", "install_dry_cost": "20.00", "proposed_brand": "Gyproc" },
       { "master_boq_id": "M2", "supply_dry_cost": "8.00", "install_dry_cost": "2.00", "proposed_brand": "Gyproc" }
     ]
   }
   ```
   Execute (add `--schema-json "<WORK_DIR>/.tender/rfq_schema.json"` for any non-CharterQS external RFQ layout):
   ```bash
   <PY> "<SKILL_DIR>/scripts/fill_subcontractor_rfq.py" --rfq-in "<Unpriced_RFQ.xlsx>" --quote-json "<WORK_DIR>/.tender/quote.json" --out "<WORK_DIR>/Priced_Subcontractor_RFQ.xlsx"
   ```

## Gotchas

- Passing both or neither of `markup_pct` and `gross_margin_pct`, `gross_margin_pct >= 100`, unparseable/negative dry costs, unconfirmed `0` dry costs (without `"confirmed_zero_rate": true`), or unquoted RFQ rows exits `3` immediately with zero partial output files.
