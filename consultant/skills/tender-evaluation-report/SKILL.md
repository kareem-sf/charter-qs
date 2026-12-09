---
name: tender-evaluation-report
description: Chartered PQS multi-contractor tender evaluation report (TER), FIDIC and EBRD arithmetic math mistake correction, conditional discount rule verifier excluding Provisional Sums, incomplete unpriced bid flagging, and front-loading unbalanced early-bill rate detector. Use when opening, ranking, and evaluating competing contractor tenders against an engineer Pre-Tender Estimate. إعداد تقرير تقييم عطاءات المقاولين بعد فتح المظاريف المالية ومقارنتها بالتقدير التخميني للاستشاري. يصحح الأخطاء الحسابية ويراجع الخصم المشروط مع استبعاد المبالغ الاحتياطية ويكشف التحميل الأمامي والأسعار غير المتوازنة والبنود غير المسعرة.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Antigravity, Claude Code/Cowork/Web, ChatGPT/Codex, Gemini CLI/Web, Cursor, Windsurf, Copilot, and OpenCode (Python 3.11+; Web Sandbox fallback via web/charterqs_web_kernel.py).
metadata:
  author: Kareem Safwat
  version: 0.0.1
  domain: quantity-surveying
  role: consultant
---

# PQS Multi-Contractor Tender Evaluation & Front-Loading Detector (تقييم عطاءات المقاولين وكشف التحميل الأمامي)

Audits competing Main Contractor bids against the Pre-Tender Estimate (`PTE`), applies percentage and lump-sum discounts strictly to measured works (excluding Provisional Sums), flags incomplete bids as `"UNRANKED"`, detects high early-cashflow front-loading and penny-rate unbalancing, and writes a 2-sheet live-formula `PQS_Tender_Evaluation_Report.xlsx`.

## Harness Path & Runner Resolution

- Resolve `<SKILL_DIR>` to the directory containing this `SKILL.md` (never assume the current working directory is `<SKILL_DIR>`).
- Resolve `<WORK_DIR>` to the user's active project/tender workspace and keep transient probes, schemas, and `.tender/tender_graph.db` inside `<WORK_DIR>/.tender/`.
- Resolve `<PY>` to `uv run --no-project python` when `uv` is on `PATH`, otherwise `python3` (or `python` on Windows). In air-gapped Web Code Interpreters without the full repo, run `python3 charterqs.pyz` or `python3 web/charterqs_web_kernel.py`.
- Respond in the Engineer's native language (wrapping Arabic or mixed Arabic/English output in `<div dir="auto">` with Arabic-leading lines). Ask **one EITL question per turn** using the harness question tool when available or plain `A / B / C` options.

## Steps

1. **Option A - Direct Two-Pass Ingestion of Returned Contractor `.xlsx` BOQs:**
   Probe first (`--probe-only --xlsx "<BidderA_BOQ.xlsx>"`), prepare `boq_schema.json` (`references/schema-contract-spec.md`), and pass `--pte-boq` + repeatable `--contractor-boq "BidderName=path.xlsx"` + `--schema-json` alongside `--config-json`!
2. **Option B - Structured JSON Evaluation (`eval.json`):**
   ```json
   {
     "currency": "EUR",
     "contract_framework": "FIDIC / EBRD",
     "provisional_sum_total": "250000.00",
     "unbalanced_rate_ratio_limit": "1.50",
     "min_unbalanced_rate_ratio_limit": "0.40",
     "pte_items": [
       { "master_boq_id": "BOQ-B1-R0004", "quantity": "1000", "pte_unit_rate": "50.00", "is_early_cashflow_stage": true },
       { "master_boq_id": "BOQ-B2-R0010", "quantity": "500", "pte_unit_rate": "200.00", "is_early_cashflow_stage": false }
     ],
     "contractors": [
       {
         "name": "Alpha Contracting",
         "discount_pct": "5.0",
         "lump_sum_discount": "0",
         "submitted_rates": { "BOQ-B1-R0004": "85.00", "BOQ-B2-R0010": "165.00" }
       },
       {
         "name": "Beta Builders",
         "discount_pct": "0",
         "submitted_rates": { "BOQ-B1-R0004": "52.00", "BOQ-B2-R0010": "195.00" }
       }
     ]
   }
   ```
   Execute:
   ```bash
   <PY> "<SKILL_DIR>/scripts/evaluate_contractor_tenders.py" --config-json "<WORK_DIR>/.tender/eval.json" --out "<WORK_DIR>/PQS_Tender_Evaluation_Report.xlsx"
   ```

## Gotchas

- Negative submitted rates exit `3` (`[NEGATIVE_OR_INVALID_SUBMITTED_RATE]`) so negative-rate manipulation can never lower a bid total.
- Bidders omitting any `pte_items` receive `priced_completeness = "INCOMPLETE_UNPRICED_ITEMS"` and `rank = "UNRANKED"`, and are never returned as `lowest_corrected_bidder`.
