---
name: tender-evaluation-report
description: "Chartered PQS multi-contractor tender evaluation report (TER), FIDIC and EBRD arithmetic math mistake correction, conditional discount rule verifier excluding Provisional Sums, incomplete unpriced bid flagging, and front-loading unbalanced early-bill rate detector. Use when opening, ranking, and evaluating competing contractor tenders against an engineer Pre-Tender Estimate. إعداد تقرير تقييم عطاءات المقاولين بعد فتح المظاريف المالية ومقارنتها بالتقدير التخميني للاستشاري. يصحح الأخطاء الحسابية ويراجع الخصم المشروط مع استبعاد المبالغ الاحتياطية ويكشف التحميل الأمامي والأسعار غير المتوازنة والبنود غير المسعرة."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# PQS Multi-Contractor Tender Evaluation & Front-Loading Detector (تقييم عطاءات المقاولين وكشف التحميل الأمامي)

Evaluates competing Main Contractor bids against the Pre-Tender Estimate (`PTE`), verifies conditional discounts excluding Provisional Sums, and flags front-loaded early-bill unbalancing.

## Workflow

1. Assemble `pte_items` (with `is_early_cashflow_stage` flags) and competing `contractors` rates/discounts.
2. Run `scripts/evaluate_contractor_tenders.py --config-json <eval.json> --out PQS_Tender_Evaluation_Report.xlsx`.
3. Recommend clarifications or performance-security uplift under FIDIC Sub-Clause 14.2 / ITB Front-Loading rules if `front_loading_flagged` is true.
4. Bids with unpriced items are marked `INCOMPLETE_UNPRICED_ITEMS` and listed in `incomplete_bidders_not_rankable`; they are never returned as `lowest_corrected_bidder`, because a missing rate silently lowers a total. Clarify or price them before ranking.
