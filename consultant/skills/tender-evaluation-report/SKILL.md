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

Evaluates competing Main Contractor bids against the Pre-Tender Estimate (`PTE`) or, when no PTE exists, against the median of
the other bidders; corrects arithmetic item by item; recomputes dependent and fixed items; verifies conditional discounts
excluding Provisional Sums; and flags front-loading, unbalanced and abnormally low rates. Read `references/evaluation-rules.md`.

## Constitutional Gate (cite the Instructions to Bidders)

- Give every bid line a unique `master_boq_id`. Published bid tabs repeat item codes; duplicates stop the run (exit `3`).
- When bidders' stated extensions are entered as `submitted_amounts`, `arithmetic_correction_rule` (`unit_rate_governs` or
  `amount_governs`) must be cited from the ITB. Each correction is logged in `item_corrections`.
- Declare each line's `pricing_basis`: `measured` (qty x rate), `pct_of_measured_subtotal` (for example Mobilization = 10% of
  Sub Total, with `pct`), or `fixed_amount` (owner-fixed contingency or allowance every bidder must carry, with `fixed_amount`).
- `extension_rounding`: `line` (each extension rounded to cents) or `total_only` (the tender's spreadsheet rounds only the
  totals). Use the convention the tender documents show.
- `unbalanced_reference`: `pte` (default when every measured line has `pte_unit_rate`) or `median_of_bidders`.

## Workflow

1. Assemble `pte_items` (with `is_early_cashflow_stage` flags confirmed by the Engineer, optional `max_amount` caps) and the
   `contractors` (rates, optional stated amounts, discounts, read-out totals).
2. Run `scripts/evaluate_contractor_tenders.py --config-json <eval.json> --out PQS_Tender_Evaluation_Report.xlsx`.
3. Review `rankings` (`rank`, `pct_over_lowest`, `arithmetic_correction_delta`, `unbalanced_items`, `abnormally_low_items`,
   `exceeds_stated_maximum`, `front_loading_flagged`), `tie_for_lowest`, `item_corrections`, and
   `formula_reconciliation.status == "ok"` (live workbook totals equal the Decimal engine).
4. Recommend clarifications or performance-security uplift under FIDIC Sub-Clause 14.2 / ITB rules when front-loading or
   unbalanced rates are found.
5. Bids with unpriced items are `INCOMPLETE_UNPRICED_ITEMS`, listed in `incomplete_bidders_not_rankable`, and never returned as
   `lowest_corrected_bidder`, because a missing rate silently lowers a total.
