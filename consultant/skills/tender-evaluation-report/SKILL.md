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

Evaluates competing Main Contractor bids against the Pre-Tender Estimate (`PTE`) or against the median of the bidders;
corrects arithmetic item by item; recomputes dependent and fixed items; verifies conditional discounts; and flags
front-loading, unbalanced and abnormally low rates. Read `references/evaluation-rules.md`.

## Facts and the Engineer (EITL, strict)

- Every value that changes a number or a decision is a Fact: `{"value": ..., "source": {"type": "document", "file", "locator"}}`
  read from the documents, or `{"value": ..., "source": {"type": "engineer", "question", "answer", "confirmed_at"}}` confirmed
  in chat. A bare value is refused. Line records (items, bids, certificates, changes) carry their own `source`.
- The engines hold no defaults. A rule the contract does not use is recorded as `{"value": "not_applied", "source": ...}`.
- Probe and extract first; never ask what a document already states. Exit code `3` prints a `NEEDS_ENGINEER` envelope:
  ask only its `ask_now` question, in the Engineer's language (`question_en` / `question_ar`), with options only from
  the documents. Record the answer as an engineer Fact and re-run. Never answer it yourself.
- Outputs carry `provenance` (JSON) and a `Provenance` sheet listing each Fact used and its source.

## Required Facts (cite the Instructions to Bidders or the Engineer)

- `rounding.*` with the stages `rounding.line_amounts`, and, when a percentage item or a discount exists,
  `rounding.subtotals` and `rounding.percentage_amounts` (each `round` or `carry_unrounded`); `extension_rounding` (`line`
  = all stages round, `total_only` = none) is a cited shorthand for stages not given one by one. Every rounding fact is a
  rule: cite the words that state it, or ask. Never deduce it from how the tender's printed totals came out.
- `provisional_sum_total`.
- `arithmetic_correction_rule` (`unit_rate_governs`, `amount_governs`, or `error_is_major_deviation` where the ITT says
  the read-out sum is final and an arithmetic error makes the bid non-responsive) is asked, DECISIVE, only when a stated
  amount differs from rate x quantity. Each correction is logged in `item_corrections`.
- Words versus figures: enter the tender sum in words as `total_in_words` (`{"text", "minor_unit_words": ["cents"]}`)
  beside `opening_readout_total`, and rates / amounts in words as `submitted_rates_in_words` / `submitted_amounts_in_words`.
  The engine reads the words exactly (English or Arabic). A difference asks `words_figures_rule` (`words_govern` or
  `figures_govern`, DECISIVE, cited from the ITB) before anything else; a phrase it cannot read asks for the Engineer's
  `reading`. Never transcribe words as a number yourself.
- `unbalanced_reference` (`pte` or `median_of_bidders`); `unbalanced_rate_ratio_limit`, `unbalanced_low_ratio_limit`,
  `frontload_share_delta_limit_pct` and `abnormally_low_pct_of_pte`, each a sourced number or `not_applied`. A test that
  is `not_applied` is reported as not tested, never as passed. `early_stage_item_ids` when the front-loading test applies.
- Every `pte_items` line: unique `master_boq_id`, `pricing_basis` (`measured`, `pct_of_measured_subtotal` with `pct`, or
  `fixed_amount` with `fixed_amount`) and `source`. Every contractor: `discount_pct` (0 only when the form of bid offers
  none), `discount_applies_to_provisional_sum` when a discount is offered, and `source`.

## Workflow

1. Assemble the Facts and records above from the bid tab / forms of tender.
2. Run `scripts/evaluate_contractor_tenders.py --config-json <eval.json> --out PQS_Tender_Evaluation_Report.xlsx`.
3. Review `rankings` (`rank`, `pct_over_lowest`, `arithmetic_correction_delta`, `unbalanced_items`, `abnormally_low_items`,
   `front_loading_flagged`, `unbalanced_check_applied`), `tie_for_lowest`, `item_corrections`, `provenance` and
   `formula_reconciliation.status`.
4. Bids with unpriced items are `INCOMPLETE_UNPRICED_ITEMS`, listed in `incomplete_bidders_not_rankable`, and never returned
   as `lowest_corrected_bidder`. Under `error_is_major_deviation` a bid with an arithmetic error is
   `NON_RESPONSIVE_ARITHMETIC_ERROR` and listed in `non_responsive_bidders`.

## Round-4 behaviours (conflicts as facts, findings before questions)

- Before any threshold or rounding question the engine scans every bid at its own printed precision: a rate x quantity that differs from the stated amount by a printed unit or more asks `arithmetic_correction_rule`, and words that read differently from figures ask `words_figures_rule` (both DECISIVE, first); the envelope shows the discrepancies and how the order of the bids changes with the rule.
- **Findings before questions, provisional result:** every flag the cited figures already show is computed first and returned in `findings_so_far` with the question; where possible the envelope also carries a `provisional` result (pending items left blank, never filled) and a `confirmation_table` (every pending item with its cited options; rounding and other PRESENTATION items are deferred until the rest is settled).
- **One fact stated twice:** any record value may be `{"statements": [{value, source}, ...], "ruling": {...}}`; agreeing statements are accepted with every citation, differing ones are a `DOCUMENT_CONFLICT` decided only by the Engineer.
- **Engineer sources:** record the request text under `task_request`; an engineer source whose question or answer is that text (or whose question is the answer) is refused and the fact is asked again.
- Words: record your own reading of the cited words as `reading` {value, source} on the words entry; the engine compares it exactly with the figures. Without a reading the engine's reader is used (numeral + scale word, 'and a half', Arabic duals); a phrase it cannot read exactly (for example a per-unit figure inside the text) is asked, never guessed.
