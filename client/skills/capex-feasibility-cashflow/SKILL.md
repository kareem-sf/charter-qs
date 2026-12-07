---
name: capex-feasibility-cashflow
description: "Employer and real-estate developer total Development CapEx capital budget and monthly capital funding drawdown S-curve builder. Use when forecasting monthly cash outflows, treasury funding schedules, advance payment recovery, retention holdback and release timings, and owner development contingency reserves. إعداد ميزانية المالك والميزانية الرأسمالية للمشروع العقاري وجدول التمويل والسحب الشهري للمطور. تنمذج التدفقات النقدية واسترداد الدفعة المقدمة وحجز وإفراج ضمان الأعمال وحساب احتياطي الطوارئ."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Employer CapEx Budget & Funding Drawdown Builder (ميزانية المالك وخطة التمويل والسحب الشهري)

Models total Development CapEx and month-by-month Employer funding drawdowns across construction, advance recovery,
retention holdback/release, and contingency reserves.

## Facts and the Engineer (EITL, strict)

- Every value that changes a number or a decision is a Fact: `{"value": ..., "source": {"type": "document", "file", "locator"}}`
  read from the documents, or `{"value": ..., "source": {"type": "engineer", "question", "answer", "confirmed_at"}}` confirmed
  in chat. A bare value is refused. Line records (items, bids, certificates, changes) carry their own `source`.
- The engines hold no defaults. A rule the contract does not use is recorded as `{"value": "not_applied", "source": ...}`.
- Probe and extract first; never ask what a document already states. Exit code `3` prints a `NEEDS_ENGINEER` envelope:
  ask only its `ask_now` question, in the Engineer's language (`question_en` / `question_ar`), with options only from
  the documents. Record the answer as an engineer Fact and re-run. Never answer it yourself.
- Outputs carry `provenance` (JSON) and a `Provenance` sheet listing each Fact used and its source.

## Required Facts

- `rounding.minor_unit_decimals`, `rounding.mode`, `construction_months`, `capex_packages` (each cited).
- `monthly_progress_pct`: one percentage per month, summing to exactly 100, from the contractor's programme or cash-flow
  forecast. There is no built-in S-curve; without a sourced profile the engine stops and asks for one. When the
  forecast is in money, give `monthly_progress_amounts` instead: each month's exact share of their total is used. A
  printed percentage row that does not add to exactly 100 is refused, never adjusted.
- `employer_contingency_pct` and `contingency_drawdown_basis` (`explicit_monthly_pct` with `contingency_monthly_pct`,
  `pro_rata_to_progress`, or `not_drawn_in_forecast`), as the Employer decides.
- `advance_payment_pct` and, when it is above 0, `advance_recovery.rate_pct` and
  `advance_recovery.start_after_cumulative_progress_pct` from the contract.
- `retention_pct` and, when it is above 0, `retention_limit_pct` (or `not_applied`) and `retention_release_schedule`
  (`[{"month_after_completion", "pct"}]` summing to 100) from the contract.

## Workflow

1. Read the budget, programme and contract; build the Facts above.
2. Run `scripts/build_employer_capex_cashflow.py --config-json <capex.json> --out Employer_CapEx_Drawdown.xlsx`.
3. Check `total_approved_capex`, `monthly_drawdowns`, `retention_held_at_completion`, `flags`
   (`ADVANCE_NOT_FULLY_RECOVERED_BY_COMPLETION` is reported, never swept into a balancing month), `provenance` and
   `formula_verification.status`.

## Round-4 behaviours (conflicts as facts, findings before questions)

- `programme_phases` [{months, source}] are checked against `construction_months`, and `stated_base_capex` against the packages; a difference is a DOCUMENT_CONFLICT with both readings.
- **Findings before questions, provisional result:** every flag the cited figures already show is computed first and returned in `findings_so_far` with the question; where possible the envelope also carries a `provisional` result (pending items left blank, never filled) and a `confirmation_table` (every pending item with its cited options; rounding and other PRESENTATION items are deferred until the rest is settled).
- **One fact stated twice:** any record value may be `{"statements": [{value, source}, ...], "ruling": {...}}`; agreeing statements are accepted with every citation, differing ones are a `DOCUMENT_CONFLICT` decided only by the Engineer.
- **Engineer sources:** record the request text under `task_request`; an engineer source whose question or answer is that text (or whose question is the answer) is refused and the fact is asked again.

