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

Models total Development CapEx and month-by-month Employer funding drawdowns across construction, advance recovery, retention holdback/release, and contingency reserves.

## Constitutional Gate (EITL)

- Confirm `construction_months`, `advance_payment_pct`, `retention_pct`, `employer_contingency_pct` and `capex_packages`
  from the contract or the Employer, citing `[File - Page/Row]`.
- Prefer `monthly_progress_pct` (one percentage per month, summing to exactly 100) from the contractor's programme or
  cash-flow forecast, with `progress_profile_source`. Without it a generic logistic curve is used and reported in
  `assumptions_flagged`; never present that curve as the programme.
- Optional contract facts: `retention_limit_pct` (of base CapEx) and `retention_release_schedule`
  (for example 50% one month after completion and 50% after the defects period). Every default the engine applies is
  listed in `assumptions_flagged` so it can be confirmed one A / B / C question at a time.

## Workflow

1. Gather the facts above; exit code `3` means a required fact is missing or invalid.
2. Run `scripts/build_employer_capex_cashflow.py --config-json <capex.json> --out Employer_CapEx_Drawdown.xlsx`.
3. Check `total_approved_capex`, `monthly_drawdowns`, `retention_held_at_completion`, `assumptions_flagged` and
   `formula_verification.status == "ok"`; the drawdowns always sum to the approved CapEx.
