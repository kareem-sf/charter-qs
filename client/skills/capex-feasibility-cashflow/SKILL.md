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

## Workflow

1. Confirm `construction_months`, `advance_payment_pct`, `retention_pct`, `employer_contingency_pct`, and `capex_packages` via EITL.
2. Run `scripts/build_employer_capex_cashflow.py --config-json <capex.json> --out Employer_CapEx_Drawdown.xlsx`.
