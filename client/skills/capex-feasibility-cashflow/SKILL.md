---
name: capex-feasibility-cashflow
description: Employer and real-estate developer total Development CapEx capital budget and monthly capital funding drawdown S-curve builder. Use when forecasting monthly cash outflows, treasury funding schedules, advance payment recovery, retention holdback and release timings, and owner development contingency reserves. إعداد ميزانية المالك والميزانية الرأسمالية للمشروع العقاري وجدول التمويل والسحب الشهري للمطور. تنمذج التدفقات النقدية واسترداد الدفعة المقدمة وحجز وإفراج ضمان الأعمال وحساب احتياطي الطوارئ.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Antigravity, Claude Code/Cowork/Web, ChatGPT/Codex, Gemini CLI/Web, Cursor, Windsurf, Copilot, and OpenCode (Python 3.11+; Web Sandbox fallback via web/charterqs_web_kernel.py).
metadata:
  author: Kareem Safwat
  version: 0.0.1
  domain: quantity-surveying
  role: client
---

# Employer CapEx Budget & Funding Drawdown Builder (ميزانية المالك وخطة التمويل والسحب الشهري)

Builds a 2-sheet formula-verified `Employer_CapEx_Drawdown.xlsx` (`Employer_CapEx_Summary` and `Monthly_Drawdown_Schedule`) modeling construction and soft-cost packages, Owner contingency, advance payment amortization, retention holdback/caps, and Taking-Over / DLP retention releases reconciled to the exact minor currency unit.

## Harness Path & Runner Resolution

- Resolve `<SKILL_DIR>` to the directory containing this `SKILL.md` (never assume the current working directory is `<SKILL_DIR>`).
- Resolve `<WORK_DIR>` to the user's active project/tender workspace and keep transient probes, schemas, and `.tender/tender_graph.db` inside `<WORK_DIR>/.tender/`.
- Resolve `<PY>` to `uv run --no-project python` when `uv` is on `PATH`, otherwise `python3` (or `python` on Windows). In air-gapped Web Code Interpreters without the full repo, run `python3 charterqs.pyz` or `python3 web/charterqs_web_kernel.py`.
- Respond in the Engineer's native language (wrapping Arabic or mixed Arabic/English output in `<div dir="auto">` with Arabic-leading lines). Ask **one EITL question per turn** using the harness question tool when available or plain `A / B / C` options.

## Steps

1. **EITL Checkpoints - Schedule, Payment Terms, Contingency & CapEx Packages:**
   Confirm `construction_months`, `advance_payment_pct`, `retention_pct` (plus optional `retention_cap_pct`, `dlp_months`, `toc_retention_release_pct`, `payment_lag_months`), `employer_contingency_pct`, and `capex_packages` (`subject_to_advance_retention: false` optional for land/permits/consultancy fees).

2. **Build & Verify CapEx Drawdown Workbook (`build_employer_capex_cashflow.py`):**
   Save `<WORK_DIR>/.tender/capex.json`:
   ```json
   {
     "currency": "AED",
     "construction_months": 18,
     "advance_payment_pct": "10.0",
     "retention_pct": "10.0",
     "retention_cap_pct": "5.0",
     "dlp_months": 12,
     "toc_retention_release_pct": "50.0",
     "employer_contingency_pct": "5.0",
     "capex_packages": [
       { "code": "CAP-01", "name": "Main Works Construction Package", "amount": "45000000.00", "subject_to_advance_retention": true },
       { "code": "CAP-02", "name": "MEP & Specialist Systems", "amount": "18500000.00", "subject_to_advance_retention": true }
     ]
   }
   ```
   Execute:
   ```bash
   <PY> "<SKILL_DIR>/scripts/build_employer_capex_cashflow.py" --config-json "<WORK_DIR>/.tender/capex.json" --out "<WORK_DIR>/Employer_CapEx_Drawdown.xlsx"
   ```

## Gotchas

- `sum(Monthly_Drawdown_Schedule!ColB)` reconciles 100% identically to `total_approved_capex` (`0.00` / `0.000` / `0` drift across 2-dp, 3-dp, and 0-dp ISO-4217 currencies). Negative package amounts or percentages outside `0..100` exit `3`.
