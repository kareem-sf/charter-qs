---
name: cost-plan-nrm
description: RICS NRM1 elemental cost plan and GIFA cost-per-square-meter benchmark builder for concept and early design stages (RIBA Stages 2 to 4). Use when estimating preliminary building cost per square meter of gross internal floor area, preparing an order-of-cost elemental breakdown (substructure, superstructure, finishes, services), or setting design cost limits. إعداد خطة التكاليف العنصرية وتقدير التكلفة المبدئية للمشروع في مراحل التصميم، مع حساب تكلفة المتر المربع وسعر المتر المسطح وفق المساحة الإجمالية وتوزيع الميزانية الاسترشادية على العناصر الإنشائية والمعمارية.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Antigravity, Claude Code/Cowork/Web, ChatGPT/Codex, Gemini CLI/Web, Cursor, Windsurf, Copilot, and OpenCode (Python 3.11+; Web Sandbox fallback via web/charterqs_web_kernel.py).
metadata:
  author: Kareem Safwat
  version: 0.0.1
  domain: quantity-surveying
  role: consultant
---

# RICS NRM1 & Universal Elemental Cost Plan Builder (خطة التكاليف العنصرية وتكلفة المتر المربع)

Builds a formula-verified `Elemental_Cost_Plan.xlsx` with exact `Decimal`-text cascading percentage formulas (Groups `9..14`) and `Cost / m2 GIFA` (or custom functional unit) intensity benchmarks.

## Harness Path & Runner Resolution

- Resolve `<SKILL_DIR>` to the directory containing this `SKILL.md` (never assume the current working directory is `<SKILL_DIR>`).
- Resolve `<WORK_DIR>` to the user's active project/tender workspace and keep transient probes, schemas, and `.tender/tender_graph.db` inside `<WORK_DIR>/.tender/`.
- Resolve `<PY>` to `uv run --no-project python` when `uv` is on `PATH`, otherwise `python3` (or `python` on Windows). In air-gapped Web Code Interpreters without the full repo, run `python3 charterqs.pyz` or `python3 web/charterqs_web_kernel.py`.
- Respond in the Engineer's native language (wrapping Arabic or mixed Arabic/English output in `<div dir="auto">` with Arabic-leading lines). Ask **one EITL question per turn** using the harness question tool when available or plain `A / B / C` options.

## Steps

Read `references/nrm1-elements.md`:

1. **EITL Checkpoints - Functional Area, Elemental Rates & Add-On Percentages:**
   Confirm `gifa_m2` (`> 0`), elemental items (each carrying explicit `code`, `name`, `unit`, `quantity`, `unit_rate`), `preliminaries_pct` (Group 9), `ohp_pct` (Group 10), optional `project_fees_pct` (Group 11), optional `other_dev_costs_pct` (Group 12), `risk_contingency_pct` (Group 13), and optional `inflation_pct` (Group 14).

2. **Build & Verify Workbook (`build_elemental_cost_plan.py`):**
   Save `<WORK_DIR>/.tender/nrm_cost_plan.json`:
   ```json
   {
     "currency": "GBP",
     "measurement_standard": "RICS NRM1",
     "functional_unit_label": "m2 GIFA",
     "gifa_m2": "4500",
     "preliminaries_pct": "10.0",
     "ohp_pct": "5.0",
     "project_fees_pct": "0",
     "risk_contingency_pct": "5.0",
     "inflation_pct": "0",
     "elements": [
       { "code": "1.1", "name": "Substructure Foundations & Basement", "unit": "m2", "quantity": "1500", "unit_rate": "420.00" },
       { "code": "2.1", "name": "Superstructure Frame & Upper Floors", "unit": "m2", "quantity": "4500", "unit_rate": "510.00" },
       { "code": "5.1", "name": "MEP Building Services", "unit": "m2", "quantity": "4500", "unit_rate": "680.00" }
     ]
   }
   ```
   Execute:
   ```bash
   <PY> "<SKILL_DIR>/scripts/build_elemental_cost_plan.py" --config-json "<WORK_DIR>/.tender/nrm_cost_plan.json" --out "<WORK_DIR>/Elemental_Cost_Plan.xlsx"
   ```

## Gotchas

- `build_elemental_cost_plan.py` exits `3` if `gifa_m2 <= 0`, if any element omits `unit` (unless `default_unit` is explicitly set in config), or if any quantity, rate, or percentage is negative.
