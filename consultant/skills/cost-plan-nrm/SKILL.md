---
name: cost-plan-nrm
description: "RICS NRM1 elemental cost plan and GIFA cost-per-square-meter benchmark builder for concept and early design stages (RIBA Stages 2 to 4). Use when estimating preliminary building cost per square meter of gross internal floor area, preparing an order-of-cost elemental breakdown (substructure, superstructure, finishes, services), or setting design cost limits. إعداد خطة التكاليف العنصرية وتقدير التكلفة المبدئية للمشروع في مراحل التصميم، مع حساب تكلفة المتر المربع وسعر المتر المسطح وفق المساحة الإجمالية وتوزيع الميزانية الاسترشادية على العناصر الإنشائية والمعمارية."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# RICS NRM1 Elemental Cost Plan Builder (خطة التكاليف العنصرية وتكلفة المتر المربع)

Builds live-formula Elemental Cost Plans organized per `references/nrm1-elements.md` with exact `Cost / m2 GIFA` benchmarks.

## Workflow

1. Confirm `gifa_m2`, elemental quantities/rates, `preliminaries_pct`, `ohp_pct`, and `risk_contingency_pct` with the Consultant via EITL.
2. Run `scripts/build_elemental_cost_plan.py --config-json <nrm.json> --out Elemental_Cost_Plan.xlsx`.
