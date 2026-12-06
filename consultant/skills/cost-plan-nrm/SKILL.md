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

Builds live-formula Elemental Cost Plans organized per `references/nrm1-elements.md` with exact `Cost / m2 GIFA` benchmarks,
NRM1 group subtotals, and an add-on cascade that follows the cost plan's own sequence.

## Constitutional Gate

- Confirm `gifa_m2` (record any ft2 conversion), every element amount or quantity and rate, and every add-on percent with
  its base, citing `[File - Page/Row]` or the Engineer's confirmation. Ask one A / B / C question at a time.
- Never assume the add-on order. Use `markups` with explicit `base` lists (`WORKS` plus earlier add-on codes). The legacy
  `preliminaries_pct`, `ohp_pct`, `risk_contingency_pct` trio is only a shorthand for prelims, then OH&P, then risk.
- Map every element to an NRM1 group (code prefix or `nrm1_group`). Set `require_nrm1_group_codes: true` for benchmarking so
  unmapped elements stop the run (exit `3`).
- Set `markup_rounding_decimals` (0, 1 or 2) when the source plan rounds add-ons to whole currency units.

## Workflow

1. Read the cost plan or design information; move consultant "abnormals" into their NRM1 groups per the reference notes.
2. Run `scripts/build_elemental_cost_plan.py --config-json <nrm.json> --out Elemental_Cost_Plan.xlsx`.
3. Check `nrm1_group_totals`, `unmapped_element_codes == []`, each `markups[].amount`, `total_cost_limit`,
   `cost_per_m2_gifa`, and `formula_verification.status == "ok"`.
