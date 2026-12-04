---
name: cost-plan-nrm
description: RICS NRM1 elemental cost plan and GIFA cost-per-square-meter benchmark builder for PQS and Cost Consultants. Use when preparing pre-tender elemental cost estimates, calculating cost per m2 GIFA, or establishing employer cost limits.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# RICS NRM1 Elemental Cost Plan Builder

Builds live-formula Elemental Cost Plans organized per `references/nrm1-elements.md` with exact `Cost / m2 GIFA` benchmarks.

## Workflow

1. Confirm `gifa_m2`, elemental quantities/rates, `preliminaries_pct`, `ohp_pct`, and `risk_contingency_pct` with the Consultant via EITL.
2. Run `scripts/build_elemental_cost_plan.py --config-json <nrm.json> --out Elemental_Cost_Plan.xlsx`.
