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

Builds live-formula Elemental Cost Plans organized per `references/nrm1-elements.md` with exact `Cost / m2 GIFA` figures,
NRM1 group subtotals, and an add-on cascade that follows the cost plan's own sequence.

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

- `rounding.*`, `gifa_m2` (record any ft2 conversion), `markup_rounding_decimals` (as the source plan rounds its add-ons).
- `elements`, each cited, with an amount or quantity and rate, and an `nrm1_group`. If some elements carry no group, the
  engine asks for `element_code_scheme` (`nrm1` codes or a `house` scheme) and then for each unmapped group.
- `markups`, each cited, in the plan's own order with an explicit `base` list (`WORKS` plus earlier add-on codes). There is
  no built-in preliminaries / OH&P / risk trio and no benchmark rate.

## Workflow

1. Read the cost plan or design information; move consultant "abnormals" into their NRM1 groups per the reference notes.
2. Run `scripts/build_elemental_cost_plan.py --config-json <nrm.json> --out Elemental_Cost_Plan.xlsx`.
3. Check `nrm1_group_totals`, each `markups[].amount`, `total_cost_limit`, `cost_per_m2_gifa` (exact, not display-rounded),
   `provenance` and `formula_verification.status`.
