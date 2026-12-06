---
name: award-governance-gate
description: "Employer Board and Tender Committee contract award governance auditor before signing or issuing a Letter of Acceptance (LOA). Checks consultant award recommendation sum against approved CapEx budget headroom, minimum compliant bidder competition rules, performance security bond adequacy, and front-loading safeguards. حوكمة الترسية ومراجعة توصية الترسية أمام مجلس الإدارة ولجنة المناقصات قبل إصدار خطاب الترسية والإسناد، مع مقارنة قيمة الترسية بالميزانية المعتمدة وفحص عدد المتنافسين وتغطية ضمان حسن التنفيذ وضوابط التحميل الأمامي."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Employer Board Award Governance Gate (حوكمة الترسية واعتماد لجنة المناقصات)

Audits the Consultant's recommended contract award against the Employer's approved CapEx budget, competition policy, bond
coverage, and unbalanced-bid protections before issuing a Letter of Acceptance.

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

- `approved_package_budget`, `recommended_award_amount`, `compliant_bidders_count`, `performance_security_pct` (from the
  Tender Evaluation Report and the bid security / Contract Data).
- `min_compliant_bidders` and `min_performance_security_pct`: the Employer's own procurement policy, statute or board
  resolution. There is no built-in policy; without them the gate stops and asks.
- `front_loading_flagged` and `unbalanced_items_count` from the PQS evaluation; `lowest_compliant_bid_amount` (or
  `not_applied`) so a recommendation above the lowest compliant corrected bid is flagged `NOT_LOWEST_COMPLIANT_BID`.

## Workflow

1. Read the evaluation report and the Employer's policy; build the Facts above.
2. Run `scripts/verify_award_recommendation.py --config-json <award_gate.json>`; on exit `3` ask the `ask_now` question.
3. Report `governance_decision`, `governance_conditions`, `budget_variance_amount`, `thresholds_applied` and `provenance`.
