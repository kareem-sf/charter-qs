---
name: award-governance-gate
description: Employer and Tender Committee contract award governance auditor checking recommended award sums against approved CapEx budgets, competition thresholds, performance security, and front-loading safeguards.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Employer Board Award Governance Gate

Audits the Consultant's recommended contract award against the Employer's approved CapEx budget, competition policy, bond coverage, and unbalanced-bid protections before issuing a Letter of Acceptance.

## Workflow

1. Pass the confirmed package budget, recommended award sum, compliant bidder count, bond percentage, and PQS front-loading flags. Override the policy thresholds with `min_compliant_bidders` (default 3) and `min_performance_security_pct` (default 10) when the Employer's procurement rules differ; the thresholds used are echoed in `thresholds_applied`.
2. Run `scripts/verify_award_recommendation.py --config-json <award_gate.json>`.
