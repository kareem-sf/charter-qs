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

Audits the Consultant's recommended contract award against the Employer's approved CapEx budget, competition policy, bond coverage, and unbalanced-bid protections before issuing a Letter of Acceptance.

## Workflow

1. Pass the confirmed package budget, recommended award sum, compliant bidder count, bond percentage, and PQS front-loading flags. Override the policy thresholds with `min_compliant_bidders` (default 3) and `min_performance_security_pct` (default 10) when the Employer's procurement rules differ; the thresholds used are echoed in `thresholds_applied`. Defaults are listed in `assumptions_flagged` until the Engineer cites the policy. Pass `lowest_compliant_bid_amount` from the tender evaluation report so a recommendation above the lowest compliant corrected bid is flagged `NOT_LOWEST_COMPLIANT_BID`.
2. Run `scripts/verify_award_recommendation.py --config-json <award_gate.json>`.
