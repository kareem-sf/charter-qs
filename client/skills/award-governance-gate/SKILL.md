---
name: award-governance-gate
description: Employer Board and Tender Committee contract award governance auditor before signing or issuing a Letter of Acceptance (LOA). Checks consultant award recommendation sum against approved CapEx budget headroom, minimum compliant bidder competition rules, performance security bond adequacy, and front-loading safeguards. حوكمة الترسية ومراجعة توصية الترسية أمام مجلس الإدارة ولجنة المناقصات قبل إصدار خطاب الترسية والإسناد، مع مقارنة قيمة الترسية بالميزانية المعتمدة وفحص عدد المتنافسين وتغطية ضمان حسن التنفيذ وضوابط التحميل الأمامي.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Antigravity, Claude Code/Cowork/Web, ChatGPT/Codex, Gemini CLI/Web, Cursor, Windsurf, Copilot, and OpenCode (Python 3.11+; Web Sandbox fallback via web/charterqs_web_kernel.py).
metadata:
  author: Kareem Safwat
  version: 0.0.1
  domain: quantity-surveying
  role: client
---

# Employer Board Award Governance Gate (حوكمة الترسية واعتماد لجنة المناقصات)

Runs a 100%-stdlib deterministic Board Governance check comparing the PQS recommended award sum against approved CapEx budget headroom, compliant bidder competition rules, performance bond thresholds, bid completeness, and unbalanced/front-loading safeguards under any contract standard (`FIDIC 14.2`, `NEC4`, `JCT`, `AIA`, `World Bank/EBRD`, or national procurement law).

## Harness Path & Runner Resolution

- Resolve `<SKILL_DIR>` to the directory containing this `SKILL.md` (never assume the current working directory is `<SKILL_DIR>`).
- Resolve `<WORK_DIR>` to the user's active project/tender workspace and keep transient probes, schemas, and `.tender/tender_graph.db` inside `<WORK_DIR>/.tender/`.
- Resolve `<PY>` to `uv run --no-project python` when `uv` is on `PATH`, otherwise `python3` (or `python` on Windows). In air-gapped Web Code Interpreters without the full repo, run `python3 charterqs.pyz` or `python3 web/charterqs_web_kernel.py`.
- Respond in the Engineer's native language (wrapping Arabic or mixed Arabic/English output in `<div dir="auto">` with Arabic-leading lines). Ask **one EITL question per turn** using the harness question tool when available or plain `A / B / C` options.

## Steps

1. **EITL Verification of Award & Policy Inputs:**
   Confirm `approved_package_budget`, `recommended_award_amount`, `compliant_bidders_count` (exact integer), `performance_security_pct`, `priced_completeness` (from `tender-evaluation-report`), `front_loading_flagged`, `unbalanced_items_count`, and Employer policy overrides (`min_compliant_bidders` default `3`, `min_performance_security_pct` default `"10"`, `unbalanced_clause_ref` default `"FIDIC 14.2"`).

2. **Execute Governance Gate (`verify_award_recommendation.py`):**
   Save `<WORK_DIR>/.tender/award_gate.json`:
   ```json
   {
     "currency": "SAR",
     "approved_package_budget": "25000000.00",
     "recommended_award_amount": "24150000.00",
     "compliant_bidders_count": 4,
     "performance_security_pct": "10",
     "min_compliant_bidders": 3,
     "min_performance_security_pct": "10",
     "priced_completeness": "COMPLETE",
     "front_loading_flagged": false,
     "unbalanced_items_count": 0,
     "unbalanced_clause_ref": "FIDIC Sub-Clause 14.2"
   }
   ```
   Execute:
   ```bash
   <PY> "<SKILL_DIR>/scripts/verify_award_recommendation.py" --config-json "<WORK_DIR>/.tender/award_gate.json"
   ```

## Governance Verdicts & Fail-Closed Rules

- `APPROVED_UNCONDITIONAL`: Within budget, complete bid, and satisfies all competition, security, and balance thresholds.
- `CONDITIONAL_BOARD_APPROVAL`: Within budget and complete, but requires Board waiver or additional security (`governance_conditions`).
- `REQUIRES_BUDGET_VIREMENT_OR_VE`: Recommended award exceeds `approved_package_budget` (even by `0.01`).
- `REJECTED_INCOMPLETE_TENDER`: `priced_completeness != "COMPLETE"` or `unpriced_items_count > 0`.
- Missing, non-integer, or negative `compliant_bidders_count`, non-positive budget/award, or invalid percentages exit `3`.
