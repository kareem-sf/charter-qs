---
name: change-control-board
description: "Employer change control board and delegation-of-authority governance for change orders after contract award. Tracks contingency drawdown, revised contract sum and cumulative contract growth against statutory or policy caps, tests each change order approval against the delegated authority matrix and escalation rules, and flags split change orders and pending exposure. Use when an owner must approve, escalate or audit change orders. لجنة التحكم في التغييرات لدى المالك وصلاحيات اعتماد الأوامر التغييرية وتتبع السحب من احتياطي الطوارئ ونسبة الزيادة التراكمية في قيمة العقد وكشف تجزئة الأوامر التغييرية."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Employer Change Control Board (لجنة التحكم في التغييرات وصلاحيات الاعتماد)

Applies the employer's own change-order policy to the change register and shows who must approve each change, how much
contingency remains and how close the contract is to its growth cap. Read `references/change-governance.md` first.

## Constitutional Gate (EITL)

- `delegated_authority` roles and limits, `escalation_rules`, `contingency` and `cumulative_growth_limit_pct` come from the
  employer's cited policy, statute or board resolution. A "generally" figure must be confirmed for the project.
- Each change request needs `status` (`APPROVED`, `PENDING`, `REJECTED`, `WITHDRAWN`) and a PQS-valued amount for approved or
  pending items. Record `approved_by_role`, `scope_ref` and `time_impact_days` when the documents give them.
- Missing or duplicated facts stop the run with exit `3`. Ask one A / B / C question at a time.

## Workflow

1. Build the change register in decision order from the change-order log or pay applications.
2. Run `scripts/run_change_control_board.py --config-json <ccb.json> --out Change_Control_Register.xlsx`.
3. Review `required_authority`, `contingency_remaining`, `contract_growth_pct`, `growth_limit_headroom` and `flags`
   (`AUTHORITY_EXCEEDED`, `APPROVER_NOT_RECORDED`, `POSSIBLE_SPLIT_CHANGE`, `CONTINGENCY_EXHAUSTED`,
   `PENDING_EXCEEDS_CONTINGENCY`, `CUMULATIVE_GROWTH_LIMIT_BREACH`, `QUOTE_ABOVE_VALUATION`), then
   `formula_reconciliation.status == "ok"`.
4. Ask the PQS to value disputed changes (Consultant pack, `variation-and-final-account`) before approval.

## Output Workbook

`Summary`, `Change_Register` (running approved total and contingency balance), `Delegated_Authority`, `Flags`.
