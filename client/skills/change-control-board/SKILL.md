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

- `rounding.*`, `contract.original_contract_sum`, `contingency.basis` (`amount`, `pct_of_original_contract_sum` or
  `not_applied`) with `contingency.value`, and `cumulative_growth_limit_pct` (or `not_applied`), from the employer's cited
  policy, statute or board resolution. A "generally" figure in a policy is not a project Fact until confirmed.
- `delegated_authority` (each role cited, with `max_single_change` or `unlimited: true`) and `escalation_rules` (an empty
  list is a valid, cited answer). The growth cap is tested on the unrounded percentage.
- Each change request is cited and needs `status` (`APPROVED`, `PENDING`, `REJECTED`, `WITHDRAWN`), a PQS-valued amount for
  approved or pending items, and `time_impact_days` when a `changes_completion_date` escalation rule exists.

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
