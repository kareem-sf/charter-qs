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
- Bands and rules are rule-type records: cite the policy clause or add a `quote` of its words. A locator that only points at
  a log row or a printed figure is refused (a rule inferred from printed figures is not a document fact).
- Ceilings ("X or less shall be approved by ...") use `max_single_change` only. Value bands ("between 15,000 and 50,000")
  add `min_single_change`; record `min_inclusive` / `max_inclusive` from the words ("or less", "not less than" = true;
  "below", "exceeding", "in excess of" = false). A change in a GAP between bands or in an OVERLAP held by different roles
  is a DOCUMENT_CONFLICT question showing the cited bands; a change exactly on an edge whose inclusiveness is unstated is
  asked. Record the ruling on the change as `required_authority_ruling` (a Fact) and re-run. Never pick a band yourself.
- Escalation conditions: `cumulative_exceeds_contingency`, `changes_completion_date`, `material_scope_change`,
  `out_of_project_scope` (with a `role`, or `action: "separately_procured"` when the policy says such work is bid
  separately). Scope conditions need a cited `scope_classification` (`within_scope`, `material_scope_change`,
  `out_of_project_scope`) on every approved or pending change.
- `near_limit_band_pct` (a sourced percentage, or `not_applied`): approvals within it below the approver's limit are
  flagged `APPROVED_JUST_UNDER_LIMIT`; two or more sharing `scope_ref` or `approved_on` are `POSSIBLE_SPLIT_CHANGE_NEAR_LIMIT`.
  Policies that forbid splitting rarely give a figure, so cite one or record the Engineer's.
- Each change request is cited and needs `status` (`APPROVED`, `PENDING`, `REJECTED`, `WITHDRAWN`), a PQS-valued amount for
  approved or pending items, and `time_impact_days` when a `changes_completion_date` escalation rule exists.

## Workflow

1. Build the change register in decision order from the change-order log or pay applications.
2. Run `scripts/run_change_control_board.py --config-json <ccb.json> --out Change_Control_Register.xlsx`.
3. Review `required_authority`, `contingency_remaining`, `contract_growth_pct`, `growth_limit_headroom` and `flags`
   (`AUTHORITY_EXCEEDED`, `APPROVED_OUTSIDE_OWN_BAND`, `APPROVER_NOT_RECORDED`, `POSSIBLE_SPLIT_CHANGE`,
   `APPROVED_JUST_UNDER_LIMIT`, `OUT_OF_PROJECT_SCOPE_APPROVED_AS_CHANGE`, `OUT_OF_PROJECT_SCOPE_CHANGE`, `CONTINGENCY_EXHAUSTED`,
   `PENDING_EXCEEDS_CONTINGENCY`, `CUMULATIVE_GROWTH_LIMIT_BREACH`, `QUOTE_ABOVE_VALUATION`), then
   `formula_reconciliation.status == "ok"`.
4. Ask the PQS to value disputed changes (Consultant pack, `variation-and-final-account`) before approval.

## Output Workbook

`Summary`, `Change_Register` (running approved total and contingency balance), `Delegated_Authority`, `Flags`.

## Round-4 behaviours (conflicts as facts, findings before questions)

- Band gaps, overlaps and unstated edges are asked (DECISIVE) for every valued change whatever its status, with or without a recorded approver, before threshold and rounding questions. Changes sharing a `scope_ref` (or approval date) whose values each need a lower authority than their total are flagged `POSSIBLE_SPLIT_CHANGE` from the cited bands alone; no approver is needed.
- **Findings before questions, provisional result:** every flag the cited figures already show is computed first and returned in `findings_so_far` with the question; where possible the envelope also carries a `provisional` result (pending items left blank, never filled) and a `confirmation_table` (every pending item with its cited options; rounding and other PRESENTATION items are deferred until the rest is settled).
- **One fact stated twice:** any record value may be `{"statements": [{value, source}, ...], "ruling": {...}}`; agreeing statements are accepted with every citation, differing ones are a `DOCUMENT_CONFLICT` decided only by the Engineer.
- **Engineer sources:** record the request text under `task_request`; an engineer source whose question or answer is that text (or whose question is the answer) is refused and the fact is asked again.
- **Rulings are tied to what they decided:** an Engineer ruling on a document conflict records `decided` (the statement values, the readings shown, the previous-certificate figure or the change value); if the documents change, the ruling is not applied (`RULING_NOT_APPLIED`) and the conflict is asked again. Spreadsheet floats are read at 15 significant digits.
