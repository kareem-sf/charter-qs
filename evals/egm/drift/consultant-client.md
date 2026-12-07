## consultant/skills/consultant-router/SKILL.md

- [Major] SKILL.md:27-28 says every routed skill "has no built-in policy, rounding, threshold or curve". The engines contradict this. Line rounding is applied with no `rounding.line_amounts` Fact in `consultant/skills/cost-plan-nrm/scripts/build_elemental_cost_plan.py:147,150` and in `consultant/skills/variation-and-final-account/scripts/build_final_account.py:106,115,125,271,277`. The tender evaluator has a built-in "rate derived from amount" correction rule at `consultant/skills/tender-evaluation-report/scripts/evaluate_contractor_tenders.py:420-423`. The IPC engine hardcodes the exclusion of materials on site from the advance-recovery base at `consultant/skills/interim-valuation-certifier/scripts/certify_interim_payment.py:555`.
- [Major] SKILL.md:28-29 describes the loop as "ask the single `ask_now` … record the answer as an engineer Fact, and re-run". This leaves out what every engine envelope now carries: `findings_so_far`, `provisional` and a one-turn `confirmation_table` (`_shared/qs_eitl.py:300-331`, CLAUDE.md §0). That envelope also tells the agent to record answers "under engineer_rulings[field]" (`_shared/qs_eitl.py:290-293`). No Consultant engine reads `engineer_rulings`: `FactBook.get` resolves only the fact's own path (`_shared/qs_eitl.py:109-126,164`), and grep finds no reader in any `consultant/skills/*/scripts/*.py`. An agent that follows the envelope is asked the same question again, which contradicts CLAUDE.md §0 "Remember the Engineer".
- [Major] The shared gate that enforces CLAUDE.md §2 ("a locator that only names a page, row, line or total is refused") is a keyword regex in `scripts/qs_rule_facts.py:61-67,96-97`, vendored into every engine. Any locator containing "letter", "note(s)", "specification", "minute", "rule" or "policy" passes. Verified: `"Letter of Tender, page 3, total"`, `"Specification p.12 row 4"` and `"BOQ Notes sheet, row 14 total"` are all accepted as rule citations. This is a hardcoded text heuristic in place of the agent's reading (§0), and it lets page and total locators through (§2).

## consultant/skills/consultant-router/references/pqs-governance.md

- [Major] Rule 1, "Never leak Pre-Tender Estimate (PTE) rates … inside issued unpriced tender BOQs", is absolute. The auditor instead treats bound rates as an Engineer decision with no default (`consultant/skills/pte-and-boq-auditor/scripts/audit_unpriced_boq_and_pte.py:151-160`), and CLAUDE.md §4 keeps rates in percentage-rate BoQs. The reference contradicts the engine's design.
- [Nit] Rule 2, "Always check … front-loading before recommending contract award": the evaluator accepts a sourced `not_applied` for the front-loading test (`consultant/skills/tender-evaluation-report/scripts/evaluate_contractor_tenders.py:215-223,551-560`), so "always" is not enforced anywhere.

## consultant/skills/cost-plan-nrm/SKILL.md

- [Major][STRICT §2] `markup_rounding_decimals` is read with plain `fb.get` (`scripts/build_elemental_cost_plan.py:54-56`), not `get_rule`, so a page or total locator is accepted for a rounding rule. SKILL.md:30 invites taking it "as the source plan rounds its add-ons". That is exactly the rule inferred from printed figures that §2 forbids.
- [Major][STRICT §2] Each element line and each stated amount is quantised to the currency unit (`scripts/build_elemental_cost_plan.py:147` `m.q(eq * er)`, `:150` `m.q(amount)`). The `rounding.line_amounts` stage is never read, although `scripts/qs_rule_facts.py:28-31,49-59` defines it as a rule-type Fact. Required Facts (SKILL.md:30) does not list it, so the line-rounding stage is a hardcoded choice.
- [Major][§0] `stop_with(fb, findings)` is called without `provisional` (`scripts/build_elemental_cost_plan.py:101`), although SKILL.md:46 promises one "where possible". A missing PRESENTATION fact (rounding mode, `markup_rounding_decimals`) stops the whole plan, even though group totals and the exact cost per m2 are computable.
- [Major][§0] After `stop_with`, record gaps are raised one at a time with no findings attached: unmapped groups (`:119-123`), element amount (`:143-145`), markup pct/base (`:179-187`). Findings already established by the `stated_elements_total` and floor-area checks (`:83-100`) are dropped from the envelope, and only the first bad markup is asked.
- [Major][Missing] `stated_elements_total` is checked only when every element carries `amount` (`:84-85`). With any quantity × rate element the check silently does not run, although SKILL.md:45 says it "is checked against" the total. The `gifa_floor_areas_m2` check runs only against an m2 statement of `gifa_m2` (`:94-96`), not when GIFA is stated in ft2 only.
- [Major][Logic] Formulas are checked only with `recalculate_and_verify_xlsx` (`:220`). That function scans for error tokens (`_shared/qs_excel_engine.py:4085-4115`) and never checks values against the Decimal figures; there is no `reconcile_formulas`, unlike the IPC, final-account, CCB and ledger engines. Under `rounding.mode = half_even`, `Money.excel_round` writes the unrounded expression (`scripts/qs_contract_ledger.py:200-206`). The workbook's F-cells can then differ from the JSON totals while `formula_verification.status` (SKILL.md:41) still reads `ok`.
- [Nit] Shared drift: the `confirmation_table` tells the agent to record answers under `engineer_rulings[field]` (`scripts/qs_eitl.py:290-293`), which this engine never reads.

## consultant/skills/cost-plan-nrm/references/nrm1-elements.md

- [Major][Missing] The reference says "Group subtotals … reconcile to the stated works total, and record any one-unit rounding line explicitly" (:33-34). The engine has no input for stated group subtotals and no rounding-line element. The only printed-total check is `stated_elements_total` (`scripts/build_elemental_cost_plan.py:83-90`), and `NRM1_Group_Summary` is pure SUMIF (`:204-215`).
- [Nit] The table maps sub-elements as `group.element` (:5). An explicit `nrm1_group` must be exactly `"0"`..`"8"` (`:109-117`), so `"2.5"` is treated as unmapped and asked.

## consultant/skills/interim-valuation-certifier/SKILL.md

- [Blocker][Contradicts] SKILL.md:64 says "Never certify valued work on an unapproved change without the Engineer's explicit instruction". The engine still values variation items whose `change_order_id` is not APPROVED, or is missing from the register, and adds them to D2, line D and the amount due (`scripts/certify_interim_payment.py:442-446,485,500,579`) with only a flag. There is no Engineer-instruction Fact. Line C excludes the same change (`:408-411`), so line D includes work on a change that line C leaves out.
- [Major][STRICT §2] The advance-recovery base and the threshold test exclude materials on site by code (`:555` comment "advance itself, retention and MOS are excluded"; `:563-564`). This is an undocumented commercial rule, not read from the recovery clause; FIDIC 14.2 excludes only the advance and retention.
- [Major][STRICT §2] Retainable value always includes all measured and variation work (`:515`). Only `other_additions` carry a cited `retainable` flag (SKILL.md:44-45).
- [Major][STRICT §2] VAT is always rounded, with `m.q` (`:582`) and `ROUND` (`:703`), whatever the cited `rounding.percentage_amounts` stage says, although that stage's own question names VAT (`scripts/qs_rule_facts.py:56-58`).
- [Major][Logic] Engineer rulings on arithmetic conflicts are never applied to the figures. `arithmetic_conflict` only closes the question when a ruling exists (`scripts/qs_rule_facts.py:448-454`), and the line is always valued as `cumulative_qty × unit_rate` (`:71`). A ruling recorded as `arithmetic_rulings.<check>` (SKILL.md:74) that chooses the printed amount is silently overridden.
- [Major][§0] `read_facts` promises all questions "at once" (`:85`), but `dec()` raises immediately inside it for a non-numeric previous payment or previous-certificate figure (`:233,252`; `scripts/qs_contract_ledger.py:90-97`). Every other missing fact collected so far is discarded.
- [Major][§0] After the provisional stop (`:401-402`), record gaps raise with no findings and no provisional (`:415-417,429-440,525-528,559-562`), so the precheck findings (`:400`) disappear. The provisional result itself holds only per-line quantity × rate (`:378-395`): a missing PRESENTATION rounding fact withholds retention, advance and amount due entirely.
- [Nit][§0] `retention.basis` and `retention.limit.type` are asked even when `retention.rate_pct` is 0 (`:101-111`), which are needless questions.
- [Nit][Missing doc] `advance_payment.previous_additions_value` is required for `rate_on_each_certificate_after_threshold` (`:158-159`) but is not listed in SKILL.md:41-42.
- [Nit][Missing doc] These findings are not documented: `CHANGE_ORDER_LISTED_TWICE` (`:315`), `POSSIBLE_DUPLICATE_CHANGE_ORDER` (`:316-321`, a text heuristic on equal descriptions), `CHANGE_ORDER_SUMMARY_VS_REGISTER` (`:338`) and `APPLICATION_ARITHMETIC` (`:364`).
- [Nit][STRICT §2] The `NEGATIVE_CERTIFICATE` detail asserts "FIDIC 14.6 allows a negative or nil IPC" (`:584`) whatever form of contract is cited.
- [Nit] SKILL.md:79 says "Spreadsheet floats are read at 15 significant digits". That holds only for `qs_rule_facts._dec` (`scripts/qs_rule_facts.py:290-301`). The valuation path, `dec()` and `FactBook.get`, uses `Decimal(str(float))` (`_shared/qs_excel_engine.py:265-270`, `_shared/qs_eitl.py:99-106`); verified, `dec(0.1+0.2)` returns `0.30000000000000004`.
- [Nit] Shared drift: the `confirmation_table` tells the agent to record answers under `engineer_rulings[field]` (`scripts/qs_eitl.py:290-293`), which this engine never reads.

## consultant/skills/interim-valuation-certifier/references/ipc-rules-guide.md

- [Major][Contradicts] §2 says "basis: incremental … each increment rounded to the currency minor unit" (:29-31). The code rounds or carries according to the cited `rounding.percentage_amounts` stage (`scripts/certify_interim_payment.py:470-472,530-531`).
- [Major][Missing] §3 says `rate_on_each_certificate_after_threshold` recovers "rate x that certificate's value" and "needs `previously_recovered`" (:45-46). The code also requires `previous_additions_value` (`:158-159`), and it removes materials on site from both that certificate's value and the threshold test (`:555,563-564`). The guide states neither.
- [Major][Logic] §2 says to list `releases` as events and "only enter a release once the triggering certificate exists" (:39-40), so the list accumulates over time. The engine deducts every listed release from this certificate's retention (`:535-541`) and labels the total "Released this certificate" (`:669`). No field separates earlier releases from releases on this certificate. Under `incremental`, where `previous_retention_held` is already net of earlier releases (`:120-122`), an earlier release is deducted again.

## consultant/skills/pte-and-boq-auditor/SKILL.md

- [Major][Contradicts] `publication_ready_as_is` requires zero hidden sheets, hidden rows, rates, amounts and comments (`scripts/audit_unpriced_boq_and_pte.py:222-230`), whatever the Engineer recorded. A sheet the Engineer decided to `keep`, or rates kept for a percentage-rate BoQ (SKILL.md:31-33), leaves the re-audit `false` for good. Workflow step 4, "must be `true`" (SKILL.md:41), therefore cannot be reached in exactly the cases the doc protects. The counters are labelled `leaked_pte_*` regardless (`:91-101,238-239`).
- [Major][Missing] Hidden rows are audited (SKILL.md:14), but there is no decision Fact and no sanitize action for them. `hidden_rows_detected` alone blocks readiness (`:224`).
- [Major][§0] In sanitize mode, a missing decision raises through `fb.require_complete()` (`:161`) and the formula-dependants check raises `gap` (`:166-168`). Neither attaches the audit already computed (hidden sheets, leaked counts, duplicate codes, formula anomalies, `:89-115`), so `findings_so_far` is empty.
- [Nit] The boilerplate "Outputs carry … a `Provenance` sheet" (SKILL.md:26) is not true here: there is no `add_provenance_sheet` call, and decisions appear only in the JSON `provenance` (`:251`).
- [Nit][Missing doc] Two outputs are not documented: `format_warning` (`:255-256`; `.xls`/`.xlsm` are issued as `.xlsx` without macros) and `sanitized_formula_verification` (`:221,252`).
- [Nit] Shared drift: the `confirmation_table` tells the agent to record answers under `engineer_rulings[field]` (`scripts/qs_eitl.py:290-293`), which this engine never reads.

## consultant/skills/tender-evaluation-report/SKILL.md

- [Major][STRICT §2] `RATE_DERIVED_FROM_AMOUNT` (`scripts/evaluate_contractor_tenders.py:420-423`): when a bidder wrote only an amount, the engine derives the rate "whichever rule applies". This is a built-in correction rule, never read from the ITB, and it stops such a line from being reported as an unpriced item (`INCOMPLETE_UNPRICED_ITEMS`).
- [Major][STRICT §2] Words with no figure are applied as `"words_govern"` hardcoded (`:406`) and logged with `rule: "words_govern"` (`:410-412`), although no `words_figures_rule` Fact exists.
- [Major][§0] The second stop is a bare `raise NeedsEngineer(fb.missing)` (`:546-547`) after every bid has been evaluated. It carries no `findings_so_far` and no provisional ranking, so corrections and evaluations already computed are hidden (compare the first stop at `:252-253`). Record gaps at `:249-250,322-329,339-362,374-377` also raise without the discrepancy scan.
- [Major][Contradicts] The workbook shows a test that was not run as a pass. The Front-Loading Flag cell gets `FILL_BEST` when `front_loading_flagged` is `None` (`:688`), against SKILL.md:46, "reported as not tested, never as passed": the text reads NOT_TESTED but the colour reads pass.
- [Nit][Contradicts] Extension differences are judged twice with different tests: at the printed precision in the scan (`:114`) and with `m.q` money rounding in the correction (`:425`). A line caught only by the second test asks the DECISIVE `arithmetic_correction_rule` after every threshold and rounding question, against SKILL.md:64 "Before any threshold or rounding question".
- [Nit] `unbalanced_check_applied` reflects only the high-ratio limit (`:526`). With only `unbalanced_low_ratio_limit` cited, low items are tested but reported as not applied.
- [Nit][Missing doc] The input `pte_items[].max_amount` and the output `exceeds_stated_maximum` (`:337,530-533`) are not documented.
- [Nit] Shared drift: the `confirmation_table` tells the agent to record answers under `engineer_rulings[field]` (`scripts/qs_eitl.py:290-293`), which this engine never reads.

## consultant/skills/tender-evaluation-report/references/evaluation-rules.md

- [Major][Missing] The reference says the unit rate governs "unless there is an obvious misplacement of the decimal point in the rate, in which case the line total governs" (:5-7). `CORRECTION_RULES` has no such variant (`scripts/evaluate_contractor_tenders.py:53`), and under `unit_rate_governs` every discrepancy is corrected to rate × quantity (`:441-443`). The decimal-shift reading that `extension_check` already provides (`scripts/qs_rule_facts.py:418-419`) is not used.
- [Major][Contradicts] The reference says front-loading compares against the PTE share, "or … the median share of the other complete bidders when no PTE exists" (:31-32). The code chooses by `unbalanced_reference` instead (`:553-556`): with a complete PTE and `median_of_bidders`, it uses the bidders' median.
- [Nit][Missing] End-of-job items priced far below the reference (:33) have no test; only per-rate low ratios exist (`:510-511`).

## consultant/skills/variation-and-final-account/SKILL.md

- [Major][STRICT §2] `final_amount_basis` decides which figure governs, so it is an arithmetic-correction rule. It is read with `fb.get`, not `get_rule` (`scripts/build_final_account.py:54-57`), so a page or row locator is accepted. It is also asked every time, even with no remeasured items or no extension difference, which is a needless question under §0.
- [Major][STRICT §2] Line rounding is hardcoded. Every variation, remeasured line and daywork entry is rounded with `m.q` (`:106,115,125,271,277`), and no `rounding.line_amounts` stage Fact is read. Required Facts (SKILL.md:30) lists only `rounding.*`.
- [Major][Logic] Engineer arithmetic rulings close the conflict (`:165-169,180-183`) but are never used as values. `compute` values remeasured lines from `final_qty × rate` or the basis (`:271-285`) and variations from `qty × unit_rate` (`:106`). A ruling that the printed amount or a transposed quantity is correct leaves the Final Account unchanged.
- [Major][§0] Record gaps raised in `value_variation` and `compute` after the stop (`:91,101,119,251-253,264-265,295-300`) carry no findings. A negative Final Account Sum is a hard stop (`:323-325`) that discards every flag and the computed account. In the provisional path these `NeedsEngineer` are swallowed (`:232-233`), so `provisional` silently becomes `None`.
- [Nit][STRICT §2] Daywork percentage additions are bare per-entry values on the variation record (`:124`), not a cited Fact from the contract's daywork schedule (SKILL.md:35). `rate_adjustment_pct` is the same (`:112`).
- [Nit][Missing doc] These flags are not documented: `STAR_RATE_BUILD_UP_MISMATCH` (`:105`), `DAYWORK_SHEET_NOT_REFERENCED` (`:127`), `VARIATION_EXTENSION_ARITHMETIC` (`:184`), `VARIATION_SUMMARY_VS_REGISTER` (`:203`), `CONTRACTOR_FINAL_ACCOUNT_DIFFERS` (`:337`) and `OVERPAYMENT_RECOVERABLE` (`:339`).
- [Nit] SKILL.md:61 "Spreadsheet floats are read at 15 significant digits" does not hold for the `dec()` path used throughout `compute` (`:248-330`), which keeps binary noise.
- [Nit] Shared drift: the `confirmation_table` tells the agent to record answers under `engineer_rulings[field]` (`scripts/qs_eitl.py:290-293`), which this engine never reads.

## consultant/skills/variation-and-final-account/references/final-account-rules.md

- [Major][STRICT §2] "Each line is extended and rounded to the contract's minor unit, then summed" (:33) presents as fixed a convention that CLAUDE.md §2 and `scripts/qs_rule_facts.py:28-31` treat as a cited rule-type stage Fact. The engine applies it unconditionally (`scripts/build_final_account.py:106,115,271,277`).
- [Nit] "The engine flags each line with the implied quantity" (:34-35): the implied quantity appears only on `FINAL_EXTENSION_DIFFERS` (`:280-282`), not on `CONTRACT_EXTENSION_DIFFERS` (`:273`).
- [Nit] Dayworks are valued with "the percentage additions in the contract's daywork schedule" (:27), but the engine takes per-entry bare values (`:124`).

## client/skills/client-router/SKILL.md

- [Major][Missing] Route 2 is "Board Contract Award Audit & Contingency Gate" (SKILL.md:20), but the award gate has no contingency input or test (`client/skills/award-governance-gate/scripts/verify_award_recommendation.py:29-63,73-83`).
- [Major] SKILL.md:26-27 says no skill has a "built-in policy, rounding, threshold or curve". The engines contradict this:
  - The CapEx model assumes zero payment lag and pays the advance in "Month 0" (`client/skills/capex-feasibility-cashflow/scripts/build_employer_capex_cashflow.py:219,234-235`), and rounds by cumulative difference (`:210-212`).
  - The award gate treats "any unbalanced rate" as a safeguard trigger and writes a fixed FIDIC 14.2 remedy (`verify_award_recommendation.py:78-79`).
  - The change-control board rounds growth % to 2 dp with banker's rounding (`client/skills/change-control-board/scripts/run_change_control_board.py:477-478`).
  - The ledger requires each draw to equal 100% of the certificates it names (`client/skills/drawdown-and-retention-ledger/scripts/reconcile_payment_ledger.py:217-219`).
- [Major] The EITL loop has the same shared drift as consultant-router. The guidance is "ask the single `ask_now`" (SKILL.md:27-28), but engines emit a `confirmation_table`. That table tells the agent to record answers under `engineer_rulings[field]` (`_shared/qs_eitl.py:290-293`), which no Client engine reads (grep finds no reader in `client/skills/*/scripts/*.py`). The keyword rule-source gate (`scripts/qs_rule_facts.py:61-67`) accepts "Letter …, page 3, total" as a rule citation.

## client/skills/client-router/references/employer-governance.md

- [Major][Missing] The reference says to "Verify … contingency coverage … prior to signing Letter of Acceptance". No engine on the award path checks contingency coverage: the award gate reads no contingency. Contingency exists only post-award in the change-control board (`client/skills/change-control-board/scripts/run_change_control_board.py:71-80`) and as a reserve in the CapEx model.

## client/skills/award-governance-gate/SKILL.md

- [Major][STRICT §2] The safeguard threshold is hardcoded. Any unbalanced item (`unbalanced > 0`) or a front-loading flag triggers `UNBALANCED_BID_SAFEGUARD` with a fixed remedy, "require enhanced Performance Security or cap interim advance under FIDIC 14.2" (`scripts/verify_award_recommendation.py:78-79`). Neither the trigger level nor the remedy or clause is a cited Fact.
- [Major][STRICT §2] The board decision is a built-in policy. The outcomes `APPROVED_UNCONDITIONAL` / `CONDITIONAL_BOARD_APPROVAL` / `REQUIRES_BUDGET_VIREMENT_OR_VE` and the text "Board virement/contingency release required" (`:75,85`) are not read from the Employer's procurement policy, which SKILL.md:32-33 names as the only source.
- [Major][Contradicts] `front_loading_flagged` is a bool and `unbalanced_items_count` an int (`:51-56`). The tender evaluator's "not tested" results (`front_loading_flagged: None` and `"NOT_TESTED"`, `consultant/skills/tender-evaluation-report/scripts/evaluate_contractor_tenders.py:560,679`) can only be entered here as false or 0, so a test that was never run counts as passed.
- [Major][§0] `fb.require_complete()` (`:68`) stops with no findings and no provisional. When only a policy threshold is missing, the budget variance and the other tests that are already computable are hidden.
- [Nit] The gate writes no workbook, so there is no `Provenance` sheet, despite SKILL.md:26.
- [Nit] Shared drift: the `confirmation_table` tells the agent to record answers under `engineer_rulings[field]` (`scripts/qs_eitl.py:290-293`), which this engine never reads.

## client/skills/capex-feasibility-cashflow/SKILL.md

- [Major][STRICT §2] Payment lag is assumed to be zero: each month's drawdown is that month's valuation net of recovery and retention (`scripts/build_employer_capex_cashflow.py:221-235`). CLAUDE.md §2 names payment lag as never assumed, and no Fact exists for it. The advance is paid in a hardcoded "Month 0" (`:219`).
- [Major][STRICT §2] The advance amount, retention, retention cap and progress-driven gross valuation are all computed on `base_capex`, the sum of every CapEx package whatever its `category` (`:174-178,214,216,222`), not on a cited contract sum. Non-construction packages are drawn down on the contractor's progress profile and have retention and advance applied as if they were contract work.
- [Major][STRICT §2] Rule-type Facts are read without the clause-words check. `advance_recovery.rate_pct`, `advance_recovery.start_after_cumulative_progress_pct` and `retention_pct` use plain `fb.get` (`:106-112`), and `retention_release_schedule` uses `check_source` only (`:117-129`). The IPC engine reads the same rules with `get_rule` (`consultant/skills/interim-valuation-certifier/scripts/certify_interim_payment.py:101-151`).
- [Major][STRICT §2] The recovery-start reading is hardcoded: recovery begins only when the previous month's cumulative progress is `>=` the start percentage (`:226-228`). The clause is never asked how this is read.
- [Major][§0] `stop_with(fb, findings)` is called with no provisional (`:160`), although base CapEx, contingency and the profile are computable. `dec()` on a package amount (`:176`) raises after the stop with no findings.
- [Nit][STRICT §2] The rounding method is fixed and undocumented: monthly figures are differences of rounded cumulatives (`:210-212`), and retention is rounded each month with `m.q` (`:230`). No stage Fact is read.
- [Nit][Logic] Only the error-token scan `recalculate_and_verify_xlsx` runs (`:264`). Monthly gross, recovery, retention and contingency are not written to the workbook; only the net draws appear, as static values (`:250-258`). `formula_verification.status` (SKILL.md:47-48) therefore proves nothing about the drawdown arithmetic.
- [Nit] Shared drift: the `confirmation_table` tells the agent to record answers under `engineer_rulings[field]` (`scripts/qs_eitl.py:290-293`), which this engine never reads.

## client/skills/change-control-board/SKILL.md

- [Major][§0] `time_impact_days` is required for every change, including REJECTED and WITHDRAWN ones (`scripts/run_change_control_board.py:142-145`), and is parsed as required for every change in `run` (`:403`). Changes that cannot escalate still cause needless stops.
- [Major][§0][Contradicts] Band questions are raised for REJECTED changes; only WITHDRAWN ones are skipped (`:170`). A rejected change on a band edge therefore blocks the whole register. SKILL.md:69 says "whatever its status", yet WITHDRAWN changes are excluded.
- [Major][Logic] In ceiling mode, a value above every cited limit with no `unlimited` role is assigned an invented authority, `ABOVE_DELEGATED_LIMITS` (`:50,237`). Band mode asks such a gap as a question instead (`:244-254`).
- [Major][§0] Gaps raised after `read_facts` (`:346-361,380-386`) carry no findings, and the band-question stop (`:428-430`) has no provisional.
- [Nit][STRICT §2] Growth % is rounded to 2 dp with Python's default half-even (`:477-478`), while the workbook uses Excel `ROUND`, which rounds half away from zero (`:527-528`). `reconcile_formulas` compares them only at the currency's minor unit (`:550-555`, `scripts/qs_contract_ledger.py:305`), so with a 0-decimal currency growth is checked only to the whole percent.
- [Nit][Missing doc] These flags are not documented: `UNKNOWN_APPROVER` (`:420`), `OUT_OF_PROJECT_SCOPE_CHANGE_REQUESTED` (`:408`), `PENDING_WOULD_BREACH_GROWTH_LIMIT` (`:489`) and `RULING_NOT_APPLIED` (`:167`).
- [Nit][Incomplete model] The `Delegated_Authority` sheet writes only role and maximum (`:511-514`). The `min_single_change`, `min_inclusive` and `max_inclusive` values that band mode uses are missing.
- [Nit] Shared drift: the `confirmation_table` tells the agent to record answers under `engineer_rulings[field]` (`scripts/qs_eitl.py:290-293`), which this engine never reads.

## client/skills/change-control-board/references/change-governance.md

- [Major][Missing] "Record any exclusions the statute allows; the engine reports headroom against the cap" (:16-17): there is no input for statutory exclusions. Growth and headroom are computed on every approved change (`scripts/run_change_control_board.py:471-476,570`).
- [Nit] "`changes_completion_date`: the change carries a non-zero `time_impact_days`" (:11): the engine also requires and parses the field on non-live changes (`:142-145,403`).

## client/skills/drawdown-and-retention-ledger/SKILL.md

- [Major][STRICT §2] `retention_policy.limit.type` and `.value` are read with plain `fb.get` (`scripts/reconcile_payment_ledger.py:53-62`). A locator that points at a certificate line or printed figure is therefore accepted, which SKILL.md:30-32 ("from the contract clause … A rule inferred from certificates is a candidate to confirm, not a Fact") and CLAUDE.md §2 forbid. The IPC engine reads the same rule with `get_rule`.
- [Major][STRICT §2] `DRAW_NOT_SUPPORTED` fires whenever a draw differs from 100% of the certified amounts it names (`:217-219`). The lender's funding share (loan-to-cost) is a built-in assumption with no Fact.
- [Nit][Missing doc] Not documented: the flag `RETENTION_AT_LIMIT_ROUNDING_LEVEL` (`:158-160`), and the input `funding.approved_budget` that drives `CONTRACT_SUM_EXCEEDS_BUDGET` (`:63-66,221-223`), which is missing from Required Facts.
- [Nit] SKILL.md:56 "Spreadsheet floats are read at 15 significant digits" holds only for bare figures. Values given as `{value, source}` go through `FactBook.get`, which keeps binary noise (`scripts/qs_eitl.py:99-106`).
- [Nit] Shared drift: the `confirmation_table` tells the agent to record answers under `engineer_rulings[field]` (`scripts/qs_eitl.py:290-293`), which this engine never reads.

## client/skills/drawdown-and-retention-ledger/references/ledger-rules.md

No drift detected.
