# EGM Drift Report: Subcontractor and Claims packs (2026-12-07)

Scope: 9 SKILL.md files and 3 references under `subcontractor/skills/` and `claims/skills/`, checked against each skill's `scripts/` and the shared engines (vendored copies verified byte-identical to `_shared/` and to their `sync_skills.py` canonical sources). Severity: Blocker / Major / Nit. Tags: [§0] = CLAUDE.md section 0 (non-blocking harness), [§2] = CLAUDE.md section 2 STRICT RULE.

## subcontractor/skills/subcontractor-router/SKILL.md

- **Major [§2]**: Line 21 says "Every engine reads values only as Facts". The RFQ contract values that change how a line is priced (`pricing.blank_qty_kind`, `pricing.row_kind_overrides`, `pricing.lump_sum_qty_tokens`) are read as bare strings with no source (`qs_rfq_contract.py:219-221`, `:283`). A Fact-shaped value `{"value","source"}` raises `ValueError` (`qs_rfq_contract.py:220-226`; reproduced). Both the auditor and the quotation builder use these values.

## subcontractor/skills/subcontractor-router/references/subcontract-risk-rules.md

- **Nit**: Rule 2 says an item ticked for nobody, or with no boxes, is a priced risk to raise as a tender qualification. The auditor's register labels every such row `"RFI: no party allocated"` and every other party's row `"OK: by others"` (`audit_main_contractor_rfq.py:345-350`). So the code chooses a treatment that both this rule and the auditor SKILL (line 37: "the script does not decide") leave to the Engineer.

## subcontractor/skills/subcontract-terms-risk-review/SKILL.md

- **Blocker [§0]**: Section heading line 46 promises "findings before questions". In the code, any missing fact stops the run and discards the whole computed register: `review()` builds `res` (register, `not_found`, agreeing word-figure pairs), then `fb.require_complete()` raises and `emit_needs_engineer(err, language=...)` is called with no `findings=` or `provisional=` (`review_subcontract_terms.py:472-479`). The missing facts that trigger this include a words/figures DOCUMENT_CONFLICT, a review with a document source, and a bad `words_figures_rule` citation.
- **Major [§0]**: There is no `confirmation_table`. Pending flags are offered one per run through `next_review_question` (`review_subcontract_terms.py:340-347`), so N proposed flags take N turns. The shared `qs_eitl.confirmation_table` is not used.
- **Major [§2]**: Line 37 says a conflict is resolved "with an Engineer ruling in `words_figures_rulings[]`". The code accepts a ruling with any source type, including `document` (`review_subcontract_terms.py:365-372`: plain `FactBook.get`, with no engineer check like the one `_reviews` applies at `:262`). It also never checks that the ruled value equals either reading. Its fallback `Question(..., "ruling", "", "")` (`:368`) has empty `question_en` / `question_ar`, so a malformed ruling produces an `ask_now` with no question text.
- **Nit**: Line 42 promises the "full verbatim `clause_text`". Segmentation converts Arabic-Indic digits to ASCII (`review_subcontract_terms.py:177`), and the register stores `norm()` text, which is NFKC-normalised with whitespace collapsed (`:58-59`, `:329`). Arabic clauses are therefore not verbatim.
- **Nit [§0]**: Segmentation uses heuristics the document does not mention. The page-break gluing of "words (figure)" uses the engine's own running-line set (`repeated_line_candidates`, `review_subcontract_terms.py:173-174`), not the agent's declared `strip_repeated_lines`. Clause-label margins use a fixed ±3.0 pt tolerance (`:183`).

## subcontractor/skills/scope-and-attendance-auditor/SKILL.md

- **Blocker [§0]**: A missing `our_party` stops the run and hides findings the engine has already established. `fb.require_complete()` runs before the attendance matrix is read (`audit_main_contractor_rfq.py:454`). `main` then emits `emit_needs_engineer(err)` with no findings or provisional result (`:562-563`). This throws away `pricing`, `hidden_structure` and `rfq_vs_source_boq`, which were computed at `:386-437`. The unallocated, box-less and ambiguous attendance rows do not depend on `our_party`, yet they are never shown.
- **Major [§0]**: There is no consolidated confirmation and no structured question. `eitl_next_question` is a free-text string picked by a fixed if/elif chain (`audit_main_contractor_rfq.py:495-528`). It has no cited options and no impact rank. A tax-basis DOCUMENT_CONFLICT is only a boolean (`qs_rfq_contract.py:468`) folded into that text, and it is asked only when no hidden rows exist (`:501`).
- **Major**: Lines 22 and 32 say a bad contract exits 4. In the code, several schema errors raise a plain `ValueError` that `main` does not catch (`:559-563` catches only `AgentSchemaRequired` and `NeedsEngineer`), so they end in a Python traceback with no exit 4 and no envelope:
  - missing required pricing columns (`qs_rfq_contract.py:253`)
  - an invalid `blank_qty_kind` or override kind (`:223`, `:226`)
  - a missing attendance sheet (`audit_main_contractor_rfq.py:264`)
  - an unknown attendance kind (`:463`)
  - `pdf_tickbox_table` on an xlsx file (`:458`)
  - missing glyphs or party columns (`:137`)
- **Major**: Lines 25-26 describe the xlsx attendance kinds with an incomplete key list. `item_col` is required (exit 4 at `audit_main_contractor_rfq.py:268-271`), and `description_col`, `allocation_col` and `last_data_row` are read (`:272-285`); none of these appears in the document. `header_cell_values` also works for `xlsx_tickbox_columns` (`:275-284`) but is documented only for `xlsx_allocation_text`.
- **Major**: Line 39 describes two heading rules; the code has more:
  - A third rule: a row with no tick box and no item label is also read as a heading (`audit_main_contractor_rfq.py:189`, `:198`).
  - A silent merge: the first body row of a page that has description text but no box and no label is appended to the previous item's description (`:190-191`). It is not listed in `rows_read_as_section_headings`, so an obligation row can disappear without a trace.
- **Major**: Line 51 says the `--source-boq` comparison finds dropped and added lines. `compare_rfq_to_source` keys rows by `item_code` only (`qs_rfq_contract.py:416-419`). When a BOQ or RFQ repeats item codes across bills, the earlier rows are overwritten, so their dropped or changed lines are never reported.
- **Major [§2]**: Line 23 says `blank_qty_kind` is "what a blank or zero quantity means ... from its preamble", which makes it a rule. It is accepted as a bare value with no citation (`qs_rfq_contract.py:221`, `:283`), even though it decides the row kind.
- **Nit**: Line 28 says `our_party` is "the Engineer's answer". The code accepts a document source too (`audit_main_contractor_rfq.py:450-453`, plain `FactBook.get`).
- **Nit**: The PDF probe silently stops at 60 pages (`audit_main_contractor_rfq.py:71`, `:77`). Tables and glyphs after page 60 never appear, and the document does not mention this.
- **Nit**: Line 41 promises a check for missing or repeated item numbers in attendance rows, which uses the older `numbering_gaps` (`audit_main_contractor_rfq.py:315-329`). It skips equal consecutive heads, so a repeated item number on consecutive rows is never flagged, and it has no steps-back or restart detection. The priced-row check (`numbering_anomalies`) has both.
- **Nit**: The document calls the contract `RfqAuditContract`; the code calls it `RfqWorkbookContract` (`audit_main_contractor_rfq.py:12`, `:540`; `qs_rfq_contract.py:6`, `:10`, `:155`).

## subcontractor/skills/trade-quotation-builder/SKILL.md

- **Blocker**: Lines 22 and 39 say a contract column may be an Excel letter (anything else exits 4). The reader accepts letters (`col_index`), but the writer calls `int(cols.get(...))` on the raw contract value (`fill_subcontractor_rfq.py:273-274`, `:328-329`). For a column given as `"E"`, `int("E")` raises an uncaught `ValueError` after the output copy is already made (`:262`). Reproduced.
- **Blocker**: Line 14 says the builder "never overwrites a Main Contractor formula". PERCENTAGE_ADJUSTMENT rows write the computed amount into `rate_col` / `supply_rate_col` with no check (`fill_subcontractor_rfq.py:328-331`); the formula-conflict check covers only `PRICED_KINDS` (`:182`).
- **Major [§2]**: Line 22 says `pricing.blank_qty_kind` is "(cited)", but it cannot carry a citation: it is read as a bare string, and a Fact-shaped value raises `ValueError` (`qs_rfq_contract.py:220-226`). The engine's own question for an unclassified row has the same problem (`pricing.row_kind_overrides.<key>`, `fill_subcontractor_rfq.py:233-242`):
  - Recording the answer as an engineer Fact, as the envelope instructs, crashes `read_pricing_rows`. Reproduced.
  - Recording it bare bypasses provenance, which contradicts line 18 ("A bare value is refused").
- **Major [§2]**: The rounding stages are hardcoded:
  - Each rate is rounded twice when VAT-inclusive: once net, again after VAT (`fill_subcontractor_rfq.py:284-285`).
  - Every extension is rounded (`:305`), and so is every percentage line (`:323`).
  - No `line_amounts` / `percentage_amounts` stage Fact is read (compare `qs_rule_facts.read_stage`).
  - `rounding.mode` is read with `FactBook.get`, not `get_rule` (`:146-148`), so a page-only locator is accepted for this rule-type fact.
- **Major [§0]**: Line 47 promises a `provisional` result; none is produced. `stop_with(fb, ...)` is called without one (`fill_subcontractor_rfq.py:257`), and `findings_so_far` holds only refusals and the unquoted-line count. Line 46 says the run "never stops at the first one", but two later checks stop with one question each: `_stop` for a MEASURED row with no quantity (`:302-304`) and for unpriced percentage targets (`:319-321`). Each leaves a half-made output copy behind (`:262`).
- **Major**: DAYWORK rows are skipped silently: never quoted, never asked, never reported (`fill_subcontractor_rfq.py:280`; unquoted lines are collected only for `PRICED_KINDS` at `:180`). The auditor SKILL defines DAYWORK as a row kind.
- **Major**: Line 14 says the rates are written "cell by cell", but line extensions are never written where the amount cell holds no formula. Priced rows get rates only (`fill_subcontractor_rfq.py:286-290`), and the amount is reconciled only for formula cells (`:308-309`). The priced workbook can therefore show blank amounts while the JSON reports totals.
- **Major**: With an INCLUSIVE tax basis, the totals mix tax bases. Priced lines are grossed up by `vat_mult` (`fill_subcontractor_rfq.py:285`), but provisional sums and percentage lines are not (`:276-278`, `:322-325`). Those gross amounts are then added unchanged into `total_quotation_excl_tax_equivalent` (`:325`, `:347`, `:370`).
- **Major**: Line 41 says `formula_verification.status` must be `ok`, but a `NOT_VERIFIED` reconciliation (LibreOffice missing) still returns `status: ok` and exit 0 (`fill_subcontractor_rfq.py:350`, `:392-393`). `qs_commercial_xlsx.py:83` says callers must not pass in that case.
- **Nit**: The agent-declared `pricing.total_cells` reconciliation (`fill_subcontractor_rfq.py:338-342`) is not documented.

## subcontractor/skills/subcontract-payment-application/SKILL.md

- **Blocker [§2]**: Retention and advance-recovery rules are read without the rule-words check. CLAUDE.md §2 makes retention basis, rate and limit, and the advance-recovery rule, rule-type facts. They are read with plain `F.top` → `FactBook.get` (`build_payment_application.py:303-338`): retention `pct`, `applies_to`, `limit_basis`, limit %, limit amount, `release_pct`, the recovery method, threshold and rate. A page/row-only locator, or a rate read off an earlier certificate, is accepted. The sibling consultant engine uses `get_rule` for the same facts (`certify_interim_payment.py:101-150`).
- **Major [§2]**: The advance-recovery formulas are hardcoded and not Facts:
  - PROPORTIONAL_TO_COMPLETION recovers `adv × min(1, (measured + variations + dayworks) / subcontract_sum)` (`build_payment_application.py:409-410`).
  - PCT_OF_GROSS_AFTER_THRESHOLD uses the gross including materials on site (`:412-413`).
  - Which components count, and the use of the original subcontract sum as the denominator, are built in, and the two methods use different bases.
- **Major [§2]**: The cited rounding stages are ignored in places. These amounts are always rounded with `q()`, whatever `rounding.percentage_amounts` / `line_amounts` say: VAT (`:418`; workbook `:568`), retention release (`:404`, `:559`), advance recovery (`:410`, `:413`), the retention cap (`:398`), dayworks lines (`:273`) and contra charges (`:357`). Line 22 names only gross, retention held and amount due as always rounded. Also, with no measured or variation lines, `st_line` defaults to `ROUND` (`:169`) and is reported under `rounding.stages` (`:620`) with no source.
- **Major**: Under a conditional-payment clause, `amount_due_exposed` equals the amount due unless the upstream status is `CERTIFIED_AND_PAID` (`build_payment_application.py:431`). A pay-when-certified clause with the upstream certificate `CERTIFIED` is still reported as exposed. Whether the clause is pay-when-paid or pay-when-certified is never a Fact (`:372-379`), although the description names both.
- **Major**: Status filters can silently become empty. `include_variation_statuses` and `deduct_contra_statuses` are read as kind `text`; a single string passes the fact gate but fails the `isinstance(list)` test and becomes an empty set (`build_payment_application.py:247`, `:346`). Every variation is then excluded and no contra charge is deducted, with no question asked.
- **Major [§0]**: Line 45 promises findings and a provisional result with every question, but the `GateError` path loses both and stops at the first error. `_gate` is raised inside the measured-work loop (`:227-229`), for `retention.applies_to` (`:308-311`) and for the pay-less period (`:424-427`). `main` then emits `emit_needs_engineer(err.as_needs_engineer())` with no findings or provisional result (`:636-641`).
- **Major**: Line 40 says "All totals are Excel formulas". The computed advance recovery (`build_payment_application.py:561`) and retention cap (`:555`) are typed values, and so are the computed variation and materials-on-site values to date (`:506`).
- **Major**: A `NOT_VERIFIED` reconciliation is reported as `status: ok` (`build_payment_application.py:612`).
- **Nit**: Line 48 lists rulings that record `decided` for "the previous-certificate figure or the change value". This engine has neither check; only line arithmetic exists (`:133-153`, via `qs_rule_facts.line_arithmetic`).

## claims/skills/claims-router/SKILL.md

No drift detected.

## claims/skills/claims-router/references/claims-workflow.md

No drift detected.

## claims/skills/delay-analysis-tia/SKILL.md

- **Blocker**: Line 36 says `update_selection` and `logic_ties_confirmed` are asked, but the answers are ignored. Both are read with `_sub` and the return value is thrown away (`run_delay_analysis.py:404-411`, `:424-429`). An answer of `STOP` or `USE_EARLIER_UPDATE`, or `ADD_TIES`, still produces a delay result on this update without the ties.
- **Blocker**: A file holding several projects can never be analysed:
  - `_pre_findings` loads each XER without `proj_id` (`run_delay_analysis.py:759`).
  - The resulting `PROJECT_SELECTION_REQUIRED` decision is appended to `fb0.missing` unconditionally (`:824-827`) and raised (`:833`), even when `facts.proj_id` is given.
  - `run_windows` never passes `proj_id` at all (`:561`).
  - Line 27 covers only `--proj-id` for the probe, and the contract key `facts.proj_id` (`:448`) is undocumented.
- **Major**: Two questions have no answer path, so the run stops on them forever:
  - A missing data date asks `facts.data_date` (`qs_cpm_engine.py:684-689`), but nothing reads it: neither `load_network` nor `run_delay_analysis` does, and PROJECT rows get no `_apply_field_facts` (`qs_cpm_engine.py:631-634`). This contradicts line 25 ("data date ... is a NEEDS_ENGINEER envelope").
  - The logic-loop option `NAME_WRONG_RELATIONSHIP` (`qs_cpm_engine.py:776-783`) has no input path either.
- **Major [§0]**: Line 42 promises that every pending question comes with `findings_so_far`; several paths drop them:
  - The `GateError`, `ScheduleError` and `MissingOptions` handlers emit with no findings (`run_delay_analysis.py:846-851`).
  - A key activity missing from the programme (`:475-479`) or a fragnet calendar missing from the XER (`:345-351`) stops at the first and hides the reproduction and fragnet flags.
  - `fb.require_complete()` right after `_scheduling_overrides` (`:446`, `:558`) also raises with no findings.
  - The progress-integrity flags and the file's stated threshold (`_pre_findings`, `:745-778`) travel only with the method/acceptance stop (`:833`). Once the method is known they are missing from the `run_tia` / `run_windows` questions (`:490`, `:613`) and from the final result (`:869`).
- **Major [§2]**: Rule-type facts are not enforced: the claims skills do not vendor `qs_rule_facts`. `delay_reporting.rounding_mode` (`run_delay_analysis.py:241-244`) and a contract-sourced `critical_float_threshold_hours` (`:207`, `:218`) are read with plain `FactBook.get`, which accepts a page-only locator for a rounding rule or a flag threshold.
- **Nit**: Hours are converted to minutes by truncation for fragnet durations (`run_delay_analysis.py:355`), fragnet lags (`:374`), the threshold (`:507`, `:622`) and `working_day_hours` (`:292`). XER values are rounded instead (`qs_cpm_engine.py:485-486`). This is an unstated rounding rule that applies to numbers in the result.
- **Nit**: Pass 2 offers only the first 12 key-activity candidates, in dictionary order (`run_delay_analysis.py:461`, `:583`), while the probe offers 40 sorted by finish (`:146`). The contractual completion milestone can be missing from the cited options.
- **Nit**: Line 35 requires a structured fragnet `source`. Only the source `type` is checked (`run_delay_analysis.py:327`), so `{"type": "document"}` with no file and no locator passes.
- **Nit**: A `NOT_VERIFIED` reconciliation is reported as `status: ok` (`run_delay_analysis.py:868`).

## claims/skills/delay-quantum/SKILL.md

- **Blocker [§2]**: Line 27 says each step's `round` is "cited to the printed figures of the source". That is a rounding rule inferred from printed figures, which CLAUDE.md §2 forbids. The engine reads `round` with plain `FactBook.get`, kind `text` (`compute_delay_quantum.py:84-88`), and does not check for a quote or a clause.
- **Major**: Line 30 says "Exit 3 without an envelope: an unknown reference, a step used before it is computed, or a division by zero". This contradicts the code:
  - Gate errors do print a NEEDS_ENGINEER envelope (`compute_delay_quantum.py:297-299`, `:59-63`).
  - An unknown argument is not a gate at all: it becomes a missing-input question (`:137-143`).
- **Major [§0]**: A `GateError` in one method stops the whole run and hides the provisional results of every other method. The gates are division by zero (`compute_delay_quantum.py:161-166`), a bad `round` spec (`:93-103`) and step name or op errors (`:130-135`). The envelope is emitted without the provisional block (`:297-299`).
- **Nit**: Line 32 says every step is a live `ROUND`, `ROUNDDOWN` or `ROUNDUP` formula. Steps with `round: "NONE"` are written as plain formulas (`compute_delay_quantum.py:232`).
- **Nit**: A `NOT_VERIFIED` reconciliation is reported as `status: ok` (`compute_delay_quantum.py:303`).

## claims/skills/delay-quantum/references/quantum-recipes.md

- **Major [§2]**: Line 3 and the "round N" notes (lines 8-11, 19-20, 26, 28, 30, 32, 36, 41-43) tell the agent to place rounding where the CMAA worked example prints a rounded figure. That is a rounding rule inferred from printed figures, which §2 says is not a document Fact.
- **Major**: The Manshul recipe `cost_factor = div(100, 100 + markup)` (line 28) cannot be written for this engine. Arguments must be identifiers that are cited inputs or earlier steps, and the engine has no constants or inline expressions (`compute_delay_quantum.py:42`, `:133-143`). As written, `"100"` and `"100 + markup"` become missing-input questions.

## claims/skills/notice-time-bar-tracker/SKILL.md

- **Major [§0]**: Line 33 says "Every pair whose facts are complete is evaluated anyway and returned as a PROVISIONAL_RESULT". On the `GateError` path the rows already evaluated are thrown away. The gates fire mid-evaluation:
  - an unreadable trigger or submission date (`_date` at `track_notice_time_bars.py:506`, `:521`)
  - a submission recorded for a trigger marked NOT_YET_OCCURRED (`:500-501`)
  - the calendar checks (`:368-371`) and the `applies_to_events` check (`:467`)

  `main` emits these without findings (`:663-665`). Date errors are also asked under the generic field `contract` (`:332`, `:50-56`), not the field that holds the bad date.
- **Major [§2]**: Rule-type facts are not enforced. `condition_precedent`, `day_count`, `rollover` and `period` are read with plain `FactBook.get` (`track_notice_time_bars.py:413-448`). Line 23 ("true only when the clause says the claim fails") and line 27 ("Cite the clause's own words ... as `quote`") are therefore not checked: a page-only locator with no quote is accepted. `qs_rule_facts` is not vendored into the claims skills.
- **Major**: Weeks and months are not supported. `unit` allows only `CALENDAR_DAYS` / `WORKING_DAYS` (`track_notice_time_bars.py:43`), so a period in weeks or months (NEC "eight weeks", "within 6 months") can only be entered after a conversion done in prose. The quote check also compares figures without their units (`:189-191`): a quote of "within 8 weeks" for a 56-day period raises a false DOCUMENT_CONFLICT.
- **Major**: Line 30 says `NOT_SUBMITTED` must be "confirmed by the Engineer". `submissions[].date` is read as kind `text` and accepts `NOT_SUBMITTED` from a document source (`track_notice_time_bars.py:478-481`).
- **Nit [§0]**: The words-and-figures reader handles only words followed by a bracketed figure (`track_notice_time_bars.py:83`, `:160-165`). The figures-first form ("14 (fourteen) days"), which the subcontract terms review does read, is never checked. The Pass-2 quote check also uses the built-in English/Arabic unit vocabulary (`:189`, `:201-202`) with no contract-level override.
- **Nit**: The status `PENDING_AS_OF_DATE` (`track_notice_time_bars.py:526`) is missing from "Reading the Register". A `NOT_VERIFIED` reconciliation is reported as `status: ok` (`:669`).
