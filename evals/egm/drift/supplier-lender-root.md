# EGM drift report: Supplier pack, Lender pack and root documents

Date: 2026-12-07. Reviewer: EGM drift (Codebase Details Goldfish), read-only on the code.
Scope: 15 documents. Code: each skill's `scripts/`, the canonical helpers
`supplier/skills/supplier-quote-builder/scripts/qs_party_facts.py` and
`subcontractor/skills/subcontract-payment-application/scripts/qs_commercial_xlsx.py`, and `_shared/`. Every vendored
`qs_eitl.py`, `qs_excel_engine.py`, `qs_graph_db.py` and `qs_schedule_engine.py` in the two packs is byte-identical
to `_shared/`. The 11 copies of `qs_commercial_xlsx.py` and the 6 copies of `qs_party_facts.py` match each other.
Behaviour marked "(probe)" was confirmed by running the engine on a scratch copy of the repository, using the
fixture configs from `tests/test_supplier_lender_packs.py` with one change each.

## supplier/skills/supplier-router/SKILL.md

- Line 29 says that "every engine exits 3 with a `NEEDS_ENGINEER` envelope when a fact is missing". All three
  supplier engines also exit 3 on a `GateError`, but that path prints one stderr line and no envelope. There is no
  `ask_now`, no `findings_so_far`, no `provisional` and no `confirmation_table`:
  `build_supplier_quotation.py:800-802`, `compute_price_adjustment.py:477-479` and
  `plan_deliveries_from_programme.py:294-296`. Some of these gates are substantive, not structural. One example is
  the Engineer answering PRINTED to a printed-figure question (`qs_party_facts.py:280-281`). The router never tells
  the agent that an exit 3 can lack the envelope.
- Line 23 says there is "no default ... tax base". The quotation engine still taxes a line by default: a line
  without a `taxable` Fact counts as taxable (`build_supplier_quotation.py:403-404`). See the quote-builder entry.

## supplier/skills/supplier-router/references/supplier-workflow.md

- Line 17 says "`ton`, `oz` and `gal` name several units: the engine asks which". For `gal` it asks, but the
  only answer it accepts is `us_gal`. `AMBIGUOUS["gal"]` lists `"imperial gallon"`
  (`build_supplier_quotation.py:85-86`). That unit is not in `UNITS`, and the enum choices keep only units that are
  in `UNITS` (`:185`). An answer of "imperial gallon" is refused with "must be one of ['us_gal']" (probe). A UK
  quotation priced per gallon therefore cannot be converted.
- Line 24 says the event a lead time runs from is a Fact. The engine reads `lead_time.from`
  (`build_supplier_quotation.py:307-309`) and then never uses it. The arrival date is always `rfq.order_date` plus
  the lead time (`:471-493`). A lead time that runs from approved submittal or from advance payment therefore
  produces a wrong arrival date and a wrong `LEAD_TIME_MISSES_REQUIRED_DATE` flag.
- Lines 28-29 say "every engine writes a workbook ... reconciled in LibreOffice (`formula_verification.status ==
  "ok"`)". Without LibreOffice, `reconcile_cells` returns `NOT_VERIFIED` with `checked: 0`
  (`qs_commercial_xlsx.py:116-118`). The engines still report top-level `status: "ok"` and exit 0
  (`build_supplier_quotation.py:807`, `compute_price_adjustment.py:485`,
  `plan_deliveries_from_programme.py:299`). No static formula scan runs either.

## supplier/skills/supplier-quote-builder/SKILL.md

- Ambiguous unit symbols (line 27): see the router reference above. For `gal`, the Engineer can answer only
  `us_gal` (`build_supplier_quotation.py:82-87`, `:185`).
- Lines 34-37 say "Tax base and tax rounding: asked unless a clause states them (never reverse-engineered)". The
  engine never checks that a document source for a rule-type fact cites the rule. The tax base, tax rounding, line
  rounding and FX rounding are read with plain `cited()` (`:110-114`, `:431-440`, `:452`), so any non-empty
  locator passes. A source such as `{"locator": "Page 2, tax row"}` is accepted. Thirteen other skills vendor
  `qs_rule_facts.rule_source_problem` / `get_rule` for exactly this check (for example
  `client/skills/award-governance-gate/scripts/qs_rule_facts.py:82-117`). The Supplier and Lender packs do not.
- The skill has hardcoded defaults that enter the arithmetic:
  - A line without `taxable` is taxed (`:403-404`).
  - A missing `discount_pct` is set to 0 (`:392-395`).
  - A `printed.total` without `includes` is treated as LINES + CHARGES + TAXES (`:587`). That decides which sum
    the printed total is checked against, and whether `PRINTED_TOTAL_LABEL_CONTRADICTS_FIGURE` fires.
  - With an `EACH_*` tax base, an absent `taxable` therefore produces tax on that line without any cited fact.
- Lines 43-44 cover working-day lead times, which are counted from `rfq.order_date` only. The cited
  `lead_time.from` event is ignored (`:307-309` against `:473-486`).
- Line 45 ("Non-blocking") holds only for `NeedsEngineer`. Every `GateError` is a bare exit 3 with no provisional
  workbook (`:800-802`). Examples:
  - responsibilities missing a key (`:275-278`);
  - an unknown `quotation_wording` key (`:286`);
  - a rounding fact that is not `{decimals, mode}` (`:117-122`);
  - the Engineer's PRINTED answer to a printed-figure mismatch (`qs_party_facts.py:280-281`).
- Line 57 says "On exit 0 check `formula_verification.status == "ok"`". Exit 0 also happens when the status is
  `NOT_VERIFIED`, because the engine maps it to top-level `"ok"` (`:807`).
- `qs_party_facts.printed_check` accepts a printed figure within half a unit of its own printed decimals as
  `MATCHES_PRINTED`, with no question asked (`qs_party_facts.py:253-263`). The tolerance comes from the printed
  precision, not from a cited rounding rule. Line 32 ("compared at the printed precision") states this, but it
  conflicts with the router's "a printed total that the cited inputs do not give is ... never accepted silently"
  (router line 27).

## supplier/skills/supplier-quote-builder/references/quotation-contract.md

- Line 23 lists `lead_time.from` as a Fact, but no calculation uses it (`build_supplier_quotation.py:307-309`).
  Line 12 has `rfq.order_date` marked "optional", yet it is the only start point for an arrival date.
- Line 25 has `taxable` as "Fact bool (optional; per-line tax)". When it is omitted, the engine defaults it to
  `true` (`:403-404`) instead of asking. With base `LINES` / `LINES_AND_CHARGES`, `taxable: false` is silently
  ignored and every line is taxed (`:575-579`). The contract never says this.
- Line 45 has `printed.total.includes`, but the contract does not say it is required. When it is omitted, the
  engine assumes all three parts (`:587`).
- Lines 54-56 list the definitional constants, and they include no imperial gallon. The engine still offers
  "imperial gallon" as a reading of `gal` (`:85-86`) and then refuses it as an answer (`:185`, probe).

## supplier/skills/price-escalation-calculator/SKILL.md

- CLAUDE.md section 0 calls for a provisional result. This engine always emits the envelope with
  `provisional: null` (`compute_price_adjustment.py:474-476`: `emit(err, cfg, ctx)` without `provisional=`), and
  no `_PROVISIONAL.xlsx` is written (probe: a missing `rounding.adjustment` gives `provisional: None`). Partial
  figures appear only as text inside `findings_so_far`.
- Lines 17-22 make rule-type facts subject to the Fact Rule. Rounding modes, the dead-band threshold and mode, and
  the late-completion rule are rule-type facts, but they are read with plain `cited()` (`:51-58`, `:176-185`,
  `:249-266`). No check requires the locator to quote or cite the clause (see the quote-builder entry). Line 22
  says rounding seen in a printed worked example "is not a rule". In practice, any locator such as "Appendix 2 C,
  terms column" is accepted.
- Line 26 says "Coefficients that do not add to 1 ... asks which figure in the table is wrong". The question
  (`:285-295`) uses the field `coefficients_sum`, and no config key is ever read for it. No Engineer ruling can
  close it, so a table of adjustment data whose published coefficients do not add up blocks the engine forever.
  The only way out is to edit a cited coefficient. That is a needless stop under CLAUDE.md section 0.
- Lines 27-28 say the index FX "rate source, direction and date are asked (DECISIVE)". `rate_date` is asked as
  MATERIAL (`:131-132`). The engine also never checks that the cited rate date matches the index's own date, so
  "converted at the cited rate of each index's own date" is not enforced.
- The engine raises flags that the skill does not list: `COEFFICIENTS_DO_NOT_ADD_UP` (`:283`),
  `NEGATIVE_PERIOD_VALUE` (`:279`), `LATE_COMPLETION_INDEX_APPLIED` (`:311`) and `WITHIN_DEAD_BAND` (`:348`).
- Line 46 makes exit 0 conditional on `formula_verification.status == "ok"`, but `NOT_VERIFIED` also exits 0 with
  top-level `"ok"` (`:485`). A `GateError` is a bare exit 3 with no envelope (`:477-479`), for example a
  non-positive index (`:116`) or a malformed rounding fact (`:63-68`).

## supplier/skills/price-escalation-calculator/references/formula-patterns.md

- Lines 46-47 say "Printed terms are cross-footed against the printed factor exactly". The cross-foot runs only
  when every element's term is printed and the fixed part is a Fact dict
  (`compute_price_adjustment.py:271-277`: `len(parts) == len(rows) + 1`). If only some terms are printed, the
  check is skipped and nothing records that it was skipped.
- Line 11 lists `index_dates.base_date_rule` / `current_date_rule`, and line 21 lists `fx.*.rate_date`. All three
  are required Facts (`:164-168`, `:131-132`), but none takes part in any check. They are stored as provenance only,
  so the 28-day and 49-day FIDIC pattern in line 38 is never verified against the index dates supplied.

## supplier/skills/delivery-schedule-from-programme/SKILL.md

- The skill contradicts itself, and the code follows one side. Line 24 says the need date is "read from every
  forecast field the file states (P6 remaining and early dates)". Line 29 says "early, target and baseline dates are
  never substituted". The code offers `early_start_date` / `early_end_date` as forecast statements
  (`qs_party_facts.py:466-473`, used at `plan_deliveries_from_programme.py:158-159`). The module docstring also
  promises the opposite (`plan_deliveries_from_programme.py:17-19`: "asks instead of using early ... dates").
- The module docstring is out of date: "working-day periods need the Engineer's calendar-day equivalent"
  (`:19-20`). The code supports cited working calendars (`:88-97`), as the skill says.
- Line 30 says "an activity with an actual start is flagged `ACTIVITY_ALREADY_PAST_NEED_POINT`". For `need: FINISH`
  the engine checks `actual_finish` only (`:149`). A started but unfinished activity is not flagged, and its forecast
  finish is used.
- Non-blocking (line 26) does not cover two stops, each a bare `GateError` exit 3 with no envelope and no provisional
  workbook (`:294-296`):
  - A missing programme data date (`:114-115`). Only `days_left` / `ORDER_DATE_ALREADY_PASSED` need the data
    date, but the engine refuses before computing any delivery date, and it never asks for the data date.
  - An `activity_code` that is not in the file (`:147`). That should be a question with the candidates, not a stop.
- Line 34 gives the contract keys. It omits `need_date`, which the engine reads both as the Engineer's date and
  for a `ruling` on conflicting forecast fields (`:163-171`).
- Activity candidates come from a fixed text heuristic: words of four or more letters (`:51`), ranked by overlap
  count and cut to the top 6 (`:54-67`). The activity the material needs can be dropped from the options, and the
  skill does not say the list is truncated.

## lender/skills/lender-router/SKILL.md

- Lines 22-23 say "There is no default ... in-balance test". `verify_drawdown.py` applies one fixed formula, available
  = undrawn facility after the draw + undrawn equity + other committed sources, compared with cost to complete
  (`:349-354`). It does so whatever `in_balance.definition` says. The definition is read (`:174-176`) and only
  stored as provenance.
- Line 28 says "Engines exit 3 with a `NEEDS_ENGINEER` envelope". All three lender engines also exit 3 on
  `GateError` with only a stderr line (`verify_drawdown.py:459-461`, `assess_cost_to_complete.py:412-414`,
  `monitor_programme_slippage.py:399-401`). Some of these paths are substantive (see below).

## lender/skills/lender-router/references/monitoring-workflow.md

- Lines 8-9 say "Facility headroom and the in-balance test use the facility agreement's own definition". The test
  is hardcoded (`verify_drawdown.py:349-354`), and `in_balance.definition` is never applied (`:174-176`).
- Line 32 says "Each engine writes a workbook with live formulas reconciled in LibreOffice". When LibreOffice is
  missing, the lender engines still exit 0 with `status: "ok"` (`verify_drawdown.py:465`,
  `assess_cost_to_complete.py:418`, `monitor_programme_slippage.py:405`), and `formula_verification` is
  `NOT_VERIFIED` with zero cells checked.

## lender/skills/drawdown-verification/SKILL.md

- The skill's contract includes `in_balance.definition` and the facility's funds-sufficiency test. The test is a
  hardcoded formula (`verify_drawdown.py:349-354`), and the cited definition does not change it. Any facility that
  counts other items, such as cash in accounts, contingency or financing costs, gets the wrong `NOT_IN_BALANCE`
  verdict.
- Line 35 lists `CERTIFICATE_CITED_TWICE`, which can never produce a deliverable when two request lines cite one
  certificate (probe). The engine counts the certificate once (`:283-307`). The workbook still writes
  `=Certificates!I{row}` for the second line (`:396-399`), LibreOffice disagrees, and the run exits 5 with
  `RECONCILIATION_MISMATCH` on `Drawdown_Request!F3/G3/H3/G4`.
- Line 43 ("Non-blocking") does not cover several substantive findings that exit 3 bare, losing every other flag
  (`:459-461`):
  - a RETENTION_RELEASE line citing a certificate that certifies no release (`:311`);
  - an ADVANCE_PAYMENT line citing one with no advance (`:314`);
  - a line citing a certificate or invoice that was not supplied (`:290`, `:296`);
  - a draw-register entry without an amount (`:236`, `:257`).
- Lines 18-19 say "A certificate must state whether all its deductions were entered ... left out would overstate
  the net due". `deductions_complete: false` only adds a flag (`:192-194`), and the recompute carries on. If the
  printed-net question is answered INPUTS, the support uses the recomputed net that leaves the deductions out
  (`:208-212`), which is the overstatement the skill warns about. The question does not mention the missing
  deductions.
- Line 42 covers `POSSIBLE_DUPLICATE_INVOICE`, which the engine asks with a proposed answer `true` cited to the
  invoice's own amount source (`:245-250`). `confirmation_table` then marks that row's `proposal` as the
  document-cited reading. In fact, a vendor and number match (a heuristic) suggests the answer, not a document
  statement. CLAUDE.md section 2 allows heuristics to propose only options found in the documents.
- Two CONTINGENCY lines are each supported by the full remaining contingency (`:323-324`). Nothing detects or
  limits drawing it twice in one request.
- Lines 23-29 ("Contract") omit `facility.invoices_funded_previously` (required whenever invoices exist, `:146`)
  and the invoice fields `id`, `amount`, `vendor`, `number` and `same_as` (`:139-145`). Line 39 names only some of
  them.

## lender/skills/cost-to-complete-and-contingency-adequacy/SKILL.md

- A single pending line fact, combined with any `printed_totals`, turns into a bare structural stop (probe). If one
  line lacks a cited `cost_to_complete`, `all_ready` becomes false and
  `gate(all_ready, "every line must carry that column")` exits 3 (`assess_cost_to_complete.py:266-268`). The run
  prints only a stderr line: no `ask_now` for the missing fact, no findings and no provisional. That contradicts
  line 52 ("Exit 3: ask `ask_now`") and CLAUDE.md section 0.
- Line 34 says committed and uncommitted totals are re-added. A printed `committed` total is silently left
  unchecked whenever any line has no `committed` figure: `all_ready` is true but `committed` is not in `tot`, so the
  gate passes and the check is skipped (`:266-272`). The probe returned exit 0, `status: ok`, `printed_checks: []`.
- Line 35 says "an unknown printed column is refused, not skipped". That holds for `printed_totals` only (`:264-265`).
  For `printed_subtotals`, any key outside `budget/committed/incurred/forecast_final/cost_to_complete/variance` is
  silently ignored (`:274-286`). That includes `remaining_budget`, `uncommitted` and typos.
- CLAUDE.md section 0 calls for a provisional result, but there is none: `emit(err, cfg, ctx)` passes no
  `provisional` (`:409-411`, probe gives `provisional: None`), and no provisional workbook is written.

## lender/skills/programme-slippage-monitor/SKILL.md

- Lines 36-38 contradict CLAUDE.md section 2. When a key activity's code is missing and exactly one activity has the
  same name and WBS, the engine uses that activity and computes the slippage from it without asking
  (`monitor_programme_slippage.py:99-105`). It only flags `KEY_ACTIVITY_RECODED`. A string-match pick is entering
  the slippage figure. The module's own docstring says "never picks" (`:11-12`).
- Lines 18 and 34 contradict each other. Line 18 says "never early, target or baseline dates". Line 34 says "P6
  remaining AND early dates". The code reads early dates as forecast statements (`:136` via
  `qs_party_facts.py:466-473`). The module docstring (`:13-14`) says early dates are never substituted.
- When a programme states no data date, the engine stops bare with a `GateError` (`:159-160`) instead of asking for
  the data date as a Fact. No key date is compared, and nothing else is returned.
- No provisional result: `emit(err, cfg, ctx)` passes no `provisional` (`:396-398`). The slips already computed
  appear only as text in `findings_so_far`.
- `FLOAT_ERODED` and `NEGATIVE_FLOAT` are still raised after `CALENDAR_CHANGED` has said "float days not comparable"
  (`:231-233` against `:310-317`).
- In reported mode, float is asked "in its own day unit" (`:267-268`). The workbook header and the flags still call
  it "working days" (`:329`, `:314-317`), whatever unit the report used.
- Line 20 says that with no key dates the engine "offers the current update's milestones". Only the first 12 are
  offered (`:167-168`). Candidates for a named key date come from a fixed word-substring heuristic, words longer than
  3 letters, capped at 8 (`:183-186`). The skill mentions neither the caps nor the heuristic.

## README.md

- Line 219 says "Without it [LibreOffice], workbooks get a static formula check and their formula verification
  reports `NOT_VERIFIED`, never `ok`". The engines that use `qs_commercial_xlsx.reconcile_cells` run no static check
  (`qs_commercial_xlsx.py:116-118` returns `checked: 0`). The 11 such copies cover all of Supplier and Lender, three
  Claims skills and two Subcontractor skills. The static scan exists only in `qs_excel_engine.py:4119-4128`. These
  engines also report top-level `status: "ok"` and exit 0 when verification is `NOT_VERIFIED` (for example
  `verify_drawdown.py:465`).
- Line 195 says `pytest -q` gives "387 passed". At this revision `pytest -q` on a clean copy reports "452 passed,
  2 skipped" (454 collected), so the published figure does not describe "this revision" (line 190).
- Line 217 says "results per round are in the scoreboard". `evals/agentic/scoreboard.json` stops at round 3, while
  `evals/agentic/rounds/round-04/` exists with logs D1-D5.
- The comment on line 85 lists `--role contractor|consultant|subcontractor|client`. `scripts/install_local.py:15-18,88`
  accepts all seven packs, including claims, supplier and lender.

## CLAUDE.md

- Section 0, "Non-blocking engines" (line 8), is not implemented across the engines. Each of these emits the envelope
  with `provisional: null`:
  - `compute_price_adjustment.py:475`, `assess_cost_to_complete.py:410` and `monitor_programme_slippage.py:397`;
  - `contractor/skills/bid-leveler/scripts/audit_and_level_bids.py:485`, which passes no findings either;
  - `consultant/skills/cost-plan-nrm/scripts/build_elemental_cost_plan.py:101` and
    `client/skills/capex-feasibility-cashflow/scripts/build_employer_capex_cashflow.py:160` (`stop_with(fb, findings)`).

  Every Supplier and Lender engine also has bare `GateError` exits that hide findings (see the entries above). That
  includes pending facts turned into structural stops (`assess_cost_to_complete.py:266-268`).
- Section 0, "Remember the Engineer" (line 10), and section 2, "Record each answer under `engineer_rulings` and
  re-run" (line 32), are not wired into the generic engines:
  - The envelope tells the agent to record answers under `engineer_rulings[field]` (`_shared/qs_eitl.py:290-293`).
    `FactBook.get` reads only the fact's own path (`_shared/qs_eitl.py:164`).
  - No Supplier or Lender engine reads `engineer_rulings`. The probe recorded the answer for `lines[A].incurred`
    under `engineer_rulings`, and the same question came back.
  - Only five contractor scripts and the workbook/PDF schema readers consume it.
  - "Firm-level standing instructions" have no implementation anywhere in the code.
- Section 2 (line 25) says "Engines enforce this: a document source for a rule-type fact ... must quote the rule or
  cite its clause". The enforcement (`qs_rule_facts.rule_source_problem`) is vendored only in client, consultant and
  subcontractor skills (13 skills). Supplier, Lender, Claims and Contractor engines accept any non-empty locator for
  rounding modes, tax bases, thresholds, late-completion and in-balance rules, among others. The enforcement itself is
  also a hardcoded English and Arabic keyword regex (`_RULE_WORDS`,
  `client/skills/award-governance-gate/scripts/qs_rule_facts.py:61-66`). That is the kind of fixed text heuristic
  section 0 (line 6) rules out "where the agent's reading is the better tool".
- Section 2 (line 25) says "Heuristics may only propose ... the Engineer chooses". The programme slippage monitor
  picks a recoded key activity by name and WBS match without asking (`monitor_programme_slippage.py:99-105`). The
  drawdown engine offers a heuristic `true` as the document-cited `proposal` for duplicate invoices
  (`verify_drawdown.py:250`).
- Section 4, line 54, describes commercial-closer as "Logistic S-Curve Cash-Flow". The engine has no logistic or
  S-curve model. Cash flow follows a cited monthly `progress_profile_pct`
  (`contractor/skills/commercial-closer/scripts/close_tender_and_writeback.py:321-333`), and "logistic" appears
  nowhere in its code.
- Section 4, line 53, describes dry-cost-builder as "Pareto 80/20". No 80/20 cut-off exists. The list is cut only at
  a cited `pareto_cutoff_pct` Fact (`contractor/skills/dry-cost-builder/scripts/build_dry_cost_workbook.py:164-170`).
  The index advertises the built-in rule that the strict rule forbids.
- Section 4, line 87 (supplier-quote-builder), says "cited ... tax and surcharge facts". The engine taxes lines by
  default and assumes what a printed total includes (`build_supplier_quotation.py:403-404`, `:587`).
- Section 4, line 93 (drawdown-verification), describes a check against "amounts already funded". It omits that the
  in-balance test is a fixed formula and does not follow the facility's cited definition (`verify_drawdown.py:349-354`).

## llms.txt

- Line 5 says "Zero hardcoded column names, units, sheet names, or language regexes in Python". The supplier quotation
  engine hardcodes English unit vocabularies:
  - `UNITS`, `ALIASES` and `AMBIGUOUS` (`build_supplier_quotation.py:50-87`, entries such as "cubic yards", "lbs",
    "nos" and "metric ton");
  - an English prefix regex `^(per|/)` that decides `SAME_UNIT` against conversion (`:90-93`, `:174`).

  Delivery and slippage candidates use fixed word regexes (`plan_deliveries_from_programme.py:51`,
  `monitor_programme_slippage.py:185-186`). Rule-source enforcement is a fixed English and Arabic keyword regex
  (`qs_rule_facts.py:61-66`).
- Line 19 says "Logistic S-Curve Financing Cost". No logistic curve exists: commercial-closer uses a cited monthly
  progress profile (`close_tender_and_writeback.py:321-333`).
- Line 18 says "Pareto 80/20". The cut-off is a cited Fact with no 80/20 default (`build_dry_cost_workbook.py:164-170`).
