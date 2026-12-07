# EGM drift report — CharterQS (2026-12-07)

Produced with Google's Elephant-Goldfish Model (egm-drift-report), four fresh-context Goldfish reviewers, code at commit 966b29b. Documents checked: 78; with drift: 70. Besides EGM's drift classes, each document was checked against CLAUDE.md section 2 (STRICT RULE) and section 0 (Agentic Harness, Not a Cage).


# Part: contractor

## contractor/skills/contractor-router/SKILL.md

- [Major] (CLAUDE.md §0) The Gotcha at line 52 says only "the schedule, QTO and claims engines are non-blocking". That matches the code, but CLAUDE.md §0 makes every engine non-blocking. Five contractor engines still stop with an empty envelope: no `findings_so_far`, no `provisional`, and their established flags are hidden. They are `bid-leveler/scripts/audit_and_level_bids.py:253,485`, `bid-leveler/scripts/extract_returned_rfq_quotes.py:458`, `dry-cost-builder/scripts/build_dry_cost_workbook.py:413`, `tender-brief/scripts/score_gonogo.py:182` and `tender-rfi-hunter/scripts/export_rfi_logs.py:314`. The router documents the gap instead of the rule.
- [Major] Rule 3 (line 28: "only one focused checkpoint question per message") leaves out the consolidated `confirmation_table`. Every NEEDS_ENGINEER envelope carries one (`_shared/qs_eitl.py:261-297,326`), as do the ingest, packager and closer results (`tender-graph/scripts/ingest_tender.py:1207`, `boq-packager/scripts/generate_rfq_packages.py:69,298`, `commercial-closer/scripts/close_tender_and_writeback.py:796`). The router never tells the agent to present it.
- [Nit] Step 3 (line 48) says to "refresh `tender-map.html` automatically whenever a stage locks new confirmed data". No script that writes the graph re-renders the map: `generate_rfq_packages.py:255-292`, `audit_and_level_bids.py:439-472`, `build_dry_cost_workbook.py:376-389`, `close_tender_and_writeback.py:781-791`, `reconcile_qto_vs_boq.py:679-694` and `export_rfi_logs.py:251-289` all leave it out.

## contractor/skills/contractor-router/references/eitl-protocol.md

- [Major] (CLAUDE.md §2) The doc treats rule-type Facts like any other Fact. CLAUDE.md §2 says a document source for a rounding mode, a retention rate or limit, or a flag threshold must quote the rule or cite its clause, and a page-only locator is refused. The only check that does this, `_shared/qs_excel_engine.py:2991-3001` (`_threshold_source_problem`), covers BOQ plausibility thresholds only. Every other rule-type Fact goes through `qs_eitl._source_problem` (`_shared/qs_eitl.py:86-96`), which needs only a non-empty `file` and `locator`:
  - schedule limits, `_shared/qs_schedule_engine.py:1602-1604`
  - QTO `tolerance_pct`, `qto-takeoff-verifier/scripts/reconcile_qto_vs_boq.py:509`
  - leveler `outlier_flag_threshold_pct`, `bid-leveler/scripts/audit_and_level_bids.py:139`
  - closer retention rate, limit and rounding modes, `commercial-closer/scripts/close_tender_and_writeback.py:360,368,421,425`
  - verify-math `tolerance` and rounding, `pdf/scripts/pdf_triage_and_crop.py:81-94`
  - Go/No-Go `verdict_thresholds`, `tender-brief/scripts/score_gonogo.py:100`
- [Major] The doc says a flag threshold "is a Fact as well", but code still holds hardcoded ones:
  - a page under 45 characters becomes `SCANNED_NEEDS_VISION` (`_shared/qs_pdf_vision.py:750`)
  - a description at least 78 % capitals becomes a section heading and is never a preamble (`_shared/qs_excel_engine.py:1933`)
  - a description of 180 characters or more becomes PREAMBLE (`_shared/qs_excel_engine.py:1607`)
  - a contents page is detected as page ≤ 15 with ≥ 5 or ≥ 8 matching lines, or the English phrase "table of contents" (`tender-graph/scripts/ingest_tender.py:683-685`)
  - a check over an empty population passes (`_shared/qs_schedule_engine.py:1512-1513`)
- [Major] Rule 4 (provenance tagging) does not hold:
  - `VISION_OCR` is declared (`_shared/qs_graph_db.py:34`) but no contractor script ever assigns it.
  - No output table is split by tag.
  - `ENGINEER_CONFIRMED` is stamped on values that are document-cited or have no source at all: every non-plug dry-cost line (`dry-cost-builder/scripts/build_dry_cost_workbook.py:385`), package assignments read as bare plan values (`boq-packager/scripts/generate_rfq_packages.py:128,269,281`), and a bare `selected_winner` (`bid-leveler/scripts/audit_and_level_bids.py:418,451,460`).
- [Nit] "There are no defaults, fallbacks": three exist.
  - A workbook missing from `excel_schemas` falls back to the whole contract as its schema (`boq-packager/scripts/parse_boq_hierarchy.py:62`, `boq-packager/scripts/generate_rfq_packages.py:62`).
  - `parse_boq_with_schema` defaults to `include_hidden_rows=True` (`_shared/qs_excel_engine.py:1438`).
  - The write-back relies on that default (`_shared/qs_excel_engine.py:4276`).
- [Nit] The envelope is described as `ask_now` plus `missing` and `candidates`. It also carries `findings_so_far`, `confirmation_table` and `provisional` (`_shared/qs_eitl.py:311-329`), which are not documented here.

## contractor/skills/tender-graph/SKILL.md

- [Major] (CLAUDE.md §0/§1) "Documents naming different conditions of contract (`conditions_of_contract`)" is detected by hardcoded English/Arabic regexes, not by the Agent's reading. `_FORM_FAMILIES` and `_FIDIC_BOOKS` match bare words such as `\bRed\b`, `\bGreen\b` and `\bGold\b` (`_shared/qs_excel_engine.py:3606-3624`). `_YEAR_RE` takes any year in the sentence as the edition year (`_shared/qs_excel_engine.py:3625`). These matches raise a DECISIVE `conditions_of_contract` DOCUMENT_CONFLICT (`_shared/qs_excel_engine.py:3665-3690`). That heuristic question also suppresses the Agent's own cited `contract_form_readings` (`tender-graph/scripts/ingest_tender.py:1168-1169`, `already_asked=bool(xq)`).
- [Major] Re-running to apply `engineer_rulings` (line 58) is recorded as an addendum:
  - Any change to the contract, rulings included, changes `contract_hash` (`ingest_tender.py:180,193`).
  - Every file is then re-indexed as `MODIFIED_FILE`.
  - A new revision `REV-0n` is created and labelled "Tender Update / Addendum" (`ingest_tender.py:223-225`), and items are diffed against themselves.
- [Major] Line 57 says parse failures become flags. Only DXF, IFC and schedule files are wrapped in `try` (`ingest_tender.py:977,1034,1082`). An exception while reading Excel (`:309`), PDF (`:604`), DOCX (`:1114-1116`) or the `dwg2dxf` call (`:1008`, `check=True`) aborts the whole ingest after the graph is partly written.
- [Major] (CLAUDE.md §0) A workbook without a schema ends the run with a bare `sys.exit(3)` and stderr text (`ingest_tender.py:300-307`). There is no NEEDS_ENGINEER envelope, and every flag already collected is lost.
- [Major] (CLAUDE.md §0) Spec-section linking is a text heuristic that decides which page is linked as the definition:
  - A contents page is taken as page ≤ 15 with ≥ 5 dot-leader lines or ≥ 8 number-only lines, or an English "table of contents" in the first 250 characters (`ingest_tender.py:683-685`).
  - The link goes to the first page of the highest class (`:711,741`).
  - `SPEC_DEFINITION_PAGE_CANDIDATES` is raised only when the top class ties.
- [Nit] Line 30 says the probe adds an IFC `unit_check`. `summarize_ifc_qto` returns no `unit_check`, only `unit_evidence` (`_shared/qs_qto_engine.py:669`).
- [Nit] The module docstring and graph model still advertise automatic `SYSTEM_SCOPE` / `BELONGS_TO_SYSTEM` linking (`ingest_tender.py:21-22`). Every section, item, preamble, drawing, BIM element and activity gets an automatic `BELONGS_TO_SYSTEM` edge, with "General" filled in when no discipline is declared (`:240,372,409,511,979,1036,1088`). This contradicts the spec line "There are no automatic `BELONGS_TO_SYSTEM` semantic edges".

## contractor/skills/tender-graph/references/schema-contract-spec.md

- [Blocker] The `word_rows` key list (line 157) is incomplete. The engine also requires `x_tolerance` always, plus `min_ruling_len` and `ruling_cluster_tol` when `bands_x` is `"vertical_rulings"` (`_shared/qs_pdf_vision.py:1388-1424`). A schema written from the spec fails with `AGENT_SCHEMA_REQUIRED`.
- [Major] Line 161 says `percentage_unit_tokens` defaults to `["%"]`. No such default exists: the value is `... or []` in both engines (`_shared/qs_pdf_vision.py:1153-1157`, `_shared/qs_excel_engine.py:1566`). `PERCENTAGE_OF_BASE_ITEM` is never raised unless the tokens are declared.
- [Major] (CLAUDE.md §0/§2) Line 145, "defaults preserve earlier behaviour", hides undocumented defaults that decide what a row is:
  - `min_unquantified_preamble_len` = 180 (`_shared/qs_excel_engine.py:1607`; the spec example shows 120)
  - `unlabeled_amount_only_is_subtotal` = true and `col1_heading_fallback` = true (`:1611-1612`)
  - `merge_adjacent_tag_continuation` 24 / 18 (`:1615-1616`)
  - a hardcoded 78 %-capitals rule that classifies a row as heading or preamble (`:1933`)
  - PDF `compact_null_spacers` = true and `merge_continuation_rows` = true (`_shared/qs_pdf_vision.py:1099-1100`)
- [Major] Contract keys that ingest reads are missing from the spec: `pdf_drawing_sets` (with `sheet_code_regex`, `page_discipline_rules[].text_contains`, `volume_code`, `scope_summary`, `additional_disciplines`), `stated_readings`, `contract_form_readings`, `confirmed_boq_pairs`, top-level `engineer_rulings` and `fact_probes` (`tender-graph/scripts/ingest_tender.py:169,232,323,753-833,1168,1171,1180`). The `pdf_section_rules` keys `files`, `start_page`, `end_page` and `discipline` are also missing (`:689-696`).
- [Nit] Preamble context is truncated: pinned notes at 240 / 360 characters (`_shared/qs_excel_engine.py:1660`) and row preambles at 220 / 450 (`:1935`). This conflicts with the stated "full untruncated" storage.

## contractor/skills/tender-brief/SKILL.md

- [Major] (CLAUDE.md §0/§2) The scanned-page alerts that Step 1 relies on (`scanned_pages_requiring_llm_vision`) come from `triage_and_extract_pdf(f)` with library defaults (`tender-brief/scripts/audit_tender_docs.py:97`):
  - crops are capped at 40 per PDF with no note (`_shared/qs_pdf_vision.py:753,804`)
  - a page under 45 characters is classed as scanned (`:750`)
  - `max_scanned_crops_per_pdf` from the contract is ignored
  - crops are written into the tender folder as `_vision_crops` (`:760`)
- [Major] (CLAUDE.md §0) The Go/No-Go step blocks. When answers are pending, `score_gonogo.py:182` emits no `findings_so_far` and no provisional score. Two bare inputs also change the verdict:
  - `custom_conditions` is appended to the conditions (`score_gonogo.py:127`), which turns GO into CONDITIONAL GO when `go_requires_no_conditions` is set (`:145`).
  - `missing_docs_list` (`:89`).
  Neither has provenance.
- [Major] `audit_tender_docs.py:62` parses bound bills without `engineer_rulings` and drops the parse's `open_questions` and `pending_confirmations`; only counts are returned (`:63-75`). A schema `ValueError` (missing `data_start_row`) crashes the audit.
- [Nit] Line 51 lists `overall` as PASS, FAIL or NOT_ASSESSABLE. The engine also returns `PROVISIONAL` (`_shared/qs_schedule_engine.py:1788`).
- [Nit] Line 51: "a check the file cannot measure" makes the result NOT_ASSESSABLE. A check with an empty denominator returns `pass = True` instead (`_shared/qs_schedule_engine.py:1512-1513`, used at `:1755` and by every `_pmax`).

## contractor/skills/tender-brief/references/contract-risk-checklist.md

No drift detected.

## contractor/skills/tender-brief/references/go-nogo-rubric.md

- [Major] (CLAUDE.md §2) "Facts the script needs" leaves out two payload keys the script reads as bare values and lets change the outcome. `custom_conditions` (`tender-brief/scripts/score_gonogo.py:127`) can demote GO under `go_requires_no_conditions` (`:145`). `missing_docs_list` fills the HOLD conditions (`:89`).
- [Nit] A malformed scorecard or malformed thresholds end the run with a bare exit 2 (`score_gonogo.py:112-114`), not a question.

## contractor/skills/tender-brief/references/schedule-assessment-facts.md

- [Major] (CLAUDE.md §2) The doc says each threshold is cited from "that document". The engine reads them with plain `FactBook.get` (`_shared/qs_schedule_engine.py:1602-1604`) and never applies the rule-quote check, so a page-only locator is accepted.
- [Major] The doc says an unmeasurable check makes the result NOT_ASSESSABLE. `_pct_ok` passes an empty population instead (`_shared/qs_schedule_engine.py:1510-1513`). For example, `fs_relationships` passes with zero relationships (`:1755`).
- [Nit] The Fact table leaves out keys the engine asks for: `facts.data_date` (`_shared/qs_schedule_engine.py:1645-1655`) and `file_conflicts.<TABLE|row|field>` (`:1563-1579`).

## contractor/skills/tender-brief/references/schema-contract-spec.md

- [Major] This is a stale copy of the full reference: it differs from `tender-graph/references/schema-contract-spec.md`. Its example sets `"max_scanned_crops_per_pdf": 6` with no semantics (line 9). It lacks `candidate_linker` and the whole "Ingest keys owned by `ingest_tender.py`" section, even though `tender-brief/scripts/ingest_tender.py` (byte-identical to tender-graph's) enforces those keys and exits 2 without them (`:1244,1273,1314`).
- [Major] It carries the same divergences as `tender-graph/references/schema-contract-spec.md`:
  - `word_rows` is missing `x_tolerance`, `min_ruling_len` and `ruling_cluster_tol`
  - the false `percentage_unit_tokens` default of `["%"]`
  - undocumented row-classification defaults (180, 0.78, true/true)
  - missing `pdf_drawing_sets`, `stated_readings`, `contract_form_readings` and `confirmed_boq_pairs`

## contractor/skills/tender-rfi-hunter/SKILL.md

- [Major] (CLAUDE.md §0) The leak guard stops at the first failing RFI with a bare `sys.exit(4)` and stderr text (`tender-rfi-hunter/scripts/export_rfi_logs.py:151-172`). Other blocked RFIs and every finding already read are not reported.
- [Major] (CLAUDE.md §0) A missing disposition emits the envelope without `findings_so_far` or a provisional export (`export_rfi_logs.py:314`).
- [Major] Graph write-back ignores the disposition. Every finding, `DISMISS` included, creates an `RFI:` node and a `CONFLICTS_WITH` edge marked `ENGINEER_CONFIRMED`, and sets the BOQ item's `status_flag` to `RFI_CONFLICT` (`export_rfi_logs.py:255-286`).
- [Nit] Line 72 says an exposure figure is blocked in "any number format". `_leaks_figure` only catches whole-number spellings with separators (`export_rfi_logs.py:54-67`). Scaled or abbreviated forms such as "1.25 million" or "1,250k" pass.
- [Nit] Line 14 says the skill "filters self-answered Preamble items". `hunt_rfi_conflicts.py` filters nothing; it only returns `precedence_excerpts` (`hunt_rfi_conflicts.py:85-89`).

## contractor/skills/tender-rfi-hunter/references/rfi-triage-strategy.md

- [Major] `INTERNAL_NOTE` items are not carried "forward to `dry-cost-builder`". The seed reads only BOQ-item anomalies (`dry-cost-builder/scripts/export_dry_cost_seed.py:78-84,139-142`). It never reads RFI nodes, `CONFLICTS_WITH` edges or `status_flag`.
- [Major] `DISMISS` ("resolved") findings are still written as conflicts. `export_rfi_logs.py:255-286` creates the RFI node and edge and sets `RFI_CONFLICT` on the BOQ item whatever the disposition.

## contractor/skills/boq-packager/SKILL.md

- [Major] Line 55 says "The bill's own contradictions (stated amount vs amount column, unit families) are asked before any RFQ is written." These contradictions are non-blocking `pending_confirmations` (`_shared/qs_excel_engine.py:652-656,664-667`). The RFQ workbooks are still written and moved to `out_dir`, with `result_status: PROVISIONAL` (`boq-packager/scripts/generate_rfq_packages.py:79,219-253,297`). This also breaks CLAUDE.md §0, "only the final deliverable waits", since the RFQs are the deliverable issued to bidders.
- [Major] The "100 % conserved" claim (lines 14 and 45) is overstated.
  - The gate checks only that MEASURED_ITEM ids are assigned (`generate_rfq_packages.py:196-212`). Unassigned RATE_ONLY and PROVISIONAL_SUM rows are dropped silently, and no quantity sum is compared.
  - The result is a fixed string, `"100%_MEASURED_ITEMS_ACCOUNTED"` (`:300`).
  - Provisional-sum rows assigned to a package are left out of its RFQ while `items_count` still counts them (`:231,242`).
  - The module docstring claims an item and quantity check, "Packages + Self-Perform + Provisional Sums == Master BOQ" (`:13`).
- [Major] (CLAUDE.md §2) Make-vs-Buy is not a Fact. `packages`, `master_boq_ids`, `procurement_mode` and `approved_vendors` are read as bare plan values (`generate_rfq_packages.py:128,164-168`) and then stamped `ENGINEER_CONFIRMED` in the graph (`:269,281`).
- [Major] (CLAUDE.md §0) `parse_boq_hierarchy.py:48-54` ends with a bare `sys.exit(3)` and no envelope. When no actionable rows are found, `:74-76` exits 2 and drops every anomaly and reconciliation result it has.
- [Nit] The hidden-rows question cites only the first 10 hidden rows (`generate_rfq_packages.py:95`). The spec says "one question that cites each hidden row".

## contractor/skills/boq-packager/references/attendance-matrix.md

No drift detected.

## contractor/skills/boq-packager/references/schema-contract-spec.md

- [Major] This is a stale copy, identical to `tender-brief/references/schema-contract-spec.md`, and has the same divergences:
  - the `"max_scanned_crops_per_pdf": 6` example (line 9)
  - no `candidate_linker` or ingest-keys section
  - `word_rows` is missing `x_tolerance`, `min_ruling_len` and `ruling_cluster_tol` (`_shared/qs_pdf_vision.py:1388-1424`)
  - the false `percentage_unit_tokens` default of `["%"]` (`_shared/qs_pdf_vision.py:1153-1157`)
  - undocumented row-classification defaults, `_shared/qs_excel_engine.py:1607,1611-1616,1933`
- [Nit] Lines 166-167 say "a plan that references one [excluded hidden row] while the Fact is `false` fails". The packager asks a `packages[...].master_boq_ids[...]` question instead (`generate_rfq_packages.py:171-183`).

## contractor/skills/boq-packager/references/smm-classification-guide.md

No drift detected.

## contractor/skills/bid-leveler/SKILL.md

- [Major] (CLAUDE.md §0) The leveler hides established findings when it stops. `fb.require_complete()` at `bid-leveler/scripts/audit_and_level_bids.py:253` runs after arithmetic errors, quantity tampering, unit differences and RFQ changes have all been computed (`:161-250`). The envelope at `:485` passes none of them (`findings_so_far` is empty and there is no provisional ranking).
- [Major] (CLAUDE.md §2) Step 4 says to "ask the Engineer which bidder (or split award) to lock". The code reads `selected_winner` as a bare value with no provenance (`audit_and_level_bids.py:418`), writes it to the graph as `ENGINEER_CONFIRMED` (`:451,460`), and supports a single bidder only: there is no split award.
- [Major] AVL checks are missing. The description, line 19 and the guide's axis 6 promise a brand-vs-AVL check. The code only echoes a bare `avl_status` (default `NOT_STATED`) and `proposed_brand` (`audit_and_level_bids.py:384,398`). Neither the leveler nor `extract_returned_rfq_quotes.py` compares anything to an AVL.
- [Major] The Gotcha says "All totals and rankings in `Commercial_Leveling` must remain live". The ranking exists only in the JSON (`audit_and_level_bids.py:382-390`). The workbook marks the lowest rate with a static fill (`:353`), and the net rates are static floats with VAT and FX already applied (`:340`), so changing FX or VAT does not reflow.
- [Nit] The extractor stops the whole run at the first undeclared vendor layout (`extract_returned_rfq_quotes.py:128,289`). Tampering alerts already found for earlier vendors are dropped from the envelope (`:458`).

## contractor/skills/bid-leveler/references/leveling-adjustments-guide.md

- [Major] Axis 6, "A proposed brand outside the Approved Vendor List is flagged", is not implemented. The code makes no AVL comparison and only echoes `avl_status` and `proposed_brand` (`bid-leveler/scripts/audit_and_level_bids.py:384,398`).

## contractor/skills/dry-cost-builder/SKILL.md

- [Major] The Gotcha says that changing "a wastage % or crew output updates the entire tender instantly". The workbook has no gang cost or gang output cells: labour is the pre-divided `g_cost / g_out` written as a static float (`dry-cost-builder/scripts/build_dry_cost_workbook.py:132,213`).
- [Major] (CLAUDE.md §2) The module docstring says every "line's quantity and unit" is a Fact. `quantity`, `unit` and `cost_route` are read as bare values (`build_dry_cost_workbook.py:88,94-104`). The seed's `quantity_source` citation (`export_dry_cost_seed.py:114`) is never read, so bill quantities never reach the Provenance sheet.
- [Major] Step 1 says an unresolved conflict from `tender-rfi-hunter` is shown before pricing. The seed never reads RFI nodes, `CONFLICTS_WITH` edges or `status_flag`; only `meta.anomalies` is read (`export_dry_cost_seed.py:78-84,139-142`).
- [Major] "Zero-Blank Gate" and "enforcing zero blank BOQ items" (lines 14 and 37): the builder checks only the lines given in `boq_cost_items` and never compares them with the bill or graph. A line left out of the JSON is silently absent (`build_dry_cost_workbook.py:159-170`).
- [Major] (CLAUDE.md §0) Missing components stop the run with no findings and no provisional totals (`build_dry_cost_workbook.py:170,413`).
- [Nit] The graph is stamped `ENGINEER_CONFIRMED` for every non-plug line, including bill-cited and leveled rates (`build_dry_cost_workbook.py:385`).
- [Nit] Line 35 says quantities cite "their bill cell". PDF-bill items have no cell, so the locator falls back to "Page N (qty column)" (`export_dry_cost_seed.py:99`).

## contractor/skills/dry-cost-builder/references/schema-contract-spec.md

- [Major] This is a stale copy, identical to `boq-packager/references/schema-contract-spec.md`, and has the same divergences:
  - the `"max_scanned_crops_per_pdf": 6` example
  - no `candidate_linker` or ingest-keys section
  - incomplete `word_rows` keys (`_shared/qs_pdf_vision.py:1388-1424`)
  - the false `percentage_unit_tokens` default (`_shared/qs_pdf_vision.py:1153-1157`)
  - undocumented row-classification defaults (`_shared/qs_excel_engine.py:1607,1611-1616,1933`)

## contractor/skills/dry-cost-builder/references/wastage-and-smm-rules.md

No drift detected.

## contractor/skills/commercial-closer/SKILL.md

- [Major] (CLAUDE.md §0) The final deliverable is written while DECISIVE items are still pending. Every client percentage line becomes a DECISIVE `percentage_line_base[...]` item (`commercial-closer/scripts/close_tender_and_writeback.py:109-128,633`). These items never block: `Client_BOQ_Final_Priced.xlsx` is written and the result only says `PROVISIONAL` (`:767-769,795`).
- [Major] Line 20 says the bill's percentage lines are listed "as cited options". The code puts them under `for_information_not_an_option`, with an empty options list (`close_tender_and_writeback.py:94-106,270-283`).
- [Major] (CLAUDE.md §0) The client's percentage lines are found with a hardcoded heuristic. The regex `(\d+(?:[.,]\d+)?)\s*%` (`close_tender_and_writeback.py:133`) misses Arabic-Indic digits and the Arabic "٪" sign. A fixed rule decides that a "%" in a measured line is a specification and not a candidate (`:155-172`).
- [Major] `amount_rounding_mode` accepts ROUND_HALF_EVEN, ROUND_UP and ROUND_DOWN as valid Facts (`close_tender_and_writeback.py:425-429`, `_shared/qs_excel_engine.py:1229-1263`). The write-back then rejects any mode other than ROUND_HALF_UP (`_shared/qs_excel_engine.py:4270-4275`) with a bare exit 2 (`close_tender_and_writeback.py:1035-1037`), after the settlement workbook is already saved (`:758`).
- [Major] The write-back parses the client bill with the default `include_hidden_rows=True` (`_shared/qs_excel_engine.py:4276`, default at `:1438`). Hidden measured rows therefore need selling rates (ZERO_BLANK gate) and receive written rates, whatever `include_hidden_rows` ruling was given upstream.
- [Nit] `Executive_Settlement!B7` ("Target Measured Selling Sum") is `=SUM(B2:B6)`, the required sum. The JSON `target` includes `target_cover_surplus` (`close_tender_and_writeback.py:998-1000` vs `:697-714`). So the workbook's B9 "Rate-Rounding Variance" equals `rounding_variance` + `target_cover_surplus`, not the JSON value.

## contractor/skills/commercial-closer/references/commercial-closure-guide.md

- [Major] (CLAUDE.md §2) Rule 6 says `model_definition` lists the conventions applied, but several built-in conventions are not listed in `MODEL_DEFINITION` (`commercial-closer/scripts/close_tender_and_writeback.py:66-77`):
  - The retention limit is applied to target + provisional sums, even when provisional sums are excluded from the cash flow (`:564`). This is a base assumed in code; the advance base, by contrast, is asked.
  - Advance recovery starts on cumulative certified value strictly above the threshold (`:571`).
  - Retention releases are counted from month `duration` (`:599`).
  - Month 0 is included in the interest horizon (`:601-608`).
- [Major] (CLAUDE.md §2) Rule 5 says the rounding mode is "stated, not assumed". It has no rule-quote check (`close_tender_and_writeback.py:421-429`), and three of its four accepted modes fail at write-back (`_shared/qs_excel_engine.py:4270-4275`).

## contractor/skills/qto-takeoff-verifier/SKILL.md

- [Blocker] (CLAUDE.md §2) The Gotcha says the measured quantity is "never a fabricated `0`". A mapped `CAD_BLOCK` that exists in no drawing (not inserted, not defined, files readable) measures `0` and is classed as a normal variance. It should be `NO_MODEL_SOURCE` (`qto-takeoff-verifier/scripts/reconcile_qto_vs_boq.py:448-456`).
- [Major] Line 40 says the run stops with `UNIT_CHECK_REQUIRED` "when the declared length unit contradicts the model's own magnitudes". The check runs only when the Agent sets the undocumented `ask_length_unit`, or when a cited envelope is supplied (`reconcile_qto_vs_boq.py:336-338`, `_shared/qs_qto_engine.py:581-601`). There is no automatic contradiction detection.
- [Major] The documented config is incomplete. Undocumented keys change the result: `ifc_files[].ask_length_unit` and the plausibility envelopes `ifc_storey_height_m`, `ifc_door_width_m`, `ifc_door_height_m` and `ifc_wall_thickness_m` (`reconcile_qto_vs_boq.py:338,527-529`). Item 6 lists only `dxf_extent_m` and `ifc_median_length_m`.
- [Major] (CLAUDE.md §2) `tolerance_pct` and `contract_type` are read with plain `FactBook.get` (`reconcile_qto_vs_boq.py:503-512,603`). No rule-quote check applies, although `tolerance_pct` is a flag threshold.
- [Nit] Workflow step 1 says to read "the IFC `unit_check`" from the probe. The probe returns `unit_evidence` only (`_shared/qs_qto_engine.py:669`).
- [Nit] EITL statuses, which the doc says are "not variances", are still written to the graph as `RFI:QTO-nnn` `CONFLICTS_WITH` nodes (`reconcile_qto_vs_boq.py:679-694`). The node IDs are positional, so re-runs overwrite unrelated RFIs.

## contractor/skills/qto-takeoff-verifier/references/qto-reconciliation-rules.md

- [Major] Line 43 says "occurrence sets override type-level sets of the same name". The code treats a type-vs-occurrence difference as a DOCUMENT_CONFLICT, which is not summed until `type_occurrence_resolution` is given (`_shared/qs_qto_engine.py:359-372`, `qto-takeoff-verifier/scripts/reconcile_qto_vs_boq.py:371-397,482`).
- [Major] The `NO_MODEL_SOURCE` row says "Mapped layer, block or IFC class is absent". An absent block is not given that status; it measures 0 (`reconcile_qto_vs_boq.py:448-456`).
- [Nit] The config contract does not list `outline_closing_tolerance`, `drawing_check`, `documented_length_units`, `length_unit_check`, `ask_length_unit`, `type_occurrence_resolution` or the four extra IFC envelopes. The code reads all of them (`reconcile_qto_vs_boq.py:237-238,285,333,338,350,381,527-529`).

## contractor/skills/xlsx/SKILL.md

- [Blocker] The mandatory command in Step 4, `recalc_and_validate_xlsx.py --xlsx "<workbook.xlsx>" --boq-audit`, always fails. The script exits 2 when `--boq-audit` is given without `--schema-json` (`xlsx/scripts/recalc_and_validate_xlsx.py:52-59`).
- [Major] Step 4 says the audit asks the bill's own contradictions with exit 3 (amount in words or figures vs the amount column, two amounts in a description, unit families). These are non-blocking `pending_confirmations`, returned with exit 0 (`recalc_and_validate_xlsx.py:63-81`, `_shared/qs_excel_engine.py:652-667`). Exit 3 happens only for undeclared currency or decimal conventions.
- [Major] Missing features. The description claims `.csv` support and "enforcing financial cell color coding". The script handles neither: there is no CSV path and no colour audit or enforcement anywhere (`recalc_and_validate_xlsx.py:38-82`).
- [Nit] Errors are capped at 100 entries but reported as `total_errors = len(errors_found)` (`_shared/qs_excel_engine.py:4098,4113`), so more than 100 errors still reads as 100. The "unbalanced parentheses" check runs only in the static scan used when LibreOffice is absent (`:4118-4135,4138`).

## contractor/skills/xlsx/references/qs-spreadsheet-standards.md

- [Major] Number formats do not follow `brand/OUTPUTS.md` §3.4 (money `#,##0.00;(#,##0.00);"-"`). Generated workbooks use `#,##0.00` and `#,##0.00##` (for example `bid-leveler/scripts/audit_and_level_bids.py:333,343,378`, `commercial-closer/scripts/close_tender_and_writeback.py:942,957,1006`, `boq-packager/scripts/generate_rfq_packages.py:419`). The QTO workbook also uses `0.0###%` (`qto-takeoff-verifier/scripts/reconcile_qto_vs_boq.py:656`).
- [Nit] The colour convention is not applied everywhere:
  - Cross-sheet links are not green in the closer's `Executive_Settlement` (`close_tender_and_writeback.py:993-1008`).
  - Hardcoded inputs are not blue on cream in the closer's preliminaries and cash-flow inputs (`:938-957`) or in the QTO workbook (`reconcile_qto_vs_boq.py:652-656`).

## contractor/skills/pdf/SKILL.md

- [Major] Step 2 says to read "`pdfplumber` tables directly from the JSON output". The triage CLI never sets `extract_ruled_tables` (`pdf/scripts/pdf_triage_and_crop.py:136-140`), so `extracted_tables` is always empty. Even when enabled, the engine skips PDFs over 80 pages (`_shared/qs_pdf_vision.py:769`).
- [Major] The "300-DPI" crops are not 300 DPI. Effective resolution is capped by a hardcoded 3200-pixel long edge, `min(dpi, max(120, 3200*72/max_dim))` (`_shared/qs_pdf_vision.py:808`): an A4 page gets about 273 DPI and an A1 drawing 120 DPI.
- [Major] (CLAUDE.md §0/§2) Triage relies on undisclosed limits:
  - only the first 40 scanned pages are cropped (`_shared/qs_pdf_vision.py:753,804`)
  - page text is cut at 5,000 characters and the bookmark list at 120 entries (`:754,763,829`)
  - a page with fewer than 45 characters is classed `SCANNED_NEEDS_VISION` (`:750,782`), so a scanned sheet with a short text title block is never cropped
- [Major] The description, line 19 and `compatibility` (pypdf, reportlab) promise splitting, merging and PDF generation. No such code exists in `pdf/scripts/`.

## contractor/skills/pdf/references/tender-pdf-workflows.md

- [Major] Step 2 reads extracted pdfplumber tables, but triage never extracts them (`pdf/scripts/pdf_triage_and_crop.py:136-140`, `_shared/qs_pdf_vision.py:752,769`).
- [Major] Step 3 opens a "300 DPI" crop, but crops are capped at a 3200-pixel long edge and at 40 pages per PDF (`_shared/qs_pdf_vision.py:753,808`).

## contractor/skills/docx/SKILL.md

- [Major] The description and line 19 promise "genuine OOXML Tracked-Change Contract Redlines on Particular Conditions" and "Marking up Particular Conditions of Contract". The builder only creates a new document (`docx/scripts/build_and_validate_docx.py:117`) and adds standalone `<w:del>`/`<w:ins>` paragraphs (`:30-66,140-149`). It cannot open and redline an existing contract `.docx`.
- [Nit] Deleted text is changed before it is tracked: a trailing space is appended (`build_and_validate_docx.py:50`).

## contractor/skills/docx/references/contract-redlining-guide.md

No drift detected.

## contractor/skills/pptx/SKILL.md

- [Major] (CLAUDE.md §2) Line 25 says every figure is "taken from a deliverable or tender document". The spec has no citation field, and `build_adjudication_pptx.py:56-76` renders bullets as given with no provenance.
- [Nit] The Gotcha asks to confirm the audience (Internal Management vs Client Technical Presentation). No `audience` field exists, and nothing guards against margin slides (`pptx/scripts/build_adjudication_pptx.py:28-85`).
- [Nit] The description promises Go/No-Go and Pareto summaries. The builder only lays out title and bullet text slides: it reads no `score_gonogo` or dry-cost output and renders no tables or charts.

## contractor/skills/company-branding/SKILL.md

- [Major] Most profile keys are ignored. The description promises the company name in Arabic and English, a logo, typography, accent and alert colours, and a header or footer stamp. The script uses only `company_name_en`, `primary_hex`, `font_heading` and `header_tagline` (`company-branding/scripts/apply_contractor_brand.py:40-75`). It ignores `company_name_ar`, `accent_hex`, `alert_hex` and `font_body` from `assets/default-brand-profile.json`, and writes no footer or logo.
- [Major] The description lists "RFI logs" as targets. `Consultant_RFI_Log.xlsx` has no Provenance sheet and no generated-marker keyword (`tender-rfi-hunter/scripts/export_rfi_logs.py:125-193`), so branding refuses it with exit 2 (`apply_contractor_brand.py:58-65`).
- [Nit] The Gotcha says brand colours go to "table headers, cover sheets, and page headers only". The script fills row 1 of every sheet with the header style (`apply_contractor_brand.py:76-79`). That includes data rows, such as the `Package Code` row of the RFQ `Instructions_&_Attendance` sheet (`boq-packager/scripts/generate_rfq_packages.py:358`), and the Provenance sheet.

# Part: consultant-client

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

# Part: subcontractor-claims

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

# Part: supplier-lender-root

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
