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
