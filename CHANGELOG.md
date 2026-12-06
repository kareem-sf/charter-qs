# Changelog

## [Unreleased]

### Added
- **Agentic real-project evaluation** (`evals/agentic/`): agents run the skills on real, published tender documents and grade every figure against oracles outside CharterQS (printed totals, LibreOffice, IfcOpenShell, MPXJ, independent recomputation), with ratcheting tiers T1 to T5+. Each agent records its corpus with source URL and SHA-256; raw third-party files are never committed.
- **Consultant / PQS** (4 -> 6): `interim-valuation-certifier` (IPC with retention limit, advance recovery, materials on site, applied-vs-certified register) and `variation-and-final-account`.
- **Client / Employer** (3 -> 5): `change-control-board` (delegated authority, contingency drawdown, growth cap, split changes) and `drawdown-and-retention-ledger`.
- **Subcontractor** (3 -> 5): `subcontract-terms-risk-review` and `subcontract-payment-application`.
- **Claims & Disputes role pack** (new, 4 skills): `claims-router`, `delay-analysis-tia` (P6 time impact analysis, CPM verified against P6 stored dates), `delay-quantum`, `notice-time-bar-tracker`.
- **New identity** (`brand/`): datum-target mark and bilingual lockups, design tokens with role colours, WCAG 2.2-checked palette (150/150 pairs), colour-blind-safe chart palette, restyled offline `tender-map.html` (light/dark, Arabic RTL, 0 axe violations), README rewrite, `BRAND.md` and `OUTPUTS.md`.
- **Excel / PDF engine**: legacy `.xls` through read-only LibreOffice conversion; `word_rows` / `table_settings` for column-ruled PDF Schedules of Quantities; `row_semantics` keys for heading, provisional-sum and percentage rows.
- `scripts/build_llms_full.py` regenerates `llms-full.txt` and gates drift in CI.

### Changed
- **Strict EITL rule enforced in every engine** (`_shared/qs_eitl.py`): every value that can change a number or a decision is a Fact `{value, source}` cited from the documents or confirmed by the Engineer. A missing or unsourced Fact stops with exit `3` and a `NEEDS_ENGINEER` envelope whose `ask_now` is one bilingual question; every engine writes a provenance ledger and a `Provenance` sheet. 158 rule violations were removed across the five packs (B1 59, B2 27, B3 36, B4 36 per the round-02 logs) (V-01..V-30 from the independent red-team baseline plus sites found by each owner), e.g. award-gate 3 bidders / 10% security, logistic S-curve, 100% retention release, DCMA 44-day / 5% thresholds, Go/No-Go weights, QTO 5% tolerance, 8 h/day, FIDIC "28 days", tax basis EXCLUSIVE, built-in currency list.
- `recalculate_and_verify_xlsx` and every reconciler report `NOT_VERIFIED` (never `ok`) when LibreOffice did not recalculate the workbook.
- Numbers typed as text in external workbooks are parsed only when the decimal mark is unambiguous; `1,250` / `1.250` are refused, not read as 1250 or 1.25.
- `to_decimal(..., decimal_comma_mode="false", currency_tokens=None)`: no built-in currency list; `WorkbookAuditReport.open_questions` / `require_complete()`; `data_start_row` and PDF `word_rows` geometry are required; `description_position: "above"`; new anomaly types `AMOUNT_FORMULA_NOT_CALCULATED`, `EXTENSION_ROUNDING_UNDECLARED`, `PERCENTAGE_EXTENSION_RULE_UNDECLARED`; `extract_returned_rfq_quotes.py` drops `--plug-strategy`; docx needs `title`, pptx needs `project_title`.
- Primavera / MS Project: blank status, type, duration, relationship type or lag cells are never filled with a P6/MSP default; schedule checks report NOT_ASSESSABLE and the delay engine stops with `XER_FIELD_MISSING` until the Engineer confirms the exact cell (`xer_field_values`).
- `delay-analysis-tia` adds windows analysis and writes `Delay_Analysis.xlsx` (was `TIA_Report.xlsx`).
- Skill counts, role lists and installer/release role packs are discovered from `marketplace.json` and the `SKILL.md` files on disk instead of hard-coded numbers.
- Wording: "source-available" instead of "open-source" (the licence is non-commercial) and no "Chartered-grade" claim; unverifiable benchmark badges were removed from the README.

### Fixed (found by real-project evals)
- tender-brief completeness audit now inventories `.xls` BOQs and `.xml` schedules and lists every skipped file in `excluded_paths`.
- MS Project `CurrentDate` was used as the data date (33 of 33 activities flagged invalid on a real file); revision diffs paired look-alike BOQ rows by order (now `AMBIGUOUS_MATCH`); the PTE auditor would have deleted a live hidden bill and blanked 70 published rates on a real percentage BoQ; change-control growth was rounded before the cap test (15.004% passed a 15% cap).
- **Main Contractor** (19 defects): hidden bound bills skipped, far-right formula columns invisible, narrative rows counted as items, text quantities silently dropped, local currency prefixes (R, Rs, KShs) unparsed, a provisional sum without an amount carried at zero (now an EITL stop), column-ruled PDF pages collapsed into one row, next-line descriptions dropped, hidden measured rows vanishing from RFQs, an empty PDF extraction reported as ready to price, and more (see `evals/agentic/rounds/round-01/A1.md`).
- **Consultant / Client**: tender evaluation crashed without a pre-tender estimate, silently merged duplicate item codes and ignored percentage and owner-fixed items; the NRM1 add-on order was hard-coded (24,462.92 short on a real cost plan); the CapEx S-curve was hard-coded and released retention in one month; the award gate applied default thresholds silently.
- **Subcontractor / Schedules**: the attendance auditor crashed on PDF schedules and returned note rows as line items on a real BOQ; the quotation filler crashed on a hard-coded key; progressed P6 activities used the wrong start date and a missing options table silently fell back to defaults.

### Changed
- **License**: relicensed from MIT to the PolyForm Noncommercial License 1.0.0. Personal, educational and non-commercial use stays free; commercial use by companies requires a paid commercial license. Version 0.0.1 remains under MIT.

## [0.0.1] - 2026-12-04

First public release.

### Added
- **Complete 4-Role Construction Ecosystem (`24` Self-Contained Skills)**: Expanded CharterQS from `12` Main Contractor skills to `24` self-contained skills across **`contractor/` (`14`)**, **`consultant/` (`4`)**, **`subcontractor/` (`3`)**, and **`client/` (`3`)** with native plugin manifests (`.claude-plugin`, `.cursor-plugin`, `gemini-extension.json`, `.agents`).
- **Native Primavera P6 (`.xer`) & MS Project (`.xml`) Engine + DCMA 14-Point Auditor (`_shared/qs_schedule_engine.py`)**: Multi-calendar duration/float normalization, hammock/summary filtering, milestone-aware open-end detection, negative-lag lead & hard-constraint traps, and `SCHEDULE_ACTIVITY` / `PRECEDES_ACTIVITY` graph ingestion.
- **Full CAD (`.dxf`) Multi-Geometry & BIM (`.ifc` `IfcElementQuantity`) QTO Reconciler (`qto-takeoff-verifier`)**: Computes exact `Decimal` quantities across `LINE`, `ARC`, `CIRCLE`, open/closed `LWPOLYLINE`, `INSERT` blocks, and STEP-21 `IfcQuantityVolume`/`Area`/`Length`/`Weight`/`Count`, reconciling variances against Client BOQ (`REMEASURED` vs `LUMP_SUM`) and injecting Graph RFIs.
- **Commercial Closer, Logistic S-Curve Financing & Penny-Exact Client BOQ Write-Back (`commercial-closer`)**: Site Preliminaries build-up, monthly cash-flow `S-Curve` & net financing cost calculator, differential trade markup spreader, penny-rounding reconciler, non-destructive Client `.xlsx` BOQ rate write-back (`0` non-rate cell mutations), and `SUBMITTED_SELLING_RATE` tracking in `tender-map.html`.
- **Subcontractor RFQ Extraction & Stealth Tampering Defense (`extract_returned_rfq_quotes.py` + `export_dry_cost_seed.py`)**: Automatically extracts returned `RFQ_*.xlsx` quotes, catches stealth unit/quantity/description tampering, and bridges leveled quotes directly into `Master_Dry_Cost_Workbook.xlsx`.
- **Consultant PQS & Client Governance Suites + World-Class Omnibus Gauntlet (`evals/world_class_omnibus_gauntlet.py`)**: RICS NRM1 GIFA Cost Plan, Pre-Publication Hidden-Sheet/Rate-Leak Sanitizer, PQS Front-Loading & Non-PS Discount Evaluator, Employer CapEx Drawdown S-Curve, Board Award Governance Gate, and 16-assertion 4-Party Closed-Loop Simulation (`16/16` passed).

### Fixed (pre-release audit)
- **Packaging**: `pip install -e .` failed on setuptools flat-layout auto-discovery; the project now declares its build backend and installs dependencies only.
- **Tender evaluation**: a bid with unpriced items had a lower total and was returned as `lowest_corrected_bidder`. Incomplete bids are now marked `INCOMPLETE_UNPRICED_ITEMS`, ranked after complete bids, and never recommended.
- **Subcontractor quotes**: `gross_margin_pct` was applied as a markup on cost. The builder now takes exactly one of `markup_pct` (on cost) or `gross_margin_pct` (on selling price, sell = cost / (1 - m)).
- **HTML hub XSS**: embedded JSON only neutralised the exact lowercase `</script>`. All `<`, `>`, `&`, U+2028 and U+2029 are now JSON-escaped, so case variants, `<!--` and `onerror` payloads stay inert (verified in headless Chromium).
- **Primavera P6**: relationship lags are converted with the successor activity's calendar instead of a fixed 8 h day; `.xer` files exported in Windows code pages are decoded without silent character replacement (`source_encoding` is reported).
- **MS Project**: durations honour `MinutesPerDay` and include minutes (`PT7H30M0S`), and lags are reported in working days.
- **Bid leveler**: peer statistics and plugged rates use exact `Decimal` with `ROUND_HALF_UP` instead of binary-float `round()`.
- **RFI price-leak guard**: no longer crashes on formatted exposures such as `"1,250,000"`, and catches EU, space, apostrophe and Arabic-Indic grouped figures with whole-number matching.
- **CapEx model & award gate**: amounts are cent-rounded identically in the workbook and in Python, percentages outside 0 to 100 and non-positive budgets fail closed, and competition / security thresholds are explicit inputs (`thresholds_applied`).
- **NRM1 cost plan**: percentages and GIFA are written into formulas as exact decimal text instead of floats.
- **Windows**: CLIs emit UTF-8 regardless of the console code page, subprocess output is decoded as UTF-8, LibreOffice is discovered in standard install folders (or `CHARTERQS_SOFFICE`) with a valid `file:///` profile URL, release bundles use `/` archive paths, and the installer clears read-only files.
- **Installer safety**: `install_local.py` no longer deletes a same-named skill folder (e.g. `pdf`, `xlsx`) that was not installed by CharterQS unless `--force` is given.
- **LibreOffice failures**: a timeout or failed recalculation no longer crashes or masquerades as a LibreOffice result; the static check's verdict is returned with `engine: static_xml_fallback`.
- **Optional benchmarks**: the fixture-based suites print setup instructions and exit cleanly instead of raising tracebacks, and no longer read or write folders outside the repository by default.
- **PDF & Vision OCR hardening**: aligned multi-line PDF cells split deterministically with parent code inheritance and continuation text merging; unaligned multi-line or unreadable quantities fail closed and block `pricing_ready`; bookmarkless 30+-page PDFs discover tables across the full document and suppress merged subtotal banners; `verify_vision_quote_math` closes 7 false-OK traps (empty items, missing qty/rate, multi-line qty, unverified totals).
- **Excel engine & write-back hardening**: resolves sheet-name collisions in `item_id` generation and Client BOQ write-back, enforces atomic zero-blank write-back rollback (leaving no partial output on failure), hardens `to_decimal` rejection of ambiguous/corrupt tokens, fixes zero-qty `SUM` formula / unresolvable rate-only / negative amount auditing, and preserves tail-row accuracy when workbook probes truncate large scans.
- **Commercial, Bid Leveler, BOQ Packager & PQS hardening**: `commercial-closer` achieves exact `0.00` penny drift across 1,200+ fractional-quantity items and handles `lag > duration` with zero markup; `bid-leveler` enforces strict zero-assumption FX, VAT, confirmed-zero rate, and custom plug-rate gates; `boq-packager` rolls back atomically with zero leaked files on invalid IDs or conservation failure; `pte-and-boq-auditor` strips `veryHidden` tabs, hardcoded PTE amounts, confidential comments, and dangling defined names while preserving formulas and Provisional Sums; `tender-evaluation-report` validates `discount_pct` bounds and marks incomplete bids `"UNRANKED"`.
- **CAD (`.dxf`), BIM (`.ifc`) & Schedule DCMA-14 hardening**: DXF takeoff honors `$INSUNITS` scaling (`mm -> m`), computes `LWPOLYLINE` bulge arcs accurately, and traverses nested `INSERT` blocks; IFC STEP-21 streaming handles multi-line entities, comments, escaped quotes, and `\X2\...\X0\` Arabic Unicode escapes searchable via FTS5; Primavera `.xer` auto-decodes Arabic `cp1256` and Western `cp1252` without mojibake; DCMA-14 fails closed on empty schedules, circular dependency cycles (including self-loops), and dangling predecessors.
- **Bilingual Arabic/English skill routing**: enriched all 24 `SKILL.md` descriptions for `100%` top-2 accuracy across `48` pure-Arabic and `48` English paraphrases with OOD cosine `< 0.06` and max pairwise similarity `0.262`.

### Changed
- CI now verifies vendored-copy parity (`sync_skills.py --verify`) instead of silently rewriting it, adds a Windows job, runs real headless-Chromium checks of the HTML hub, and runs `evals/brutal_adversarial_gauntlet.py` (`35/35` across 9 adversarial & extreme-scale pillars) on every push.
- The 25k-node FTS5 latency gate is judged on the median of three warm measurement rounds, so shared-runner noise no longer causes random failures while the thresholds stay unchanged.
- Added `tests/test_role_packs_e2e.py`, `tests/test_tender_map_browser.py`, `tests/test_hardening_regressions.py` (`22` regression tests), and `evals/brutal_adversarial_gauntlet.py` (`35` adversarial & extreme-scale cases).
