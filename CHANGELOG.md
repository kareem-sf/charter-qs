# Changelog

## [3.0.0] - 2026-12-04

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

### Changed
- CI now verifies vendored-copy parity (`sync_skills.py --verify`) instead of silently rewriting it, adds a Windows job, and runs real headless-Chromium checks of the HTML hub.
- The 25k-node FTS5 latency gate is judged on the median of three warm measurement rounds, so shared-runner noise no longer causes random failures while the thresholds stay unchanged.
- Added `tests/test_role_packs_e2e.py` and `tests/test_tender_map_browser.py` (12 new tests covering the Consultant, Subcontractor and Client packs and every fix above).

## [2.2.0] - 2026-12-04

### Added
- **Zero-Hardcode Schema-Bound PDF BOQ Table Extractor (`parse_pdf_boq_with_schema`)**: Extracts structured `BOQ_ITEM` hierarchies directly from PDF-only Schedules of Quantities with full `REV-00 -> REV-01+` Addendum diffing.
- **4-Pass Renumbering-Resilient Addendum Alignment**: Absorbs mid-section item insertions, renumberings, and duplicate-item deletions with zero false hallucinations while preserving `STALE_PACKAGE_ALERT` triggers.
- **Uncached Chained Formula & Multilingual Number Engine**: Evaluates `openpyxl` uncached arithmetic & cross-sheet formulas via safe AST/ref resolution and parses Eastern Arabic-Indic (`٠-٩`), Persian (`۰-۹`), BiDi marks, space/EU separators, and accounting parentheses negatives.
- **Subcontractor Sabotage Defense & Print-Ready Landscape Workbooks**: Catches RFQ quantity tampering alongside extension fraud, and auto-computes multi-line row heights with A4 Landscape `fitToWidth=1` across all generated Excel deliverables.
- **Cross-Platform User-Space Installer (`scripts/install_local.py`) & Artificial-Analysis Extreme Gauntlet (`evals/artificial_analysis_extreme_evals.py`)**.

## [2.1.0] - 2026-12-04

### Added
- **100% Zero-Hardcode Two-Pass Agentic Schema-Binding** & **Minimalist Monochrome 6-Tab Project Intelligence Hub (`tender-map.html`)**.

## [1.0.0] - 2026-12-03

### Added
- Initial public release of **CharterQS (`charter-qs`)** Main Contractor (`contractor/`) plugin & skill suite (12 self-contained skills).
