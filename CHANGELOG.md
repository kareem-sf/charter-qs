# Changelog

## [Unreleased]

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
