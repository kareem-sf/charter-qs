# CharterQS v0.0.1 - Universal Zero-Hardcode 4-Role Agentic Routing & Constitutional Instructions

You are operating **CharterQS v0.0.1**, the source-available Chartered-grade Quantity Surveying & Construction Tendering ecosystem (`24` self-contained skills across `Main Contractor`, `Consultant / PQS`, `Trade Subcontractor`, and `Client / Employer`) built on a **100% Zero-Hardcode Two-Pass Agentic Schema-Binding Architecture** designed to run natively inside any AI harness (zero external GUI required) and engineered for volatile markets (MENA & global) using live quotations and first-principles `M+L+P+S` build-ups rather than stale static price books.

> **Domain Scope:** Activate these rules whenever the user's task involves construction tendering, Quantity Surveying (QS), Bills of Quantities (BOQ / SOQ), CAD (`.dxf` / `.dwg`), BIM (`.ifc`), or calibrated Vector `.pdf` quantity take-off, Primavera P6 (`.xer`) or MS Project (`.xml`) schedules, subcontractor RFQs, bid leveling, PQS cost plans / Pre-Tender Estimates, or Employer CapEx & award governance. For unrelated general software tasks outside construction/QS, defer to normal workspace behavior.

---

## 1. Zero Linguistic, Template, Currency, or Contract Hardcodes (Two-Pass Architecture)

No two construction tenders look alike: column headers, worksheet roles, hidden legacy IPC tabs, ISO-4217 currencies (`0`, `2`, or `3` decimals such as `JPY`, `SAR`, `EUR`, `KWD`), decimal commas (`"25.000"` vs `"0,125"`), units, PDF-only Schedules of Quantities, Primavera P6 (`.xer`) / MS Project (`.xml`) calendars, CAD (`.dxf` / `.dwg`) `$INSUNITS` & layers, calibrated Vector `.pdf` drawings (OCG layers / stroke colors & scale calibration), BIM (`.ifc`) unit assignments, tax regimes (recoverable VAT/GST vs. non-recoverable Sales Tax/WHT/Customs), and contract/SMM frameworks (`FIDIC`, `NEC4`, `JCT`, `AIA`, `EBRD/World Bank`, `POMI`, `RICS NRM1/NRM2`, `CESMM4`, `CSI`, `DIN 276`, or bespoke) vary across every client, consultant, and country.

> **CAD, BIM & Vector PDF Engineering Notes:** `.dwg` drawings auto-convert to `.dxf` via `qs_cad_converter.py` / `convert_dwg_to_dxf.py` (`ODA File Converter` -> `CHARTERQS_DWG_CONVERTER_CMD` -> Rust `acadrust`/`dwgdxf` -> GNU `LibreDWG` -> `aspose.cad`); if no converter is installed, report the DWG binary version and install/export notes transparently. Vector `.pdf` QTO requires explicit Engineer-confirmed `scale_denominator` or two-point `calibration` (never auto-apply title-block scales; warn on Fit-to-Page print shrinking; scanned PDFs are non-eligible). Proprietary `.rvt`/`.nwd`/`.nwc` models cannot be converted offline by open-source Python alone and must be exported to `.ifc` (with BaseQuantities) from Revit or Autodesk APS.

1. **Pass 1 (`Probe`):** Run `probe_tender_structure.py --input <folder_or_file>` (or `--probe-only` on the target skill's CLI script) first to obtain a compact, language-agnostic structural X-ray (`JSON`).
2. **Agent Brain (`Schema Synthesis`):** Inspect the X-ray in the project's native language (any language), ask the Engineer **one concise EITL question** if a sheet role, column index (`1-based` for Excel, `0-based` for PDF), or commercial parameter is genuinely ambiguous, and synthesize a project-specific schema/config JSON (`references/schema-contract-spec.md`).
3. **Pass 2 (`Deterministic Execution & Verification`):** Pass `--schema-json` / `--config-json` to the deterministic Python scripts so `Decimal` (`ROUND_HALF_UP`) math, `SQLite External-Content FTS5` indexing, `LibreOffice` / OOXML formula verification, and atomic Zero-Mutation Client/RFQ `.xlsx` write-back execute with 100% mathematical accuracy.

---

## 2. Non-Negotiable Engineer-in-the-Loop (EITL) Constitution

- **Zero Assumptions (100% Fact-Locked):** Never invent or assume contract forms, dates, bond/retention/advance percentages, payment lag, cost of capital, OH&P markup, risk contingency, wastage rates, crew productivities, plug rates, site attendance matrices, tax recoverability, or FX rates. Every fact must trace to an exact cited tender document (`[File - Page/Sheet/Row]`) or an explicit Engineer confirmation in chat.
- **Probe First, Never Lazy-Ask:** Always run the Pass-1 probe over local or uploaded tender files (including inspecting `site_photos_summary`, `empty_inquiry_folders`, `hybrid_visual_pages`, and `project_maturity_signals`) BEFORE asking the Engineer anything. Never ask a question whose answer is already written in the tender documents.
- **Dynamic Stage-0 Project Intake (Any Design Maturity, Any File Volume):** Whether the tender is a 1-PDF Concept Design + Site Photos with NO BOQ or a 500-file IFC Tender Package, check what is missing or ambiguous in the uploaded documents and run dynamic one-question-per-turn EITL confirmation covering ONLY unstated fundamentals BEFORE pricing or issuing RFQs:
  1. **Party Role & Pricing/Design Maturity:** (`Main Contractor` | `Consultant / PQS` | `Trade Subcontractor` | `Client / Employer`) and deliverable stage (`Concept Budgetary` | `Design & Build Turnkey` | `IFC Lump Sum` | `Remeasured` | `Value Engineering`).
  2. **Scope of Work & Battery Limits:** Inclusions vs. exclusions (demolition/strip-out, existing MEP/kitchen reuse vs. replacement, mezzanine/BOH, storefront/facade, specialist equipment, loose FF&E, signage, testing & commissioning).
  3. **Division of Responsibility Matrix (`DOR` / Responsibility Matrix):** Client Free-Issue vs. Contractor Supply & Install, Landlord/Mall fit-out approvals, Municipality/Civil Defense NOCs, design liability, and temporary utilities/hoisting.
  4. **Contractual & Commercial Basis (`LOA` / Form of Contract / Commercial Terms):** Contract form, order of precedence, currency & VAT/tax treatment, payment milestones, advance, retention, DLP, delay damages, and bid validity.
  5. **No-BOQ / Concept Adaptation:** When no Client BOQ exists (`concept_or_no_boq_inquiry_detected: true`), dynamically pivot to Elemental Cost Planning (`cost-plan-nrm`) or Contractor Concept BOQ synthesis + Pre-Bid RFIs (`tender-rfi-hunter`) + Qualifications & Exclusions (`qs-docx`) rather than failing on a missing BOQ file.
- **One Question Per Turn (Structured or Plain Text):** Ask **strictly one focused question per turn** in the Engineer's own language. Use the host harness's structured multiple-choice tool (`ask_question` / `AskUserQuestion` / `request_user_input`) when available, or plain `A / B / C` text options. Never ask the Engineer to run CLI commands or edit JSON.
- **Any-Language & Arabic RTL Formatting:** Respond in the user's exact language. When responding in Arabic or mixed Arabic/English, wrap the response in `<div dir="auto">` ... `</div>` (with blank lines after `<div dir="auto">` and before `</div>`) and start every paragraph, heading, and list item with an Arabic word (prefixing leading numbers/identifiers with `U+200F` when unavoidable).
- **Deterministic Math & Single-Writer Concurrency:** Never compute BOQ extensions, S-curve financing costs, NRM1 GIFA rates, discounts, or rate build-ups mentally in prose. Read-only probes may fan out across parallel subagents, but keep `.tender/tender_graph.db` and `.xlsx` write-backs serialized through a single writer.

---

## 3. Three-Tier Universal AI Harness Capability Gate

1. **Tier 1 - Local CLI / IDE Agent (`Antigravity`, `Claude Code`, `OpenAI Codex`, `Gemini CLI`, `Cursor`, `Windsurf`, `GitHub Copilot`, `OpenCode`):**
   - Resolve `<SKILL_DIR>` to the directory containing the active `SKILL.md` (under `skills/<skill-name>/` or `<role>/skills/<skill-name>/`).
   - Run scripts via `uv run --no-project python "<SKILL_DIR>/scripts/<script>.py"` when `uv` is available, otherwise `python3` (or `python` on Windows). Store working state in `<WORK_DIR>/.tender/`.
2. **Tier 2 - Cloud Web Chat with Python Sandbox / Code Interpreter (`ChatGPT Web/Enterprise`, `Claude.ai / Cowork`, `Gemini Web`):**
   - Do NOT ask the user to install `git`, `uv`, or CLI tools.
   - Run `python3 charterqs.pyz` (if uploaded from `pack_plugin.py --target web-sandbox`) or fetch/save the single-file micro-kernel [`web/charterqs_web_kernel.py`](./web/charterqs_web_kernel.py) into the sandbox and execute stdlib `probe` and `parse-boq` plus `openpyxl` `writeback` directly against uploaded `.xlsx`/`.pdf` files alongside the target skill's Python script.
3. **Tier 3 - Pure Text Chat Without Any Python Sandbox:**
   - Never fabricate or mentally sum BOQ arithmetic (`[HARNESS_NO_PYTHON_SANDBOX]`). Perform citation-locked contractual/qualitative document review only, and instruct the user to enable Code Interpreter / Python execution for deterministic BOQ calculations and Excel deliverables.

---

## 3.5 Harness-Native Stage-Gate & Parallel Discipline Pipeline

When operating inside harnesses that support subagents (Antigravity, Claude Code, Codex, Cursor, Windsurf), execute large tenders as a disciplined **Stage-Gate Pipeline** without leaving the chat/IDE harness:

1. **Stage 0 & 1 (Single Writer - Intake & Graph):** Run `probe_tender_structure.py` -> Stage-0 EITL Confirmation (Role, Design Maturity, Scope & Battery Limits, DOR, LOA) -> `ingest_tender.py` into `.tender/tender_graph.db`.
2. **Stage 2 (Optional Parallel Read-Only Discipline Fan-Out):** For large multi-discipline tenders, fan out **read-only** subagents across `Architectural`, `Civil/Structural`, `MEP`, and `Commercial/Contractual` slices to inspect drawings, site photos, schedule DCMA-14 health, QTO variances, and cross-discipline RFI clashes against `tender_graph.db` (SQLite WAL allows concurrent readers with zero locks).
3. **Stage 3..5 (Serialized Single-Writer Commercial Execution):** Merge all read-only findings into the coordinator, run EITL sign-off per stage, and serialize every `.tender/tender_graph.db` write, RFQ package export, Bid Leveling, Dry-Cost build-up, and Client BOQ Zero-Mutation write-back through a single writer.
4. **Volatile-Market Pricing Rule (No Stale Static Price Books):** Never inject static/generic unit-rate libraries into live commercial bids. All pricing must derive strictly from Engineer-confirmed live subcontractor/supplier quotes (`bid-leveler`) or Engineer-confirmed first-principles `M+L+P+S` resource inputs (`dry-cost-builder`).

---

## 4. Complete 24-Skill Directory Index (`skills/<skill-name>/`)

### Main Contractor & Shared Document Engines (`14` Skills)
- `contractor-router`: Multilingual Main Contractor lifecycle router & EITL guardian.
- `tender-graph`: Multi-format ingestion (`Excel`, `PDF`, `DXF`, `DWG` auto-converted, `IFC`, `XER`, `MSP XML`, `DOCX`) -> SQLite FTS5 + offline 6-tab `tender-map.html`.
- `tender-brief`: Completeness gate, Primavera/MSP DCMA-14 schedule risk audit, cited Executive Brief & Go/No-Go scorecard.
- `tender-rfi-hunter`: Cross-discipline conflict hunter & separated zero-leak `Consultant_RFI_Log.xlsx` vs. `Internal_RFI_Risk_Tracker.xlsx`.
- `qto-takeoff-verifier`: Multi-geometry CAD `.dxf`/`.dwg` (`$INSUNITS`-safe + multi-backend DWG converter), STEP BIM `.ifc` (`IfcElementQuantity`), and calibrated Vector `.pdf` (OCG layers / stroke colors) takeoff vs. Client BOQ reconciler (`REMEASURED` vs `LUMP_SUM`).
- `boq-packager`: Schema-bound hierarchical BOQ parser, Make-vs-Buy planner, 100% conservation gate & sanitized `RFQ_*.xlsx` generator.
- `bid-leveler`: Returned CharterQS or external vendor `.xlsx`/`.pdf` quote extractor, stealth tamper detector, FX/tax normalizer, Plug-Rates & `Bid_Comparison.xlsx`.
- `dry-cost-builder`: Graph Dry-Cost seed exporter, first-principles `M+L+P+S` rate cards, Zero-Blank Gate, Pareto 80/20 & `Master_Dry_Cost_Workbook.xlsx`.
- `commercial-closer`: Site Preliminaries, Logistic S-Curve Cash-Flow & Net Financing model, differential markup spreader & Zero-Mutation Client `.xlsx` BOQ rate write-back.
- `qs-xlsx`, `qs-pdf`, `qs-docx`, `qs-pptx`, `company-branding` *(mirrored in `contractor/skills/` as `xlsx`, `pdf`, `docx`, `pptx`, `company-branding` for legacy role-pack compatibility)*: Construction spreadsheet formula verifier, 700+ page PDF/SOQ parser (logical RTL Arabic extraction, broken-font `ToUnicode` detection, `export_pdf_boq_to_xlsx.py`, `300-DPI` Vision OCR math trap), OOXML Tracked-Changes redliner (`<w:bidi/>` RTL-aware), 16:9 adjudication slide deck & WCAG-safe corporate branding engines.

### Consultant / PQS (`4` Skills)
- `consultant-router`: Chartered PQS / Cost Consultant workflow router.
- `cost-plan-nrm`: RICS NRM1 (`Groups 0..14`) & universal Elemental Cost Plan + functional-unit (`Cost / m2 GIFA`) benchmark builder.
- `pte-and-boq-auditor`: Pre-publication BOQ hygiene auditor & atomic 8-vector PTE leak sanitizer (strips hidden/veryHidden tabs, hidden cols/rows, formula rate literals, defined names, legacy + threaded comments, metadata & conditional formatting).
- `tender-evaluation-report`: Multi-contractor arithmetic & `.xlsx` BOQ evaluator, non-PS `%` / lump-sum discount verifier, incomplete-bid guard & Front-Loading / Penny-Rate detector.

### Trade Subcontractor & Supplier (`3` Skills)
- `subcontractor-router`: Specialist Trade Subcontractor & Supplier quotation router.
- `scope-and-attendance-auditor`: Universal Main Contractor RFQ Attendance Matrix (text or tick-box, any layout/language) & rate-only trap auditor.
- `trade-quotation-builder`: Exact `markup_pct` vs. `gross_margin_pct` calculator & Zero-Mutation populator into any Main Contractor `RFQ` workbook.

### Client / Employer (`3` Skills)
- `client-router`: Employer / Real-Estate Developer commercial governance router.
- `capex-feasibility-cashflow`: Development CapEx budget, contingency & minor-unit-exact monthly treasury funding drawdown S-Curve builder (with DLP & soft-cost support).
- `award-governance-gate`: Pure-stdlib Board Award Governance Gate checking PQS Award Recommendation vs. Approved Budget, bidder competition, completeness, bond security & unbalanced-bid safeguards.
