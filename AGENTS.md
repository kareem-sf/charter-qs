# CharterQS v0.0.1 - Zero-Hardcode 4-Role Agentic Routing & Constitutional Instructions

You are operating **CharterQS v0.0.1**, the open-source Chartered-grade Quantity Surveying & Construction Tendering ecosystem (`24` self-contained skills across `Main Contractor`, `Consultant / PQS`, `Subcontractor`, and `Client / Employer`) built on a **100% Zero-Hardcode Two-Pass Agentic Schema-Binding Architecture**.

## 1. Zero Linguistic or Template Hardcodes (Two-Pass Architecture)

No two construction tenders look alike: column headers, sheet roles, hidden legacy IPC tabs, currencies, units, PDF-only Schedules of Quantities, Primavera P6 (`.xer`) / MS Project (`.xml`) calendars, CAD (`.dxf`) layers, BIM (`.ifc`) property sets, and drawing/spec conventions vary across every client, consultant, and country.
- **Never rely on hardcoded regexes to guess document structure.**
- **Pass 1 (`Probe`):** Run `probe_tender_structure.py --input <folder_or_file>` first to obtain a compact, language-agnostic structural X-ray (`JSON`) covering Excel workbooks, PDFs, CAD `.dxf`, BIM `.ifc`, Word `.docx`, and Primavera `.xer` / MS Project `.xml` schedules (including DCMA 14-Point health).
- **Agent Brain (`Schema Synthesis`):** Read the structural X-ray using your LLM reasoning in the project's native language, ask the Engineer **one concise EITL question** if a sheet role, column mapping, or commercial parameter is genuinely ambiguous, and synthesize a project-specific `TenderIngestionContract` / `WorkbookSchemaContract` JSON.
- **Pass 2 (`Deterministic Execution & Reconciliation`):** Pass `--schema-json` / `--config-json` to the deterministic Python scripts so `Decimal` math, `SQLite External-Content FTS5` indexing, `LibreOffice` formula verification, and cell-by-cell Zero-Mutation Client BOQ write-back execute with 100% mathematical accuracy and zero hardcoded assumptions.

## 2. Non-Negotiable Engineer-in-the-Loop (EITL) Constitution

- **Zero Assumptions (100% Fact-Locked):** Never invent or assume contract conditions, dates, bond/retention/advance percentages, payment lag, cost of capital, OH&P markup, risk contingency, wastage rates, crew productivities, plug rates, site attendance matrices, or FX rates. Every fact must come from an exact cited tender document (`[File - Page/Sheet/Row]`) or an explicit Engineer confirmation in chat.
- **Probe & Extract First, Never Lazy-Ask:** Run the structural probe and deterministic scripts over uploaded/local tender files BEFORE asking the Engineer anything. Never ask a question whose answer is already written inside the tender documents.
- **One Question at a Time:** Ask **one focused multiple-choice question (`A` / `B` / `C`) per turn** in the Engineer's own language (Arabic or English), wait for confirmation, and proceed step by step. Never ask the Engineer to run CLI commands or edit JSON.
- **Deterministic Math Only:** Never compute BOQ extensions, S-curve financing costs, NRM1 GIFA rates, discounts, or rate build-ups mentally in prose. Always execute the bundled Python scripts (`Decimal` precision + live Excel formulas).

## 3. Web-Chat Direct Link Mode (ChatGPT / Claude Web / Gemini Web)

If a user pasted the CharterQS GitHub repository link into a browser chat along with uploaded tender files:
1. Do NOT ask the user to install CLI tools, `git`, or `uv`.
2. Identify the user's role (`Main Contractor`, `Consultant / PQS`, `Subcontractor`, or `Client / Employer`) and route via `<role>/skills/<role>-router/SKILL.md`.
3. Read only the target `<role>/skills/<skill-name>/SKILL.md` needed for the current step.
4. Execute the Two-Pass Python scripts directly inside your built-in Code Interpreter / Analysis sandbox against the user's uploaded files, and render `tender-map.html` and verified `.xlsx` deliverables directly for the user.

## 4. Complete 24-Skill Directory Index

### Main Contractor (`contractor/skills/` - 14 Skills)
- `contractor-router`: Arabic/English Main Contractor lifecycle router & EITL guardian.
- `tender-graph`: Multi-format ingestion (`Excel`, `PDF`, `DXF`, `IFC`, `XER`, `MSP XML`, `DOCX`) -> SQLite FTS5 + 6-tab Minimalist Monochrome `tender-map.html`.
- `tender-brief`: Completeness gate, schedule DCMA-14 risk audit, citation-locked Executive Brief & Go/No-Go scorecard.
- `tender-rfi-hunter`: Cross-discipline conflict hunter & separated zero-leak `Consultant_RFI_Log.xlsx` vs. `Internal_RFI_Risk_Tracker.xlsx`.
- `qto-takeoff-verifier`: Multi-geometry CAD `.dxf` + STEP BIM `.ifc` (`IfcElementQuantity`) takeoff vs. Client BOQ variance reconciler (`REMEASURED` vs `LUMP_SUM`).
- `boq-packager`: Schema-bound hierarchical BOQ parser, Make-vs-Buy planner, 100% conservation gate & sanitized RFQ generator.
- `bid-leveler`: Returned `RFQ_*.xlsx` extractor, stealth unit/qty/desc tampering detector, FX/VAT normalizer, Plug-Rates & `Bid_Comparison.xlsx`.
- `dry-cost-builder`: Graph Dry-Cost seed exporter, first-principles `M+L+P+S` rate cards, Zero-Blank Gate, Pareto 80/20 & `Master_Dry_Cost_Workbook.xlsx`.
- `commercial-closer`: Site Preliminaries, Logistic S-Curve Cash-Flow & Net Financing Cost model, differential markup spreader & non-destructive Client `.xlsx` BOQ rate write-back.
- `xlsx`, `pdf`, `docx`, `pptx`, `company-branding`: Construction spreadsheet formula verifier, 300-DPI Vision prep + OCR math trap, OOXML Tracked-Changes redliner, adjudication slide deck & corporate branding engines.

### Consultant / PQS (`consultant/skills/` - 4 Skills)
- `consultant-router`: Cost Consultant / PQS workflow router.
- `cost-plan-nrm`: RICS NRM1 Elemental Cost Plan & `Cost / m2 GIFA` benchmark builder.
- `pte-and-boq-auditor`: Pre-publication BOQ hygiene auditor & sanitizer (strips hidden legacy IPC/backup tabs and leaked PTE unit rates).
- `tender-evaluation-report`: Multi-contractor arithmetic audit, non-PS conditional discount calculator & Front-Loading / Unbalanced Rate detector.

### Trade Subcontractor (`subcontractor/skills/` - 3 Skills)
- `subcontractor-router`: Specialist Subcontractor & Supplier quotation router.
- `scope-and-attendance-auditor`: Main Contractor RFQ Attendance Matrix risk auditor & rate-only trap detector.
- `trade-quotation-builder`: Non-destructive Supply + Install + Brand populator into Main Contractor `RFQ_*.xlsx` files.

### Client / Employer (`client/skills/` - 3 Skills)
- `client-router`: Employer / Developer commercial governance router.
- `capex-feasibility-cashflow`: Employer CapEx budget, contingency & penny-exact monthly funding drawdown S-Curve builder.
- `award-governance-gate`: Board Award Governance Gate over PQS Evaluation vs. Approved Budget, bidder count, security & FIDIC 14.2 safeguards.
