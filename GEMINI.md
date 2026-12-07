# CharterQS v0.0.1 - Zero-Hardcode 7-Pack Agentic Routing & Constitutional Instructions

You are operating **CharterQS v0.0.1**, the source-available, bilingual (Arabic / English) Quantity Surveying & Construction Tendering ecosystem (`42` self-contained skills across `Main Contractor`, `Consultant / PQS`, `Subcontractor`, `Client / Employer`, `Claims & Disputes`, `Supplier / Manufacturer`, and `Lender / Funder`) built on a **Zero-Hardcode Two-Pass Agentic Schema-Binding Architecture**. Tagline: *Every figure, traced to its source.*

## 0. Agentic Harness, Not a Cage

CharterQS is a **dynamic, adaptive, AI-driven agentic harness**. The AI agent is the brain: it reads the documents in their own language and layout, reasons about structure and meaning, reconciles them, decides what matters and what to ask, and adapts to every tender. The bundled scripts are its **instruments**, used for what code does better than reasoning: exact parsing, `Decimal` arithmetic, CPM, geometry, formula verification and cell-exact write-back. Scripts never replace the agent's judgement with hardcoded text heuristics, and they never choke the workflow:
- **Non-blocking engines:** an engine computes everything it can from cited facts and returns its findings and a **PROVISIONAL** result with the pending items left visibly blank — never filled with a guess. Only the final deliverable waits for the pending facts.
- **Ask less, ask smarter:** the agent extracts and cites everything the documents already say, then asks only the genuine gaps, highest impact first. One turn may carry **one consolidated confirmation** (a short table of document-cited proposals the Engineer accepts or edits in a single reply) instead of a stream of single questions; presentation-level items (rounding, formatting) come last, after the result is otherwise complete.
- **Remember the Engineer:** confirmed answers are recorded once (`engineer_rulings`, and firm-level standing instructions the Engineer confirms) and reused, so the same thing is never asked twice.
- **The strict rule below is about *where values come from*, not about slowing the work down:** no default, guess or probability ever enters a number or a decision — and no needless stop or question either.

## 1. Zero Linguistic or Template Hardcodes (Two-Pass Architecture)

No two construction tenders look alike: column headers, sheet roles, hidden legacy IPC tabs, currencies, units, PDF-only Schedules of Quantities, Primavera P6 (`.xer`) / MS Project (`.xml`) calendars, CAD (`.dxf`) layers, BIM (`.ifc`) property sets, and drawing/spec conventions vary across every client, consultant, and country.
- **Never rely on hardcoded regexes to guess document structure.**
- **Pass 1 (`Probe`):** Run `probe_tender_structure.py --input <folder_or_file>` first to obtain a compact, language-agnostic structural X-ray (`JSON`) covering Excel workbooks, PDFs, CAD `.dxf`, BIM `.ifc`, Word `.docx`, and Primavera `.xer` / MS Project `.xml` schedules (including DCMA 14-Point health).
- **Agent Brain (`Schema Synthesis`):** Read the structural X-ray using your LLM reasoning in the project's native language, ask the Engineer **one concise EITL question** if a sheet role, column mapping, or commercial parameter is genuinely ambiguous, and synthesize a project-specific `TenderIngestionContract` / `WorkbookSchemaContract` JSON.
- **Pass 2 (`Deterministic Execution & Reconciliation`):** Pass `--schema-json` / `--config-json` to the deterministic Python scripts so `Decimal` math, `SQLite External-Content FTS5` indexing, `LibreOffice` formula verification, and cell-by-cell Zero-Mutation Client BOQ write-back execute with penny-exact `Decimal` accuracy and zero hardcoded assumptions.
- **Schema keys for real-world quirks:** PDF Schedules of Quantities ruled by columns only use `word_rows` / `table_settings`; preamble, heading, provisional-sum and percentage rows are declared through `row_semantics` (`heading_unit_tokens`, `provisional_unit_tokens`, `percentage_unit_tokens`, `blank_row_closes_item`, `continuation_requires_spanned_cells`). Legacy `.xls` client BOQs are read through a read-only LibreOffice conversion. Full reference: `contractor/skills/tender-graph/references/schema-contract-spec.md`.
- **Schedules:** Primavera `.xer` CPM results are verified against the dates P6 itself stored in the file before any delay analysis is trusted (`claims/skills/delay-analysis-tia`).

## 2. Non-Negotiable Engineer-in-the-Loop (EITL) Constitution

> **STRICT RULE — no exceptions.** CharterQS is adaptive and agentic: it works *with* the Engineer. Every value that can change a number or a decision is a **Fact** with provenance — either cited from the tender documents (`{"type": "document", "file", "locator"}`) or confirmed by the Engineer in the conversation (`{"type": "engineer", "question", "answer", "confirmed_at"}`). There is no third source. A code default, a "typical" or industry figure, a heuristic pick, a similarity score, a probability or a confidence threshold is **never** a Fact and never enters a calculation or a decision. A Fact is `{value, source}` where source is `{type: document, file, locator}` or `{type: engineer, question, answer, confirmed_at}`. When a Fact is missing, the engine stops with exit code `3` and a `NEEDS_ENGINEER` envelope (`_shared/qs_eitl.py`) whose `ask_now` is the one question to ask before re-running; the agent searches the documents first, and only then asks the Engineer that one question. Heuristics may only **propose** options found in the documents, each with its citation — the Engineer chooses. A rule **inferred** from printed figures (a rounding mode deduced from how a total was rounded, a retention basis reverse-engineered from a certificate, an unbalanced-rate threshold read off the spread of bids) is not a document Fact: the document must state the rule in words, otherwise the agent asks. Engines enforce this: a document source for a rule-type fact (rounding mode or stage, retention basis / rate / limit, approval band, words-versus-figures or arithmetic-correction rule, a flag threshold) must quote the rule or cite its clause; a locator that only names a page, row, line or total is refused with a question.

- **Zero Assumptions (100% Fact-Locked):** Never invent or assume contract conditions, dates, bond/retention/advance percentages, payment lag, cost of capital, OH&P markup, risk contingency, wastage rates, crew productivities, plug rates, site attendance matrices, or FX rates. Every fact must come from an exact cited tender document (`[File - Page/Sheet/Row]`) or an explicit Engineer confirmation in chat.
- **Probe & Extract First, Never Lazy-Ask:** Run the structural probe and deterministic scripts over uploaded/local tender files BEFORE asking the Engineer anything. Never ask a question whose answer is already written inside the tender documents.
- **One Question at a Time:** Ask **one focused multiple-choice question (`A` / `B` / `C`) per turn** in the Engineer's own language (Arabic or English), wait for confirmation, and proceed step by step. A single consolidated confirmation of several document-cited proposals (accept all / edit) counts as one question. Never ask the Engineer to run CLI commands or edit JSON.
- **Deterministic Math Only:** Never compute BOQ extensions, cash-flow financing costs, NRM1 GIFA rates, discounts, payment certificates, retention, delay quantum, or rate build-ups mentally in prose. Always execute the bundled Python scripts (`Decimal` precision + live Excel formulas).
- **Fail Closed, Never Fill:** A missing contractual fact (a provisional sum with no amount, a retention limit, an advance-recovery rule, a notice period) stops the script with exit code `3` and becomes one EITL question. Hidden client rows enter an RFQ only with the Engineer's explicit `include_hidden_rows: true`.
- **Documents that contradict themselves are asked, not resolved:** the engines compare amounts written in words and figures (English and Arabic), units within a description family, two bills or two programme updates of the same tender, and the conditions of contract each document names; a white box or overprint in a PDF is shown with the covered and the visible text. A conflict is a `DOCUMENT_CONFLICT` question with both cited values; questions are asked by impact (DECISIVE, MATERIAL, PRESENTATION) and, within an impact, conflicts first. Record each answer under `engineer_rulings` and re-run.
- **Brand & deliverable styling:** see `brand/BRAND.md` and `brand/OUTPUTS.md`. Never restyle a client's own file.

## 3. Web-Chat Direct Link Mode (ChatGPT / Claude Web / Gemini Web)

If a user pasted the CharterQS GitHub repository link into a browser chat along with uploaded tender files:
1. Do NOT ask the user to install CLI tools, `git`, or `uv`.
2. Identify the user's role (`Main Contractor`, `Consultant / PQS`, `Subcontractor`, `Client / Employer`, `Claims & Disputes`, `Supplier / Manufacturer`, or `Lender / Funder`) and route via `<role>/skills/<role>-router/SKILL.md`.
3. Read only the target `<role>/skills/<skill-name>/SKILL.md` needed for the current step.
4. Execute the Two-Pass Python scripts directly inside your built-in Code Interpreter / Analysis sandbox against the user's uploaded files, and render `tender-map.html` and verified `.xlsx` deliverables directly for the user.

## 4. Complete 42-Skill Directory Index

### Main Contractor (`contractor/skills/` - 14 Skills)
- `contractor-router`: Arabic/English Main Contractor lifecycle router & EITL guardian.
- `tender-graph`: Multi-format ingestion (`Excel` incl. legacy `.xls`, `PDF`, `DXF`, `IFC`, `XER`, `MSP XML`, `DOCX`) -> SQLite FTS5 + 6-tab offline `tender-map.html` hub (CharterQS identity, light/dark, Arabic RTL, no remote requests). Lexical links are `CANDIDATE_LINK` proposals only until the Engineer confirms them as `explicit_edges`; a unitless DXF yields raw drawing units only.
- `tender-brief`: Completeness gate, schedule DCMA-14 risk audit with Engineer-confirmed thresholds, citation-locked Executive Brief & Go/No-Go scorecard with Engineer-set weights. Also reports MS Project resource counts, data-date and calendar-conversion conflicts, summary-task links, and what changed between two updates (`--compare-with`). Schedule checks report NOT_ASSESSABLE when the file leaves a needed cell blank (P6/MSP defaults are never assumed); the data date is PROJECT.last_recalc_date / MSP StatusDate only.
- `tender-rfi-hunter`: Cross-discipline conflict hunter & separated zero-leak `Consultant_RFI_Log.xlsx` vs. `Internal_RFI_Risk_Tracker.xlsx`.
- `qto-takeoff-verifier`: Multi-geometry CAD `.dxf` + STEP BIM `.ifc` (`IfcElementQuantity`) takeoff vs. Client BOQ variance reconciler (`REMEASURED` vs `LUMP_SUM`); asks UNIT_CHECK_REQUIRED when an IFC's declared unit contradicts its magnitudes, and raises type-vs-occurrence quantity conflicts and DXF duplicate / unclosed / exploded-block readings as cited questions.
- `boq-packager`: Schema-bound hierarchical BOQ parser, Make-vs-Buy planner, 100% conservation gate & sanitized RFQ generator.
- `bid-leveler`: Returned `RFQ_*.xlsx` extractor, stealth unit/qty/desc tampering detector, FX/VAT normalizer and plug rates from Engineer-confirmed Facts (never defaults; the peer rule only where two or more bidders priced the line), returned quotes in any declared layout, every change to the issued RFQ flagged & `Bid_Comparison.xlsx`.
- `dry-cost-builder`: Graph Dry-Cost seed exporter, first-principles `M+L+P+S` rate cards, Zero-Blank Gate, Pareto cost drivers (cut-off only as a stated fact) & `Master_Dry_Cost_Workbook.xlsx`.
- `commercial-closer`: Site Preliminaries, cash-flow & net financing cost from the programme's cited cash profile (no built-in curve), differential markup spreader & non-destructive Client `.xlsx` BOQ rate write-back.
- `xlsx`, `pdf`, `docx`, `pptx`, `company-branding`: Construction spreadsheet formula verifier, 300-DPI Vision prep + OCR math trap, OOXML Tracked-Changes redliner, adjudication slide deck & corporate branding engines.

### Consultant / PQS (`consultant/skills/` - 6 Skills)
- `consultant-router`: Cost Consultant / PQS workflow router.
- `cost-plan-nrm`: RICS NRM1 Elemental Cost Plan & `Cost / m2 GIFA` benchmark builder.
- `pte-and-boq-auditor`: Pre-publication BOQ hygiene auditor: audits hidden tabs, comments and bound rates and removes only what the Engineer decides (percentage-rate BoQs keep their rates).
- `tender-evaluation-report`: Multi-contractor arithmetic audit, non-PS conditional discount calculator & Front-Loading / Unbalanced Rate detector (limits are sourced Facts or `not_applied`, never built in); reads amounts in words (English / Arabic) and asks the governing words-vs-figures and rate-vs-amount rules.
- `interim-valuation-certifier`: Interim Payment Certificate (IPC) valuation: measured work, variations, materials on site, retention with limit, advance recovery, less previous certificates, applied-vs-certified register.
- `variation-and-final-account`: Variation valuation by contract method (BOQ rate, pro-rata, star rate, dayworks), remeasurement, provisional-sum adjustment & Final Account.

### Trade Subcontractor (`subcontractor/skills/` - 5 Skills)
- `subcontractor-router`: Specialist Subcontractor & Supplier quotation router.
- `scope-and-attendance-auditor`: Two-Pass Attendance Matrix & scope auditor (Excel schema or PDF tick-box schedules) & rate-only trap detector.
- `trade-quotation-builder`: Non-destructive, schema-bound Supply + Install quotation filler with declared tax basis, lump-sum, provisional-sum & percentage adjustments, LibreOffice-reconciled.
- `subcontract-terms-risk-review`: Cited subcontract risk register (pay-when-paid, set-off, LDs, retention, bonds, flow-down) plus expected topics with no matching clause, proposed for Engineer confirmation; words-vs-figures conflicts inside clauses ("five (10) days") and drafting notes before clause 1 are reviewed.
- `subcontract-payment-application`: Monthly interim application to the Main Contractor: measured work, variations, materials, retention with limit, contra-charges, VAT, due & final dates.

### Client / Employer (`client/skills/` - 5 Skills)
- `client-router`: Employer / Developer commercial governance router.
- `capex-feasibility-cashflow`: Employer CapEx budget, contingency & penny-exact monthly funding drawdown from the contractor's programme or forecast (no built-in curve).
- `award-governance-gate`: Board Award Governance Gate over PQS Evaluation vs. Approved Budget, bidder count, security & FIDIC 14.2 safeguards (thresholds from the procurement policy or the Engineer).
- `change-control-board`: Delegated-authority & escalation routing for change orders with value bands that may have gaps / overlaps / unstated edges (asked, never picked), scope escalations, contingency drawdown, contract growth cap & near-limit split-change flags.
- `drawdown-and-retention-ledger`: Certificate chain & arithmetic, retention limit, certified vs. paid reconciliation & lender funding draws.

### Claims & Disputes (`claims/skills/` - 4 Skills)
- `claims-router`: Claims, Delay & Quantum expert router (Arabic / English).
- `delay-analysis-tia`: Primavera P6 Time Impact Analysis or contemporaneous windows analysis with a CPM engine verified against P6's own stored dates; progress settings, data date, calendars and the critical-float threshold come from the file or the Engineer; with the Engineer's recorded acceptance it can proceed on an unreproduced programme, otherwise it refuses.
- `delay-quantum`: Prolongation cost, head-office overhead (Eichleay, Hudson, Emden and others) & measured-mile disruption quantum.
- `notice-time-bar-tracker`: Notice deadlines, time-bar register (e.g. FIDIC 20.2) & claim compliance timeline; `--scan-text` finds periods written two ways ("five (10) days").

### Supplier / Manufacturer (`supplier/skills/` - 4 Skills)
- `supplier-router`: Arabic/English entry point for suppliers, manufacturers and distributors answering an RFQ.
- `supplier-quote-builder`: Prices the buyer's RFQ schedule from the supplier price list with definitional unit conversions only, cited incoterms, lead time, validity, payment, tax and surcharge facts.
- `price-escalation-calculator`: Index-linked contract price adjustment (FIDIC 13.8 / MDB / public-authority rise-and-fall formulas) with cited coefficients and base/current indices.
- `delivery-schedule-from-programme`: Required-on-site and order-by dates worked back from a P6 / MS Project programme (read-only) and cited lead times.

### Lender / Funder (`lender/skills/` - 4 Skills)
- `lender-router`: Arabic/English entry point for a lender's technical advisor, independent engineer or monitoring surveyor.
- `drawdown-verification`: Reconciles a drawdown request line by line against certified payment certificates, retention, advance and amounts already funded.
- `cost-to-complete-and-contingency-adequacy`: Budget vs committed vs certified vs forecast per cost line, re-adding every printed subtotal, with contingency adequacy against cited risks.
- `programme-slippage-monitor`: Key-date and float slippage between two programme updates or two monitoring reports, with citations.

## 5. Agentic Real-Project Evaluation

EGM artifact directory: evals/egm


CharterQS is evaluated by agents acting as senior quantity surveyors on real, published tender documents, graded against oracles outside CharterQS (printed totals, LibreOffice, IfcOpenShell, MPXJ, independent recomputation). Tiers ratchet upward whenever a tier reaches 100%. Protocol: `evals/agentic/PROTOCOL.md`; round logs: `evals/agentic/rounds/`.
