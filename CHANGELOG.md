# Changelog

## [0.0.1] - 2026-12-09

First production public release of **CharterQS (`v0.0.1`)** — the source-available, Chartered-grade Quantity Surveying & Construction Tendering AI skill and plugin ecosystem.

### Highlights & Architecture
- **Universal Multi-Harness Plugin & Canonical `skills/` Architecture (`24` Self-Contained, Collision-Free Skills):**
  - Covers the complete 4-party construction lifecycle: **Main Contractor & Shared Document Engines (`14`)**, **Consultant / PQS (`4`)**, **Trade Subcontractor & Supplier (`3`)**, and **Client / Employer (`3`)**.
  - Native manifests for **Antigravity** (`plugin.json`, `.antigravity-plugin/plugin.json`, `.agents/plugins/marketplace.json`), **Claude Code / Cowork** (`.claude-plugin/marketplace.json`, `<role>/.claude-plugin/plugin.json`), **OpenAI Codex / ChatGPT** (`.codex-plugin/plugin.json` + 24 `agents/openai.yaml` & `assets/icon.svg`), **Gemini CLI** (`gemini-extension.json`), **Cursor** (`.cursor-plugin/`), **Windsurf** (`.windsurf/rules/`), **GitHub Copilot** (`.github/agents/`, `com.github.copilot/`), **OpenCode** (`opencode.json`), and **Universal `npx skills`**.
  - Added `scripts/pack_plugin.py` reproducible multi-harness bundler (`--target openai | claude | antigravity | claude-ai-skills | web-sandbox | all`) and automated GitHub Releases workflow (`.github/workflows/release.yml`).
  - Added `web/charterqs_web_kernel.py` zero-dependency single-file Web-Chat Sandbox Micro-Kernel (`probe`, `parse-boq`, `writeback`) and deterministic runnable `charterqs.pyz` zipapp for air-gapped ChatGPT / Claude / Gemini Code Interpreters.
- **Dynamic Stage-0 Project Intake, Site Photo Inventory & Concept/No-BOQ Resilience:**
  - Enforces a universal Stage-0 EITL intake gate across all 4 role routers covering unstated **Party Role & Design Maturity**, **Scope of Work & Battery Limits**, **Division of Responsibility Matrix (`DOR`)**, and **`LOA` / Form of Contract** (one concise question per turn, zero assumptions, volatile-market live-quote & first-principles pricing with zero static price books).
  - `probe_tender_structure.py` and `audit_tender_docs.py` automatically inventory `.heic`/`.jpg`/`.png` site photos (`site_photos_summary`), legacy `.doc`/`.xls`/`.ppt` files, `empty_inquiry_folders`, `hybrid_visual_pages` (raster floorplan slides with overlay text), and `project_maturity_signals` (`concept_or_no_boq_inquiry_detected`).
  - Documented Harness-Native Stage-Gate & Parallel Read-Only Discipline Pipeline over SQLite WAL `tender_graph.db` with serialized single-writer commits.
- **Dynamic Multi-Backend `.dwg -> .dxf` Converter & Calibrated Vector `.pdf` CAD QTO (`_shared/qs_cad_converter.py`, `convert_dwg_to_dxf.py`):**
  - Pure-stdlib DWG binary header inspection (`AC1006`..`AC1032`) plus cascading auto-conversion (`ODA File Converter` with headless Linux `xvfb-run` -> `CHARTERQS_DWG_CONVERTER_CMD` -> Rust `acadrust-cli`/`dwgdxf` -> GNU `LibreDWG` -> optional `aspose.cad`) with content-hashed caching.
  - Calibrated Vector `.pdf` CAD QTO (`PyMuPDF` + `shapely`/Shoelace + 16-segment Bezier subdivision + degenerate back-and-forth line fix) grouped by OCG Layers and/or Stroke/Fill Hex Colors with mandatory Engineer-confirmed scale or two-point calibration and automatic false-positive rejection on hybrid raster presentation slides.
- **Pure-Stdlib Core Math, Universal External RFQs & Commercial Forensics (`_shared/qs_core_math.py`):**
  - Zero-dependency `to_decimal` handling Unicode currency symbols, ISO-4217 codes, 0/2/3/4-decimal precision (`JPY`, `SAR`, `AED`, `EGP`, `KWD`, `BHD`, `EUR`, `USD`), Arabic-Indic/Persian digits, EU decimal commas, accounting negatives, and Excel `=ROUND(..., dp)` live formulas verified via headless LibreOffice.
  - Universal `--probe-only` / `--schema-json` two-pass binding across external Main Contractor & Vendor RFQs (`scope-and-attendance-auditor`, `trade-quotation-builder`, `bid-leveler`), atomic 8-vector PTE leak sanitizer (`pte-and-boq-auditor`), multi-contractor tender evaluator with non-PS discount & front-loading detection (`tender-evaluation-report`), Employer CapEx S-curve drawdown (`capex-feasibility-cashflow`), and Board Award Governance Gate (`award-governance-gate`).
- **Adversarial Verification & Quality Gates:**
  - Verified byte-identical sync (`sync_skills.py --verify`), strict AST/CLI validator (`validate_repo.py`), `51` E2E/regression tests (`pytest`), `22/22` routing/scale benchmarks, `12/12` extreme edge-case gauntlet, and `35/35` brutal adversarial gauntlet (`100%` AR & `100%` EN routing accuracy).
- **License:** Source-available under the [PolyForm Noncommercial License 1.0.0](./LICENSE) with a **Solo Freelancer Additional Grant** (free for individuals, students, researchers, charities, government bodies, and single-person solo freelancers; paid commercial license required for companies, multi-person firms, and employees using CharterQS for employer work).
