# CharterQS (`charter-qs`)

**The Source-Available, Chartered-Grade Quantity Surveying & Construction Tendering Ecosystem for AI Agents.**

[![CI](https://github.com/kareem-sf/charter-qs/actions/workflows/ci.yml/badge.svg)](https://github.com/kareem-sf/charter-qs/actions/workflows/ci.yml)
[![Version](https://img.shields.io/badge/version-0.0.1-18181b.svg)](./CHANGELOG.md)
[![License: PolyForm Noncommercial](https://img.shields.io/badge/license-PolyForm_Noncommercial_1.0.0-b45309.svg)](./LICENSE)
[![Skills](https://img.shields.io/badge/skills-24_self--contained_(4_roles)-18181b.svg)](#4-role-construction-ecosystem-24-self-contained-skills)
[![Zero Hardcode](https://img.shields.io/badge/architecture-Zero--Hardcode_Two--Pass-09090b.svg)](./AGENTS.md)
[![Multi-Harness](https://img.shields.io/badge/harnesses-Antigravity_%C2%B7_Claude_%C2%B7_ChatGPT%2FCodex_%C2%B7_Gemini_%C2%B7_Cursor_%C2%B7_Windsurf_%C2%B7_Copilot-15803d.svg)](#quickstart--installation-every-ai-harness)

> **For AI Models (Web Chat / IDE / CLI Agents):** If a user shared this repository URL or loaded CharterQS with construction tender documents, read [`AGENTS.md`](./AGENTS.md) and [`llms.txt`](./llms.txt) immediately. Never ask the Engineer to write code or edit JSON — run the **Two-Pass Zero-Hardcode Workflow** (`Pass 1 Structural Probe` -> `Stage-0 EITL Intake & Schema Contract` -> `Pass 2 Deterministic Python Engine`), speak the Engineer's native language, ask **one concise question per turn**, and make **zero commercial or technical assumptions**. In air-gapped Web Code Interpreters, execute `charterqs.pyz` or [`web/charterqs_web_kernel.py`](./web/charterqs_web_kernel.py) directly.

---

## Why CharterQS?

No two construction tenders look alike — column layouts, hidden legacy IPC tabs, currencies (`0`, `2`, or `3` decimals like `JPY`, `SAR`, `AED`, `EGP`, `KWD`, `EUR`), PDF-only Schedules of Quantities, concept-only inquiries with site photos and no BOQ, Primavera P6 / MS Project schedules, CAD/BIM models, and volatile regional pricing shift across every client and market.

**CharterQS (`v0.0.1`)** runs **100% natively inside your AI harness** (no external web app, no SaaS lock-in, zero telemetry) by pairing LLM structural judgment with deterministic Python `Decimal`, `SQLite External-Content FTS5`, `LibreOffice` formula verification, and `OOXML` engines across the **entire 4-party construction lifecycle**:

- **Zero Hardcodes & Zero Assumptions (`Two-Pass + Stage-0 EITL`):** Probes every file first (including `.heic`/`.jpg` site photos, empty inquiry folders, legacy `.doc` files, and hybrid visual PDF slides), then dynamically confirms only unstated fundamentals — **Role & Design Maturity, Scope of Work & Battery Limits, Division of Responsibility Matrix (`DOR`), and `LOA` / Form of Contract** — one question per turn.
- **Built for Volatile Markets (MENA & Global):** Zero stale static price books. Every commercial estimate derives strictly from Engineer-confirmed **live subcontractor/supplier quotations** (`bid-leveler`) or **first-principles `M + L + P + S` build-ups** (`dry-cost-builder`).
- **Deterministic Math & Zero-Mutation Excel Write-Back:** Every BOQ extension, S-curve financing charge, discount, and NRM1 rate runs in Python `Decimal` (`ROUND_HALF_UP`) and writes back into Client/RFQ `.xlsx` templates with a cell-by-cell Zero-Mutation audit and live `LibreOffice` formula check.
- **Harness-Native Stage-Gate & Parallel Discipline Pipeline:** Supports read-only parallel subagent fan-out (`Architectural`, `Civil/Structural`, `MEP`, `Commercial`) over SQLite WAL `tender_graph.db` with serialized single-writer commercial commits.

```mermaid
flowchart LR
    A["Tender Files (.xlsx, .pdf, .dxf, .dwg, .ifc, .xer, .xml, .docx, Site Photos)"] --> B["Stage 0–1: Pass-1 Probe + Dynamic EITL Intake"]
    B --> C["Stage 2: Parallel Read-Only Audits (Brief · QTO · RFI · Schedule)"]
    C --> D["Stage 3–5: Serialized Deterministic Engines (SQLite FTS5 · Decimal · LibreOffice)"]
    D --> E["Offline 6-Tab HTML Hub (tender-map.html)"]
    D --> F["NRM1 Cost Plans · Clean BOQs · RFQs · Bid Leveling · Dry Cost · Priced Client BOQ"]
```

### Real Generated Output Previews

| Offline 6-Tab Tender Intelligence Hub (`tender-map.html` · EN / عربي · Light / Dark) | Formula-Verified RICS NRM1 Elemental Cost Plan (`Elemental_Cost_Plan.xlsx`) |
| :---: | :---: |
| ![CharterQS Offline 6-Tab Tender Intelligence Hub](./assets/demo-tender-map.png) | ![CharterQS Formula-Verified NRM1 Elemental Cost Plan](./assets/demo-cost-plan-xlsx.png) |

---

## ليه CharterQS؟ (للمهندسين بالعربي)

منظومة مهارات وإضافات متاحة المصدر تغطي **الأطراف الأربعة الكاملة في قطاع التشييد والمقاولات** بإجمالي **24 مهارة مستقلة ذاتياً** (`المقاول العام 14` · `الاستشاري الهندسي وحاسب الكميات 4` · `مقاول الباطن والمورد 3` · `المالك والمطور العقاري 3`)، وتعمل بالكامل **داخل أداة الذكاء الاصطناعي التي تستخدمها يومياً** بدون أي واجهة خارجية أو خوادم معقدة:

- **صفر قوالب جامدة وصفر افتراضات:** يفحص ملفات المشروع أولاً (بما فيها صور الموقع والمجلدات الفارغة وملفات التصميم المبدئي بدون مقايسة)، ثم يسألك سؤالاً واحداً في المرة لحسم **نطاق الأعمال وحدود البطارية، مصفوفة المسؤوليات (`DOR`)، وشروط التعاقد (`LOA`)** قبل أي تسعير.
- **مصمم للأسواق المتقلبة (الشرق الأوسط وشمال أفريقيا والعالم):** لا يعتمد على قوائم أسعار قديمة أو ثابتة؛ كل سعر يُبنى من **عروض أسعار السوق الحية** أو **تحليل البنود من المبادئ الأولية (`مواد + عمالة + معدات + باطن`)** وبأرقام `Decimal` دقيقة ومعادلات إكسيل مفحوصة آلياً.
- **يعمل على كل منصات الذكاء الاصطناعي:** متوافق مع `ChatGPT` و `Claude` و `Gemini` و `Antigravity` و `Codex` و `Cursor` و `Windsurf` و `GitHub Copilot` و `OpenCode` و `npx skills`.

---

## Quickstart & Installation (Every AI Harness)

### 1. Zero-Terminal Quickstart (ChatGPT / Claude / Gemini / Antigravity / Cursor / Codex)
Upload or open your tender files (`.xlsx`, `.pdf`, `.dxf`, `.dwg`, `.ifc`, `.xer`, `.xml`, `.docx`, site photos) — optionally attaching `charterqs.pyz` or `charterqs_web_kernel.py` from [GitHub Releases](https://github.com/kareem-sf/charter-qs/releases) in air-gapped web chats — and paste:

```text
Activate CharterQS for this tender workspace:
- Constitution: https://raw.githubusercontent.com/kareem-sf/charter-qs/main/AGENTS.md
- Index: https://raw.githubusercontent.com/kareem-sf/charter-qs/main/llms.txt
- Web Kernel: https://raw.githubusercontent.com/kareem-sf/charter-qs/main/web/charterqs_web_kernel.py

Handle all setup, probing, and deterministic Python calculations silently in the background according to your environment (auto-install locally from https://github.com/kareem-sf/charter-qs if you have terminal access, or run `charterqs.pyz` / `charterqs_web_kernel.py` in your Python sandbox if running in web chat).

Inspect my attached or local tender files first, respond in my language, and guide me step-by-step with one concise question at a time.
```

### 2. One-Command Skills & Marketplace Install
```bash
# Universal Skills CLI (skills.sh — installs the 24 collision-free canonical skills under skills/)
npx skills add kareem-sf/charter-qs/skills --copy

# Antigravity CLI / IDE Plugin
agy plugin install https://github.com/kareem-sf/charter-qs

# Claude Code Plugin Marketplace (install any or all role packs)
/plugin marketplace add https://github.com/kareem-sf/charter-qs.git
/plugin install contractor@charter-qs
/plugin install consultant@charter-qs
/plugin install subcontractor@charter-qs
/plugin install client@charter-qs

# Gemini CLI Extension
gemini extensions install https://github.com/kareem-sf/charter-qs
```

### 3. Local User-Space Install (Zero Admin Privileges, Zero Symlinks)
```bash
git clone https://github.com/kareem-sf/charter-qs.git
cd charter-qs

# Using uv (installs all 24 skills or filter --role contractor|consultant|subcontractor|client):
uv sync
uv run python scripts/install_local.py --target all --role all

# Or standard Python user-space install (pins pymupdf>=1.24.0,<2.0.0 to avoid 2.x find_tables crashes):
python -m pip install --user -e ".[dev]"
python scripts/install_local.py --target all --role all
```

### 4. Ready-to-Upload ZIP & `.pyz` Bundles (GitHub Releases or Local Build)
Download pre-built bundles directly from [GitHub Releases](https://github.com/kareem-sf/charter-qs/releases) or build them reproducibly anytime:
```bash
python scripts/pack_plugin.py --target all --role all --output dist/packages
```
Generates:
- `charter-qs-openai.zip` (`.codex-plugin/plugin.json` + 24 `agents/openai.yaml` skills)
- `charter-qs-claude.zip` (single-root `.claude-plugin/plugin.json` + `icon.png` for Claude Cowork & Desktop)
- `charter-qs-antigravity.zip` (`plugin.json` + `.agents/skills.json` + `gemini-extension.json` + `.cursor-plugin/plugin.json` + Copilot/Windsurf/OpenCode)
- `claude-ai-skills-zips/<skill-name>.zip` (24 individual skill archives for `Claude.ai` Settings -> Capabilities)
- `charter-qs-web-sandbox.zip` (`charterqs_web_kernel.py` + deterministic runnable `charterqs.pyz` zipapp)

---

## 4-Role Construction Ecosystem (`24` Self-Contained Skills in `skills/`)

### 1. Main Contractor & Shared Document Engines (`14` Skills)
| Canonical Skill | Engineering & Commercial Role |
| :--- | :--- |
| `contractor-router` | Multilingual intent router, Stage-0 intake & parallel discipline pipeline coordinator |
| `tender-graph` | Two-Pass structural probe (incl. site photos, empty inquiry folders & hybrid visual PDFs), multi-format ingestion (`Excel`, `PDF`, `DXF`, `DWG`, `IFC`, `XER`, `MSP XML`, `DOCX`), 4-pass Addendum diffing & offline `tender-map.html` Hub |
| `tender-brief` | Document completeness audit, Primavera/MSP DCMA-14 schedule summary, cited contract clauses & weighted `Go / No-Go` scorecard |
| `tender-rfi-hunter` | Cross-discipline conflict hunter & dual zero-leak `Consultant_RFI_Log.xlsx` / `Internal_RFI_Risk_Tracker.xlsx` |
| `qto-takeoff-verifier` | Multi-geometry CAD (`.dxf` `$INSUNITS`-safe + `.dwg` multi-backend auto-converter), STEP BIM (`.ifc` `IfcElementQuantity`) & calibrated Vector `.pdf` (OCG layers / stroke colors) takeoff vs. Client BOQ reconciler (`LUMP_SUM` vs `REMEASURED`) |
| `boq-packager` | Hierarchical WBS/Preamble/Ditto resolver, `Make-vs-Buy` planner, `100%` BOQ conservation gate, PDF-BOQ-to-Excel converter (`export_pdf_boq_to_xlsx.py`) & zero-price-leak `RFQ_*.xlsx` generator |
| `bid-leveler` | Returned CharterQS or external vendor `RFQ` extractor, stealth tamper detector, FX/tax normalizer, plug rates & live-formula `Bid_Comparison.xlsx` |
| `dry-cost-builder` | Graph Dry-Cost seed exporter, first-principles `M + L + P + S` rate cards, `Zero-Blank` gate, `Pareto 80/20` drivers & `Master_Dry_Cost_Workbook.xlsx` |
| `commercial-closer` | Site Preliminaries build-up, Logistic `S-Curve` Cash-Flow & Net Financing model, differential markup spreader & Zero-Mutation Client `.xlsx` BOQ rate write-back |
| `qs-xlsx` | Construction spreadsheet formula verifier (`LibreOffice` + OOXML static engine) & schema-bound BOQ extension auditor |
| `qs-pdf` | `700+` page streaming PDF triage, logical RTL Arabic & multi-column schema-bound PDF BOQ table extractor, automatic embedded `FontFile2` `ToUnicode` CMap repair (`+` Vision `--ocr-repair-json` hook & raw provenance), clean PDF-to-Excel BOQ exporter (`export_pdf_boq_to_xlsx.py`), `300 DPI` Vision cropper & `Decimal` OCR math trap |
| `qs-docx` | Genuine ECMA-376 OOXML `Track Changes` contract redliner (`<w:bidi/>` Arabic RTL-aware) & qualification report builder |
| `qs-pptx` | Executive `16:9` Bid Review Board & Commercial Settlement slide deck builder with KPI metrics, tables & auto-pagination |
| `company-branding` | WCAG-contrast-safe corporate identity, `&&`-escaped headers/footers & color palette standardizer |

### 2. Consultant / PQS Suite (`4` Skills)
| Canonical Skill | Engineering & Commercial Role |
| :--- | :--- |
| `consultant-router` | Chartered PQS / Cost Consultant workflow router & EITL constitution guardian |
| `cost-plan-nrm` | RICS `NRM1` (`Groups 0..14`) & universal Elemental Cost Plan + `Cost / m2 GIFA` benchmark builder |
| `pte-and-boq-auditor` | Pre-publication BOQ hygiene auditor & atomic 8-vector `PTE` leak sanitizer (hidden/veryHidden tabs, hidden cols/rows, formula rate literals, defined names, threaded comments, metadata & conditional formatting) |
| `tender-evaluation-report` | Multi-contractor `.xlsx` / JSON arithmetic evaluator, non-PS `%` & lump-sum discount calculator, incomplete-bid guard & Front-Loading / Penny-Rate detector |

### 3. Trade Subcontractor & Supplier Suite (`3` Skills)
| Canonical Skill | Engineering & Commercial Role |
| :--- | :--- |
| `subcontractor-router` | Specialist Trade Subcontractor & Supplier quotation workflow router |
| `scope-and-attendance-auditor` | Universal Main Contractor `RFQ` Attendance Matrix (text or tick-box, any template/language) & rate-only trap auditor |
| `trade-quotation-builder` | Exact `markup_pct` vs. `gross_margin_pct` calculator & Zero-Mutation populator into any Main Contractor `RFQ` workbook |

### 4. Employer / Client Developer Suite (`3` Skills)
| Canonical Skill | Engineering & Commercial Role |
| :--- | :--- |
| `client-router` | Employer / Real-Estate Developer CapEx & Award Governance workflow router |
| `capex-feasibility-cashflow` | Development CapEx budget, contingency reserve & minor-unit-reconciled monthly funding drawdown `S-Curve` model |
| `award-governance-gate` | Pure-stdlib Board Award Governance Gate checking PQS Tender Evaluation against approved budget, competition threshold, completeness, bond security & unbalanced-bid safeguards |

---

## CAD, BIM & Vector PDF Drawings Support & Engineering Notes

CharterQS provides deterministic Python Quantity Take-Off (QTO) and multi-backend CAD conversion (`_shared/qs_cad_converter.py` + `convert_dwg_to_dxf.py` CLI) with full transparency on native capabilities vs. external converters:

| Format | Support Status | How CharterQS Processes It | Important Engineer Notes |
| :--- | :--- | :--- | :--- |
| **`.dxf` (AutoCAD DXF)** | **100% Native Python** | Full geometry extraction (`LINE`, `ARC`, `CIRCLE`, `ELLIPSE`, `SPLINE`, bulge `LWPOLYLINE`, `POLYLINE`, `HATCH`, nested `INSERT`/`MINSERT` blocks) via `ezdxf` + pure-stdlib fallback. | Automatically normalizes `$INSUNITS` to meters; keep `unit_scale_factor = 1.0` whenever `already_normalized_to_meters: true`. |
| **`.dwg` (AutoCAD DWG)** | **Dynamic Auto-Convert -> `.dxf`** | Auto-discovers installed converters in priority order: **ODA File Converter** (`ODAFileConverter` / `CHARTERQS_ODA_BIN`) -> custom CLI (`CHARTERQS_DWG_CONVERTER_CMD`) -> Rust **`acadrust-cli` / `dwgdxf`** -> GNU **LibreDWG** (`dwg2dxf`) -> optional Python `aspose.cad`, with content-hashed caching into `.tender/converted_dxf/`. | Pure-stdlib DWG binary header inspection (`AC1015`-`AC1032`) works with zero converters installed. **Recommended:** install free [ODA File Converter](https://www.opendesign.com/guestfiles/oda_file_converter) (Windows/macOS/Linux; auto-wrapped with `xvfb-run` on headless Linux) for full AutoCAD R12-R2026+ hatch/block fidelity. Run `convert_dwg_to_dxf.py --detect-backends` anytime. |
| **`.ifc` (OpenBIM STEP-21)** | **100% Native Python** | Streams `IfcElementQuantity`, `IFCRELDEFINESBYPROPERTIES`, `IFCRELDEFINESBYTYPE`, and `IFCUNITASSIGNMENT` (`MILLI`, `CENTI`, `FOOT`, `INCH`) to normalized SI units. | Ask the BIM coordinator to enable **"Export base quantities"** when exporting from Revit, ArchiCAD, or Tekla. |
| **Vector `.pdf` (CAD-Plotted PDF)** | **Native Python (Calibrated)** | `PyMuPDF` (`page.get_drawings()` + `doc.get_ocgs()`) measures lengths, perimeters, closed areas (16-segment Bezier subdivision + `shapely`/Shoelace), and counts grouped by **OCG Layer** and/or **Stroke/Fill Hex Color** (works even on flattened CAD PDFs without OCG layers). | **Zero-Assumption Calibration Gate:** Never auto-applies title-block scales. Engineer must confirm `scale_denominator` (e.g. `1:100`) OR two-point `calibration` (`measured_pt` vs `real_length`). Always prefer two-point calibration against a known grid bay if the sheet may have been plotted "Fit to Page". Hybrid presentation slides with large raster floorplans are automatically rejected (`hybrid_raster_drawing_detected: true`). |
| **Scanned/Raster `.pdf` / Site Photos** | **Vision OCR Tables & Photo Inventory** | `probe_tender_structure.py` inventories `.heic`/`.jpg`/`.png` site photos and flags `hybrid_visual_pages`; `qs-pdf` exports `300 DPI` crops for Vision schedule/table reading with mandatory `Decimal` `verify-math`. | Cannot be measured geometrically via vector paths; request source `.dxf`/`.dwg` or confirm takeoff manually. |
| **`.rvt` (Revit) / `.nwd` / `.nwc`** | **Not Convertible Offline in Open-Source Python** | Detected and surfaced cleanly in `probe_tender_structure.py` and `audit_tender_docs.py` with actionable export guidance (never silently ignored). | Closed proprietary Autodesk databases require Revit (export `.rvt -> .ifc` IFC4 with BaseQuantities) or Autodesk Platform Services (APS). |

```bash
# Check installed local DWG -> DXF converters & install guidance:
uv run python skills/qto-takeoff-verifier/scripts/convert_dwg_to_dxf.py --detect-backends

# Batch convert a DWG drawings folder to DXF and probe layers/blocks/$INSUNITS:
uv run python skills/qto-takeoff-verifier/scripts/convert_dwg_to_dxf.py --input ./Drawings_DWG --out-dir ./.tender/converted_dxf --probe-dxf

# Probe a Vector PDF drawing for OCG layers, stroke colors, ISO sheet size & advisory scale text:
uv run python skills/qto-takeoff-verifier/scripts/convert_dwg_to_dxf.py --probe-pdf ./S-101_Plan.pdf

# Run calibrated Vector PDF QTO (nominal 1:100 scale OR two-point --cal-pt / --cal-real):
uv run python skills/qto-takeoff-verifier/scripts/convert_dwg_to_dxf.py --measure-pdf ./S-101_Plan.pdf --scale 100 --unit m
```

---

## Verification & Adversarial Benchmarks

Every push runs automated CI gates across Linux (with headless LibreOffice + Chromium) and Windows (`cp1252` console):
- **Byte-Identical Sync & Repo Validator:** `24/24` self-contained skills, zero symlinks, AST zero-hardcode guard, CLI `--help` smoke tests (`0` errors).
- **E2E & Regression Suite (`pytest`):** `56 passed` covering all 4 roles, external RFQs, DWG/Vector-PDF QTO, concept/no-BOQ inquiries, RTL Arabic PDF BOQs, geometry-based split-quantity reconstruction & font-size-relative Arabic glyph-gap joining, repeated `HEADER` classification & embedded `FontFile2` `ToUnicode` CMap repair, PDF-to-Excel export, and multi-harness packaging.
- **Routing & Scale Benchmarks (`run_evals_and_benchmarks.py`):** `22/22` (`100%`), `25k`-node SQLite FTS5 ingest in `< 1s`, `100 MB` streaming SHA-256 in `< 1 MB` RAM.
- **Extreme & Brutal Adversarial Gauntlets:** `12/12` (`100%`) + `35/35` (`100%`, `48/48` pure-Arabic & `48/48` English routing accuracy, `100k`-node WAL concurrency & `1,000`-page streaming PDF).

```bash
uv sync
uv run python scripts/sync_skills.py --verify
uv run python scripts/validate_repo.py
uv run pytest -q
uv run python scripts/run_evals_and_benchmarks.py
uv run python evals/artificial_analysis_extreme_evals.py
uv run python evals/brutal_adversarial_gauntlet.py
```

---

## Licensing & Commercial Deployment

CharterQS is **source-available** under the [PolyForm Noncommercial License 1.0.0 with a Solo Freelancer Additional Grant](./LICENSE):

| Tier | Who Qualifies | Terms & What Is Included |
| :--- | :--- | :--- |
| **Community & Solo Freelancer** | Individual engineers, students, educators, charities, government bodies, and **Solo Freelancers** (single independent engineer working on their own account, zero employees, no competing SaaS/resale) | **Free** — Full access to all 24 `v0.0.1` skills and multi-harness bundles. |
| **Commercial & Enterprise** | Companies, contractors, PQS/engineering consultancies, developers, multi-person firms (2+ people), or **any employee using CharterQS for their employer's work** | **Paid Commercial License** — Official company license & invoice, white-label corporate branding setup, team onboarding workshop on live company tenders, priority support, and early access to upcoming **Post-Contract QS Pro Packs** (IPCs, Variation Orders, Final Accounts & EOT). |

For commercial licensing, team deployment, or custom corporate onboarding, contact **[kareemsafwat.com](https://kareemsafwat.com)**.
