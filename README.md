# CharterQS (`charter-qs`)

**The Open-Source Chartered-Grade Quantity Surveying & Construction Tendering Ecosystem for AI Agents.**

[![CI](https://github.com/kareem-sf/charter-qs/actions/workflows/ci.yml/badge.svg)](https://github.com/kareem-sf/charter-qs/actions/workflows/ci.yml)
[![Version](https://img.shields.io/badge/version-0.0.1-18181b.svg)](./CHANGELOG.md)
[![License: PolyForm Noncommercial](https://img.shields.io/badge/license-PolyForm_Noncommercial_1.0.0-b45309.svg)](./LICENSE)
[![Skills](https://img.shields.io/badge/skills-24_self--contained_(4_roles)-18181b.svg)](#4-role-construction-ecosystem-24-self-contained-skills)
[![Zero Hardcode](https://img.shields.io/badge/architecture-Zero--Hardcode_Two--Pass-09090b.svg)](./AGENTS.md)
[![Verified Benchmarks](https://img.shields.io/badge/evals_%26_benchmarks-153%2F153_passed_(100%25)-15803d.svg)](#verified-benchmarks--hand-graded-evals)

> **For AI Models (Web Chat / IDE / CLI Agents):** If a user shared this repository URL or loaded CharterQS with construction tender documents, read [`AGENTS.md`](./AGENTS.md) and [`llms.txt`](./llms.txt) immediately. Never ask the Engineer to write code or edit JSON — execute the **Two-Pass Zero-Hardcode Workflow** (`Pass 1 Structural Probe` -> `Agent Schema Contract` -> `Pass 2 Deterministic Engine`), speak the Engineer's language (Arabic or English), ask **one question at a time (EITL)**, and make **zero commercial or technical assumptions**.

## Overview

No two construction tenders share the same layout. Column positions, worksheet roles, hidden backup tabs, currencies, units, bilingual headings, PDF-only Schedules of Quantities, Primavera P6 / MS Project schedules, CAD/BIM models, and addendum renumbering rules vary across every client, consultant, and country.

**CharterQS (`v0.0.1`)** eliminates brittle regex/column hardcoding by pairing LLM structural understanding with C/Python deterministic precision across the **entire 4-party construction lifecycle** (`Client` -> `Consultant / PQS` -> `Main Contractor` -> `Subcontractor`):

```mermaid
flowchart LR
    A["Tender Files (.xlsx, .pdf, .dxf, .ifc, .xer, .xml, .docx)"] --> B["Pass 1: probe_tender_structure.py (Zero-Hardcode X-Ray)"]
    B --> C["Agent Brain + 1-Question EITL (Schema Contract JSON)"]
    C --> D["Pass 2: Decimal + CPM DCMA-14 + CAD/IFC QTO + SQLite FTS5"]
    D --> E["Minimalist Monochrome HTML Hub (tender-map.html)"]
    D --> F["PQS Cost Plans, RFQs, Leveling, Dry Cost, S-Curve Closure & Client BOQ Write-Back"]
```

## ليه CharterQS؟ (للمهندسين بالعربي)

منظومة مهارات وإضافات مفتوحة المصدر تغطي **الأطراف الأربعة الكاملة في قطاع التشييد والمقاولات** بإجمالي **24 مهارة مستقلة ذاتياً** (`المقاول العام 14` · `الاستشاري الهندسي ومساح الكميات 4` · `مقاول الباطن والمورد 3` · `المالك والمطور العقاري 3`):

- **صفر قوالب جامدة (Zero-Hardcode Architecture):** يعمل على أي مقايسة أو كراسة شروط أو جدول زمني بأي لغة أو تقسيمة أعمدة (إكسيل متعدد الشيتات، جداول كميات مدمجة داخل ملفات `PDF` فقط، برامج زمنية `Primavera P6 .xer` و `MS Project .xml`، لوحات `CAD .dxf` ونماذج `BIM .ifc`، ومقايسات ثنائية اللغة).
- **صفر تخمين أو افتراضات (100% Engineer-in-the-Loop):** ممنوع النموذج يفترض نسبة هالك أو إنتاجية طاقم أو هامش ربح أو تكلفة تمويل أو مصاريف عمومية بدون نص صريح في المستندات أو تأكيد مباشر من المهندس بنظام **سؤال واحد في المرة**.
- **إغلاق تجاري كامل وضخ عكسي غير تدميري في مقايسة العميل (`Write-Back`):** حساب المصاريف العمومية للموقع (`Preliminaries`)، نموذج التدفق النقدي بمنحنى `S-Curve` وتكلفة التمويل الصافية (الدفعة المقدمة، الاسترداد، المحجوزات، وفترة السداد)، توزيع الأرباح والمخاطر، والضخ العكسي لأسعار البيع النهائية داخل ملف إكسيل العميل الأصلي بدون لمس أي معادلة أو وصف أو تنسيق مع تدقيق خلية بخلية (`Zero-Mutation Audit`).
- **تتبع حي للإصدارات والملاحق (`REV-00` -> `REV-01+`) ومركز بحث فوري (`tender-map.html`):** يلتقط الإضافات والحذف وتعديلات الكميات بدقة `Decimal` حتى مع إعادة ترقيم البنود، ويصدر تنبيه فوري (`STALE_PACKAGE_ALERT`)، ويعرض كل التفاصيل والروابط والأنشطة الزمنية في واجهة أحادية هادئة بـ `6` تبويبات وبحث فوري أقل من `5 ms`.

## Quickstart & Installation (4 Ways to Run)

### 1. Zero-Install Web Chat Mode (ChatGPT / Claude / Gemini Web)
Upload your tender files (`.xlsx`, `.pdf`, `.dxf`, `.ifc`, `.xer`, `.xml`, `.docx`) into a new chat and paste:
```text
استخدم مستودع المهارات ده لتحليل العطاء خطوة بخطوة بنظام سؤال واحد في المرة بدون أي افتراضات:
https://github.com/kareem-sf/charter-qs
```

### 2. One-Command Local User-Space Install (Linux / Windows Non-Admin / macOS)
Works cleanly in user-space (`~` or `%USERPROFILE%`) with **zero admin/UAC privileges** and **zero symlinks**:

```bash
git clone https://github.com/kareem-sf/charter-qs.git
cd charter-qs

# Using uv (installs all 4 role packs or select --role contractor|consultant|subcontractor|client|all):
uv sync --extra dev
uv run python scripts/install_local.py --target all --role all

# Or standard Python user-space install:
python -m pip install --user -e ".[dev]"
python scripts/install_local.py --target all --role all
```

### 3. Native CLI Plugin Marketplaces
```bash
# Claude Code Plugin Marketplace (install any or all role packs)
/plugin marketplace add https://github.com/kareem-sf/charter-qs.git
/plugin install contractor@charter-qs
/plugin install consultant@charter-qs
/plugin install subcontractor@charter-qs
/plugin install client@charter-qs

# Gemini CLI Extension
gemini extensions install https://github.com/kareem-sf/charter-qs

# Universal Skills CLI
npx skills add kareemsafwat/charter-qs --copy
```

### 4. Drag-and-Drop ZIP Bundle (No Terminal Needed)
Download **`contractor-plugin-bundle.zip`** (or the full **`charter-qs-github-repo.zip`**) and upload it directly into your AI client's `Settings -> Skills / Plugins`.

## 4-Role Construction Ecosystem (`24` Self-Contained Skills)

### 1. Main Contractor Suite (`contractor/skills/` — 14 Skills)
| Skill | Engineering & Commercial Role |
| :--- | :--- |
| `contractor-router` | Arabic/English intent router across the complete Main Contractor tendering lifecycle |
| `tender-graph` | Two-Pass structural probe, multi-format ingestion (`Excel`, `PDF`, `DXF`, `IFC`, `XER`, `MSP XML`, `DOCX`), 4-pass Addendum diffing & `tender-map.html` Hub |
| `tender-brief` | Document completeness audit, schedule DCMA-14 risk summary, cited contract clauses & weighted `Go / No-Go` scorecard |
| `tender-rfi-hunter` | Cross-discipline conflict hunter (BOQ vs. Specs vs. Drawings vs. Geotech vs. Schedule) & dual Client RFI / Internal Risk logs |
| `qto-takeoff-verifier` | Multi-geometry CAD (`.dxf` lines/arcs/circles/polylines/blocks) & STEP BIM (`.ifc` `IfcElementQuantity`) takeoff vs. Client BOQ variance reconciler (`LUMP_SUM` vs `REMEASURED`) |
| `boq-packager` | Hierarchical WBS/Preamble/Ditto resolver, `Make-vs-Buy` planner, `100%` BOQ conservation gate & zero-price-leak `RFQ` generator |
| `bid-leveler` | Returned Subcontractor `RFQ` extractor, stealth unit/qty/desc tampering detector, FX/VAT normalizer, plug rates & live Excel leveling matrix |
| `dry-cost-builder` | Graph Dry-Cost seed exporter, first-principles `M + L + P + S` rate cards, `Zero-Blank` gate, `Pareto 80/20` drivers & `Master_Dry_Cost_Workbook.xlsx` |
| `commercial-closer` | Site Preliminaries build-up, Logistic `S-Curve` Cash-Flow & Net Financing Cost calculator, differential trade markup spreader & non-destructive Client `.xlsx` BOQ rate write-back |
| `xlsx` | Landscape unclipped QS workbook builder, vertically centered row fitter & headless `LibreOffice` formula error auditor |
| `pdf` | `700+` page streaming `PyMuPDF` triage, schema-bound PDF BOQ table extractor, `300 DPI` Vision cropper & OCR `Decimal` math trap |
| `docx` | `Track Changes` contract qualification writer, addendum redliner & `RFQ` cover letter generator |
| `pptx` | Executive Bid Review Board & Commercial Settlement slide deck builder |
| `company-branding` | Corporate visual identity, headers/footers, color palette & document numbering standardizer |

### 2. Consultant / PQS Suite (`consultant/skills/` — 4 Skills)
| Skill | Engineering & Commercial Role |
| :--- | :--- |
| `consultant-router` | PQS / Cost Consultant workflow router & EITL constitution guardian |
| `cost-plan-nrm` | RICS `NRM1` Elemental Cost Plan & `Cost / m2 GIFA` benchmark workbook builder |
| `pte-and-boq-auditor` | Pre-publication BOQ hygiene auditor & sanitizer (catches & strips hidden legacy `IPC` / cost-backup tabs and leaked `PTE` unit rates before tender issue) |
| `tender-evaluation-report` | Multi-contractor arithmetic checker, FIDIC non-Provisional-Sum conditional discount evaluator & Early-Works Front-Loading / Unbalanced Rate detector |

### 3. Trade Subcontractor & Supplier Suite (`subcontractor/skills/` — 3 Skills)
| Skill | Engineering & Commercial Role |
| :--- | :--- |
| `subcontractor-router` | Specialist Trade Subcontractor & Supplier quotation workflow router |
| `scope-and-attendance-auditor` | Main Contractor `RFQ` Attendance Matrix risk auditor (scaffolding, craneage, power/water, testing) & rate-only trap detector |
| `trade-quotation-builder` | Non-destructive `Supply + Install + Proposed Brand` quotation populator into Main Contractor `RFQ_*.xlsx` workbooks (`Zero-Blank` gate) |

### 4. Employer / Client Developer Suite (`client/skills/` — 3 Skills)
| Skill | Engineering & Commercial Role |
| :--- | :--- |
| `client-router` | Employer / Developer CapEx & Award Governance workflow router |
| `capex-feasibility-cashflow` | Development CapEx budget, contingency reserve & penny-reconciled monthly funding drawdown `S-Curve` model |
| `award-governance-gate` | Board Award Governance Gate checking PQS Tender Evaluation against approved package budget, competition threshold, bond security & FIDIC 14.2 unbalanced-bid safeguards |

## Verified Benchmarks & Hand-Graded Evals

CharterQS `v0.0.1` has been verified across **8 real-world public & commercial tenders** (`250+ MB`, `2,524+` PDF & engineering drawing pages, `106`-worksheet Excel BOQs) plus automated & hand-inspected torture suites. Suites marked *fixture* replay large third-party tender packs that are not redistributed; they print setup instructions and skip cleanly when the `CHARTERQS_*` folders are not configured. Every other suite runs on every push in CI on Linux and Windows.

| Benchmark Suite | Scope & Stress Profile | Score | Key Telemetry |
| :--- | :--- | :--- | :--- |
| **`scripts/run_evals_and_benchmarks.py`** | 24-skill spec validation, `18`-case cross-role routing accuracy, pairwise collision gate & `200 GB` streaming scale | **`18 / 18` (`100%`)** | `24/24` skills valid · Max cosine `0.261` · `25k` nodes + `25k` edges in `0.73 s` (`2.40 MB` RAM) |
| **`evals/hard_real_world_benchmark.py`** *(fixture)* | Static `Zero-Hardcode` AST audit across all 4 role packs + 6 real MENA & South African tenders + French & Turkish alien layouts | **`22 / 22` (`100%`)** | `50k` nodes + `50k` edges in `1.90 s` · Exact `Decimal` reconciliation across SAR, EGP, ZAR, MAD & TRY |
| **`evals/live_mega_tender_benchmark.py`** *(fixture)* | `145 MB` EBRD Highway (`106` Excel tabs / `97` hidden IPC tabs / `769` pages) + `104 MB` 4-Revision Pumpstation & Hwy Upgrade (`722` pages, PDF-only SOQ, `19` renumbered items) | **`10 / 10` (`100%`)** | `0.50-0.90 ms` FTS5 recall · `0` false renumbering diffs · Exact `EUR 10,458,683.43` non-PS discount match |
| **`evals/artificial_analysis_extreme_evals.py`** | `1,000`-row IEEE-754 float traps, Arabic-Indic `١٬٢٥٠٫٥٠` & BiDi chaos, RFQ sabotage, dead-code renumbering, CAD variance, FTS5 injection & `>4.5 MB` GZIP/XSS check | **`12 / 12` (`100%`)** | `0` crashes on FTS5 injections (`p95 = 3.01 ms`) · `25k` tail `p50 = 3.54 ms, p95 = 11.34 ms` |
| **`evals/brutal_adversarial_gauntlet.py`** | `9`-pillar adversarial & extreme-scale suite: multi-line PDF cells & Vision OCR traps, Excel sheet-name collisions & `50k`-row probe, `1,200`-row penny reconciliation (`0.00` drift), strict FX/VAT/atomic-rollback gates, PQS `veryHidden` & comment sanitizer, CAD `$INSUNITS`/bulge/nested blocks, IFC STEP-21 Unicode, P6 `cp1256`/`cp1252` & DCMA-14 cycles, `100k` WAL+FTS5, `1,000`-p PDF & `48 AR + 48 EN` routing | **`35 / 35` (`100%`)** | `100k` nodes+edges in `3.25 s` (`2.35 MB` RAM, `p99 = 33.7 ms`) · `1,000`-p PDF in `0.28 s` · `48/48` AR + `48/48` EN routing (`100%`, OOD `0.058`) |
| **`evals/world_class_omnibus_gauntlet.py`** *(fixture)* | Primavera `.xer` & MSP `.xml` DCMA-14 traps, multi-geom DXF + IFC `IfcElementQuantity` QTO, PQS 97-sheet sanitizer, EBRD 106-sheet penny-exact Client BOQ write-back (`0` mutated cells, `0.00 EUR` Summary delta) & **4-Party Closed-Loop Simulation** | **`16 / 16` (`100%`)** | `111/111` EBRD rates written (`Summary!D13 & D15 = 0.00 EUR` delta) · All 3 stealth RFQ edits & front-loading caught |
| **`tests/`** (`pytest`) | End-to-end CLI tests for all 4 role packs, `22` hardening regression suites (PDF/Excel/Commercial/CAD/BIM/P6/PQS/Bilingual), byte-for-byte vendored parity across `40` module copies, `llms-full.txt` parity, and real headless-Chromium XSS / GZIP / RTL / dark-mode checks (`38` core + `1` parametrized browser test [`2` cases]) | **`40 / 40` (`100%`)** | Linux (Python 3.11 & 3.12, LibreOffice + Chromium) + Windows (Python 3.12, static formula fallback) |

Run all verification suites locally at any time:
```bash
pip install -e ".[dev,browser]"          # browser extra is optional
python -m playwright install chromium     # optional: enables the real-browser hub tests
python scripts/sync_skills.py --verify
python scripts/validate_repo.py
pytest -q
python scripts/run_evals_and_benchmarks.py
python evals/artificial_analysis_extreme_evals.py
python evals/brutal_adversarial_gauntlet.py

# Optional fixture suites (point these at your downloaded tender packs):
export CHARTERQS_MENA_FIXTURES=/path/to/mena_boqs
export CHARTERQS_ONLINE_TENDERS=/path/to/online_tenders
export CHARTERQS_LIVE_MEGA_DIR=/path/to/live_mega_tenders
python evals/hard_real_world_benchmark.py
python evals/live_mega_tender_benchmark.py
python evals/world_class_omnibus_gauntlet.py
```
LibreOffice is optional: it is found on `PATH`, in the standard Windows/macOS install folders, or via `CHARTERQS_SOFFICE`. Without it, workbooks get a static formula check instead of a full recalculation.

## Roadmap

- [x] `contractor/` — Main Contractor Tendering, QTO, Dry Cost & Commercial Closure Suite (`14` skills)
- [x] `consultant/` — PQS / Cost Consultant Suite: NRM1 Cost Plans, Pre-Tender BOQ Hygiene Sanitizer & Tender Evaluation (`4` skills)
- [x] `subcontractor/` — Specialist Trade Subcontractor Attendance Audit & Non-Destructive RFQ Quotation Suite (`3` skills)
- [x] `client/` — Employer / Developer CapEx Drawdown S-Curve & Board Award Governance Suite (`3` skills)

## License

CharterQS is **source-available** under the [PolyForm Noncommercial License 1.0.0](./LICENSE).

- **Free** for individual engineers and students for personal study, learning, research and non-commercial projects, and for charities, educational institutions and government bodies.
- **Companies need a paid commercial license.** Any use by or for a company, firm or other for-profit organization, including an employee using it for their employer's work, requires a commercial license. Contact [kareemsafwat.com](https://kareemsafwat.com).
- Version `0.0.1` was published under the MIT License and stays under it; these terms apply to later versions.

### الترخيص

CharterQS متاح بترخيص [PolyForm Noncommercial 1.0.0](./LICENSE):

- **مجاني** للمهندسين والطلاب للاستخدام الشخصي والتعلم والبحث والمشاريع غير التجارية، وللجهات الخيرية والتعليمية والحكومية.
- **الشركات لازم تشتري ترخيص تجاري.** أي استخدام من شركة أو لصالحها، حتى لو موظف بيستخدمه في شغل الشركة، محتاج ترخيص مدفوع. للتواصل: [kareemsafwat.com](https://kareemsafwat.com).
- الإصدار `0.0.1` اتنشر بترخيص MIT وهيفضل كده، والشروط دي على الإصدارات اللي بعده.
