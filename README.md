<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="./brand/logo/charterqs-lockup-bilingual-reversed.svg">
    <img src="./brand/logo/charterqs-lockup-bilingual.svg" alt="CharterQS · تشارتر كيو إس" width="360">
  </picture>
</p>

<h3 align="center">Every figure, traced to its source.<br><span dir="rtl">كل رقم منسوب لمصدره.</span></h3>

<p align="center">
  Source-available, bilingual (Arabic / English) quantity-surveying and tendering skills for AI agents.<br>
  Messy tender packs in. Cited facts, deterministic calculations and Engineer-confirmed decisions out.
</p>

<p align="center">
  <a href="https://github.com/kareem-sf/charter-qs/actions/workflows/ci.yml"><img src="https://github.com/kareem-sf/charter-qs/actions/workflows/ci.yml/badge.svg" alt="CI"></a>
  <a href="./CHANGELOG.md"><img src="https://img.shields.io/badge/version-0.0.1-0E1B2C.svg" alt="Version 0.0.1"></a>
  <a href="./LICENSE"><img src="https://img.shields.io/badge/licence-PolyForm_Noncommercial_1.0.0-8A5F12.svg" alt="Licence: PolyForm Noncommercial 1.0.0"></a>
  <a href="#roles-and-skills"><img src="https://img.shields.io/badge/skills-42_across_7_role_packs-1E3A5A.svg" alt="42 skills across 7 role packs"></a>
</p>

<p align="center">
  <a href="#quickstart">Quickstart</a> ·
  <a href="#roles-and-skills">Roles &amp; skills</a> ·
  <a href="#verification">Verification</a> ·
  <a href="#بالعربي">بالعربي</a> ·
  <a href="./brand/BRAND.md">Brand</a> ·
  <a href="#licence">Licence</a>
</p>

---

> **For AI agents (web chat, IDE or CLI):** if a user shared this repository with tender documents, read [`AGENTS.md`](./AGENTS.md) and [`llms.txt`](./llms.txt) first. Follow the Two-Pass workflow: structural probe, then a schema contract, then the deterministic engine. Reply in the Engineer's language, ask one question at a time, and assume no commercial or technical fact.

## What it does

No two tenders share a layout. Column positions, sheet roles, hidden backup tabs, currencies, units, PDF-only schedules of quantities, Primavera P6 / MS Project programmes, CAD and BIM models all change from client to client and country to country. CharterQS doesn't guess at structure with hard-coded patterns. An agent reads a compact structural X-ray of the files, writes a schema contract, and hands it to deterministic Python that does the arithmetic.

| | | |
|---|---|---|
| **01 · Cited** | **02 · Calculated** | **03 · Confirmed** |
| Every fact carries `[File - Page/Sheet/Row]` or an explicit Engineer confirmation. | BOQ extensions, cash flow, financing cost and write-back run in `Decimal` Python with live Excel formulas, never in prose. | Commercial judgement stays with the Engineer: one multiple-choice question at a time. |

```mermaid
flowchart LR
    A["Tender files<br/>xlsx · pdf · dxf · ifc · xer · xml · docx"] --> B["Pass 1<br/>probe_tender_structure.py"]
    B --> C["Agent + Engineer<br/>schema contract (one question at a time)"]
    C --> D["Pass 2<br/>Decimal · SQLite FTS5 · DCMA-14 · CAD/IFC QTO"]
    D --> E["tender-map.html hub"]
    D --> F["Cost plans · RFQs · leveling · dry cost · cash flow · client BOQ write-back"]
```

The `tender-graph` skill renders everything into one offline `tender-map.html` hub. It makes no network requests, follows your light/dark setting, and works in Arabic (RTL) and English.

<p align="center">
  <img src="./brand/screenshots/hub-desktop-light-en-overview.png" alt="tender-map.html hub, English, light theme" width="49%">
  <img src="./brand/screenshots/hub-desktop-dark-ar-overview.png" alt="tender-map.html hub, Arabic, dark theme" width="49%">
</p>
<p align="center"><sub>Fictional demo project (<code>brand/scripts/build_demo_hub.py</code>). Left: English, light. Right: Arabic, dark.</sub></p>

## Quickstart

### 1. Web chat, no install (ChatGPT, Claude, Gemini)

Upload your tender files into a new chat and paste:

```text
Use this skills repository to analyse the tender step by step, one question at a time, with no assumptions:
https://github.com/kareem-sf/charter-qs
```

```text
استخدم مستودع المهارات ده لتحليل العطاء خطوة بخطوة بنظام سؤال واحد في المرة بدون أي افتراضات:
https://github.com/kareem-sf/charter-qs
```

### 2. Local install (user space; no admin rights or symlinks needed)

```bash
git clone https://github.com/kareem-sf/charter-qs.git
cd charter-qs

# with uv
uv sync --extra dev
uv run python scripts/install_local.py --target all --role all   # or --role contractor|consultant|subcontractor|client

# or with pip
python -m pip install --user -e ".[dev]"
python scripts/install_local.py --target all --role all
```

### 3. Plugin marketplaces

```bash
# Claude Code
/plugin marketplace add https://github.com/kareem-sf/charter-qs.git
/plugin install contractor@charter-qs      # also: consultant, subcontractor, client, claims, supplier, lender

# Gemini CLI
gemini extensions install https://github.com/kareem-sf/charter-qs
```

### 4. ZIP bundles

Tagged releases attach one `<role>-plugin-bundle.zip` per role pack (built by `scripts/ship_incremental.py`). Upload one in your AI client's skills or plugins settings.

## Roles and skills

Forty-two self-contained skills in seven role packs. Each pack has a router that reads Arabic or English intent and sends the request to the right skill.

### Main Contractor · المقاول الرئيسي (`contractor/skills/`, 14)

| Skill | What it does |
|---|---|
| `contractor-router` | Routes Arabic/English requests across the tendering lifecycle and enforces the Engineer-in-the-Loop rules |
| `tender-graph` | Probes and ingests Excel, PDF, DXF, IFC, XER, MSP XML and DOCX into SQLite FTS5; diffs addenda; renders `tender-map.html` |
| `tender-brief` | Completeness gate, DCMA-14 programme check, cited clauses and a weighted Go / No-Go scorecard |
| `tender-rfi-hunter` | Finds conflicts across BOQ, specs, drawings and programme; writes a consultant RFI log and a separate internal risk log |
| `qto-takeoff-verifier` | Compares DXF and IFC take-off against the client BOQ (`REMEASURED` vs `LUMP_SUM`) |
| `boq-packager` | Parses the BOQ hierarchy, plans make-vs-buy, checks 100% quantity conservation and writes price-free RFQs |
| `bid-leveler` | Extracts returned RFQs, flags tampered units, quantities or descriptions, reads returned quotes in any declared layout, flags every change to the issued RFQ, normalises FX/VAT, plugs missing rates from Engineer-confirmed Facts (the peer rule only where two or more bidders priced the line) and builds `Bid_Comparison.xlsx` |
| `dry-cost-builder` | First-principles M + L + P + S rate cards, zero-blank gate, Pareto drivers (cut-off only as a stated fact) and `Master_Dry_Cost_Workbook.xlsx` |
| `commercial-closer` | Preliminaries, cash flow and net financing cost from the programme's cited cash profile (no built-in curve), markup spread and non-destructive client BOQ write-back |
| `xlsx` | QS workbook builder and formula checker (LibreOffice recalculation, or a static check without it) |
| `pdf` | Streaming PDF triage, schema-bound BOQ table extraction, 300 DPI crops for vision and OCR arithmetic checks |
| `docx` | Track-changes qualifications, addendum redlines and RFQ cover letters |
| `pptx` | Bid review and commercial settlement decks |
| `company-branding` | Applies a contractor's own name, colours and headers to generated deliverables |

### Consultant / PQS · الاستشاري / مساح الكميات (`consultant/skills/`, 6)

| Skill | What it does |
|---|---|
| `consultant-router` | Routes cost-consultant and PQS requests |
| `cost-plan-nrm` | Elemental cost plan structured on NRM1 with cost / m² GIFA benchmarks |
| `pte-and-boq-auditor` | Pre-issue BOQ hygiene: audits hidden tabs, comments and bound rates, and removes only what the Engineer decides (percentage-rate BoQs keep their rates) |
| `tender-evaluation-report` | Arithmetic audit across bidders, conditional discounts outside provisional sums, front-loading and unbalanced-rate detection |
| `interim-valuation-certifier` | Interim payment certificate: measured work, variations, materials on site, retention and its limit, advance recovery, less previous certificates, applied-vs-certified register |
| `variation-and-final-account` | Values variations by the contract's method (BOQ rate, pro-rata, star rate, dayworks), remeasures, adjusts provisional sums and settles the final account |

### Subcontractor · مقاول الباطن (`subcontractor/skills/`, 5)

| Skill | What it does |
|---|---|
| `subcontractor-router` | Routes trade subcontractor and supplier quotation requests |
| `scope-and-attendance-auditor` | Reads the main contractor's attendance matrix (Excel or PDF tick-box schedules: scaffold, craneage, power, water, testing) and flags rate-only traps |
| `trade-quotation-builder` | Fills supply, install and brand into the contractor's `RFQ_*.xlsx` without changing its structure, with declared tax basis, lump-sum, provisional-sum and percentage lines |
| `subcontract-terms-risk-review` | Cited register of proposed subcontract risk flags (pay-when-paid, set-off, LDs, retention, bonds, flow-down) with full clause text; the Engineer confirms or rejects each flag and each topic with no matching clause |
| `subcontract-payment-application` | Monthly payment application to the main contractor: measured work, variations, materials, retention and its limit, contra-charges, VAT, due and final dates |

### Client / Employer · المالك / صاحب العمل (`client/skills/`, 5)

| Skill | What it does |
|---|---|
| `client-router` | Routes employer and developer requests |
| `capex-feasibility-cashflow` | CapEx budget, contingency and a monthly funding drawdown from the contractor's programme or forecast (no built-in curve), reconciled to the cent |
| `award-governance-gate` | Checks the PQS evaluation against approved budget, bidder count, security and FIDIC 14.2 safeguards before award, with thresholds from the procurement policy or the Engineer |
| `change-control-board` | Routes each change order to the authority that must approve it, tracks contingency drawdown and the contract growth cap, and spots split changes |
| `drawdown-and-retention-ledger` | Checks the certificate chain, retention limit, certified vs. paid and lender funding draws |

### Claims & Disputes · المطالبات والنزاعات (`claims/skills/`, 4)

| Skill | What it does |
|---|---|
| `claims-router` | Routes claims, delay and quantum requests |
| `delay-analysis-tia` | Time impact analysis or contemporaneous windows analysis on Primavera P6 programmes, with a CPM engine checked against the dates P6 itself stored. Progress settings, data date, calendars and the critical-float threshold come from the file or the Engineer, never a default |
| `delay-quantum` | Prolongation cost, head-office overhead (Eichleay, Hudson, Emden and others) and measured-mile disruption |
| `notice-time-bar-tracker` | Notice deadlines and time bars (for example FIDIC 20.2) and the claim compliance timeline |

### Supplier / Manufacturer · المورد / المصنّع (`supplier/skills/`, 4)

| Skill | What it does |
|---|---|
| `supplier-router` | Routes supplier, manufacturer and distributor requests (Arabic / English) |
| `supplier-quote-builder` | Prices the buyer's RFQ schedule from the supplier price list with definitional unit conversions only; incoterms, lead time, validity, payment, tax and surcharges are cited facts |
| `price-escalation-calculator` | Index-linked contract price adjustment (FIDIC 13.8, MDB and public-authority rise-and-fall formulas) with cited coefficients and base / current indices |
| `delivery-schedule-from-programme` | Order-by and required-on-site dates worked back from a P6 / MS Project programme and cited lead times; matching activities are offered as options, never picked |

### Lender / Funder · الجهة الممولة (`lender/skills/`, 4)

| Skill | What it does |
|---|---|
| `lender-router` | Routes requests from a lender's technical advisor, independent engineer or monitoring surveyor |
| `drawdown-verification` | Reconciles a drawdown request line by line against certified payment certificates, retention, advance and amounts already funded |
| `cost-to-complete-and-contingency-adequacy` | Budget vs committed vs certified vs forecast per cost line, re-adding every printed subtotal, with contingency adequacy against cited risks |
| `programme-slippage-monitor` | Key-date and float slippage between two programme updates or two monitoring reports, with citations |

## Verification

Every row below is a command you can run. The numbers are from a local run of this revision (Linux, Python 3.13, headless Chromium for the browser tests).

| Command | What it checks | Result |
|---|---|---|
| `python scripts/validate_repo.py` | Manifests and version sync, skill frontmatter, referenced files, no symlinks | 0 errors |
| `pytest -q` | End-to-end CLI tests for all seven packs, strict-EITL fact-gate and detection regressions, real-corpus regressions, real-browser hub tests (XSS, GZIP, RTL, dark mode) | 454 passed |
| `python scripts/run_evals_and_benchmarks.py` | 42 skill specs, 49 cross-role Arabic/English routing cases, routing collision gate | 42/42 valid · 49/49 routed |
| `python scripts/build_llms_full.py --check` | `llms-full.txt` is rebuilt from `CLAUDE.md`, `llms.txt` and every `SKILL.md` | no drift |
| `python evals/artificial_analysis_extreme_evals.py` | Float traps, Arabic-Indic digits and bidi, RFQ sabotage, FTS5 injection, GZIP/XSS | 12/12 |
| `python evals/brutal_adversarial_gauntlet.py` | 35 adversarial and scale cases across PDF, Excel, commercial, CAD, IFC, P6, WAL/FTS5 and bilingual routing | 35/35 |
| `python brand/scripts/check_palette.py` | WCAG 2.2 contrast for 150 colour pairs and colour-vision-deficiency separation | 150/150 · status ok |

Three further suites (`evals/hard_real_world_benchmark.py`, `evals/live_mega_tender_benchmark.py`, `evals/world_class_omnibus_gauntlet.py`) replay large third-party tender packs that can't be redistributed. They skip cleanly unless you point the `CHARTERQS_*` variables at your own copies, so CI does not run them and this README reports no score for them.

```bash
pip install -e ".[dev,browser]"
python -m playwright install chromium   # optional: enables the browser tests
python scripts/validate_repo.py && pytest -q
python scripts/run_evals_and_benchmarks.py
python evals/artificial_analysis_extreme_evals.py
python evals/brutal_adversarial_gauntlet.py
```

### Real-project evaluation

The scripted suites above use synthetic data. On top of them, agents acting as senior quantity surveyors run the skills on **real, published tender documents** and grade every figure against an oracle outside CharterQS: totals printed in the document, LibreOffice recalculation, IfcOpenShell, MPXJ or an independent recomputation. Difficulty ratchets from T1 (one clean file) to T5 (faults planted by a different agent) and up whenever a tier reaches 100%. Raw third-party files are never committed; each case records its source URL and SHA-256.

See [`evals/agentic/PROTOCOL.md`](./evals/agentic/PROTOCOL.md), the [scoreboard](./evals/agentic/scoreboard.json) and the round logs in [`evals/agentic/rounds/`](./evals/agentic/rounds/). Round 1 found and fixed defects that every scripted suite had passed. Round 2 enforced the strict Engineer-in-the-loop rule in every engine. A blind red-team set of 40 sealed cases (56 injected faults, 30 traps where the only correct behaviour is to stop and ask) is graded by an independent grader against a sealed key; results per round are in the scoreboard, and a harder sealed T6 set (44 cases, 7 parties) follows once T5 reaches 100%.

LibreOffice is optional. CharterQS finds it on `PATH`, in the standard Windows/macOS folders, or through `CHARTERQS_SOFFICE`. Without it, workbooks get a static formula check and their formula verification reports `NOT_VERIFIED`, never `ok`.

## بالعربي

<div dir="rtl">

**تشارتر كيو إس** مجموعة مهارات متاحة المصدر لوكلاء الذكاء الاصطناعي في حساب الكميات والمناقصات، بالعربي والإنجليزي. بتغطي سبع أطراف: **المقاول الرئيسي (14)**، **الاستشاري / مساح الكميات (6)**، **مقاول الباطن (5)**، **المالك / صاحب العمل (5)**، **المطالبات والنزاعات (4)**، **المورد / المصنّع (4)**، و**الجهة الممولة (4)**.

- **موثّق:** كل رقم معاه مصدره `[الملف - الصفحة/الشيت/الصف]` أو تأكيد صريح من المهندس.
- **محسوب:** حساب المقايسة والتدفق النقدي وتكلفة التمويل والضخ العكسي في مقايسة العميل بيتعمل بسكربتات بايثون بدقة `Decimal`، مش بالكلام.
- **معتمد:** القرار التجاري للمهندس: سؤال واحد في المرة بخيارات أ / ب / ج، ومن غير أي افتراض لنسبة هالك أو إنتاجية أو هامش ربح أو تكلفة تمويل.
- **من غير قوالب جامدة:** بيشتغل على أي مقايسة أو كراسة شروط أو برنامج زمني: إكسيل متعدد الشيتات، مقايسات جوه PDF بس، Primavera P6 و MS Project، لوحات CAD ونماذج BIM.
- **مركز المناقصة `tender-map.html`:** ملف واحد بيشتغل من غير إنترنت، بيتابع الملاحق والإصدارات (`REV-00` ← `REV-01`)، ويدعم العربي من اليمين للشمال والوضع الداكن.

**البداية السريعة:** ارفع ملفات المناقصة في شات جديد والصق:

```text
استخدم مستودع المهارات ده لتحليل العطاء خطوة بخطوة بنظام سؤال واحد في المرة بدون أي افتراضات:
https://github.com/kareem-sf/charter-qs
```

</div>

## Identity

The mark is a datum target: a quartered level symbol sitting on a datum line that doubles as the tail of a Q. The palette is Datum Ink, Drawing Paper and one Survey Brass accent, and the type is IBM Plex Sans and IBM Plex Sans Arabic. Guidelines, tokens and checks are in [`brand/`](./brand/BRAND.md). Office deliverable rules are in [`brand/OUTPUTS.md`](./brand/OUTPUTS.md).

## Licence

CharterQS is **source-available** under the [PolyForm Noncommercial License 1.0.0](./LICENSE).

- **Free** for individual engineers and students for personal study, learning, research and non-commercial projects, and for charities, educational institutions and government bodies.
- **Companies need a paid commercial licence.** Any use by or for a company, firm or other for-profit organisation needs one, including an employee using it for their employer's work. Contact [kareemsafwat.com](https://kareemsafwat.com).
- Version `0.0.1` was published under the MIT License and stays under it. These terms apply to later versions.

<div dir="rtl">

**الترخيص:** مجاني للمهندسين والطلاب للاستخدام الشخصي والتعلم والبحث والمشاريع غير التجارية، وللجهات الخيرية والتعليمية والحكومية. **الشركات لازم تشتري ترخيص تجاري**: أي استخدام من شركة أو لصالحها محتاج ترخيص مدفوع، حتى لو كان موظف بيستخدمه في شغل الشركة. للتواصل: [kareemsafwat.com](https://kareemsafwat.com). الإصدار `0.0.1` اتنشر بترخيص MIT وهيفضل كده.

</div>

---

<sub>CharterQS is not affiliated with, endorsed by or accredited by RICS, CIOB, CIArb, ICE, FIDIC or any other professional or standards body. Names of standards and methods (NRM1, FIDIC, DCMA 14-point) describe what the software reads; they are not endorsements. CharterQS checks the arithmetic; a qualified professional remains responsible for every figure issued.</sub>
<br>
<sub dir="rtl">تشارتر كيو إس مش تابع ولا معتمد من RICS أو CIOB أو CIArb أو ICE أو FIDIC أو أي جهة مهنية أو جهة معايير.</sub>
