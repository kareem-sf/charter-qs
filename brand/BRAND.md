# CharterQS identity guidelines · دليل هوية تشارتر كيو إس

Version 1 · Sheet BR-001 · Rev P01. The visual showcase is [`brand/index.html`](./index.html) (open it locally; add `?lang=ar` for Arabic).
Spreadsheet, Word and PowerPoint rules are in [`OUTPUTS.md`](./OUTPUTS.md).

---

## 1. Positioning

**Tagline:** *Every figure, traced to its source.*
**بالعربي:** *كل رقم منسوب لمصدره.*

In Arabic, منسوب means both "level, measured from a datum" and "attributed to". The line describes the mark and the product at once.

**What CharterQS is.** A source-available, bilingual (Arabic/English) set of quantity-surveying and tendering skills for AI agents. Messy tender packs go in. Cited facts, deterministic `Decimal` calculations and Engineer-confirmed decisions come out.

**Three pillars**, always in this order:

| # | English | العربية | What it means in the product |
|---|---|---|---|
| 01 | Cited | موثّق | Every fact carries `[File - Page/Sheet/Row]` or an Engineer confirmation. |
| 02 | Calculated | محسوب | Money and quantities come from scripts, never from prose arithmetic. |
| 03 | Confirmed | معتمد | Commercial judgement stays with the Engineer: one question at a time. |

**Audience.**

| Party | Typical reader | What they need to see first |
|---|---|---|
| Main Contractor | Estimating manager, tender engineer, commercial manager (Egypt, KSA, UAE, Qatar) | Speed on messy packs, zero mutation of the client BOQ, RFIs and Go/No-Go |
| Consultant / PQS | Cost manager, PQS (UK and GCC practice) | Arithmetic audit, unbalanced-rate detection, NRM1 cost plans |
| Subcontractor / Supplier | Trade estimator | Attendance traps, quoting into the contractor's RFQ without breaking it |
| Client / Employer | Development director, project controls | Budget vs. award, funding drawdown, governance gates |
| Lender / Funder, Claims (in progress) | Lender's monitor, claims consultant | Traceable figures they can audit |

**Personality.** A senior quantity surveyor who has seen every way a BOQ can be wrong. Exact, calm and unflashy. Shows the working. Never sells.

| Is | Is not |
|---|---|
| Precise | Hyped |
| Traceable | Magical ("AI-powered", "smart") |
| Bilingual by default | Translated as an afterthought |
| Quietly confident | Certified, chartered or "approved" by anyone |

---

## 2. Voice and tone

### English

1. **Lead with the figure and its source.** "Retention is 5%, half released at Taking-Over [03_Particular_Conditions.pdf, p. 13]. Confirm?"
2. **Units on every number.** `612.50 m³`, `SAR 284,812.50`, `14 days`. Currency is an ISO code before the amount.
3. **One question, three options.** A / B / C, with the question last.
4. **Claim only what the repository can prove.** Name the test or script. If a suite needs private data, say so.
5. **Plain verbs.** Check, trace, flag, reconcile, write back. Not leverage, empower, revolutionise or unlock.
6. **British spelling in docs** (colour, organise, programme for a construction programme). Keep the spelling of code identifiers as written.
7. **No exclamation marks, no emoji** in product text, deliverables or commit messages.

### العربية

1. **في الشات: نفس لهجة المهندس.** لو كتب بالمصري نرد بالمصري المهني، ولو كتب بالخليجي أو بالفصحى نرد بالفصحى المبسطة. ما نخلطش لهجتين في نفس الرسالة.
2. **في الملفات والتقارير: فصحى مبسطة.** المستند الرسمي (مقايسة، تقرير تقييم، خطاب) بيتكتب بالفصحى المبسطة، بمصطلحات السوق المحلي (شوف الجدول تحت).
3. **الرقم ومصدره الأول.** «نسبة المحتجزات 5% ونصها بيتصرف عند الاستلام [الشروط الخاصة، صفحة 13]. نعتمدها؟»
4. **أرقام غربية (0-9) في كل الجداول التجارية**، علشان تطابق ملف الإكسيل. الأرقام الهندية (٠-٩) مسموحة في النص الجاري بس لو المهندس بيستخدمها.
5. **المصطلح الإنجليزي بين قوسين أول مرة** لو المصطلح العربي مش موحد: «مبلغ احتياطي (Provisional Sum)».
6. **ممنوع المبالغة:** لا «ثوري»، ولا «ذكي»، ولا «دقة 100% مضمونة». نقول اللي اتقاس واتجرب.
7. **سؤال واحد في المرة،** بخيارات أ / ب / ج.

### Say / don't say

| Say | Don't say |
|---|---|
| Three benchmark suites need private tender packs, so CI skips them. | 100% verified on 250+ MB of real tenders. |
| The BOQ has 3 rate-only items that need an RFI before pricing. | Our AI instantly handles all your pricing needs! |
| CharterQS checks the arithmetic; the Engineer signs the figure. | Chartered-grade / RICS-standard / certified accuracy. |
| المقايسة فيها 3 بنود فئة فقط محتاجة استيضاح قبل التسعير. | ذكاؤنا الاصطناعي الثوري هيحل كل مشاكل التسعير فورًا! |
| الحساب بالسكربت، والاعتماد للمهندس. | دقة 100% مضمونة في كل المناقصات. |

### Glossary (use these, consistently)

Egypt and the Gulf use different words for the same thing. Mirror the tender's own term first. If the tender has none, use the Egypt column for an Egyptian project and the Gulf column for the GCC.

| English | Egypt | Gulf (KSA / UAE / Qatar) |
|---|---|---|
| Bill of Quantities (BOQ) | المقايسة | جدول الكميات |
| Rate | الفئة | سعر الوحدة |
| Amount | الإجمالي / القيمة | المبلغ |
| Take-off | حصر الكميات | حصر الكميات |
| Tender | مناقصة | مناقصة (KSA: منافسة) |
| Addendum | ملحق | ملحق |
| RFI | استيضاح | طلب استيضاح / طلب معلومات |
| Employer | صاحب العمل / المالك | صاحب العمل |
| Engineer (FIDIC) | المهندس / الاستشاري | المهندس |
| Main contractor | المقاول الرئيسي / العام | المقاول الرئيسي |
| Subcontractor | مقاول الباطن | مقاول الباطن |
| Preliminaries | المصاريف العامة للموقع | البنود العامة (Preliminaries) |
| Provisional sum | مبلغ احتياطي | مبلغ احتياطي / مبلغ مؤقت |
| Prime cost sum | مبلغ أساسي | مبلغ تكلفة أولية (PC Sum) |
| Retention | المحتجزات | المحتجزات / ضمان محتجز |
| Advance payment | الدفعة المقدمة | الدفعة المقدمة |
| Bid bond | التأمين الابتدائي | الضمان الابتدائي |
| Performance bond | التأمين النهائي / خطاب ضمان نهائي | ضمان حسن التنفيذ |
| Interim payment certificate | مستخلص جاري | شهادة دفع مرحلية |
| Variation | أمر تغيير / أعمال إضافية | أمر تغييري |
| Taking-Over Certificate | شهادة الاستلام الابتدائي | شهادة الاستلام |
| Programme (schedule) | البرنامج الزمني | الجدول الزمني |
| Dry cost | التكلفة المباشرة | التكلفة المباشرة |
| Markup (OH&P) | نسبة المصاريف غير المباشرة والربح | نسبة المصاريف العامة والربح |

---

## 3. Naming conventions

| Thing | Rule | Examples |
|---|---|---|
| Product | **CharterQS** in prose (one word, capital C, Q, S). `charter-qs` for repo, package and CLI ids. Arabic: **تشارتر كيو إس**. | Never "Charter QS", "CharterQs", "Charter-QS" in prose. |
| Roles (folders) | One lowercase English noun per party. | `contractor/`, `consultant/`, `subcontractor/`, `client/` (future: `supplier/`, `lender/`, `claims/`) |
| Role display names | Fixed bilingual pairs from `tokens.json` → `role`. | Main Contractor · المقاول الرئيسي; Consultant / PQS · الاستشاري / مساح الكميات |
| Routers | `<role>-router` | `contractor-router`, `client-router` |
| Skills | kebab-case, 2 to 4 words, `<object>-<job>`: the document or decision first, then what the skill does or is. | `tender-brief`, `bid-leveler`, `boq-packager`, `award-governance-gate` |
| Deliverables | `Title_Case_With_Underscores.<ext>`, with a revision when issued. | `Consultant_RFI_Log.xlsx`, `Bid_Comparison_REV-01.xlsx` |
| Revisions | `REV-00`, `REV-01`… for tender issues; `P01`, `C01` for our own drafts and issued documents. | |

Never put "AI", "smart", "auto", "magic", "pro", "chartered" or an institution's name or acronym in a skill, role or file name. Methods and standards (NRM1, FIDIC, DCMA 14-point) can appear in skill descriptions, because they describe what the software reads.

---

## 4. Logo

The **datum mark** is the level target from sections and elevations: a circle split into quarters, sitting on a datum line. The NE quarter is brass and the SW quarter is ink. The datum line runs out to the right and doubles as the tail of a **Q**.

**Geometry** (R = outer radius): ring R/5, quadrant gap R/7.5, datum line R/5 thick and running R/2 past the ring. The favicon drops the gap so it stays crisp at 16 px.

**Files** (`brand/logo/`, outlined SVG paths that need no fonts):

| File | Use |
|---|---|
| `charterqs-mark.svg` / `-reversed` / `-mono` | Mark alone: avatars, app icons, stamps |
| `favicon.svg` | Browser tabs; follows the OS light/dark setting |
| `charterqs-logo.svg` / `-reversed` / `-mono` | English lockup, the default |
| `charterqs-logo-ar.svg` / `-reversed` / `-mono` | Arabic lockup. The mark sits on the right and the datum line runs toward the text. |
| `charterqs-lockup-bilingual.svg` / `-reversed` | Covers, title blocks, social cards |

Rebuild them with `python brand/scripts/build_logo.py --font-dir <IBM Plex OTF folder>`. You need `uharfbuzz` and `fonttools` to rebuild, but not to use the files.

**Clear space:** R on every side. **Minimum size:** mark 16 px (favicon art), lockup 96 px wide.

| Do | Don't |
|---|---|
| Use the supplied SVGs unchanged | Rotate, mirror (except in the Arabic lockup) or recolour the quarters |
| Use the reversed art on ink or photographs | Put the mark in a seal, shield, crest, laurel or roundel |
| Use the mono mark for stamps, fax and engraving | Typeset the wordmark in a live font |
| Keep brass to the NE quarter | Add post-nominals, "Chartered", "Accredited" or an institution's colours |

### No-affiliation rule

CharterQS is not affiliated with, endorsed by or accredited by RICS, CIOB, CIArb, ICE, FIDIC or any professional or standards body. The mark must never look like an institutional seal, and no copy may imply membership, chartered status or certification. "Charter" refers to the rules the agent is bound by (the Engineer-in-the-Loop charter), not to a Royal Charter. Put this sentence in every public surface's footer:

> CharterQS is not affiliated with, endorsed by or accredited by RICS, CIOB, CIArb, ICE, FIDIC or any other professional or standards body.
>
> تشارتر كيو إس مش تابع ولا معتمد من RICS أو CIOB أو CIArb أو ICE أو FIDIC أو أي جهة مهنية أو جهة معايير.

---

## 5. Colour

Source of truth: [`tokens/tokens.json`](./tokens/tokens.json) (DTCG format). It generates [`tokens/tokens.css`](./tokens/tokens.css) (`--cq-*` custom properties, light and dark):

```bash
python brand/scripts/build_tokens.py          # regenerate tokens.css
python brand/scripts/build_tokens.py --check  # fail if stale (use in CI)
python brand/scripts/check_palette.py         # WCAG 2.2 contrast + CVD separation
```

| Family | Key steps | Role |
|---|---|---|
| **Datum Ink** (navy) | 900 `#0E1B2C` text · 700 `#1E3A5A` action · 600 `#2A5480` link/focus | Structure, text, primary action |
| **Survey Brass** | 500 `#C08A2A` decorative lines and the mark only · 700 `#8A5F12` brass text | The single accent; use it sparingly, as a datum |
| **Drawing Paper** | 50 `#F8F6F1` page · 0 `#FFFFFF` surface · 200 `#E5E0D6` border | Light surfaces |
| **Graphite** (dark mode) | bg `#0A121E` · surface `#0F1A2A` · text `#ECEFF4` | Dark surfaces; its own steps, not an inversion |
| Status | pos `#1D6B3F` · neg `#B42318` · warn `#8F5500` (dark: `#6DD39A` / `#FF8A7A` / `#F2B65A`) | Reserved for state. Always with a word or icon. |

**Measured contrast** (WCAG 2.2, `check_palette.py`, 150 of 150 pairings pass):

| Pair | Light | Dark | Target |
|---|---|---|---|
| text-1 on surface (body) | 17.33 | 15.16 | AAA 7:1 |
| text-2, worst ground | 7.79 | 8.02 | AAA 7:1 |
| text-3, worst ground (meta only) | 5.09 | 5.12 | AA 4.5:1 |
| action-fg on action | 11.61 | 11.96 | AAA 7:1 |
| role chip label on tint (worst) | 4.60 | 5.93 | AA 4.5:1 |
| chart marks vs surface (worst) | 3.02 | 3.43 | 3:1 non-text |

Body text is AAA in both themes. `text-3` is for captions and metadata, never body copy.

### Party colours

| Party | Token | Light | Dark | Glyph |
|---|---|---|---|---|
| Main Contractor · المقاول الرئيسي | `--cq-role-contractor` | `#A3400A` | `#FF9A52` | crane |
| Consultant / PQS · الاستشاري / مساح الكميات | `--cq-role-consultant` | `#0A72A0` | `#5CCBF5` | dividers |
| Subcontractor · مقاول الباطن | `--cq-role-subcontractor` | `#0A5A4C` | `#3FCB8F` | spirit level |
| Client / Employer · المالك / صاحب العمل | `--cq-role-client` | `#8238C4` | `#E6BBFF` | building |
| Supplier · المورد | `--cq-role-supplier` | `#5F6A00` | `#C8CF4A` | crate |
| Lender / Funder · الممول | `--cq-role-lender` | `#2E3FB5` | `#8A9BFF` | bank |
| Claims & Delay · المطالبات والتأخير | `--cq-role-claims` | `#B0186E` | `#FF7AA8` | clock |

Each party also has a `-bg` tint for chips. Party colours are **identity, not data**. Seven hues at text contrast cannot all be told apart by colour-blind readers: some pairs fall to ΔE 1.2 (light, deuteranopia) and 1.1 (dark, protanopia) in simulation. So a party colour **always** ships with its glyph and its name. The gate is normal-vision separation ≥ 12 (measured: light 12.7, dark 13.5). Never use party colours as chart series.

---

## 6. Type

| Use | Family | Licence | Weights |
|---|---|---|---|
| Latin UI and documents | IBM Plex Sans | SIL OFL 1.1 | 400, 500, 600 |
| Arabic UI and documents | IBM Plex Sans Arabic | SIL OFL 1.1 | 400, 500, 600 |
| Codes, cell refs, rates in specimens | IBM Plex Mono | SIL OFL 1.1 | 400, 500 |

Plex Sans and Plex Sans Arabic were designed as one family, so mixed-script BOQ lines share colour and rhythm.

**Font-loading policy.** No font files are committed. Public pages (`brand/`, docs) may load Plex from Google Fonts. **Anything that can hold tender data (the `tender-map.html` hub, deliverables) makes no remote requests**: it uses local stacks only, because confidential tenders must not leak to third-party hosts.

```css
--cq-font-sans: "IBM Plex Sans", "IBM Plex Sans Arabic", "Segoe UI", system-ui, -apple-system, Roboto, "Noto Sans", "Noto Sans Arabic", Tahoma, sans-serif;
--cq-font-arabic: "IBM Plex Sans Arabic", "Segoe UI", "Noto Sans Arabic", "Geeza Pro", Tahoma, sans-serif;
--cq-font-mono: "IBM Plex Mono", ui-monospace, SFMono-Regular, "Cascadia Mono", Consolas, "Liberation Mono", monospace;
```

**Scale (px):** xs 11.5 · sm 12.5 · base 14 (app) · md 16 (documents) · lg 19 · xl 23 · 2xl 28 · 3xl 40 · 4xl 56. Headings 600, body 400, line-height 1.5 for Latin and 1.65 for Arabic. Arabic gets no letter-spacing, ever.

**Figures.** Use `font-variant-numeric: tabular-nums` in tables and Western digits in every commercial table. Numbers align right in LTR tables and left in Arabic tables, so the decimal column stays on the outer edge. Codes, file names and quantities keep their own direction inside Arabic text (`unicode-bidi: plaintext` / isolate).

---

## 7. Iconography

- 24 px grid, 2 px margin, **1.5 px stroke with round caps and joins**, `stroke="currentColor"`, no fills. It reads like a technical pen.
- Use objects from site and office, not metaphors: a crane, not a rocket; dividers, not a lightbulb.
- Icons label; they never replace the word. Every party glyph sits beside its name.
- Sizes: 16 (inline), 20 (buttons), 24 (navigation). Don't scale the stroke.
- Role glyphs are in `brand/icons/role-*.svg`.

---

## 8. Data visualisation

Chart colour is separate from party colour. Tokens: `--cq-viz-1…6`, `--cq-seq-100…900`, `--cq-div-under-*` / `--cq-div-over-*`, `--cq-viz-mid`.

| Job | Palette | Rule |
|---|---|---|
| Categorical (identity) | Light `#0954A6 #D47606 #1FA5A1 #733895 #8E8E1E #9A1361` · Dark `#3475C3 #C05A1F #60D4AD #984EB8 #BDB220 #C94F72` | Fixed order, never cycled. A 7th series folds into "Other". All-pairs charts (scatter, small multiples) take at most 3 series. |
| Sequential (magnitude) | Datum Ink 100 → 900 | One hue, light to dark |
| Diverging (variance) | Blue under (`#1E4F8A…`) / orange over (`#…9A4E0B`), neutral mid | Never red/green. Mid is grey, never a hue. |
| S-curve | Planned viz-1 solid · Actual viz-2 solid + markers · Forecast viz-2 dashed `6 4` · Funding viz-3 dotted `2 3` | Line style differs too, so the chart survives greyscale print. |

**Measured CVD separation** (Machado 2009 at severity 1.0, OKLab ΔE×100, `check_palette.py`):

| Palette | Normal | Protan | Deutan | Tritan |
|---|---|---|---|---|
| Categorical light, adjacent pairs | 23.9 | 16.1 | 16.9 | 18.2 |
| Categorical dark, adjacent pairs | 27.8 | 23.2 | 19.1 | 20.7 |
| Diverging poles | 17.1 | 17.3 | 17.3 | 16.0 |

The target is ≥ 8 and the floor is ≥ 6 with a second encoding. All series are ≥ 3:1 against the surface (worst: 3.02 light, 3.43 dark). Use one y-axis only. Use 2 px lines, 8 px markers, a legend for two or more series, and direct labels for four or fewer. Values and labels use text colours, never the series colour.

---

## 9. Surfaces using this identity

| Surface | Path |
|---|---|
| Showcase | `brand/index.html` |
| Social preview (1280×640) | `brand/social/social-preview.png`, from `social-preview.html` |
| Tender hub | `contractor/skills/tender-graph/assets/tender_map_template.html` |
| Screenshots | `brand/screenshots/` (regenerate with `python brand/scripts/render_and_audit.py --final`) |
| Office deliverables | [`OUTPUTS.md`](./OUTPUTS.md) |
