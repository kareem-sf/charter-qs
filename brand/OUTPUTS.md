# Deliverable guidelines: xlsx, docx, pptx · إرشادات الملفات

These rules cover files the skills produce for an Engineer: workbooks, letters, reports and decks. They apply the CharterQS identity ([`BRAND.md`](./BRAND.md)) *only where the file is ours*.

> **The client's file is never restyled.** Write-back into a client BOQ, a returned RFQ or a tender form is Zero-Mutation: no fonts, fills, widths, headers or sheet order change. Brand rules apply to the cover sheets, logs, reports and decks we generate, not to the cells we fill.

When a contractor or consultant has configured `company-branding`, **their** identity replaces CharterQS on every deliverable. CharterQS then appears only as a small "Prepared with CharterQS" line in the document properties or footer. The house defaults below are the fallback.

---

## 1. Mapping to `company-branding` profile keys

`contractor/skills/company-branding/assets/default-brand-profile.json` is the per-company override. When no company profile exists, use these house values:

| Profile key | Purpose | CharterQS house default |
|---|---|---|
| `company_name_en` / `company_name_ar` | Header left / right | Company name from the Engineer. Never "CharterQS". |
| `primary_hex` | Header band, table header fill, cover title | `0E1B2C` (Datum Ink 900) |
| `accent_hex` | Rules, totals underline, cover datum line | `8A5F12` (Survey Brass 700, text-safe) |
| `alert_hex` | Anomaly text, failed checks | `B42318` (neg) |
| `font_heading` / `font_body` | Office fonts | `Calibri` (see §2) |
| `header_tagline` | Confidentiality line | `Commercial & Tendering - Confidential` / `إدارة العطاءات - سري` |

Hex values are written without `#` to match the profile format and `openpyxl`.

---

> `apply_contractor_brand.py` refuses any workbook without a `Provenance` sheet or the `CharterQS generated` keyword, so a client's own file is never restyled.

## 2. Fonts in Office files

Office files are opened on machines we don't control, so they use fonts that ship with Windows and macOS Office. Don't embed fonts.

| Script | Headings | Body | Numbers / codes |
|---|---|---|---|
| Latin | Calibri 600 (bold) | Calibri 10 to 11 | Calibri (tabular by default); Consolas for cell refs |
| Arabic | Calibri, or Segoe UI where Calibri lacks a glyph | Same | Western digits, same font |

IBM Plex (the brand face) is used for the web, PNG and PDF exports we render ourselves. Use it in Office files only if the Engineer's organisation has it installed.

---

## 3. Workbooks (`.xlsx`)

### 3.1 Sheet order and cover sheet

1. **`Cover`**: the first sheet, always visible, printed on one A4 portrait page.
2. **`Read_Me`** (optional): sources, assumptions confirmed by the Engineer, and an EITL decision log reference.
3. Working sheets in calculation order: inputs → calculations → summary.
4. No hidden sheets in anything issued outside the company (the `pte-and-boq-auditor` rule applies to our own files too).

**Cover sheet block** (cells `B2:F20`; column A is a 2-character gutter):

| Row | Content |
|---|---|
| B2 | Company name (EN), bold 16, `primary_hex` |
| B3 | Company name (AR), right-aligned in `F3` on an RTL cover |
| B5 | Document title, e.g. `Bid Comparison: WP-09 Ceilings` |
| B6 | Project name as written in the tender |
| B8:C13 | Title block: Project ref · Package · Revision (`REV-00`) · Status (`For review` / `For approval` / `Issued`) · Prepared by · Date (ISO `2026-12-06`) |
| B15 | Source list: `[File - Sheet/Page]` for every input file |
| B18 | Confidentiality line (`header_tagline`) |
| B20 | `Prepared with CharterQS · Every figure, traced to its source.` in 8 pt grey `5A6577` |

Put a thin bottom border in `accent_hex` under the title row. That is the "datum line" and the only brass on the sheet.

### 3.2 Header and footer (page setup)

| Position | Content |
|---|---|
| Header left | `&"Calibri,Bold"` company name |
| Header centre | Document title |
| Header right | `header_tagline` |
| Footer left | `&F` file name · `&A` sheet name |
| Footer centre | `Page &P of &N` / `صفحة &P من &N` |
| Footer right | Revision and date |

Use A4 landscape for working sheets and A4 portrait for the cover. Fit all columns to one page wide, repeat header rows (`print_title_rows`), and turn gridlines off in print.

### 3.3 Cell colour conventions

These are the financial-model conventions already used by the `xlsx` skill and `qs_excel_engine.py`. Keep them exactly:

| Cell kind | Font | Fill |
|---|---|---|
| Hard-coded input (rate, wastage %, productivity, FX) | Blue `0000FF` | Light cream `FFFDF0` |
| Same-sheet formula | Black `000000` | none |
| Cross-sheet link | Green `008000` | none |
| Anomaly / plug rate / failed check | Black on light red | `FDE8E8` |
| Table header | White `FFFFFF`, bold | `primary_hex` |
| Subtotal / total rows | Bold, top border `accent_hex` | `F1EEE7` (paper subtle) |

The brand colours go on headers, covers and rules only, never on data cells. Colour is never the only signal: an anomaly also gets a text flag in a `Check` column.

### 3.4 Number formats

| Quantity | Format | Example |
|---|---|---|
| Money | `#,##0.00;(#,##0.00);"-"` | `284,812.50`, `(1,250.00)`, `-` |
| Money with code in header, not cell | header `Amount (SAR)` | |
| Quantity | `#,##0.00` (or `#,##0.000` for m³ / t when the BOQ uses three decimals) | `612.50` |
| Rate | `#,##0.00` | `465.00` |
| Percentage | `0.0%`, or `0.00%` for markups and retention | `5.00%` |
| Dates | `yyyy-mm-dd` | `2026-12-06` |
| Item refs and codes | Text (`@`) so `02.10` stays `02.10` | |

- Show negatives in brackets, not red. Red is reserved for anomalies.
- Use Western digits (0-9) in every commercial cell, Arabic sheets included.
- Keep the source's precision. Never round in a format what the calculation keeps; round only where the contract says so, with a `ROUND()` formula.
- Units go in a `Unit` column using the tender's spelling (`m3` or `m³`), never in the number format.

### 3.5 Arabic (RTL) sheets

| Rule | How (openpyxl) |
|---|---|
| Sheet direction right-to-left | `ws.sheet_view.rightToLeft = True` |
| Column A is the rightmost column; keep logical order (Ref, Description, Qty, Unit, Rate, Amount) | Don't reverse columns to "fake" RTL |
| Arabic text right-aligned, wrap on | `Alignment(horizontal="right", vertical="center", wrap_text=True, readingOrder=2)` |
| Numbers stay right-aligned in their cells (Excel mirrors the sheet, not the digits) | `Alignment(horizontal="right")` |
| Mixed AR/EN descriptions | Keep the source string; don't insert direction marks into client text |
| Sheet names | ASCII or Arabic. Max 31 chars, no `[]:*?/\`. Prefer an ASCII name plus an Arabic title in `B2` for formula portability. |
| Header/footer | Mirror left/right: company AR name on the right |
| Bilingual workbook | One sheet per language (`Summary_EN`, `Summary_AR`) linked by formula, not two languages squeezed into one column |

### 3.6 Verification

Every generated workbook goes through the `xlsx` skill's checker (`LibreOffice` recalculation where available, static formula check otherwise) before it is handed over. The cover's `Status` stays `For review` until the Engineer confirms.

---

## 4. Word documents (`.docx`)

| Element | Rule |
|---|---|
| Page | A4, margins 25 mm (top/bottom 20 mm), portrait |
| Styles | Use named styles (`Title`, `Heading 1-3`, `Normal`, `Table Grid`), never direct formatting, so the company template can restyle them |
| Title | Calibri 20 bold, `primary_hex`, with a 1 pt `accent_hex` rule under it |
| Body | Calibri 11, line spacing 1.15, 6 pt after |
| Arabic | Paragraph `bidi` on, right-aligned, `w:rtl` on Arabic runs, same font; tables set `bidiVisual` |
| Header | Company name (left in EN, right in AR) · document ref and revision opposite |
| Footer | `Page X of Y` · `header_tagline` · "Prepared with CharterQS" (8 pt grey) |
| Citations | Inline `[File - Page/Clause]` after the sentence, not footnotes, so the trace survives copy-paste |
| Qualifications and redlines | Real Track Changes (`w:ins` / `w:del`) with the author set to the Engineer's name, never coloured text pretending to be a redline |
| Numbers in text | Western digits, ISO currency code before the amount: `SAR 1,250,000.00` |

---

## 5. Presentations (`.pptx`)

| Element | Rule |
|---|---|
| Size | 16:9 (13.333 × 7.5 in) |
| Title slide | Ink `0E1B2C` background, white title, a single brass datum line, company lockup bottom-left (bottom-right in Arabic) |
| Content slides | White or paper `F8F6F1` background, ink text, one idea per slide, the headline states the conclusion ("WP-09 is 9% over budget, driven by ceilings") |
| Type | Calibri: title 28 to 32, body 16 to 20, source line 10 |
| Charts | Data-viz tokens from `BRAND.md` §8 in fixed order, one y-axis, direct labels, source line under every chart |
| Tables | Max 7 rows; numbers right-aligned (left in Arabic) with Western digits |
| Footer | Slide number · confidentiality · "Prepared with CharterQS" |
| Arabic decks | Mirror the layout (logo, page numbers, chart legends), keep charts' time axes running left to right |

---

## 6. Checklist before handing over

- [ ] Company identity applied (or house defaults if none was configured)
- [ ] Cover / title page with revision, status and sources
- [ ] Every input traceable to `[File - Page/Sheet/Row]` or an EITL decision
- [ ] Number formats as in §3.4; Western digits; negatives in brackets
- [ ] RTL sheets and paragraphs set correctly for Arabic
- [ ] No hidden sheets, no leaked rates or comments in external issues
- [ ] Formula check passed; status still `For review` until the Engineer confirms
