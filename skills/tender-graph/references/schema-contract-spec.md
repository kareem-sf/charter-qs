# CharterQS v0.0.1 - Universal Zero-Hardcode Schema Contract Specification

CharterQS separates **Semantic Structure Understanding (Agent Brain)** from **High-Speed Deterministic Execution (Python `Decimal` / `SQLite FTS5` / `OOXML` Engines)**. Never guess BOQ columns, worksheet roles, attendance matrices, currency decimals, or tender numbering with hardcoded regexes:
1. **Pass 1 (`Probe`):** Run `probe_tender_structure.py --input <path>` (or `--probe-only` on the active skill's script) to obtain a language-agnostic structural X-ray JSON.
2. **Agent Brain (`Schema Synthesis`):** Inspect the X-ray in the project's native language (Arabic, English, French, Turkish, German, Spanish, Chinese, Cyrillic, or mixed), ask the Engineer **one concise EITL question** if a sheet role, column index, or commercial parameter is genuinely ambiguous, and write the project-specific schema JSON.
3. **Pass 2 (`Deterministic Execution`):** Pass `--schema-json` to the deterministic CLI scripts and verify `reconciliation_diagnostics` and `formula_verification`.

---

## 1. Critical Indexing, Decimal, Currency & Unit Rules

1. **1-Based Excel Columns vs. 0-Based PDF Table Columns:**
   - **Excel (`WorkbookSchemaContract`)** uses **1-based** column integers matching `openpyxl` (`Col A = 1`, `Col B = 2`, ..., and **`0` disables** an optional column such as `category_col: 0`, `rate_col: 0`, or `amount_col: 0`). Probe output labels every column as `"C1(A)"`, `"C2(B)"`, `"C3(C)"` — pass the integer after `C`.
   - **PDF (`PDFBOQSchemaContract`)** uses **0-based** list indices (`first column = 0`, `second = 1`, ..., and **`null` disables** an optional column such as `"ref_idx": null`, `"rate_idx": null`, `"amount_idx": null`).
2. **European / Francophone / Turkish Decimal-Comma BOQs (`decimal_comma_mode`):**
   - Set `"decimal_comma_mode": "true"` whenever the tender uses `,` as the decimal separator and `.` or space as thousands grouping (e.g., `"25.000"` = `25,000` and `"12,50"` = `12.50`).
   - Default `"auto"` handles US/UK/MENA (`1,250.50`, Arabic-Indic `١٬٢٥٠٫٥٠`, Swiss `1'250.50`), unambiguous decimal commas (`0,125`, `12,50`, `12,3750`), and multi-dot thousands (`1.250.000`).
3. **ISO-4217 Currency & Unit-Rate Precision (`currency`, `currency_decimals`, `rate_decimals`):**
   - Pass `"currency"` (any ISO-4217 code such as `"SAR"`, `"AED"`, `"EGP"`, `"USD"`, `"EUR"`, `"GBP"`, `"ZAR"`, `"KWD"`, `"BHD"`, `"OMR"`, `"JOD"`, `"TND"`, `"JPY"`, `"KRW"`) or explicit `"currency_decimals"` (`0..6`) and optional `"rate_decimals"` (`0..6`).
   - `KWD`, `BHD`, `OMR`, `JOD`, `TND`, `IQD`, `LYD` automatically quantize amounts and Excel `=ROUND(..., 3)` / `#,##0.000` formats to **3 decimals**; `JPY`, `KRW`, `VND`, `CLP`, `XOF`, `XAF` automatically quantize to **0 decimals**; standard currencies default to **2 decimals**.
4. **CAD DXF `$INSUNITS` Double-Scaling Guard:**
   - `probe_dxf_structure` (`probe_tender_structure.py` / `reconcile_qto_vs_boq.py --probe-only`) reports `"insunits_code"`, `"insunits_name"`, `"unit_scale_to_meters"`, and `"already_normalized_to_meters"` (and layer metrics `"closed_area"` / `"open_linear_length"` vs. `"raw_closed_area"` / `"raw_open_linear_length"`).
   - Whenever `"already_normalized_to_meters": true` (`insunits_code != 0`, e.g., `4 = Millimeters`, `6 = Meters`), geometry is already in meters (`m` / `m2`), so keep `"unit_scale_factor": "1.0"` in `reconcile_qto_vs_boq.py` (unless you explicitly set `"use_raw_drawing_units": true`). Only pass `"unit_scale_factor": "0.001"` (linear mm->m) or `"0.000001"` (area mm2->m2) on unitless drawings where `"insunits_code": 0` (`"already_normalized_to_meters": false`).

---

## 2. `WorkbookSchemaContract` JSON (Standalone Excel BOQ Tools)

Used directly by `parse_boq_hierarchy.py`, `generate_rfq_packages.py`, `close_tender_and_writeback.py`, `audit_unpriced_boq_and_pte.py`, `evaluate_contractor_tenders.py`, and `recalc_and_validate_xlsx.py --boq-audit`:

```json
{
  "currency": "SAR",
  "currency_decimals": 2,
  "rate_decimals": 2,
  "include_hidden_rows": false,
  "sheets": [
    {
      "sheet_name": "Summary",
      "sheet_role": "SUMMARY_SHEET",
      "summary_amount_col": 3
    },
    {
      "sheet_name": "Bill_01_Civil",
      "sheet_role": "BOQ_BILL",
      "default_discipline": "Civil",
      "data_start_row": 5,
      "data_end_row": null,
      "pinned_note_rows": [2, 3],
      "pte_extra_cols_to_clear": [],
      "columns": {
        "code_col": 1,
        "category_col": 0,
        "description_col": 2,
        "extra_attribute_cols": [],
        "unit_col": 3,
        "default_unit": "",
        "qty_col": 4,
        "rate_col": 5,
        "amount_col": 6
      },
      "row_semantics": {
        "decimal_comma_mode": "auto",
        "currency_tokens": [],
        "null_tokens": ["-", "--", "n/a", "nil", "incl.", "included"],
        "rate_only_tokens": ["rate only", "r.o.", "سعر فقط", "فئة فقط"],
        "skip_unit_tokens": ["PAGE", "ST", "TAX"],
        "preamble_unit_tokens": ["NOTE", "CONT"],
        "provisional_unit_tokens": ["PS", "PROV", "PC"],
        "provisional_phrases": ["provisional sum", "prime cost", "مبلغ احتياطي"],
        "preamble_phrases": ["preamble", "preambles", "تمهيد", "ملاحظات عامة"],
        "min_unquantified_preamble_len": 120,
        "ditto_phrases": ["ditto", "as above", "مماثل", "كما سبق"],
        "subtotal_phrases": ["total", "sub-total", "subtotal", "carried to", "brought forward", "الإجمالي", "إجمالي"],
        "skip_exact_rows": [],
        "unlabeled_amount_only_is_subtotal": true,
        "col1_heading_fallback": true
      },
      "discipline_rules": [
        { "heading_contains": "hvac", "discipline": "MEP" }
      ]
    }
  ]
}
```

**Allowed `sheet_role` values:**
- `"BOQ_BILL"`: Active measurable Bill of Quantities or pricing schedule.
- `"SUMMARY_SHEET"`: Recap / collection / grand summary worksheet.
- `"INTERNAL_COST_MODEL"` | `"TAKEOFF_CALC"` | `"COVER_OR_NOTES"` | `"IGNORE"`: Non-BOQ auxiliary worksheets.

---

## 3. `TenderIngestionContract` JSON (`ingest_tender.py` & `audit_tender_docs.py`)

Wraps `excel_schemas` (keyed by workbook filename, or relative POSIX path if two subfolders share a basename), `pdf_boq_schemas`, `dxf_metadata`, `ifc_metadata`, `pdf_section_rules`, `cross_reference_rules`, and `referenced_documents_to_verify`:

```json
{
  "currency": "SAR",
  "max_scanned_crops_per_pdf": 10,
  "supersedes_files": {
    "Addendum_02_Revised_BOQ.xlsx": "01_Baseline_BOQ.xlsx"
  },
  "excel_schemas": {
    "01_Baseline_BOQ.xlsx": {
      "currency": "SAR",
      "sheets": [
        {
          "sheet_name": "Bill_01",
          "sheet_role": "BOQ_BILL",
          "default_discipline": "Architectural",
          "data_start_row": 2,
          "columns": {
            "code_col": 1,
            "description_col": 2,
            "unit_col": 3,
            "qty_col": 4,
            "rate_col": 5,
            "amount_col": 6
          },
          "row_semantics": {
            "provisional_unit_tokens": ["PS"],
            "provisional_phrases": ["provisional sum"],
            "preamble_phrases": ["preambles:"],
            "ditto_phrases": ["ditto"],
            "subtotal_phrases": ["total"]
          }
        }
      ]
    }
  },
  "pdf_boq_schemas": {
    "Schedule_of_Quantities.pdf": {
      "currency": "EUR",
      "compact_null_spacers": true,
      "columns": {
        "code_idx": 0,
        "ref_idx": null,
        "description_idx": 1,
        "unit_idx": 2,
        "qty_idx": 3,
        "rate_idx": 4,
        "amount_idx": 5
      },
      "row_semantics": {
        "decimal_comma_mode": "auto",
        "skip_col0_tokens": ["item"],
        "rate_only_tokens": ["rate only"],
        "null_tokens": ["-"],
        "subtotal_phrases": ["total", "carried forward"]
      },
      "sections": [
        {
          "zone_name": "Bill_1_Earthworks",
          "start_page": 12,
          "end_page": 19,
          "default_discipline": "Civil"
        }
      ]
    }
  },
  "dxf_metadata": {
    "A-101.dxf": { "discipline": "Architectural", "drawing_code": "A-101" }
  },
  "ifc_metadata": {
    "Model.ifc": { "discipline": "Structural", "include_ifc_classes": ["IFCWALL", "IFCSLAB", "IFCDOOR", "IFCCOVERING"] }
  },
  "pdf_section_rules": [
    {
      "node_type": "SPEC_SECTION",
      "regex": "Section\\s+([0-9]{2}\\s[0-9]{2}\\s[0-9]{2})",
      "id_template": "SPEC:{match_upper}",
      "title_template": "Spec Section {match}"
    }
  ],
  "cross_reference_rules": [
    {
      "edge_type": "SPECIFIES",
      "boq_regex": "\\b([0-9]{2}\\s[0-9]{2}\\s[0-9]{2})\\b",
      "target_id_template": "SPEC:{match_upper}"
    },
    {
      "edge_type": "DRAWN_ON",
      "boq_regex": "\\b([A-Z]-\\d{3})\\b",
      "target_id_template": "DRW:{match_upper}"
    }
  ],
  "referenced_documents_to_verify": [
    { "document_name": "Geotechnical Soil Investigation Report", "file_match_tokens": ["geotech", "soil"] }
  ]
}
```

---

## 4. External RFQ & Vendor Quotation Schema Contract (`--schema-json`)

Used by `audit_main_contractor_rfq.py`, `fill_subcontractor_rfq.py`, and `extract_returned_rfq_quotes.py` whenever pricing or extracting **non-CharterQS external Main Contractor or Vendor Excel templates** (after running `--probe-only`):

```json
{
  "currency": "AED",
  "currency_decimals": 2,
  "rate_decimals": 2,
  "attendance_sheets": [
    {
      "sheet_name": "Site_Facilities_Matrix",
      "data_start_row": 4,
      "item_col": 2,
      "allocation_col": 3,
      "subcontractor_check_col": 0,
      "main_contractor_check_col": 0,
      "subcontractor_tokens": ["by subcontractor", "sub-contractor", "المقاول الباطن", "مقاول الباطن"],
      "main_contractor_tokens": ["by main contractor", "main contractor", "المقاول الرئيسي"]
    }
  ],
  "sheets": [
    {
      "sheet_name": "MEP_Pricing_Bill",
      "sheet_role": "BOQ_BILL",
      "data_start_row": 6,
      "columns": {
        "master_id_col": 0,
        "code_col": 1,
        "description_col": 2,
        "unit_col": 3,
        "qty_col": 4,
        "supply_rate_col": 0,
        "install_rate_col": 0,
        "rate_col": 5,
        "amount_col": 6,
        "brand_col": 7
      },
      "row_semantics": {
        "decimal_comma_mode": "auto",
        "rate_only_tokens": ["rate only", "r.o."],
        "subtotal_phrases": ["total", "sub-total", "الإجمالي"]
      }
    }
  ]
}
```
- For **tick-box attendance matrices** (e.g., Col C = `"Main Contractor"` `"X"` and Col D = `"Subcontractor"` `"X"`), set `"allocation_col": 0`, `"main_contractor_check_col": 3`, and `"subcontractor_check_col": 4`.
- For **single combined unit-rate RFQs**, set `"rate_col": 5` and `"supply_rate_col": 0, "install_rate_col": 0`. For **split Supply + Install RFQs**, set `"supply_rate_col": 6, "install_rate_col": 7`.
