# CharterQS v2.1 - Zero-Hardcode Schema Contract Specification

CharterQS v2.1 separates **Semantic Structure Understanding (Agent Brain)** from **High-Speed Deterministic Execution (Python C/Decimal/SQLite Engines)**. Never guess BOQ columns or tender numbering with hardcoded regexes: always run Pass-1 `probe_tender_structure.py` (or `parse_boq_hierarchy.py --probe-only`), inspect the actual structural sample in the project's native language, resolve any genuine ambiguity with the Engineer via EITL, and emit a `TenderIngestionContract` / `WorkbookSchemaContract` JSON for Pass-2 execution.

## 1. `TenderIngestionContract` JSON (`--schema-json`)

```json
{
  "max_scanned_crops_per_pdf": null,
  "supersedes_files": {
    "Addendum_03_Revised_SOQ.pdf": "00_Tender_Documents_Baseline.pdf"
  },
  "excel_schemas": {
    "Client_BOQ.xlsx": {
      "sheets": [
        {
          "sheet_name": "Bill_01",
          "sheet_role": "BOQ_BILL",
          "default_discipline": "Architectural",
          "data_start_row": 2,
          "data_end_row": null,
          "pinned_note_rows": [],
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
            "null_tokens": ["-", "n/a", "incl."],
            "rate_only_tokens": ["rate only"],
            "skip_unit_tokens": ["PAGE", "ST", "TAX"],
            "preamble_unit_tokens": ["CONT"],
            "provisional_unit_tokens": ["PS", "PROV"],
            "provisional_phrases": ["provisional sum", "prime cost"],
            "preamble_phrases": ["preamble", "preambles"],
            "min_unquantified_preamble_len": 120,
            "ditto_phrases": ["ditto", "as above"],
            "subtotal_phrases": ["total", "sub-total", "carried to"],
            "skip_exact_rows": [],
            "unlabeled_amount_only_is_subtotal": true,
            "col1_heading_fallback": true,
            "merge_adjacent_tag_continuation": {
              "enabled": false,
              "max_tag_chars": 24,
              "min_spec_chars": 18
            },
            "prepend_prev_clause_for_prefixes": []
          },
          "discipline_rules": []
        }
      ]
    }
  },
  "pdf_boq_schemas": {
    "00_Tender_Documents_Baseline.pdf": {
      "expected_cols": 7,
      "compact_null_spacers": true,
      "skip_col0_tokens": ["item"],
      "columns": {
        "code_idx": 0,
        "ref_idx": 1,
        "description_idx": 2,
        "unit_idx": 3,
        "qty_idx": 4,
        "rate_idx": 5,
        "amount_idx": 6
      },
      "sections": [
        {
          "zone_name": "Site 1 - Pumpstation",
          "start_page": 37,
          "end_page": 38,
          "default_discipline": "Civil",
          "discipline_rules": [
            { "heading_contains": "division 26", "discipline": "Electrical" }
          ]
        }
      ]
    }
  },
  "dxf_metadata": {
    "A-101.dxf": { "discipline": "Architectural", "drawing_code": "A-101" }
  },
  "ifc_metadata": {
    "Model.ifc": { "discipline": "Structural", "include_ifc_classes": ["IFCWALL", "IFCSLAB", "IFCDOOR"] }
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
    }
  ],
  "referenced_documents_to_verify": [
    { "document_name": "Appendix C Geotechnical Soil Report", "file_match_tokens": ["geotech", "soil"] }
  ],
  "explicit_edges": [],
  "candidate_linker": null
}
```

### Ingest keys owned by `ingest_tender.py` (strict rule: nothing is defaulted)
- `max_scanned_crops_per_pdf`: technical render budget only. Omitted or `null` = every scanned page is cropped. When a
  number is stated, scanned pages beyond it are still flagged `SCANNED_PAGE_VISION_REQUIRED` with a "no crop rendered" note.
- `cross_reference_rules[]`: each rule must state `boq_regex`, `target_id_template` and `edge_type` (exit 2 otherwise).
  Only exact citations whose target node exists become edges.
- `explicit_edges[]`: each edge must state `edge_type` and `confidence_mode` (exit 2 otherwise).
- `candidate_linker` (optional): `{"rare_term_max_corpus_share": "0.02", "query_terms": 2, "min_token_chars": 4,
  "max_targets_per_node": null}`; every key is required when the block is present (the values shown are an
  illustration, not a recommendation). It proposes `CANDIDATE_LINK` edges only. They never count as `SPECIFIES` /
  `DRAWN_ON`, so a BOQ item with only candidate links is still reported as unlinked until the Engineer confirms one
  (add it to `explicit_edges`). There are no automatic `BELONGS_TO_SYSTEM` semantic edges.
- Paths inside `_` / `.` folders and unsupported extensions are skipped and listed in `excluded_paths`.
- Spec sections found on several pages keep every page in `metadata.occurrences`. A tie between line-start pages is
  flagged `SPEC_DEFINITION_PAGE_CANDIDATES`. Several matching `page_discipline_rules` on one drawing page are flagged
  `DRAWING_DISCIPLINE_AMBIGUOUS` (no first-match pick).

## 2. Sheet Roles & PDF BOQ Extraction
- `BOQ_BILL`: Measurable Excel bill of quantities or equipment/fixture pricing schedule.
- `SUMMARY_SHEET`: Collection/recap sheet (pass `"summary_amount_col"` to audit hardcoded summary totals lacking `=SUM` formulas).
- `INTERNAL_COST_MODEL` | `TAKEOFF_CALC` | `COVER_OR_NOTES` | `IGNORE`: Isolated from BOQ line counts while still scanned for ECMA-376 `#REF!`/`#VALUE!` errors.
- `pdf_boq_schemas`: When a tender issues its Schedule of Quantities solely inside vector PDF tables (with no `.xlsx` file), bind page-scoped `sections` and `columns` so items enter the graph with full `REV-00 -> REV-01+` 4-pass renumbering-resilient Addendum diffing and `STALE_PACKAGE_ALERT` tracking.

## 3. Mandatory Post-Parse Reconciliation Check
Always inspect `reconciliation_diagnostics` and `revision_deltas` returned by `ingest_tender.py`:
- Confirm `measured_items > 0` on every active `BOQ_BILL` sheet or PDF SOQ section.
- On priced BOQs, verify `reconciliation_status == "RECONCILED_EXACT"` (or flag broken client formulas via EITL).

## 4. Real-Tender Layout Keys (validated on public BOQs)
All keys are optional and agent-declared from the probe X-ray; defaults preserve earlier behaviour.

**Excel (`excel_schemas` / `--schema-json`)**
- Legacy `.xls` is accepted everywhere `.xlsx` is: it is converted read-only through headless LibreOffice (probe reports `converted_from_legacy_format`; a priced write-back of a `.xls` client BOQ is emitted as `.xlsx` with `eitl_format_warning`, so ask the Engineer about the submission format).
- A hidden sheet bound as `BOQ_BILL` is parsed (anomaly `HIDDEN_SHEET_BOUND_AS_BOQ_BILL`); e.g. India CPPP "BoQ_Ver3.x" bills live on hidden `BoQ1`. Note CPPP *Percentage* BoQs are quoted as a single % above/below the estimate, not by item rates.
- Probe `columns_beyond_profile_window` lists formula/error columns far right of the profiled window (e.g. CPPP amount formulas in column `BA` = 53); bind them via `amount_col`.
- `row_semantics.heading_unit_tokens`: unit-column heading markers, list or `{token: "SECTION"|"SUB"}` (ASAQS `H1/H2/H3`).
- `row_semantics.sub_heading_max_child_desc_len`: an item description longer than N closes an un-bannered clause heading's scope.
- Reported per sheet: `computed_qty_x_rate_sum` (Decimal Σ qty×rate even when amounts are macro/UDF-driven, e.g. `#VALUE!` in LibreOffice).
- Anomalies to resolve via EITL: `NON_NUMERIC_QTY_TEXT`, `AMOUNT_CELL_ERROR`, `PROVISIONAL_SUM_WITHOUT_AMOUNT` (e.g. "contingency equal to 10% of the total"; the commercial closer refuses a PS without an explicit `dry_amount`).

**PDF (`pdf_boq_schemas[file]`)**
- `word_rows: {"bands_x": "vertical_rulings" | [x0, x1, ...], "y_range": [top, bottom], "y_tolerance": 3, "blank_gap_factor": 1.8}`: for SoQs drawn with vertical column rules but no row rules (pdfplumber collapses a page into one multi-line row). Rows are rebuilt line-by-line from word boxes; a unit typeset on the line above its quantity is stitched down. Report lists `word_rows_pages` / `word_rows_fallback_pages`.
- `table_settings`: raw pdfplumber table settings when a different detection strategy is needed.
- `row_semantics.blank_row_closes_item` and `row_semantics.continuation_requires_spanned_cells`: stop sub-headings that follow an item being appended to its description.
- `row_semantics.provisional_unit_tokens` (e.g. `["prov sum"]`) and section-level `client_priced_rows_are_provisional: true` (PS/PC bills whose "Prov sum" unit is typeset around the quantity).
- `row_semantics.percentage_unit_tokens` (default `["%"]`): flags `PERCENTAGE_OF_BASE_ITEM` lines ("Overheads and profit on above  %  120 000,00") whose quantity is a money base; never extend them as qty × rate.
- `rate_only_tokens` also match a "Rate Only" marker printed in the amount column.
- Item rows whose description is on the next line are kept (`EMPTY_PDF_DESCRIPTION` if none arrives); a parse with zero actionable rows reports `no_actionable_rows: true` and `pricing_ready: false`.

**RFQ packaging plan**
- Hidden client rows have no default. When the bill has hidden priceable rows, `include_hidden_rows` is a Fact (`{"value": true|false, "source": ...}`); without it the packager stops (exit `3`) with one question that cites each hidden row. Excluded rows are always reported (`excluded_hidden_items`), and a plan that references one while the Fact is `false` fails.
- `attendance_matrix` is one table Fact (`{"value": {item: allocation}, "source": ...}`) whenever any package issues an RFQ.
