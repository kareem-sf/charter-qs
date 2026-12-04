# CharterQS v2.1 - Zero-Hardcode Schema Contract Specification

CharterQS v2.1 separates **Semantic Structure Understanding (Agent Brain)** from **High-Speed Deterministic Execution (Python C/Decimal/SQLite Engines)**. Never guess BOQ columns or tender numbering with hardcoded regexes: always run Pass-1 `probe_tender_structure.py` (or `parse_boq_hierarchy.py --probe-only`), inspect the actual structural sample in the project's native language, resolve any genuine ambiguity with the Engineer via EITL, and emit a `TenderIngestionContract` / `WorkbookSchemaContract` JSON for Pass-2 execution.

## 1. `TenderIngestionContract` JSON (`--schema-json`)

```json
{
  "max_scanned_crops_per_pdf": 6,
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
  "explicit_edges": []
}
```

## 2. Sheet Roles & PDF BOQ Extraction
- `BOQ_BILL`: Measurable Excel bill of quantities or equipment/fixture pricing schedule.
- `SUMMARY_SHEET`: Collection/recap sheet (pass `"summary_amount_col"` to audit hardcoded summary totals lacking `=SUM` formulas).
- `INTERNAL_COST_MODEL` | `TAKEOFF_CALC` | `COVER_OR_NOTES` | `IGNORE`: Isolated from BOQ line counts while still scanned for ECMA-376 `#REF!`/`#VALUE!` errors.
- `pdf_boq_schemas`: When a tender issues its Schedule of Quantities solely inside vector PDF tables (with no `.xlsx` file), bind page-scoped `sections` and `columns` so items enter the graph with full `REV-00 -> REV-01+` 4-pass renumbering-resilient Addendum diffing and `STALE_PACKAGE_ALERT` tracking.

## 3. Mandatory Post-Parse Reconciliation Check
Always inspect `reconciliation_diagnostics` and `revision_deltas` returned by `ingest_tender.py`:
- Confirm `measured_items > 0` on every active `BOQ_BILL` sheet or PDF SOQ section.
- On priced BOQs, verify `reconciliation_status == "RECONCILED_EXACT"` (or flag broken client formulas via EITL).
