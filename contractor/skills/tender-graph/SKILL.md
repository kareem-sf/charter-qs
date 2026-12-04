---
name: tender-graph
description: Build, version, query, and visualize a Zero-Hardcode Construction Tender Knowledge Graph (SQLite FTS5 + minimalist 6-tab offline tender-map.html Hub) from Excel or PDF BOQs, specs, CAD DXF/DWG drawings, BIM IFC models, contracts, addenda, RFIs, and quotes in any language or structure. Use when indexing any tender, tracking BOQ lifecycle readiness, diffing addenda, or rendering the interactive Project Intelligence Hub.
license: PolyForm-Noncommercial-1.0.0
compatibility: Python 3.11+ with openpyxl, pymupdf, pdfplumber, ezdxf, shapely, python-docx.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Tender Graph (Versioned Zero-Hardcode Project Intelligence Hub)

Transforms any construction tender (regardless of language, country, Excel/PDF BOQ layout, or drawing numbering system) into an untruncated SQLite WAL + External-Content FTS5 knowledge graph (`tender_graph.db`) with Git-style Addendum versioning (`REV-00` -> `REV-01+`) and a clean, minimalist 6-tab offline Project Intelligence Hub (`tender-map.html`).

## When to Use

- Indexing tender folders of any structure or scale (messy multi-tab Excel BOQs, PDF-only Schedules of Quantities, 700+ page specs, CAD DXF, BIM IFC) with 0 hardcoded column or regex assumptions.
- Diffing newly uploaded Addenda or revised BOQs (`ADDED_ITEM`, `DELETED_ITEM`, `QTY_CHANGED`, `DESCRIPTION_CHANGED`, and automatic `STALE_PACKAGE_ALERT` with 4-pass mid-section renumbering resilience).
- Rendering the minimalist monochrome 6-tab `tender-map.html` Hub with instant `<5ms` normalized Arabic/English `Ctrl+K` search and 360-degree entity drawers.

## Steps

1. **Pass 1 - Structural X-Ray Probe (Zero Hardcodes):**
   Run the structural probe first to inspect sheet states (including hidden IPC/backup tabs), merged headers, column profiles, PDF outlines/tables, and CAD/BIM structure:

   ```bash
   uv run --no-project scripts/probe_tender_structure.py --input "<tender_path>" --out ".tender/probe.json"
   ```

2. **Agent Brain - Synthesize Project Schema Contract:**
   Consult `references/schema-contract-spec.md` and inspect `.tender/probe.json`:
   - Map `excel_schemas` (`BOQ_BILL` vs. `SUMMARY_SHEET` / `IGNORE`) and/or `pdf_boq_schemas` (for PDF-only Schedules of Quantities), plus `supersedes_files` when an Addendum replaces an earlier BOQ file.
   - Ask **one concise EITL question** if any sheet role or column mapping is genuinely ambiguous, then save `.tender/tender_schema.json`.

3. **Pass 2 - Versioned Ingestion, Addendum Diffing & Reconciliation:**
   Ingest baseline (`REV-00`) or subsequent Addenda (`REV-01+`) and inspect `reconciliation_reports` and `revision_deltas`:

   ```bash
   uv run --no-project scripts/ingest_tender.py --input "<tender_path>" --schema-json ".tender/tender_schema.json" --db ".tender/tender_graph.db" --revision-label "<Baseline or Addendum Label>" --json
   ```

4. **Query FTS5 & Render Minimalist Project Hub (`tender-map.html`):**

   ```bash
   uv run --no-project scripts/query_graph.py --db ".tender/tender_graph.db" --search "<keywords>"
   uv run --no-project scripts/render_tender_map.py --db ".tender/tender_graph.db" --out "tender-map.html" --title "<Project Name>" --json
   ```

## Gotchas

- `ingest_tender.py` refuses to run without `--schema-json` so Python never guesses unfamiliar tender layouts.
- Always check `reconciliation_reports` and `stale_packages` after ingesting a new revision or Addendum.
