---
name: tender-graph
description: "Build, version, search, and visualize a Construction Tender Knowledge Graph (SQLite FTS5 + offline interactive tender-map.html Hub) from Excel or PDF BOQs, specs, CAD DXF/DWG, BIM IFC, Primavera P6 or MS Project schedules, and addenda. Use when indexing tender folders, comparing what changed in Addendum revisions vs baseline tender, diffing added or modified items, flagging stale packages, or rendering a visual project dashboard. بناء خريطة المناقصة التفاعلية وقاعدة معرفة المشروع وفهرسة مستندات العطاء وربط المقايسة باللوحات والبرنامج الزمني. تُستخدم لمقارنة الملاحق والتعديلات ورصد فروقات البنود والكميات وتحديد الباقات المتأثرة."
license: PolyForm-Noncommercial-1.0.0
compatibility: Python 3.11+ with openpyxl, pymupdf, pdfplumber, ezdxf, shapely, python-docx.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Tender Graph (خريطة المناقصة التفاعلية ومقارنة الملاحق)

Transforms any construction tender (regardless of language, country, Excel/PDF BOQ layout, or drawing numbering system) into an untruncated SQLite WAL + External-Content FTS5 knowledge graph (`tender_graph.db`) with Git-style Addendum versioning (`REV-00` -> `REV-01+`) and a clean, minimalist 6-tab offline Project Intelligence Hub (`tender-map.html`).

## When to Use

- Indexing tender folders of any structure or scale (messy multi-tab Excel BOQs, PDF-only Schedules of Quantities, 700+ page specs, CAD DXF, BIM IFC) with 0 hardcoded column or regex assumptions.
- Diffing newly uploaded Addenda or revised BOQs (`ADDED_ITEM`, `DELETED_ITEM`, `QTY_CHANGED`, `DESCRIPTION_CHANGED`, and automatic `STALE_PACKAGE_ALERT` with 4-pass mid-section renumbering resilience).
- Rendering the 6-tab offline `tender-map.html` Hub (light/dark, Arabic RTL, keyboard accessible) with instant `<5ms` normalized Arabic/English `Ctrl+K` search and 360-degree entity drawers.

## Steps

1. **Pass 1 - Structural X-Ray Probe (Zero Hardcodes):**
   Run the structural probe first to inspect sheet states (including hidden IPC/backup tabs), merged headers, column profiles, PDF outlines/tables, and CAD/BIM structure:

   ```bash
   uv run --no-project scripts/probe_tender_structure.py --input "<tender_path>" --out ".tender/probe.json"
   ```
   For schedules the probe adds `progress_integrity` (out-of-sequence progress incl. completed predecessors, actuals after the data date, remaining = original on started work, percent / remaining contradictions, a field or project start stated twice, calendar dates both working and non-working); for DXF, `hatches_with_several_loops` and open outlines with their actual end gap; for IFC, `conflicted_quantities` (both readings kept) and a `unit_check` that offers only definitional or documented units.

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
- Strict rule: the contract states every choice. `cross_reference_rules` need `edge_type`, `explicit_edges` need `edge_type` and `confidence_mode`, and the optional `candidate_linker` needs all four of its parameters (exit 2 otherwise).
- Lexical links are proposals only (`CANDIDATE_LINK`). They never count as `SPECIFIES` / `DRAWN_ON`, so `--orphans` still lists the item until the Engineer confirms a link (then add it to `explicit_edges`).
- Read `eitl_action_flags` after each ingest: every parse anomaly of every workbook and PDF bill is a flag (one per type, every instance listed with its cell), plus scanned pages needing vision (with or without a crop), `SPEC_DEFINITION_PAGE_CANDIDATES`, `DRAWING_DISCIPLINE_AMBIGUOUS`, and parse failures. Each one is a question for the Engineer, not something to resolve silently.
- Read `eitl_questions` / `needs_engineer.ask_now` after each ingest (the graph is built either way). The engine asks itself, document conflicts first: an amount stated in words or figures that differs from the amount column or from itself (English and Arabic number words, bid forms in DOCX/PDF), items of one description family in different units, PDF text hidden under a white box or overprinted with another value, two bills of the tender that disagree item by item (`governing_boq[...]`; declare `supersedes_files` when an addendum replaces a bill, then the differences are revisions), documents naming different conditions of contract (`conditions_of_contract`), and any `fact_probes` the Agent declares (`[{"fact", "regex", "group"}]`) stated with two values. Record each answer under `engineer_rulings` (`{"<field>": {"value", "source"}}`) in the contract and re-run; a ruled question is not asked again.
- `excluded_paths` lists every file that was not ingested (inside `_` / `.` folders or an unsupported extension). Tell the Engineer if a tender document appears there.
- `query_graph.py` and `render_tender_map.py` return every hit or node unless `--limit` / `--max-nodes` is given. When a cap is given, the totals and `nodes_omitted` are reported. A search hit marked `ANY_TERM_FALLBACK` matched only some of the terms.
