---
name: tender-graph
description: Build, version, search, and visualize a Construction Tender Knowledge Graph (SQLite FTS5 + offline interactive tender-map.html Hub) from Excel or PDF BOQs, specs, CAD DXF/DWG, BIM IFC, Primavera P6 or MS Project schedules, and addenda. Use when indexing tender folders, comparing what changed in Addendum revisions vs baseline tender, diffing added or modified items, flagging stale packages, or rendering a visual project dashboard. بناء خريطة المناقصة التفاعلية وقاعدة معرفة المشروع وفهرسة مستندات العطاء وربط المقايسة باللوحات والبرنامج الزمني. تُستخدم لمقارنة الملاحق والتعديلات ورصد فروقات البنود والكميات وتحديد الباقات المتأثرة.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Antigravity, Claude Code/Cowork/Web, ChatGPT/Codex, Gemini CLI/Web, Cursor, Windsurf, Copilot, and OpenCode (Python 3.11+; Web Sandbox fallback via web/charterqs_web_kernel.py).
metadata:
  author: Kareem Safwat
  version: 0.0.1
  domain: quantity-surveying
  role: contractor
---

# Tender Graph (خريطة المناقصة التفاعلية ومقارنة الملاحق)

Indexes any multi-format construction tender (`.xlsx`, `.xlsm`, `.pdf`, `.dxf`, `.dwg`, `.ifc`, `.xer`, `.xml`, `.docx`) into an untruncated SQLite External-Content FTS5 knowledge graph (`tender_graph.db`) with 4-pass renumbering-resilient Addendum diffing (`REV-00` -> `REV-01+`) and a 100% offline 6-tab interactive `tender-map.html` Hub.

## Harness Path & Runner Resolution

- Resolve `<SKILL_DIR>` to the directory containing this `SKILL.md` (never assume the current working directory is `<SKILL_DIR>`).
- Resolve `<WORK_DIR>` to the user's active project/tender workspace and keep transient probes, schemas, and `.tender/tender_graph.db` inside `<WORK_DIR>/.tender/`.
- Resolve `<PY>` to `uv run --no-project python` when `uv` is on `PATH`, otherwise `python3` (or `python` on Windows). In air-gapped Web Code Interpreters without the full repo, run `python3 charterqs.pyz` or `python3 web/charterqs_web_kernel.py`.
- Respond in the Engineer's native language (wrapping Arabic or mixed Arabic/English output in `<div dir="auto">` with Arabic-leading lines). Ask **one EITL question per turn** using the harness question tool when available or plain `A / B / C` options.

## When to Use

- Indexing baseline tender folders or PDF-only Schedules of Quantities in any language or layout with zero hardcoded column assumptions.
- Diffing newly received Addenda (`ADDED_ITEM`, `DELETED_ITEM`, `QTY_CHANGED`, `DESCRIPTION_CHANGED`, `STALE_PACKAGE_ALERT`) without ID collision when rows shift mid-sheet.
- Searching cross-discipline tender entities in `<5 ms` (`unicode61` Arabic/English/Unicode FTS5) and rendering an air-gapped `tender-map.html` dashboard.

## Steps

1. **Pass 1 - Zero-Hardcode Structural X-Ray:**
   ```bash
   <PY> "<SKILL_DIR>/scripts/probe_tender_structure.py" --input "<WORK_DIR>" --out "<WORK_DIR>/.tender/probe.json"
   ```
   Inspects Excel sheets (including hidden/veryHidden tabs, merged banners, ECMA-376 errors), PDF vector/scanned ratios and table previews, Word `.docx` paragraphs + tables, CAD `.dxf` layers/blocks/`$INSUNITS`, BIM `.ifc` classes/units, and Primavera `.xer` / MS Project `.xml` DCMA-14 health.

2. **Agent Brain - Synthesize `TenderIngestionContract` JSON:**
   Read `references/schema-contract-spec.md` and inspect `<WORK_DIR>/.tender/probe.json`:
   - Remember **Excel columns are 1-based** (`Col A = 1`, `0 = disabled`) whereas **PDF table columns are 0-based** (`first col = 0`, `null = disabled`).
   - Set `"decimal_comma_mode": "true"` on European/French/Turkish decimal-comma BOQs and `"currency"` (ISO-4217, e.g., `"SAR"`, `"EUR"`, `"KWD"`, `"JPY"`).
   - Map `"supersedes_files"` when an Addendum BOQ replaces an earlier file. Ask **one EITL question** if any sheet role or column mapping is ambiguous, then save `<WORK_DIR>/.tender/tender_schema.json`.

3. **Pass 2 - Schema-Bound Ingestion & Revision Diffing:**
   ```bash
   <PY> "<SKILL_DIR>/scripts/ingest_tender.py" --input "<WORK_DIR>" --schema-json "<WORK_DIR>/.tender/tender_schema.json" --db "<WORK_DIR>/.tender/tender_graph.db" --revision-label "Baseline Tender" --json
   ```
   Inspect `reconciliation_reports`, `pdf_pricing_ready`, `revision_deltas`, and `graph_summary`.

4. **Query FTS5 / Orphans & Render Air-Gapped `tender-map.html`:**
   ```bash
   <PY> "<SKILL_DIR>/scripts/query_graph.py" --db "<WORK_DIR>/.tender/tender_graph.db" --search "<keywords>" --discipline "<optional>" --node-type "<optional>" --limit 25
   <PY> "<SKILL_DIR>/scripts/query_graph.py" --db "<WORK_DIR>/.tender/tender_graph.db" --orphans --limit 50
   <PY> "<SKILL_DIR>/scripts/render_tender_map.py" --db "<WORK_DIR>/.tender/tender_graph.db" --out "<WORK_DIR>/tender-map.html" --title "<Project Title>" --json
   ```

## Gotchas

- `ingest_tender.py` requires `--schema-json` (exits `2` without it).
- Non-Project `.xml` files are automatically skipped by `is_msp_project_xml()`; PDF BOQ rows with `UNVERIFIED_PDF_QTY` are tagged `status_flag = "RFI_CONFLICT"` and `pdf_pricing_ready = false` so unreadable quantities never enter pricing silently.
- **CAD `.dwg` & BIM `.rvt`/`.nwd` Notes:** `.dwg` files are auto-converted to `.dxf` into `.tender/converted_dxf/` via cascading multi-backend discovery (`ODA File Converter` -> `CHARTERQS_DWG_CONVERTER_CMD` -> Rust `acadrust`/`dwgdxf` -> `LibreDWG` `dwg2dxf` -> `aspose.cad`); run `convert_dwg_to_dxf.py --detect-backends` to check local availability. Proprietary `.rvt`/`.nwd`/`.nwc` models cannot be converted offline by open-source Python alone and are flagged cleanly so the Engineer can export `.ifc` (with BaseQuantities). Vector `.pdf` drawings with OCG layers are summarized in `probe.json` (`vector_drawing_summary`) for calibrated QTO in `qto-takeoff-verifier`.
