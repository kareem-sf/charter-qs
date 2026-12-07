---
name: tender-rfi-hunter
description: "Hunt cross-document discrepancies, clashes, technical contradictions, scope omissions, unbilled drawing items, missing geotechnical or reference reports, and ambiguities across BOQs, Specifications, Drawings, BIM models, and Contracts, then export separated Consultant RFI / Technical Query (TQ) Logs and Internal Risk Trackers. Use when drafting pre-bid consultant questions or auditing tender clashes. استخراج التعارضات والتناقضات بين المقايسة واللوحات والمواصفات والعقد وكشف نواقص المستندات والتقارير المفقودة مثل تقرير التربة. تُستخدم لإعداد سجل استفسارات الاستشاري وصياغة الأسئلة الفنية قبل تقديم العطاء دون تسريب الأسعار."
license: PolyForm-Noncommercial-1.0.0
compatibility: Python 3.11+ with openpyxl, pymupdf, pdfplumber.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Tender RFI Hunter (استفسارات الاستشاري وكشف التعارضات)

Combines deterministic BOQ/scanned-page anomaly detection with Agent-synthesized semantic FTS5 probes in the project's native language, filters self-answered Preamble items, and exports strictly separated external vs. internal registers.

## When to Use

- Hunting contradictions between BOQ descriptions/quantities, Specifications, Drawings/Schedules, and Contract Conditions across any tender format.
- Identifying missing referenced reports (geotechnical, topographical, AVL, addenda), zeroed extensions, rate-only traps, or orphan scope items.
- Exporting `Consultant_RFI_Log.xlsx` with zero commercial price/strategy leakage alongside `Internal_RFI_Risk_Tracker.xlsx`.

## Strict Rule (no default, no guess, no probability)

Every candidate this skill produces comes from an exact comparison (an FTS5 match in the mode the Agent states, an
exact file-name token, a deterministic BOQ anomaly flag). Nothing is decided by similarity, rank or a threshold.
Dispositions and cost exposures are Facts: an Engineer-sourced `eitl_disposition` per finding, and an optional
cited or confirmed `estimated_cost_exposure`. A missing Fact exits `3` with a `NEEDS_ENGINEER` envelope; ask its
`ask_now` question only, one per turn, in the Engineer's language.

## Steps

1. **Ensure the graph and write probes:**
   If `.tender/tender_graph.db` does not exist yet, run `scripts/probe_tender_structure.py` followed by
   `scripts/ingest_tender.py --schema-json`. Then write `probes.json` in the project's native language. Every probe
   states its own search mode; nothing is defaulted:

   ```json
   {"precedence_fts_queries": [{"fts_query": "order of precedence", "match": "all", "prefix": false}],
    "missing_document_probes": [{"fts_query": "geotechnical report", "match": "all", "prefix": true,
                                 "expected_file_tokens": ["geotech", "soil"], "document_label": "Geotechnical Report"}],
    "conflict_fts_probes": [{"fts_query": "ceiling tile thickness", "match": "all", "prefix": false, "topic": "Ceiling tiles"}]}
   ```

   ```bash
   uv run --no-project scripts/hunt_rfi_conflicts.py --db ".tender/tender_graph.db" --probes-json ".tender/probes.json"
   ```

   Every hit is returned (no top-N). `probe_report` says for each probe whether it found references, whether a file
   name in the manifest contains an expected token, or whether it found nothing (rewrite the query and re-run).

2. **Self-Answer & Order-of-Precedence Filter:**
   Read `precedence_excerpts` (General Notes, Preambles, Order of Precedence) and propose dropping items the
   documents answer, quoting the clause. The Engineer confirms each drop.

3. **EITL Gate 1 & 2 - Missing Documents & Commercial Triage:**
   Read `references/rfi-triage-strategy.md`. Consultant RFI replies go to **all competing bidders**. Walk through
   findings one checkpoint at a time with dual `[Doc A]` vs. `[Doc B]` citations; the Engineer assigns `SEND_RFI`,
   `INTERNAL_NOTE` or `DISMISS`. Record each as `{"value": ..., "source": {"type": "engineer", ...}}`.

4. **Zero-Leak Certification & Dual-Workbook Export:**
   Review every `SEND_RFI` query in the project's language for cost, margin or strategy leakage
   (`"agent_zero_leak_certified": true`, plus project `confidential_terms_to_block`), confirm wording with the
   Engineer, and run:

   ```bash
   uv run --no-project scripts/export_rfi_logs.py --input-json "<triaged_findings.json>" --out-dir "<output_dir>" --db ".tender/tender_graph.db"
   ```

## Gotchas

- `export_rfi_logs.py` blocks (`exit 4`) any `SEND_RFI` lacking `agent_zero_leak_certified: true`, containing its
  own exposure figure (any size, any number format) or a blocked term.
- A finding without an exposure Fact is listed in `unquantified_findings`; its cell stays blank and the total covers
  quantified findings only. Never enter `0` for "unknown".
- `UNLINKED_SPEC_OR_DRAWING_SCOPE` counts only confirmed `SPECIFIES` / `DRAWN_ON` edges. `CANDIDATE_LINK` edges
  from the optional lexical linker are proposals and never hide an unlinked item.
