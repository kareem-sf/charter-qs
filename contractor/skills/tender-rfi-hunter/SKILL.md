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

## Steps

1. **Ensure Schema-Bound Graph Index & Synthesize Semantic Probes:**
   If `.tender/tender_graph.db` does not exist yet, run `scripts/probe_tender_structure.py` followed by `scripts/ingest_tender.py --schema-json`. Then synthesize a `probes.json` file in the project's native language (`precedence_fts_queries`, `missing_document_probes`, `conflict_fts_probes`) and run:

   ```bash
   uv run --no-project scripts/hunt_rfi_conflicts.py --db ".tender/tender_graph.db" --probes-json ".tender/probes.json"
   ```

2. **Self-Answer & Order-of-Precedence Filter:**
   Check `precedence_excerpts` (General Notes, Preambles, Order of Precedence) via FTS5 and drop items unambiguously answered in the documents.

3. **EITL Gate 1 & 2 - Missing Documents & Commercial Triage:**
   Read `references/rfi-triage-strategy.md`. Remember Consultant RFI replies broadcast to **all competing bidders**. Walk through high-impact findings one checkpoint at a time with dual `[Doc A]` vs. `[Doc B]` citations so the Engineer assigns `SEND_RFI`, `INTERNAL_NOTE`, or `DISMISS`.

4. **Zero-Leak Certification & Dual-Workbook Export:**
   Review every `SEND_RFI` query in the project's language to verify zero cost/margin/strategy leakage (`"agent_zero_leak_certified": true`, plus optional `confidential_terms_to_block`), confirm wording with the Engineer, and run:

   ```bash
   uv run --no-project scripts/export_rfi_logs.py --input-json "<triaged_findings.json>" --out-dir "<output_dir>" --db ".tender/tender_graph.db"
   ```

## Gotchas

- `export_rfi_logs.py` deterministically blocks (`exit 4`) any `SEND_RFI` lacking `agent_zero_leak_certified: true` or leaking confidential `estimated_cost_exposure` figures or blocked commercial terms.
