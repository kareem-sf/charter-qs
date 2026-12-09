---
name: tender-rfi-hunter
description: Hunt cross-document discrepancies, clashes, technical contradictions, scope omissions, unbilled drawing items, missing geotechnical or reference reports, and ambiguities across BOQs, Specifications, Drawings, BIM models, and Contracts, then export separated Consultant RFI / Technical Query (TQ) Logs and Internal Risk Trackers. Use when drafting pre-bid consultant questions or auditing tender clashes. استخراج التعارضات والتناقضات بين المقايسة واللوحات والمواصفات والعقد وكشف نواقص المستندات والتقارير المفقودة مثل تقرير التربة. تُستخدم لإعداد سجل استفسارات الاستشاري وصياغة الأسئلة الفنية قبل تقديم العطاء دون تسريب الأسعار.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Antigravity, Claude Code/Cowork/Web, ChatGPT/Codex, Gemini CLI/Web, Cursor, Windsurf, Copilot, and OpenCode (Python 3.11+; Web Sandbox fallback via web/charterqs_web_kernel.py).
metadata:
  author: Kareem Safwat
  version: 0.0.1
  domain: quantity-surveying
  role: contractor
---

# Tender RFI Hunter (استفسارات الاستشاري وكشف التعارضات)

Hunts technical and commercial conflicts across BOQs, PDFs, Drawings, BIM, and Schedules, filters self-answered Preamble clauses, and exports strictly separated `Consultant_RFI_Log.xlsx` (zero price/rate leakage) and `Internal_RFI_Risk_Tracker.xlsx`.

## Harness Path & Runner Resolution

- Resolve `<SKILL_DIR>` to the directory containing this `SKILL.md` (never assume the current working directory is `<SKILL_DIR>`).
- Resolve `<WORK_DIR>` to the user's active project/tender workspace and keep transient probes, schemas, and `.tender/tender_graph.db` inside `<WORK_DIR>/.tender/`.
- Resolve `<PY>` to `uv run --no-project python` when `uv` is on `PATH`, otherwise `python3` (or `python` on Windows). In air-gapped Web Code Interpreters without the full repo, run `python3 charterqs.pyz` or `python3 web/charterqs_web_kernel.py`.
- Respond in the Engineer's native language (wrapping Arabic or mixed Arabic/English output in `<div dir="auto">` with Arabic-leading lines). Ask **one EITL question per turn** using the harness question tool when available or plain `A / B / C` options.

## Steps

1. **Ensure Graph Index & Run Conflict Hunter (`hunt_rfi_conflicts.py`):**
   If `<WORK_DIR>/.tender/tender_graph.db` is missing, run `scripts/probe_tender_structure.py` and `scripts/ingest_tender.py` first. Write `<WORK_DIR>/.tender/probes.json` in the project's native language:
   ```json
   {
     "precedence_fts_queries": ["order of precedence", "preambles", "أولوية المستندات"],
     "missing_document_probes": [
       { "document_label": "Geotechnical Report", "fts_query": "geotechnical soil", "expected_file_tokens": ["geotech", "soil"] }
     ],
     "conflict_fts_probes": [
       { "topic": "Ceiling Material Spec vs Drawing", "fts_query": "mineral fiber metal baffle A-201" }
     ]
   }
   ```
   Run:
   ```bash
   <PY> "<SKILL_DIR>/scripts/hunt_rfi_conflicts.py" --db "<WORK_DIR>/.tender/tender_graph.db" --probes-json "<WORK_DIR>/.tender/probes.json" --limit 500
   ```

2. **EITL Triage & Zero-Leak Wording Review:**
   Consult `references/rfi-triage-strategy.md`. Drop items resolved by `precedence_excerpts`, then confirm `SEND_RFI` vs `INTERNAL_NOTE` vs `DISMISS` and neutral query wording with the Engineer.

3. **Export Dual Workbooks with Price-Leak Guard (`export_rfi_logs.py`):**
   Save `<WORK_DIR>/.tender/triaged_findings.json`:
   ```json
   {
     "currency": "SAR",
     "rtl": false,
     "confidential_terms_to_block": ["margin", "contingency", "variation upside"],
     "findings": [
       {
         "id": "RFI-001",
         "discipline": "Architectural",
         "linked_boq_id": "BOQ-BILL_01-R0004",
         "doc_a_ref": "Client_BOQ.xlsx!Bill_01!R4",
         "doc_b_ref": "Drawing A-201 Note 3",
         "eitl_disposition": "SEND_RFI",
         "agent_zero_leak_certified": true,
         "neutral_consultant_query": "Please confirm whether 600x600mm mineral fiber tiles per BOQ Item 01.01 or linear metal baffles per Drawing A-201 govern.",
         "internal_summary": "Metal baffle adds cost exposure under lump sum.",
         "fallback_pricing_assumption": "Price linear metal baffle allowance until addendum clarifies.",
         "estimated_cost_exposure": "185000.00"
       }
     ]
   }
   ```
   Execute:
   ```bash
   <PY> "<SKILL_DIR>/scripts/export_rfi_logs.py" --input-json "<WORK_DIR>/.tender/triaged_findings.json" --out-dir "<WORK_DIR>/RFI_Register" --db "<WORK_DIR>/.tender/tender_graph.db"
   ```

## Gotchas

- `export_rfi_logs.py` exits `4` (`[CONFIDENTIAL_PRICE_LEAK_BLOCKED]`) if any `SEND_RFI` leaks `estimated_cost_exposure` (across US/EU/space/Arabic-Indic/3-decimal `.500`/shorthand `1.25M` formats), graph BOQ unit rates/amounts, or blocked terms, and exits `3` if `estimated_cost_exposure` is non-numeric text.
