---
name: boq-packager
description: Parse any client Excel bill of quantities (BOQ) via Two-Pass Schema-Binding (preserving hierarchy, pre-header notes, Preambles, parent headings, and Ditto inheritance), split or break down items by Make-vs-Buy into separate trade tender packs (MEP, civil, finishes) for Subcontract Supply-and-Apply, Supply-Only, and Self-Perform, and export sanitized unpriced RFQ inquiry sheets with no internal rates. تقسيم وتجزئة المقايسة وجدول الكميات إلى باقات مقاولي الباطن وحزم الأعمال حسب التخصص لفصل بنود التوريد فقط عن التوريد والتركيب والتنفيذ الذاتي. تُستخدم لتجهيز شيتات طلبات عروض الأسعار بدون أسعار لمنع التسريب مع فك بنود مماثل وكما سبق.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Antigravity, Claude Code/Cowork/Web, ChatGPT/Codex, Gemini CLI/Web, Cursor, Windsurf, Copilot, and OpenCode (Python 3.11+; Web Sandbox fallback via web/charterqs_web_kernel.py).
metadata:
  author: Kareem Safwat
  version: 0.0.1
  domain: quantity-surveying
  role: contractor
---

# BOQ Packager & Sanitized RFQ Bundler (تقسيم المقايسة وتجهيز باقات مقاولي الباطن)

Parses any Client Excel BOQ via Two-Pass Schema-Binding (preserving Preambles, parent headings, and `Ditto` inheritance), enforces a 100% BOQ item conservation gate, and generates formula-verified, zero-price-leak `RFQ_*.xlsx` inquiry workbooks plus `Master_Procurement_Schedule.xlsx`.

## Harness Path & Runner Resolution

- Resolve `<SKILL_DIR>` to the directory containing this `SKILL.md` (never assume the current working directory is `<SKILL_DIR>`).
- Resolve `<WORK_DIR>` to the user's active project/tender workspace and keep transient probes, schemas, and `.tender/tender_graph.db` inside `<WORK_DIR>/.tender/`.
- Resolve `<PY>` to `uv run --no-project python` when `uv` is on `PATH`, otherwise `python3` (or `python` on Windows). In air-gapped Web Code Interpreters without the full repo, run `python3 charterqs.pyz` or `python3 web/charterqs_web_kernel.py`.
- Respond in the Engineer's native language (wrapping Arabic or mixed Arabic/English output in `<div dir="auto">` with Arabic-leading lines). Ask **one EITL question per turn** using the harness question tool when available or plain `A / B / C` options.

## Steps

1. **Pass 1 - Probe Client BOQ Structure (or Export Clean Excel BOQ from a PDF-Only SOQ):**
   ```bash
   <PY> "<SKILL_DIR>/scripts/parse_boq_hierarchy.py" --boq "<Client_BOQ.xlsx>" --probe-only
   # If the tender BOQ was issued only as a PDF, convert it first to a clean formula-verified Excel BOQ:
   <PY> "<SKILL_DIR>/scripts/export_pdf_boq_to_xlsx.py" --pdf "<Client_SOQ.pdf>" --schema-json "<WORK_DIR>/.tender/pdf_boq_schema.json" --out "<WORK_DIR>/Client_BOQ_From_PDF.xlsx"
   ```
2. **Pass 2 - Synthesize `WorkbookSchemaContract` & Parse Hierarchy:**
   Consult `references/schema-contract-spec.md` and `references/smm-classification-guide.md`. Write `<WORK_DIR>/.tender/boq_schema.json` (1-based column indices) and run:
   ```bash
   <PY> "<SKILL_DIR>/scripts/parse_boq_hierarchy.py" --boq "<Client_BOQ.xlsx>" --schema-json "<WORK_DIR>/.tender/boq_schema.json" --out "<WORK_DIR>/.tender/parsed_boq.json"
   ```
   Check `reconciliation_diagnostics`, `hidden_rows_count`, `provisional_sums_for_eitl`, and `rate_only_items_for_eitl`.

3. **EITL Checkpoints - Make-vs-Buy & Attendance Matrix:**
   Consult `references/attendance-matrix.md`. Confirm package splits (`SUBCONTRACT_SUPPLY_APPLY` | `SUPPLY_ONLY` | `SELF_PERFORM`) and the `attendance_matrix` one question at a time.

4. **Generate 100%-Conserved Sanitized RFQs (`generate_rfq_packages.py`):**
   Save `<WORK_DIR>/.tender/packaging_plan.json`:
   ```json
   {
     "currency": "SAR",
     "rtl": false,
     "attendance_matrix": {
       "Scaffolding above 3.0m": "By Subcontractor",
       "Temporary power at floor DB": "By Main Contractor"
     },
     "packages": [
       {
         "package_code": "WP-01",
         "package_name": "Architectural Ceilings & Partitions",
         "discipline": "Architectural",
         "procurement_mode": "SUBCONTRACT_SUPPLY_APPLY",
         "master_boq_ids": ["BOQ-BILL_01-R0004", "BOQ-BILL_01-R0005"]
       },
       {
         "package_code": "WP-02",
         "package_name": "Self-Perform Civil Works",
         "discipline": "Civil",
         "procurement_mode": "SELF_PERFORM",
         "master_boq_ids": ["BOQ-BILL_01-R0007"]
       }
     ]
   }
   ```
   Run:
   ```bash
   <PY> "<SKILL_DIR>/scripts/generate_rfq_packages.py" --boq "<Client_BOQ.xlsx>" --schema-json "<WORK_DIR>/.tender/boq_schema.json" --plan-json "<WORK_DIR>/.tender/packaging_plan.json" --out-dir "<WORK_DIR>/RFQ_Packages" --db "<WORK_DIR>/.tender/tender_graph.db"
   ```

## Gotchas

- `generate_rfq_packages.py` rolls back atomically (`exit 3` or `4`, zero partial files written) if any `procurement_mode` is invalid, any `master_boq_id` is unknown/duplicated, or any measurable item is left unassigned. Supply and Install cells in `RFQ_*.xlsx` remain genuinely blank (`None`) so vendor `0.00` ("Included") quotes are distinguishable from unquoted omissions.
