---
name: boq-packager
description: "Parse any client Excel bill of quantities (BOQ) via Two-Pass Schema-Binding (preserving hierarchy, pre-header notes, Preambles, parent headings, and Ditto inheritance), split or break down items by Make-vs-Buy into separate trade tender packs (MEP, civil, finishes) for Subcontract Supply-and-Apply, Supply-Only, and Self-Perform, and export sanitized unpriced RFQ inquiry sheets with no internal rates. تقسيم وتجزئة المقايسة وجدول الكميات إلى باقات مقاولي الباطن وحزم الأعمال حسب التخصص لفصل بنود التوريد فقط عن التوريد والتركيب والتنفيذ الذاتي. تُستخدم لتجهيز شيتات طلبات عروض الأسعار بدون أسعار لمنع التسريب مع فك بنود مماثل وكما سبق."
license: PolyForm-Noncommercial-1.0.0
compatibility: Python 3.11+ with openpyxl and LibreOffice optional for formula verification.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# BOQ Packager & Sanitized RFQ Bundler (تقسيم المقايسة وتجهيز باقات مقاولي الباطن)

Adapts dynamically to any BOQ layout or language via Two-Pass Agentic Schema-Binding, confirms Make-vs-Buy and site Attendance via EITL checkpoints, and exports 100% conserved, price-leak-free RFQ workbooks.

## When to Use

- Slicing any client or consultant BOQ (Arabic, English, French, multi-tab, merged headers, or custom schedules) into trade-specific Subcontractor (`Supply & Apply`) and Supplier (`Supply Only`) RFQs.
- Preserving pre-header free-issue notes, post-row MEP duty specs, parent headings, and `Ditto` context so subcontractors never price blind stubs.

## Steps

1. **Pass 1 - Structural Workbook X-Ray:**
   Run `--probe-only` first to inspect all sheets, merged headers, column profiles, and top/mid/bottom row samples:

   ```bash
   uv run --no-project scripts/parse_boq_hierarchy.py --boq "<Client_BOQ.xlsx>" --probe-only
   ```

2. **Agent Brain & Pass 2 - Schema-Bound BOQ Parsing:**
   Consult `references/schema-contract-spec.md` and `references/smm-classification-guide.md`. Synthesize `boq_schema.json` tailored to this exact workbook's columns, language tokens, and auxiliary sheets, then run:

   ```bash
   uv run --no-project scripts/parse_boq_hierarchy.py --boq "<Client_BOQ.xlsx>" --schema-json "boq_schema.json"
   ```

   Verify `reconciliation_diagnostics` (`RECONCILED_EXACT` on priced sheets).

3. **EITL Gate 1 - BOQ Anomalies, Hidden Rows & Rate-Only Check:**
   If `hidden_sheets`, `hidden_rows_count`, `rate_only_count`, or `formula_anomalies` are non-zero, ask the Engineer **one concise question** on handling hidden rows and `Rate Only` items.

4. **EITL Gate 2 & 3 - Make-vs-Buy Strategy & Attendance Matrix:**
   Consult `references/attendance-matrix.md`. Never assume self-perform vs. subcontract splits or site attendance defaults. Confirm each package mode (`SUBCONTRACT_SUPPLY_APPLY` | `SUPPLY_ONLY` | `SELF_PERFORM`) and explicit `attendance_matrix` (in the project's language) one checkpoint at a time.

5. **Generate Sanitized RFQ Workbooks & Verify 100% Conservation:**

   ```bash
   uv run --no-project scripts/generate_rfq_packages.py --boq "<Client_BOQ.xlsx>" --schema-json "boq_schema.json" --plan-json "<packaging_plan.json>" --out-dir "<rfq_output_dir>" --db ".tender/tender_graph.db"
   ```

## Gotchas

- `generate_rfq_packages.py` requires both `--schema-json` and an explicit Engineer-confirmed `attendance_matrix` inside `--plan-json`, and blocks execution (`exit 3/4`) if even 1 measured item is unassigned or duplicated.
