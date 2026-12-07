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
   If `hidden_sheets`, `hidden_rows_count`, `rate_only_count`, or `formula_anomalies` are non-zero, ask the Engineer **one concise question** at a time. Whether hidden priceable rows are scope is the Fact `include_hidden_rows`; `Rate Only` lines go to the RFQ with a blank quantity (never `0`).

4. **EITL Gate 2 & 3 - Make-vs-Buy Strategy & Attendance Matrix:**
   Consult `references/attendance-matrix.md`. Never assume self-perform vs. subcontract splits or site attendance allocations. Confirm each package mode (`SUBCONTRACT_SUPPLY_APPLY` | `SUPPLY_ONLY` | `SELF_PERFORM`; any other value is refused) and the `attendance_matrix` as one sourced table Fact (in the project's language), one checkpoint at a time.

5. **Generate Sanitized RFQ Workbooks & Verify 100% Conservation:**

   ```bash
   uv run --no-project scripts/generate_rfq_packages.py --boq "<Client_BOQ.xlsx>" --schema-json "boq_schema.json" --plan-json "<packaging_plan.json>" --out-dir "<rfq_output_dir>" --db ".tender/tender_graph.db" --language <ar|en>
   ```

   Exit `3` with a `NEEDS_ENGINEER` envelope means one Fact is missing (for example `include_hidden_rows` or `attendance_matrix`): ask its `ask_now` question and re-run. The RFQ pricing cells (supply and install rates) are left blank for the bidder; the internal `Master_Procurement_Schedule.xlsx` carries a `Provenance` sheet, the RFQs sent out do not.

## Gotchas

- `generate_rfq_packages.py` requires `--schema-json` and a sourced `attendance_matrix` Fact inside `--plan-json` whenever an RFQ is issued, and stops with a `NEEDS_ENGINEER` question (exit `3`) if even 1 measured item is unassigned (`unassigned_measured_items`) or in two packages (`package_assignment[<id>]`), a package lists a row that is not priceable scope, or a procurement mode is unknown. The bill's own contradictions (stated amount vs amount column, unit families) are asked before any RFQ is written.
