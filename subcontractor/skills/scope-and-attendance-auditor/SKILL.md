---
name: scope-and-attendance-auditor
description: "Main Contractor RFQ attendance matrix, site facilities obligations, and back-to-back commercial trap auditor for specialist trade subcontractors. Use when checking who pays for scaffolding, cranes, craneage, hoisting, temporary power, water, builders work, storage, waste removal, and testing in a received inquiry (Excel or PDF tick-box schedule of attendances), or spotting rate-only, lump-sum, prefilled, or ambiguous quantities before pricing. مراجعة وتدقيق شروط التسهيلات والسقالات والخدمات الموقعية في طلب عرض السعر الوارد لمقاول الباطن سواء ملف إكسل أو جدول PDF بعلامات صح. تكشف التزامات الأوناش والكهرباء المؤقتة ورفع المخلفات والاختبارات والبنود غير المخصصة والكميات المبهمة قبل التسعير."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Subcontractor Scope & Attendance Auditor (تدقيق شروط التسهيلات والسقالات لمقاول الباطن)

Reads the Main Contractor's inquiry exactly as received (any workbook layout, or a PDF Schedule of Attendances with tick boxes) and reports every attendance item allocated to us, every item allocated to nobody, every conflicting allocation, and every pricing line that cannot be priced as a normal measured rate. Nothing about sheet names, column positions, party names, or tick glyphs is hardcoded.

## Two-Pass Workflow

1. **Pass 1, Probe.** Run `scripts/audit_main_contractor_rfq.py --rfq <inquiry.xlsx or .pdf> --probe`.
   - Excel: you get the sheet X-ray (headers, sample rows, merged cells).
   - PDF: you get each detected table per page, its first three header rows, and a `single_glyph_inventory` (for example a ticked box glyph versus an empty box glyph).
2. **Agent Brain, Schema Synthesis.** Read the probe in the document's own language and write an `RfqAuditContract` JSON:
   - `pricing.sheets[]`: `sheet_name`, `first_data_row`, `last_data_row`, `columns` (`id_col`, `description_col`, `unit_col`, `qty_col`, `rate_col` or `supply_rate_col` + `install_rate_col`, `amount_col`). A column is a 1-based number (`5`) or an Excel letter (`"E"`, `"AA"`); anything else stops with exit 4 naming the key.
   - `pricing.lump_sum_qty_tokens` (the literal quantity words the document uses for a lump sum, for example `Item`), `pricing.blank_qty_kind` (what a blank or zero quantity means in this RFQ, from its preamble; omit it if the RFQ does not say) and `pricing.row_kind_overrides` for `PROVISIONAL_SUM`, `PERCENTAGE_ADJUSTMENT`, `DAYWORK`, `RATE_ONLY`, `EXCLUDED` lines you identified from the text. A row the contract cannot classify is reported as `UNCLASSIFIED`, never guessed.
   - `attendance.kind` is one of:
     - `xlsx_allocation_text`: `sheet_name`, `first_data_row` (or `header_cell_values` that match exactly one row; several matches stop with exit 4), `allocation_value_map` (exact cell text to party, for example `"By Others": "MAIN_CONTRACTOR"`).
     - `xlsx_tickbox_columns`: `sheet_name`, `party_columns`, `ticked_values`.
     - `pdf_tickbox_table`: `pages`, `item_header`, `description_header`, `party_columns` (`header` text to party), `ticked_glyphs`, `unticked_glyphs`.
   - Every kind takes `our_party` as a Fact: `{"value": "SUBCONTRACTOR", "source": {...}}`. Which party label is your company is the Engineer's answer; if it is missing the script exits 3 and asks it.
   - If a party column or a glyph meaning is genuinely ambiguous, ask the Engineer one A/B/C question. Never guess what a tick means.
3. **Pass 2, Deterministic Audit.** Run `scripts/audit_main_contractor_rfq.py --rfq <inquiry> --schema-json <contract.json> --out-xlsx Attendance_Risk_Register.xlsx`.
   - A workbook produced by CharterQS `boq-packager` is recognised natively without a contract.
   - Any other layout without a contract exits with code 4 (`AGENT_SCHEMA_REQUIRED`). That is intentional: write the contract, do not retry blind.

## What to Review with the Engineer

- `attendance.allocated_to_our_party`: costs we must carry in our rates (scaffold over 2 m, hoisting, temporary power).
- `attendance.unallocated` and `attendance.no_allocation_boxes`: items nobody owns. Ask the Engineer how to treat them (RFI, price, or qualify); the script does not decide.
- `attendance.ambiguous_tick_position`: a tick that sits outside every party column. Check the PDF and ask; never assign it to the nearest party.
- `attendance.rows_read_as_section_headings`: rows the script read as headings (full-width merged rows, or rows with no tick box and no description). Check each one is a real heading and not a lost obligation.
- `attendance.conflicting_multiple_allocation` and `attendance.unmapped_allocation_text`: the document contradicts itself or uses wording outside your map.
- `attendance.numbering_anomalies`: missing or repeated item numbers (for example a jump from 12 to 25) that may hide deleted obligations.
- `hidden_structure` (probe and audit), `pricing.hidden_pricing_rows` and `attendance.hidden_rows`: rows, sheets and columns the Main Contractor has hidden. A hidden priced row is never silently priced or skipped; ask whether it is in scope (the quotation builder asks `include_hidden_rows`).
- `pricing.unclassified_items`, `pricing.rate_only_items`, `pricing.lump_sum_items`, `pricing.prefilled_by_main_contractor`, `pricing.rate_cells_with_formulas`, and `diagnostics.duplicate_item_codes_within_sheet`.
- Every finding carries a citation such as `[RFQ.pdf - Page 7 - Item 29]` or `[RFQ.xlsx - Sheet Bill2 - Row 14]`.

On exit 3 (`status: NEEDS_ENGINEER`) ask `ask_now` only, record the answer as an engineer Fact, and re-run. Then ask the `eitl_next_question` returned by the script, one question per turn, before moving to `../trade-quotation-builder/SKILL.md`. The output's `provenance` (and the register's `Provenance` sheet) lists the Facts used.

## Round-4 behaviours (conflicts as facts, findings before questions)

- Priced rows are checked for item-numbering continuity (skips, repeats, steps back, restarts) like attendance rows.
- `--source-boq <client BOQ.xlsx>` with `contract.source_boq` (same shape as `pricing`) compares the RFQ with the BOQ it was copied from: dropped or added lines, changed quantities, units, descriptions and fixed amounts. The agent declares the cells that state the tax basis (`tax_basis_statements`: workbook, cell, basis); the engine shows each cell's text and asks when the bases differ.

