---
name: bid-leveler
description: Audit, normalize, and level asymmetric subcontractor and supplier quotes (Excel, vector PDF, or scanned PDF) against the BOQ with VAT stripping, foreign currency conversion, Approved Vendor List (AVL) checks, missing-item plug rates, delivery or scaffolding exclusion loadings, and live-formula Excel Bid Comparison Matrices (Bid Tab / CBA). Use when comparing vendor offers apples-to-apples. تفريغ ومقارنة عروض الأسعار المقدمة من مقاولي الباطن والموردين في مصفوفة المقارنة التجارية والفنية. تقوم بتوحيد العملات وفصل ضريبة القيمة المضافة وسد البنود الناقصة وتحميل الاستثناءات مثل السقالات ومراجعة قائمة الموردين المعتمدين.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Antigravity, Claude Code/Cowork/Web, ChatGPT/Codex, Gemini CLI/Web, Cursor, Windsurf, Copilot, and OpenCode (Python 3.11+; Web Sandbox fallback via web/charterqs_web_kernel.py).
metadata:
  author: Kareem Safwat
  version: 0.0.1
  domain: quantity-surveying
  role: contractor
---

# Bid Leveler (مصفوفة مقارنة وتسوية عروض الأسعار)

Extracts returned vendor quotations from CharterQS `RFQ_*.xlsx`, arbitrary external vendor `.xlsx` layouts, or vector/scanned `.pdf` offers, detects stealth unit/qty/description tampering, normalizes FX and taxes, plugs missing items, and builds a live-formula `Bid_Comparison.xlsx`.

## Harness Path & Runner Resolution

- Resolve `<SKILL_DIR>` to the directory containing this `SKILL.md` (never assume the current working directory is `<SKILL_DIR>`).
- Resolve `<WORK_DIR>` to the user's active project/tender workspace and keep transient probes, schemas, and `.tender/tender_graph.db` inside `<WORK_DIR>/.tender/`.
- Resolve `<PY>` to `uv run --no-project python` when `uv` is on `PATH`, otherwise `python3` (or `python` on Windows). In air-gapped Web Code Interpreters without the full repo, run `python3 charterqs.pyz` or `python3 web/charterqs_web_kernel.py`.
- Respond in the Engineer's native language (wrapping Arabic or mixed Arabic/English output in `<div dir="auto">` with Arabic-leading lines). Ask **one EITL question per turn** using the harness question tool when available or plain `A / B / C` options.

## Steps

1. **Extract & Audit Raw Vendor Quotations:**
   - **CharterQS `RFQ_*.xlsx` or External Vendor `.xlsx`:**
     For CharterQS RFQs, run directly; for arbitrary vendor Excel layouts, run `--probe-only` first and pass `--schema-json` (see `references/schema-contract-spec.md` Section 4):
     ```bash
     <PY> "<SKILL_DIR>/scripts/extract_returned_rfq_quotes.py" --rfq "<Vendor_A.xlsx>" --probe-only
     <PY> "<SKILL_DIR>/scripts/extract_returned_rfq_quotes.py" --rfq "<Vendor_A.xlsx>" --bidder-name "Vendor A" --baseline-json "<WORK_DIR>/.tender/parsed_boq.json"
     <PY> "<SKILL_DIR>/scripts/recalc_and_validate_xlsx.py" --xlsx "<Vendor_A.xlsx>"
     ```
   - **Vector or Scanned `.pdf` Quotations:**
     ```bash
     <PY> "<SKILL_DIR>/scripts/pdf_triage_and_crop.py" triage --pdf "<Vendor_B.pdf>" --dpi 300 --extract-tables
     <PY> "<SKILL_DIR>/scripts/pdf_triage_and_crop.py" verify-math --json-file "<WORK_DIR>/.tender/vendor_b_ocr.json"
     ```

2. **EITL Checkpoints - FX, Tax, Tamper Conversions, Plug Rule & Exclusion Loadings:**
   Read `references/leveling-adjustments-guide.md`. Confirm missing `fx_to_base`, `prices_include_vat` / `vat_rate_pct`, `unit_conversion_divisor` for alternate units, `plug_rate_strategy` (`MAX_PEER` | `AVG_PEER` | `CUSTOM`), and monetary `confirmed_exclusions_loading` / `confirmed_financing_loading` one question at a time.

3. **Build Live-Formula Leveling Matrix & Persist Winner (`audit_and_level_bids.py`):**
   Save `<WORK_DIR>/.tender/leveling_config.json`:
   ```json
   {
     "package_code": "WP-01",
     "base_currency": "SAR",
     "plug_rate_strategy": "MAX_PEER",
     "approved_vendor_list": ["Armstrong", "Knauf", "USG"],
     "selected_winner": "Vendor A",
     "boq_items": [
       { "master_boq_id": "BOQ-BILL_01-R0004", "item_code": "01.01", "description": "Acoustic ceiling", "unit": "m2", "quantity": "120" }
     ],
     "bidders": [
       {
         "name": "Vendor A",
         "currency": "SAR",
         "prices_include_vat": false,
         "confirmed_exclusions_loading": "2500.00",
         "confirmed_financing_loading": "0.00",
         "quoted_items": [
           { "master_boq_id": "BOQ-BILL_01-R0004", "raw_rate": "95.00", "proposed_brand": "Armstrong" }
         ]
       }
     ]
   }
   ```
   Execute:
   ```bash
   <PY> "<SKILL_DIR>/scripts/audit_and_level_bids.py" --input-json "<WORK_DIR>/.tender/leveling_config.json" --out "<WORK_DIR>/Bid_Comparison_WP01.xlsx" --db "<WORK_DIR>/.tender/tender_graph.db"
   ```

## Gotchas

- `audit_and_level_bids.py` exits `3` if `prices_include_vat` is omitted, if `prices_include_vat: true` lacks `vat_rate_pct`, if foreign `currency != base_currency` lacks `fx_to_base`, if `require_zero_rate_confirmation: true` sees an unconfirmed `0` rate, or if `UNIT_TAMPERED` lacks `unit_conversion_divisor`. Both quoted and plugged winner rates persist cleanly into `tender_graph.db`.
