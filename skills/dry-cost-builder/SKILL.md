---
name: dry-cost-builder
description: Synthesize Main Contractor direct Dry Cost from first-principles bottom-up unit-rate analysis cards (Materials, Wastage allowance, Labor Crew Gang Productivity daily output, and Plant equipment), leveled subcontractor quotes, and Provisional Sums or Prime Cost (PC) Rates into a verified Master Dry Cost Excel Workbook with Pareto 80/20 cost driver analysis. التسعير المباشر وبناء التكلفة المباشرة والجافة للمقاول عبر كروت تحليل أسعار البنود. تحسب تكلفة الخامات ونسب الهالك وإنتاجية أطقم العمالة والمصنعيات والمعدات وتجمع شيت التكلفة المباشرة مع تحليل باريتو والمبالغ الاحتياطية.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Antigravity, Claude Code/Cowork/Web, ChatGPT/Codex, Gemini CLI/Web, Cursor, Windsurf, Copilot, and OpenCode (Python 3.11+; Web Sandbox fallback via web/charterqs_web_kernel.py).
metadata:
  author: Kareem Safwat
  version: 0.0.1
  domain: quantity-surveying
  role: contractor
---

# Dry Cost Builder (التسعير المباشر وتحليل أسعار البنود)

Combines leveled subcontractor rates from `tender_graph.db`, bottom-up `M + L + P + S` first-principles rate analysis cards, `RATE_ONLY` unit rates, and `PROVISIONAL_SUM` allowances into a 5-sheet live-formula `Master_Dry_Cost_Workbook.xlsx` with Pareto 80/20 cost-driver ranking and a strict Zero-Blank Gate.

## Harness Path & Runner Resolution

- Resolve `<SKILL_DIR>` to the directory containing this `SKILL.md` (never assume the current working directory is `<SKILL_DIR>`).
- Resolve `<WORK_DIR>` to the user's active project/tender workspace and keep transient probes, schemas, and `.tender/tender_graph.db` inside `<WORK_DIR>/.tender/`.
- Resolve `<PY>` to `uv run --no-project python` when `uv` is on `PATH`, otherwise `python3` (or `python` on Windows). In air-gapped Web Code Interpreters without the full repo, run `python3 charterqs.pyz` or `python3 web/charterqs_web_kernel.py`.
- Respond in the Engineer's native language (wrapping Arabic or mixed Arabic/English output in `<div dir="auto">` with Arabic-leading lines). Ask **one EITL question per turn** using the harness question tool when available or plain `A / B / C` options.

## Steps

1. **Export Graph Dry-Cost Seed (or Parse Standalone BOQ):**
   When `.tender/tender_graph.db` exists, export the pre-populated seed carrying all BOQ items, `row_kind` (`MEASURED_ITEM`, `PROVISIONAL_SUM`, `RATE_ONLY`), open RFI flags, and locked `bid-leveler` rates:
   ```bash
   <PY> "<SKILL_DIR>/scripts/export_dry_cost_seed.py" --db "<WORK_DIR>/.tender/tender_graph.db" --out "<WORK_DIR>/.tender/dry_cost_seed.json"
   ```
   *(If running without `tender_graph.db`, probe and parse the BOQ via `<PY> "<SKILL_DIR>/scripts/parse_boq_hierarchy.py" --boq "<BOQ.xlsx>" --probe-only` then `--schema-json` per `references/schema-contract-spec.md`.)*

2. **EITL Checkpoints - First-Principles Cards & Zero-Blank Gate:**
   Consult `references/wastage-and-smm-rules.md`. Confirm material base prices, `wastage_pct`, labor `gang_daily_cost` / `gang_daily_output` (or `direct_unit_cost`), plant allocations, and any `BUDGETARY_PLUG` rates for unquoted items one trade group at a time.

3. **Build & Formula-Verify `Master_Dry_Cost_Workbook.xlsx` (`build_dry_cost_workbook.py`):**
   Save `<WORK_DIR>/.tender/dry_cost_input.json`:
   ```json
   {
     "currency": "SAR",
     "boq_cost_items": [
       {
         "master_boq_id": "BOQ-BILL_01-R0004",
         "item_code": "01.01",
         "description": "600x600mm mineral fiber ceiling",
         "discipline": "Architectural",
         "row_kind": "MEASURED_ITEM",
         "unit": "m2",
         "quantity": "120",
         "pricing_method": "SUBCONTRACT",
         "unit_rate": "115.83",
         "source_note": "Leveled winner Vendor A"
       },
       {
         "master_boq_id": "BOQ-BILL_01-R0007",
         "item_code": "01.04",
         "description": "Fire-rated gypsum partition 150mm",
         "discipline": "Architectural",
         "row_kind": "MEASURED_ITEM",
         "unit": "m2",
         "quantity": "200",
         "pricing_method": "FIRST_PRINCIPLES",
         "material": { "name": "FR Board + Studs", "base_price": "85.00", "wastage_pct": "10", "conversion_factor": "1.0" },
         "labor": { "gang_daily_cost": "1600.00", "gang_daily_output": "40" },
         "plant": { "daily_cost": "200.00", "daily_output": "40" },
         "sub_unit_rate": "0"
       },
       {
         "master_boq_id": "BOQ-BILL_01-R0006",
         "item_code": "01.03",
         "description": "Provisional Sum for Signage",
         "discipline": "Architectural",
         "row_kind": "PROVISIONAL_SUM",
         "unit": "PS",
         "quantity": "1",
         "pricing_method": "PROVISIONAL_SUM",
         "provisional_sum_amount": "50000.00"
       }
     ]
   }
   ```
   Run:
   ```bash
   <PY> "<SKILL_DIR>/scripts/build_dry_cost_workbook.py" --input-json "<WORK_DIR>/.tender/dry_cost_input.json" --out "<WORK_DIR>/Master_Dry_Cost_Workbook.xlsx" --db "<WORK_DIR>/.tender/tender_graph.db"
   ```

## Gotchas

- `RATE_ONLY` items keep their dry unit rate in the Rate column with `0.00` extension so Total Dry Cost is never inflated; `PROVISIONAL_SUM` rows never double-multiply when `provisional_sum_amount` is already extended; `FIRST_PRINCIPLES` exits `3` on zero/missing gang output or unconfirmed zero rate.
