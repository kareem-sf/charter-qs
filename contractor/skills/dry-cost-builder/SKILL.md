---
name: dry-cost-builder
description: "Synthesize Main Contractor direct Dry Cost from first-principles bottom-up unit-rate analysis cards (Materials, Wastage allowance, Labor Crew Gang Productivity daily output, and Plant equipment), leveled subcontractor quotes, and Provisional Sums or Prime Cost (PC) Rates into a verified Master Dry Cost Excel Workbook with Pareto 80/20 cost driver analysis. التسعير المباشر وبناء التكلفة المباشرة والجافة للمقاول عبر كروت تحليل أسعار البنود. تحسب تكلفة الخامات ونسب الهالك وإنتاجية أطقم العمالة والمصنعيات والمعدات وتجمع شيت التكلفة المباشرة مع تحليل باريتو والمبالغ الاحتياطية."
license: PolyForm-Noncommercial-1.0.0
compatibility: Python 3.11+ with openpyxl and headless LibreOffice optional for formula verification.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Dry Cost Builder (التسعير المباشر وتحليل أسعار البنود)

Builds a complete, formula-linked Main Contractor `Master_Dry_Cost_Workbook.xlsx` separating Materials, Labor/Gang Output, Plant, Subcontracts, and Provisional Sums while enforcing zero blank BOQ items.

## When to Use

- Building bottom-up unit rate breakdowns (`M + L + P + S`) for self-performed or split-package BOQ items.
- Combining leveled subcontractor rates from `bid-leveler` with self-perform rate cards, Provisional Sums, and Prime Cost (`PC`) rates.
- Ranking items by dry cost (Pareto) so the Engineer reviews the cost drivers first; a cut-off (for example the items carrying a stated share of cost) is applied only when the Engineer gives it as `pareto_cutoff_pct`.

## Steps

1. **Route BOQ Items & Surface Preambles / Open RFI Alerts:**
   Query `.tender/tender_graph.db` (or parse the uploaded BOQ via Two-Pass `scripts/parse_boq_hierarchy.py --probe-only` then `--schema-json` per `references/schema-contract-spec.md` if running standalone). Group items into `SUBCONTRACT`, `FIRST_PRINCIPLES`, `PROVISIONAL_SUM`, and unquoted gaps.
   Before pricing any item that has governing SMM Preamble rules (consult `references/wastage-and-smm-rules.md`) or an unresolved conflict from `tender-rfi-hunter`, display that exact alert to the Engineer!

2. **EITL Gate 1 - First-Principles Inputs (Prioritized by Pareto Impact):**
   Never fabricate material prices, wastage percentages, crew daily wages, or daily productivity outputs. Each line needs `cost_route`, `quantity` and `unit`; a `FIRST_PRINCIPLES` line needs every component below as a Fact (`{"value","source"}` cited to a supplier quote or rate card, or confirmed by the Engineer), or as a bare value on a line that carries a `rate_card_source` citation:
   - `material_net` and `wastage_pct` (covering cutting, laps/chairs, or bulking).
   - Labour: `labor_unit_rate`, or `gang_daily_cost` and `gang_daily_output` (output above zero).
   - `plant_unit_rate` and `specific_other_rate` (a confirmed `0` where there is none).
   `SUBCONTRACT`, `PROVISIONAL_SUM` and `BUDGETARY_PLUG` lines need a sourced `unit_rate`; a provisional sum the bill states only as an amount carries a sourced `amount` instead (no quantity needed). A blank component is never read as zero: the script stops with exit `3` and asks for that one component.

   Seeding from the graph: `scripts/export_dry_cost_seed.py --db .tender/tender_graph.db --out seed.json` carries only values that sit in a cell it can cite: bill quantities, rates and provisional-sum amounts cite their bill cell; a leveled subcontract rate cites the `Commercial_Leveling` cell the leveler wrote it to, and that cell is re-read and compared before the rate is carried. Anything else is left open with `rfi_flag: NOT_CARRIED: <reason>` and listed in `values_not_carried_untraceable` (for example a provisional sum stated as an amount for several units with no rate in the bill).

3. **EITL Gate 2 - Zero-Blank Gate for Unquoted Items:**
   If any BOQ line still lacks a confirmed rate or card, present the exact list to the Engineer to assign an explicit `BUDGETARY_PLUG` rate (tagged visibly in red for commercial review) and confirm the pricing assumption text for open RFIs.

4. **Build & Formula-Verify `Master_Dry_Cost_Workbook.xlsx`:**
   Run the deterministic builder:

   ```bash
   uv run --no-project scripts/build_dry_cost_workbook.py --input-json "<dry_cost_input.json>" --out "Master_Dry_Cost_Workbook.xlsx" --db ".tender/tender_graph.db" --language <ar|en>
   ```

   On exit `3`, ask the single `ask_now` question, record the answer as a Fact and re-run.

   Verify that `formula_verification.status == "ok"` (zero `#REF!`, `#DIV/0!`, or `#VALUE!` errors across the tabs `Executive_Cost_Summary`, `Pareto_Top_Items`, `Dry_Cost_BOQ`, `Rate_Analysis_Cards` and `Pricing_Assumptions`), and show the Engineer the `Provenance` sheet listing every Fact used.

## Gotchas

- Never bake static numbers into `Dry_Cost_BOQ` for `FIRST_PRINCIPLES` items; `build_dry_cost_workbook.py` links them via green cross-sheet formulas (`=Rate_Analysis_Cards!I...`) so changing a wastage % or crew output updates the entire tender instantly.
