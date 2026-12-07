---
name: price-escalation-calculator
description: "Contract price adjustment for changes in cost: index-linked escalation formulas such as FIDIC 13.8, MDB harmonised conditions and public authority rise-and-fall clauses, Pn = a + b Ln/Lo + c Mn/Mo, with coefficients, base and current indices, composite indices, the late-completion rule, thresholds and rounding all cited, reproduced penny-exact against the certificate and a live-formula workbook. Use for supplier or contractor escalation claims and for checking an adjustment certified by the Engineer. حساب فروق الأسعار وتعديل قيمة العقد بمعادلات المؤشرات مثل البند 13.8 من فيديك بمعاملات ومؤشرات أساس وحالية موثقة."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Price Escalation Calculator (حساب فروق الأسعار)

Computes `Pn = a + sum(coefficient x current index / base index)` and the adjustment `V x (Pn - 1)` for one payment
period. Formula patterns and how to fill them are in `references/formula-patterns.md`.

## The Fact Rule

Every coefficient, index (or composite index component and weight), index date rule, value of work, rounding step,
threshold and the late-completion rule is a Fact: `{"value", "source"}` cited to the table of adjustment data, the
published index series, the payment certificate, the contract clause, or confirmed by the Engineer. Rounding seen in a
printed worked example is not a rule: the engine asks for it.

## What the engine detects and asks by itself

- Coefficients that do not add to 1 (or 100): asks which figure in the table is wrong.
- An index published in another currency than payment (`index_currency`): converted at the cited rate of each index's
  own date; the rate source, direction and date are asked (DECISIVE) when not cited.
- Printed terms that do not add up to the printed factor, even by less than half a printed unit: asked.
- Rounding questions never hide flags: provisional / late-completion flags and the unrounded terms come back in
  `findings_so_far`; money rounding waits in `confirmation_table.held_back_presentation`.
- A base or current index stated differently by two documents (`{"statements": [...]}`): DOCUMENT_CONFLICT, asked
  first; the Engineer's answer is recorded as `ruling`.
- A printed term, factor, value of work or adjustment that the cited inputs do not give at its printed precision:
  DOCUMENT_CONFLICT with both values (`printed_resolution` INPUTS or PRINTED after the Engineer answers).
- The period is after the Time for Completion: asks for the contract's rule; with `LOWER_OF_EACH_INDEX` uses the lower
  of each index at expiry and the current index.
- Provisional indices are flagged `PROVISIONAL_INDEX` for recalculation when the final index is published.
- A threshold (dead band) applies only as cited: `FULL_IF_EXCEEDED` or `EXCESS_ONLY`.

## Workflow

1. Cite the formula clause, the table of adjustment data, the index sources and dates, and the certificate value.
2. Run `scripts/compute_price_adjustment.py --config-json <adjustment.json> --out Price_Adjustment.xlsx`.
3. Exit 3: ask `ask_now`. Exit 0: report the terms, `factor_as_tabulated`, `pn`, `adjustment`, the `printed_checks`
   and `formula_verification.status == "ok"`. Exit 5: the workbook disagreed with the engine; do not send it.
