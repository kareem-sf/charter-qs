---
name: delay-quantum
description: "Delay and disruption money calculator for claims: head office overhead formulas (Eichleay, Modified Eichleay, Hudson, Emden, Ernstrom, Manshul, Carteret, Allegheny), site prolongation costs and measured-mile productivity loss, each written as cited inputs and explicit rounding steps and delivered as a live-formula workbook reconciled in LibreOffice. Use when pricing an extension of time or disruption claim. حساب التعويض المالي عن التأخير والإطالة ومصاريف المركز الرئيسي بمعادلات إيكلي وهدسون وإمدن وتكاليف الموقع الزمنية وخسارة الإنتاجية بطريقة الميل المقاس."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Delay Quantum (حساب التعويض المالي عن التأخير)

The engine has no built-in formula. You write each method as named inputs (value plus citation) and ordered steps (`mul`, `div`, `add`, `sub`, each with an optional `round_dp` where the method or the Engineer rounds). Recipes for the common methods are in `references/quantum-recipes.md`. This keeps every number traceable and lets the claim follow the rounding convention of the jurisdiction or the source it relies on.

## Workflow

1. Take the accepted delay days from `../delay-analysis-tia/SKILL.md` and the cost records (audited accounts, overhead pools, site cost ledgers, labour timesheets).
2. Ask the Engineer one A/B/C question to choose the method(s): the contract or governing law may prescribe one, and some courts reject formula methods.
3. Write the `QuantumContract`: `currency` and `methods[]` with `method`, `basis`, `citation`, `inputs` (`value`, `citation`, `label`), `steps` (`name`, `op`, `args`, `round_dp`, `label`) and optional `result_step` (defaults to the last step). Percentages are entered as fractions (7.0% as 0.07).
4. Run `scripts/compute_delay_quantum.py --config-json <quantum.json> --out Delay_Quantum.xlsx`.
   - Exit 3 names the uncited, missing or non-numeric input, the unknown reference, or a division by zero.
   - Exit 5 means the LibreOffice recalculation of the workbook disagreed with the Decimal engine.
5. Present each method's result with its sheet: every input cell is cited and every step is a live `=ROUND()` formula a reviewer can audit.

## Rounding Discipline

Published worked examples often round intermediate ratios or daily rates (for example a billing ratio to 6 decimals and a daily rate to whole currency units). Match the rounding of the source you cite and state it in the step `label`. Never round silently.
