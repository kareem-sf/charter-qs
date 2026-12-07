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

The engine has no built-in formula and never chooses a method. You write each method the contract, the governing law or the Engineer prescribes as named inputs and ordered steps (`mul`, `div`, `add`, `sub`). Step patterns for published methods are in `references/quantum-recipes.md`; they are patterns only, not values.

## The Fact Rule

Every value that changes a number is a Fact: `{"value", "source"}` with a document source (`file`, `locator`) or an engineer source (`question`, `answer`, `confirmed_at`). A bare value is refused. A missing Fact stops the run with exit 3 and a `NEEDS_ENGINEER` envelope: first look for the fact in the documents and cite it; only if it is not written there, ask the Engineer `ask_now` (one question, in their language), record the answer and re-run.

## Workflow

1. Take the accepted delay days from `../delay-analysis-tia/SKILL.md` and the cost records (audited accounts, overhead pools, site cost ledgers, labour timesheets).
2. Ask the Engineer one A/B/C question to choose the method(s) unless the contract prescribes one: some courts reject formula methods.
3. Write the `QuantumContract`, all Facts:
   - `currency` and `currency_decimals`.
   - `methods[]`: `method` (a label), `basis` (text), `formula_source` (where the method is defined), `inputs` (`{"name": {"value", "source", "label"}}`), `steps` (`name`, `op`, `args`, `round`, `label`) and `result_step`.
   - Each step's `round` is a Fact: `{"decimals", "mode"}` (`ROUND_HALF_UP`, `ROUND_DOWN` or `ROUND_UP`) or `"NONE"`, cited to the printed figures of the source or confirmed by the Engineer. Percentages are entered as fractions (7.0% as 0.07).
   - Rounding is PRESENTATION: while it is pending, every step is still computed unrounded and returned as a `PROVISIONAL_RESULT` with the question. Without a contract the first question is which method(s) the contract or the Engineer prescribes.
4. Run `scripts/compute_delay_quantum.py --config-json <quantum.json> --out Delay_Quantum.xlsx`.
   - Exit 3 without an envelope: an unknown reference, a step used before it is computed, or a division by zero.
   - Exit 5 means the LibreOffice recalculation of the workbook disagreed with the Decimal engine.
5. Present each method's result with its sheet: every input cell is cited and every step is a live `ROUND`, `ROUNDDOWN` or `ROUNDUP` formula. `method_relied_on` is `NOT_CHOSEN`: which method the claim relies on is the Engineer's decision.
