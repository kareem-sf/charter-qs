---
name: pte-and-boq-auditor
description: Pre-publication unpriced tender bill and BOQ hygiene auditor, hidden IPC or backup cost tab sanitizer, confidential engineer PTE rate-leak remover, and duplicate item-code detector. Use before sending or publishing draft unpriced BOQs to bidders to strip hidden sheets, purge leaked internal consultant prices, and catch duplicate codes. تدقيق ومراجعة المقايسة الفارغة قبل الطرح والنشر للمقاولين. تفحص الشيتات المخفية ومستخلصات المشاريع السابقة، وتمسح تسريب أسعار التقدير الاسترشادي السرية وتكشف تكرار أرقام البنود.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Antigravity, Claude Code/Cowork/Web, ChatGPT/Codex, Gemini CLI/Web, Cursor, Windsurf, Copilot, and OpenCode (Python 3.11+; Web Sandbox fallback via web/charterqs_web_kernel.py).
metadata:
  author: Kareem Safwat
  version: 0.0.1
  domain: quantity-surveying
  role: consultant
---

# Pre-Publication BOQ Hygiene & PTE Leak Auditor (تدقيق المقايسة قبل الطرح وكشف الشيتات المخفية)

Audits draft tender `.xlsx` BOQs before publication and atomically scrubs **all 8 confidential Pre-Tender Estimate (`PTE`) leak vectors** so zero internal consultant rates, legacy IPC sheets, or comments reach bidders.

## Harness Path & Runner Resolution

- Resolve `<SKILL_DIR>` to the directory containing this `SKILL.md` (never assume the current working directory is `<SKILL_DIR>`).
- Resolve `<WORK_DIR>` to the user's active project/tender workspace and keep transient probes, schemas, and `.tender/tender_graph.db` inside `<WORK_DIR>/.tender/`.
- Resolve `<PY>` to `uv run --no-project python` when `uv` is on `PATH`, otherwise `python3` (or `python` on Windows). In air-gapped Web Code Interpreters without the full repo, run `python3 charterqs.pyz` or `python3 web/charterqs_web_kernel.py`.
- Respond in the Engineer's native language (wrapping Arabic or mixed Arabic/English output in `<div dir="auto">` with Arabic-leading lines). Ask **one EITL question per turn** using the harness question tool when available or plain `A / B / C` options.

## Steps

Read `references/schema-contract-spec.md`:

1. **Pass 1 - Structural Probe (`--probe-only`):**
   ```bash
   <PY> "<SKILL_DIR>/scripts/audit_unpriced_boq_and_pte.py" --boq "<Draft_BOQ.xlsx>" --probe-only
   ```
   Inspect all visible/hidden/veryHidden sheets, hidden columns/rows, and column profiles, then synthesize `<WORK_DIR>/.tender/boq_schema.json` (listing any extra PTE backup columns in `"pte_extra_cols_to_clear"`).

2. **Pass 2 - Hygiene Audit & Atomic Clean Unpriced Export:**
   ```bash
   <PY> "<SKILL_DIR>/scripts/audit_unpriced_boq_and_pte.py" --boq "<Draft_BOQ.xlsx>" --schema-json "<WORK_DIR>/.tender/boq_schema.json" --export-clean-unpriced "<WORK_DIR>/Sanitized_Unpriced_BOQ.xlsx"
   ```

## Eight Confidential Leak Vectors Audited & Scrubbed

1. `hidden` and `veryHidden` worksheets (legacy IPCs, PTE cost build-ups)
2. Hidden columns (`ws.column_dimensions`) and configured `pte_extra_cols_to_clear`
3. Hidden reserve rows (`hidden_rows_count` cleared in clean export)
4. Leaked non-PS unit rates (values or formulas) in `rate_col`, hardcoded non-PS amounts in `amount_col`, and embedded numeric rate multipliers inside formulas (`=D5*350.00` rewritten to `=ROUND(Qty*Rate, dp)`)
5. Broken, external, or numeric-constant workbook `DefinedName`s
6. Legacy cell Notes (`cell.comment`) AND Excel 365 `xl/threadedComments/` + `xl/persons/` XML parts
7. Workbook author/comment properties, `docProps/custom.xml`, `customXml/`, `xl/externalLinks/`, and `xl/pivotCache/`
8. PTE target-rate thresholds embedded inside `conditional_formatting` rules on pricing columns

## Gotchas

- Clean export runs inside a staging directory and commits atomically via `os.replace` ONLY when post-scrub verification confirms zero formula errors and zero remaining leaks.
