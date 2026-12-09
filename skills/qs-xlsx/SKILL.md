---
name: qs-xlsx
description: 'Construction and Quantity Surveying specialized Excel spreadsheet engine (.xlsx, .xlsm, .csv) for creating, auditing, formatting, and recalculating workbooks, detecting broken cell references and formula errors (#REF!, #DIV/0!, #VALUE!, #NAME?), checking arithmetic mismatches, and enforcing financial cell color coding. Prefer over generic spreadsheet tools for QS Excel audits. محرك تدقيق ومراجعة شيتات إكسل الهندسية والمالية. يعيد حساب المعادلات ويكشف أخطاء المعادلات المكسورة وفروقات الضرب والجمع ويطبق ألوان الخلايا المالية القياسية.'
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Antigravity, Claude Code/Cowork/Web, ChatGPT/Codex, Gemini CLI/Web, Cursor, Windsurf, Copilot, and OpenCode (Python 3.11+; Web Sandbox fallback via web/charterqs_web_kernel.py).
metadata:
  author: Kareem Safwat
  version: 0.0.1
  domain: quantity-surveying
  role: contractor
  shared_roles: contractor,consultant,subcontractor,client
---

# Construction & QS Spreadsheet Engine (محرك تدقيق ومعادلات شيتات إكسل)

Probes, recalculates (via headless LibreOffice with OOXML syntax/reference static fallback), and audits `.xlsx` and `.xlsm` construction workbooks for broken formulas, hidden tabs/rows, and BOQ extension mismatches.

## Harness Path & Runner Resolution

- Resolve `<SKILL_DIR>` to the directory containing this `SKILL.md` (never assume the current working directory is `<SKILL_DIR>`).
- Resolve `<WORK_DIR>` to the user's active project/tender workspace and keep transient probes, schemas, and `.tender/tender_graph.db` inside `<WORK_DIR>/.tender/`.
- Resolve `<PY>` to `uv run --no-project python` when `uv` is on `PATH`, otherwise `python3` (or `python` on Windows). In air-gapped Web Code Interpreters without the full repo, run `python3 charterqs.pyz` or `python3 web/charterqs_web_kernel.py`.
- Respond in the Engineer's native language (wrapping Arabic or mixed Arabic/English output in `<div dir="auto">` with Arabic-leading lines). Ask **one EITL question per turn** using the harness question tool when available or plain `A / B / C` options.

## Steps

Read `references/qs-spreadsheet-standards.md` and `references/schema-contract-spec.md`:

1. **Formula Recalculation & ECMA-376 Error Audit (All Workbooks):**
   ```bash
   <PY> "<SKILL_DIR>/scripts/recalc_and_validate_xlsx.py" --xlsx "<workbook.xlsx>"
   ```
   Exits `3` automatically if any `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`, unbalanced parenthesis, or missing sheet reference is detected.

2. **Two-Pass BOQ Extension & Hidden-Scope Audit (`--probe-only` -> `--boq-audit`):**
   ```bash
   <PY> "<SKILL_DIR>/scripts/recalc_and_validate_xlsx.py" --xlsx "<Client_BOQ.xlsx>" --probe-only
   <PY> "<SKILL_DIR>/scripts/recalc_and_validate_xlsx.py" --xlsx "<Client_BOQ.xlsx>" --boq-audit --schema-json "<WORK_DIR>/.tender/boq_schema.json"
   ```

## Gotchas

- Never hardcode Python sums in cells where live Excel `=SUM(...)` or `=ROUND(Qty*Rate, dp)` formulas belong.
- Always check `hidden_sheets` and `hidden_rows_count` on incoming workbooks before issuing or pricing.
