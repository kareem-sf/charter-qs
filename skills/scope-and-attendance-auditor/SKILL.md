---
name: scope-and-attendance-auditor
description: Main Contractor RFQ attendance matrix, site facilities obligations, and back-to-back commercial trap auditor for specialist trade subcontractors. Use when checking who pays for scaffolding, cranes, craneage, hoisting, temporary power, water, builders work, storage, waste removal, and testing in a received inquiry, or spotting ambiguous quantities before pricing. مراجعة وتدقيق شروط التسهيلات والسقالات والخدمات الموقعية في طلب عرض السعر الوارد لمقاول الباطن. تكشف التزامات الأوناش والكهرباء المؤقتة ورفع المخلفات والاختبارات والكميات المبهمة قبل التسعير.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Antigravity, Claude Code/Cowork/Web, ChatGPT/Codex, Gemini CLI/Web, Cursor, Windsurf, Copilot, and OpenCode (Python 3.11+; Web Sandbox fallback via web/charterqs_web_kernel.py).
metadata:
  author: Kareem Safwat
  version: 0.0.1
  domain: quantity-surveying
  role: subcontractor
---

# Subcontractor Scope & Attendance Auditor (تدقيق شروط التسهيلات والسقالات لمقاول الباطن)

Audits ANY Main Contractor RFQ Excel workbook (any tab layout, text-based or `"X"`/`"✓"` tick-box attendance matrix, single-sheet or multi-sheet BOQs, in Arabic, English, or any language via `--schema-json`) to surface every cost obligation shifted onto the Subcontractor plus `0`-qty / `Rate Only` traps.

## Harness Path & Runner Resolution

- Resolve `<SKILL_DIR>` to the directory containing this `SKILL.md` (never assume the current working directory is `<SKILL_DIR>`).
- Resolve `<WORK_DIR>` to the user's active project/tender workspace and keep transient probes, schemas, and `.tender/tender_graph.db` inside `<WORK_DIR>/.tender/`.
- Resolve `<PY>` to `uv run --no-project python` when `uv` is on `PATH`, otherwise `python3` (or `python` on Windows). In air-gapped Web Code Interpreters without the full repo, run `python3 charterqs.pyz` or `python3 web/charterqs_web_kernel.py`.
- Respond in the Engineer's native language (wrapping Arabic or mixed Arabic/English output in `<div dir="auto">` with Arabic-leading lines). Ask **one EITL question per turn** using the harness question tool when available or plain `A / B / C` options.

## Steps

Read `references/schema-contract-spec.md` (Section 4):

1. **Pass 1 - Probe External Main Contractor RFQ Layout:**
   *(Optional on native CharterQS `RFQ_*.xlsx` files, which auto-bind after header verification; mandatory for external Main Contractor templates!)*
   ```bash
   <PY> "<SKILL_DIR>/scripts/audit_main_contractor_rfq.py" --rfq "<MainContractor_RFQ.xlsx>" --probe-only
   ```

2. **Pass 2 - Audit Attendance Obligations & Zero/Rate-Only Traps:**
   ```bash
   <PY> "<SKILL_DIR>/scripts/audit_main_contractor_rfq.py" --rfq "<MainContractor_RFQ.xlsx>" --schema-json "<WORK_DIR>/.tender/rfq_schema.json"
   ```
   *(Omit `--schema-json` ONLY when auditing a verified CharterQS `RFQ_*.xlsx` workbook.)*

3. **EITL Review Before Rate Build-Up:**
   Present `subcontractor_cost_obligations_in_attendance`, `shared_or_ambiguous_obligations`, `unallocated_attendance_items`, and `zero_or_rate_only_items` to the Subcontractor Estimator before running `trade-quotation-builder`.

## Gotchas

- If `--schema-json` is omitted on an unfamiliar external RFQ workbook lacking verified `RFQ_BOQ_Pricing` headers, the script exits `3` (`[AGENT_SCHEMA_REQUIRED]`) rather than guessing columns or silently returning `0` obligations.
