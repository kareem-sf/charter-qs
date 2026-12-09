---
name: qs-docx
description: Construction and Quantity Surveying Word document engine (.docx) for generating and validating Tender Executive Briefs, Commercial Qualification Letters, Word Cover Letters, Subcontract Agreements, and genuine OOXML Tracked-Change Contract Redlines on Particular Conditions. Prefer over generic docx skills for construction contracts. محرك إنشاء ومراجعة مستندات وورد التعاقدية وخطابات تقديم العطاء والتحفظات التجارية. يدعم صياغة مسودات عقود مقاولي الباطن وتعديل شروط العقد الخاصة باستخدام ميزة تتبع التغييرات.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Antigravity, Claude Code/Cowork/Web, ChatGPT/Codex, Gemini CLI/Web, Cursor, Windsurf, Copilot, and OpenCode (Python 3.11+; Web Sandbox fallback via web/charterqs_web_kernel.py).
metadata:
  author: Kareem Safwat
  version: 0.0.1
  domain: quantity-surveying
  role: contractor
  shared_roles: contractor,consultant,subcontractor,client
---

# Construction Contract & Tender Word Engine (محرك مستندات وورد وتعديلات العقود بالتتبع)

Generates corporate-styled `.docx` Tender Briefs, Commercial Qualification Letters, and genuine ECMA-376 OOXML Tracked-Change (`<w:del>` / `<w:ins>`) contract redlines with automatic Arabic RTL (`<w:bidi/>`) support and XML validation.

## Harness Path & Runner Resolution

- Resolve `<SKILL_DIR>` to the directory containing this `SKILL.md` (never assume the current working directory is `<SKILL_DIR>`).
- Resolve `<WORK_DIR>` to the user's active project/tender workspace and keep transient probes, schemas, and `.tender/tender_graph.db` inside `<WORK_DIR>/.tender/`.
- Resolve `<PY>` to `uv run --no-project python` when `uv` is on `PATH`, otherwise `python3` (or `python` on Windows). In air-gapped Web Code Interpreters without the full repo, run `python3 charterqs.pyz` or `python3 web/charterqs_web_kernel.py`.
- Respond in the Engineer's native language (wrapping Arabic or mixed Arabic/English output in `<div dir="auto">` with Arabic-leading lines). Ask **one EITL question per turn** using the harness question tool when available or plain `A / B / C` options.

## Steps

Consult `references/contract-redlining-guide.md`:

1. **Assemble `doc_spec.json` After Engineer Confirmation:**
   ```json
   {
     "title": "Commercial & Contractual Qualifications - Hospital Fit-Out Tender",
     "subtitle": "Submitted with Technical & Commercial Offer",
     "author": "CharterQS Commercial Team",
     "primary_hex": "1B365D",
     "direction": "auto",
     "sections": [
       {
         "heading": "1. Executive Summary",
         "paragraphs": ["All rates are strictly based on the cited baseline drawings and specifications."],
         "bullets": ["Validity: 90 calendar days from submission."],
         "table": {
           "headers": ["Clause", "Baseline Term", "Clarification"],
           "rows": [["Sub-Clause 14.2", "0% Advance", "10% Advance against APG"]]
         }
       }
     ],
     "redlines": [
       {
         "clause_ref": "Particular Conditions 8.7 - Delay Damages",
         "original_text": "Delay damages shall be uncapped.",
         "proposed_text": "Delay damages shall not exceed 10% of the Accepted Contract Amount.",
         "rationale": "Standard bankable liability cap."
       }
     ]
   }
   ```

2. **Build & Validate OOXML (`build_and_validate_docx.py`):**
   ```bash
   <PY> "<SKILL_DIR>/scripts/build_and_validate_docx.py" build --spec-json "<WORK_DIR>/.tender/doc_spec.json" --out "<WORK_DIR>/Contract_Qualifications.docx"
   <PY> "<SKILL_DIR>/scripts/build_and_validate_docx.py" validate --docx "<WORK_DIR>/Contract_Qualifications.docx"
   ```

## Gotchas

- Never emit contractual risk waivers without Engineer EITL review. `validate` verifies unique `w:id` tracked-change IDs and well-formed OOXML across all archived XML parts.
