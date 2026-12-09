---
name: company-branding
description: Configure and apply a construction company's corporate visual identity (company name in Arabic and English, custom brand hex colors, logo, typography, default currency, and confidential header or footer stamp taglines) across generated RFQ workbooks, RFI logs, Dry Cost sheets, and tender deliverables. تطبيق الهوية البصرية للشركة وتوحيد مظهر ملفات وشيتات المناقصة. تضيف اسم الشركة بالعربي والإنجليزي وتنسق الجداول بألوان العلامة التجارية مع ترويسة وتذييل سري.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Antigravity, Claude Code/Cowork/Web, ChatGPT/Codex, Gemini CLI/Web, Cursor, Windsurf, Copilot, and OpenCode (Python 3.11+; Web Sandbox fallback via web/charterqs_web_kernel.py).
metadata:
  author: Kareem Safwat
  version: 0.0.1
  domain: quantity-surveying
  role: contractor
  shared_roles: contractor,consultant,subcontractor,client
---

# Corporate Branding Engine (محرك الهوية البصرية وتنسيق ملفات الشركة)

Applies corporate table header styling (with automatic WCAG luminance contrast), bilingual print headers/footers (`&&`-escaped for Excel), and typography across internal CharterQS workbooks without mutating cover cells, hidden tabs, or financial input/formula color coding.

## Harness Path & Runner Resolution

- Resolve `<SKILL_DIR>` to the directory containing this `SKILL.md` (never assume the current working directory is `<SKILL_DIR>`).
- Resolve `<WORK_DIR>` to the user's active project/tender workspace and keep transient probes, schemas, and `.tender/tender_graph.db` inside `<WORK_DIR>/.tender/`.
- Resolve `<PY>` to `uv run --no-project python` when `uv` is on `PATH`, otherwise `python3` (or `python` on Windows). In air-gapped Web Code Interpreters without the full repo, run `python3 charterqs.pyz` or `python3 web/charterqs_web_kernel.py`.
- Respond in the Engineer's native language (wrapping Arabic or mixed Arabic/English output in `<div dir="auto">` with Arabic-leading lines). Ask **one EITL question per turn** using the harness question tool when available or plain `A / B / C` options.

## Steps

1. **Confirm Corporate Profile JSON (Compare `assets/default-brand-profile.json`):**
   ```json
   {
     "company_name_en": "Al-Futtaim & Partners Contracting",
     "company_name_ar": "شركة الفطيم وشركاه للمقاولات",
     "primary_hex": "1B365D",
     "accent_hex": "0284C7",
     "font_heading": "Calibri",
     "font_body": "Calibri",
     "header_tagline": "Commercial & Tendering Department - Confidential",
     "currency_default": "AED",
     "rtl": false
   }
   ```

2. **Apply Brand Non-Destructively (`apply_contractor_brand.py`):**
   ```bash
   <PY> "<SKILL_DIR>/scripts/apply_contractor_brand.py" --profile "<WORK_DIR>/.tender/brand-profile.json" --xlsx "<WORK_DIR>/Master_Dry_Cost_Workbook.xlsx" --out "<WORK_DIR>/Master_Dry_Cost_Branded.xlsx"
   ```

## Gotchas

- Never run `apply_contractor_brand.py` on a Client-issued BOQ (`Client_BOQ_Final_Priced.xlsx`) where Client formatting must remain untouched; pass `--forbid-client-boq` as an extra guard when batch-styling internal deliverables.
