---
name: qs-pptx
description: Executive Tender Adjudication and Bid Review PowerPoint presentation engine (.pptx) for Main Contractors. Generates clean, non-overflowing widescreen 16:9 management slide decks and leadership briefings summarizing scope, Go/No-Go scores, Pareto 80/20 cost drivers, and commercial risks for bid review committee meetings. محرك إعداد عروض باوربوينت تنفيذية وشرائح اجتماعات مراجعة العطاء أمام لجنة التسعير والإدارة العليا، لتلخيص نطاق المناقصة والتكاليف والمخاطر التجارية بوضوح.
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Antigravity, Claude Code/Cowork/Web, ChatGPT/Codex, Gemini CLI/Web, Cursor, Windsurf, Copilot, and OpenCode (Python 3.11+; Web Sandbox fallback via web/charterqs_web_kernel.py).
metadata:
  author: Kareem Safwat
  version: 0.0.1
  domain: quantity-surveying
  role: contractor
  shared_roles: contractor,consultant,subcontractor,client
---

# Executive Tender Adjudication Deck Engine (محرك عروض باوربوينت لاجتماع لجنة التسعير)

Builds widescreen `16:9` executive `.pptx` presentations for Bid Review Committees and Board Award reviews with KPI metric cards, structured tables, Arabic RTL alignment, and automatic overflow continuation slides.

## Harness Path & Runner Resolution

- Resolve `<SKILL_DIR>` to the directory containing this `SKILL.md` (never assume the current working directory is `<SKILL_DIR>`).
- Resolve `<WORK_DIR>` to the user's active project/tender workspace and keep transient probes, schemas, and `.tender/tender_graph.db` inside `<WORK_DIR>/.tender/`.
- Resolve `<PY>` to `uv run --no-project python` when `uv` is on `PATH`, otherwise `python3` (or `python` on Windows). In air-gapped Web Code Interpreters without the full repo, run `python3 charterqs.pyz` or `python3 web/charterqs_web_kernel.py`.
- Respond in the Engineer's native language (wrapping Arabic or mixed Arabic/English output in `<div dir="auto">` with Arabic-leading lines). Ask **one EITL question per turn** using the harness question tool when available or plain `A / B / C` options.

## Steps

1. **Confirm Audience (`Internal Adjudication` vs `Client Technical Presentation`) & Assemble `deck_spec.json`:**
   ```json
   {
     "project_title": "Riyadh Medical Clinic Fit-Out - Bid Adjudication",
     "subtitle": "Executive Settlement & Risk Review (CONFIDENTIAL)",
     "primary_hex": "1B365D",
     "accent_hex": "B45309",
     "rtl": false,
     "slides": [
       {
         "title": "Commercial Settlement Snapshot",
         "metrics": [
           { "label": "Direct Dry Cost", "value": "SAR 14,250,000" },
           { "label": "Proposed Tender Sum", "value": "SAR 17,480,000" },
           { "label": "Go/No-Go Verdict", "value": "CONDITIONAL GO (89/100)" }
         ],
         "bullets": [
           "82% of Dry Cost backed by leveled binding subcontractor quotes.",
           "Peak negative cash deficit occurs in Month 5 (60-day payment cycle)."
         ]
       },
       {
         "title": "Top Pareto Cost & Risk Drivers",
         "table": {
           "headers": ["Package", "Share of Dry Cost", "Selected Strategy"],
           "rows": [
             ["WP-23 HVAC Chilled Water", "34.2%", "Back-to-back Subcontract"],
             ["WP-09 Acoustic Ceilings", "18.5%", "Split Material + In-House Crew"]
           ]
         }
       }
     ]
   }
   ```

2. **Build Presentation (`build_adjudication_pptx.py`):**
   ```bash
   <PY> "<SKILL_DIR>/scripts/build_adjudication_pptx.py" --spec-json "<WORK_DIR>/.tender/deck_spec.json" --out "<WORK_DIR>/Tender_Adjudication_Deck.pptx"
   ```

## Gotchas

- Never place internal OH&P margins, contingency reserves, or variation strategies inside a client-facing presentation deck.
