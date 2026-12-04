---
name: pptx
description: "Executive Tender Adjudication and Bid Review PowerPoint presentation engine (.pptx) for Main Contractors. Generates clean, non-overflowing widescreen 16:9 management slide decks and leadership briefings summarizing scope, Go/No-Go scores, Pareto 80/20 cost drivers, and commercial risks for bid review committee meetings. محرك إعداد عروض باوربوينت تنفيذية وشرائح اجتماعات مراجعة العطاء أمام لجنة التسعير والإدارة العليا، لتلخيص نطاق المناقصة والتكاليف والمخاطر التجارية بوضوح."
license: PolyForm-Noncommercial-1.0.0
compatibility: Python 3.11+ with python-pptx.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Executive Tender Adjudication Deck Engine (محرك عروض باوربوينت لاجتماع لجنة التسعير)

Builds crisp, management-ready `16:9` PowerPoint presentations for pre-submission Tender Adjudication and Go/No-Go committee reviews, with automatic text-density overflow checks.

## When to Use

- Preparing a Tender Adjudication / Bid Settlement presentation for executive management prior to tender submission.
- Summarizing Project Scope, Go/No-Go Matrix, Key Contractual Risks, Subcontractor Package Coverage, and Pareto 80/20 Dry Cost drivers into slides.
- Creating `.pptx` slide decks in environments without a built-in presentation skill.

## Steps

1. **Structure Executive Slide Spec (`<= 6` concise bullets per slide):**
   Keep slide bullets scannable with exact cited figures (`Dry Cost`, `Bid Bond %`, `LD Cap`, `Top Risks`).

2. **Generate Deck & Check Overflow Warnings:**

   ```bash
   uv run --no-project scripts/build_adjudication_pptx.py --spec-json "<deck_spec.json>" --out "Tender_Adjudication_Deck.pptx"
   ```

   If `overflow_warnings` is non-empty in the JSON output, split dense slides into two slides and regenerate.

## Gotchas

- Never expose confidential internal margin/markup slides inside client-facing technical presentation files; confirm audience (`Internal Management` vs. `Client Technical Presentation`) with the Engineer first.
