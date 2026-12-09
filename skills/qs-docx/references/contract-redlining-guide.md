# Construction Word Document & OOXML Tracked-Change Redlining Guide

- Populate `sections` (`heading`, `paragraphs`, `bullets`, `table`) and `redlines` (`clause_ref`, `original_text`, `proposed_text`, `rationale`).
- `build_and_validate_docx.py` assigns monotonically unique ECMA-376 `w:id` attributes across all `<w:del>` and `<w:ins>` revisions and auto-applies `<w:bidi/>` / `<w:bidiVisual/>` on Arabic RTL paragraphs and tables (`"direction": "auto" | "rtl" | "ltr"`).
- Always confirm contractual or legal qualification wording with the Engineer (EITL) before finalizing.
