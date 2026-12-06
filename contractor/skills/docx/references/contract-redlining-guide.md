# Construction Word Document & Contract Redlining Guide

- Use `build_and_validate_docx.py build --spec-json <spec.json> --out <output.docx>` to produce formatted Word deliverables (Tender Briefs, Commercial Cover Letters, Particular Condition Qualifications).
- When proposing contract amendments, populate `redlines` entries (`clause_ref`, `original_text`, `proposed_text`) so genuine OOXML `<w:del>` and `<w:ins>` tracked changes are generated for legal/commercial review. Set `author` to the company name the Engineer gives; revision ids are numbered uniquely.
- Always run `build_and_validate_docx.py validate --docx <output.docx>` before presenting the file.
