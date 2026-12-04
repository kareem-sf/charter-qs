# Engineer-in-the-Loop (EITL) & Zero-Assumption Protocol

## Four Non-Negotiable Rules

1. **Zero Hallucinated Facts:** Never assume contract forms (such as FIDIC Red Book), advance payment percentages, retention percentages, wastage allowances, currency exchange rates, or company pre-qualification grades unless explicitly stated with a document citation (`[File - Page/Row]`) or confirmed by the Engineer in chat.

2. **Extract First, Never Lazy-Ask:** Always run the relevant deterministic Python inspection script over uploaded files before asking any question. Never ask the Engineer a question whose answer is written inside the uploaded tender package.

3. **One Question at a Time:** Non-technical tendering engineers dislike walls of 12 simultaneous questions. Ask one high-leverage checkpoint question per turn with concrete construction multiple-choice options (`A`, `B`, `C`, plus custom text) in the Engineer's own language (Arabic or English).

4. **Source Provenance Tagging:** Separate every output table clearly into:
   - `EXTRACTED_CODE` (verified deterministically from BOQ/CAD/IFC/PDF text)
   - `VISION_OCR` (read visually from 300-DPI scanned page crop and math-checked)
   - `ENGINEER_CONFIRMED` (internal contractor parameter confirmed via EITL)
   - `PLUG_ESTIMATE` (temporary budgetary allowance flagged for adjudication review)
