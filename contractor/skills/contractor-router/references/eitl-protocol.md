# Engineer-in-the-Loop (EITL) & Zero-Assumption Protocol

## Four Non-Negotiable Rules

1. **Zero Hallucinated Facts:** Never assume contract forms (such as FIDIC Red Book), advance payment percentages, retention percentages, wastage allowances, currency exchange rates, or company pre-qualification grades unless explicitly stated with a document citation (`[File - Page/Row]`) or confirmed by the Engineer in chat.

2. **Extract First, Never Lazy-Ask:** Always run the relevant deterministic Python inspection script over uploaded files before asking any question. Never ask the Engineer a question whose answer is written inside the uploaded tender package.

3. **One Question at a Time:** Non-technical tendering engineers dislike walls of 12 simultaneous questions. Ask one high-leverage checkpoint question per turn with concrete construction multiple-choice options (`A`, `B`, `C`, plus custom text) in the Engineer's own language (Arabic or English).

4. **Source Provenance Tagging:** Separate every output table clearly into:
   - `EXTRACTED_CODE` (verified deterministically from BOQ/CAD/IFC/PDF text)
   - `VISION_OCR` (read visually from 300-DPI scanned page crop and math-checked)
   - `ENGINEER_CONFIRMED` (internal contractor parameter confirmed via EITL)
   - `PLUG_ESTIMATE` (temporary budgetary allowance; the figure itself must still be an Engineer-confirmed Fact, never a typical value)

## Fact Form and the Exit-3 Stop

Every value that can change a number or a decision goes into a script's config as a Fact, never as a bare number:

```json
{"value": "5", "source": {"type": "document", "file": "Tender_Conditions.pdf", "locator": "p.14 cl.4.2"}}
{"value": "5", "source": {"type": "engineer", "question": "...", "answer": "...", "confirmed_at": "2026-12-06T09:00:00Z"}}
```

There are no defaults, fallbacks, "typical" values or best-guess picks. When a Fact is missing or a match is ambiguous,
the script exits with code 3 and prints `status: NEEDS_ENGINEER` with one `ask_now` question (plus the full
`missing` list and any cited `candidates`). Ask exactly that one question in the Engineer's language, record the answer
as an engineer-sourced Fact, and re-run. A threshold that decides whether a flag is raised (DCMA limits, QTO tolerance,
Go/No-Go cut-offs) is a Fact as well.

