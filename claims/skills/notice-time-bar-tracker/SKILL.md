---
name: notice-time-bar-tracker
description: "Contractual notice deadline and time-bar register for construction claims. Use when a delay or cost event happens and you must know by when the notice of claim, the detailed particulars, interim claims and the final claim are due, whether a notice already sent was late, and which claims are time-barred under a condition precedent clause, in calendar or working days with cited periods. سجل مواعيد الإخطارات التعاقدية والمهل المسقطة للمطالبات يحدد آخر موعد لإخطار المطالبة والتفاصيل والمطالبة النهائية ويكشف المطالبات الساقطة بفوات الميعاد."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Notice & Time-Bar Tracker (سجل الإخطارات والمهل التعاقدية)

There is no default notice period in this skill. FIDIC, NEC, JCT, national standard forms and bespoke subcontracts all differ, and many amend the standard periods. Every rule comes from the contract in front of you.

## Workflow

1. Read the conditions (and the particular conditions, which often change the periods). For each notice obligation record:
   - `rule_id` (the clause number), `description`, `trigger` (the event date field the clause counts from, for example `awareness_date` or `end_of_effects_date`), `period`, `unit` (`CALENDAR_DAYS` or `WORKING_DAYS`), `condition_precedent` (true only when the clause says the claim fails or the employer is discharged), `consequence`, `citation`.
   - For working days, a cited `calendars` entry with `weekend_isoweekdays` (Monday = 1) and `holidays`.
   - Optional `applies_to_events` to limit a rule to some events.
2. Record each event with its trigger dates and a citation (site diary, instruction, letter), and each notice already sent in `submissions[]` with its date and letter reference.
3. Set `as_of_date` (today, confirmed by the Engineer).
4. Run `scripts/track_notice_time_bars.py --config-json <notices.json> --out Notice_Register.xlsx`.
   - Exit 3 names the uncited period, missing unit, unknown rule or bad date.
   - Exit 5 means the LibreOffice recalculation of the deadline formulas disagreed with the engine.

## Reading the Register

- `TIME_BARRED`: late or missing notice under a condition precedent clause. Escalate to the Engineer and counsel immediately; do not keep spending on the claim without advice.
- `OVERDUE` / `LATE`: deadline missed under a clause that is not a bar; send now and record the reason.
- `OUTSTANDING`: due in `days_remaining` days. The script's `eitl_next_question` names the most urgent one.
- `TRIGGER_NOT_YET_OCCURRED`: the clause counts from a date that has not happened (for example end of continuing effects).

Deadlines follow the Excel `WORKDAY.INTL` convention for working days and simple date addition for calendar days ("not later than N days after" the trigger). If the clause counts differently (for example excluding the trigger day differently, or "within N days of receipt"), state the trigger date accordingly and cite it.
