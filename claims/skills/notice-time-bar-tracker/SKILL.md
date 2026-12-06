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

There is no default notice period in this skill. FIDIC, NEC, JCT, national standard forms and bespoke subcontracts all differ, and many amend the standard periods. Every rule comes from the contract in front of you or from the Engineer.

## The Fact Rule

Every value that changes a number is a Fact: `{"value", "source"}` with a document source (`file`, `locator`) or an engineer source (`question`, `answer`, `confirmed_at`). A bare value is refused. A missing Fact stops the run with exit 3 and a `NEEDS_ENGINEER` envelope: first look for the fact in the documents and cite it; only if it is not written there, ask the Engineer `ask_now` (one question, in their language), record the answer and re-run.

## Workflow

1. Read the conditions (and the particular conditions, which often change the periods). For each notice obligation record a rule with `rule_id` (the clause number) and `trigger` (the event date field the clause counts from, for example `awareness_date`), and these Facts:
   - `period`, `unit` (`CALENDAR_DAYS` or `WORKING_DAYS`), `condition_precedent` (true only when the clause says the claim fails or the employer is discharged) and `applies_to_events` (`ALL` or a list).
   - `day_count`: `TRIGGER_DAY_EXCLUDED` or `TRIGGER_DAY_INCLUDED` (is the trigger day day 1?).
   - `rollover`: `NO_ROLLOVER`, `NEXT_WORKING_DAY` or `PREVIOUS_WORKING_DAY` for a calendar-day deadline that falls on a non-working day (needs a calendar).
   - `calendar` for working days, naming a `calendars` entry whose `weekend_isoweekdays` (Monday = 1) and `holidays` are Facts.
   - Cite the clause's own words in the period Fact's source as `quote`. When the documents state the period more than once (general and particular conditions, an addendum, a form), list every other statement in `period_statements[]` (each `{value, source}`). A period written in words and figures that disagree ("five (10) days") or two statements with different periods stop the run with a `DOCUMENT_CONFLICT` question showing both cited values; only the Engineer's decision (an engineer-sourced `period`) resolves it.
   - Pass 1 aid: `scripts/track_notice_time_bars.py --scan-text <contract.pdf|.txt> [--clause-pattern <regex>]` lists every period written in words and figures, each disagreement (page, clause, excerpt), and clauses that state several periods.
2. Record each event's trigger dates as Facts (site diary, instruction, letter), or `NOT_YET_OCCURRED` when the trigger has not happened. Record every event and rule pair in `submissions[]` with its date Fact, or `NOT_SUBMITTED` confirmed by the Engineer. An absent record is never read as "not sent".
3. Set `as_of_date` as a Fact.
4. Run `scripts/track_notice_time_bars.py --config-json <notices.json> --out Notice_Register.xlsx`.
   - Exit 3 always prints a `NEEDS_ENGINEER` envelope, including for an unknown rule, calendar or event, or a date that cannot be read.
   - Exit 5 means the LibreOffice recalculation of the deadline formulas disagreed with the engine.

## Reading the Register

- `TIME_BARRED`: late or missing notice under a condition precedent clause. Escalate to the Engineer and counsel immediately; do not keep spending on the claim without advice.
- `OVERDUE` / `LATE`: deadline missed under a clause that is not a bar; send now and record the reason.
- `OUTSTANDING`: due in `days_remaining` days. The script's `eitl_next_question` names the most urgent one.
- `TRIGGER_NOT_YET_OCCURRED`: the clause counts from a date that has not happened (for example end of continuing effects).

Deadline formulas use `WORKDAY.INTL` for working days and for rollover, and date addition for calendar days, with the stated day count. The register shows the day count and rollover of each row, and a `Provenance` sheet lists every Fact.
