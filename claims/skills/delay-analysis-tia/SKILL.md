---
name: delay-analysis-tia
description: "Time impact analysis on Primavera P6 XER programmes with a calendar-aware critical path engine that first proves it reproduces the early dates, late dates and total float P6 stored in the file. Use when inserting delay fragnets for instructions, late access or late information, and measuring extension of time to a completion milestone individually and cumulatively in calendar and working days. تحليل أثر التأخير الزمني على برنامج بريمافيرا بإدخال شبكات أحداث التأخير وحساب مدة التمديد المستحقة على المسار الحرج مع التحقق من تطابق التواريخ والفائض الكلي مع بريمافيرا."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Delay Analysis: Time Impact Analysis (تحليل أثر التأخير الزمني)

Schedules the programme with `scripts/qs_cpm_engine.py`: integer working minutes on each activity's own P6 calendar (weekly periods plus dated exceptions), lags on the calendar named in the project's SCHEDOPTIONS, retained logic for in-progress work, level-of-effort activities spanned after the pass, and the project must-finish-by date for late dates when the file says so.

## Two-Pass Workflow

1. **Pass 1, Probe.** Run `scripts/run_delay_analysis.py --xer <programme.xer> --probe`.
   - `p6_reproduction`: every early start, early finish, late start, late finish and total float compared with the value P6 stored. `mismatched_values` must be 0. Values that are the same working instant shown at a different clock time (17:00 versus next day 07:00) are counted separately and are not errors.
   - `scheduling_options`, `calendars` (with weekly working minutes; watch for Friday and Saturday weekends), `key_date_candidates` and `longest_path_zero_float`.
   - If the XER has no SCHEDOPTIONS table the engine stops. State the options from the scheduling specification with `--options-json`, or ask the Engineer one A/B/C question.
2. **Agent Brain, `TiaContract`.**
   - `key_activity_code`: the completion or sectional completion activity the Engineer confirms.
   - `fragnets[]`: `event_id`, `description`, `citation` (instruction, letter, diary), `activities[]` (`code`, `name`, `calendar_id` from the probe, `duration_hours`), `links[]` (`pred`, `succ`, `type` FS/SS/FF/SF, `lag_hours`, 0 when none).
   - Optional `scheduling_options` when the XER lacks them.
3. **Pass 2, Impact.** Run `scripts/run_delay_analysis.py --xer <programme.xer> --contract-json <tia.json> --out-xlsx TIA_Report.xlsx`.
   - Each fragnet is run alone (when there are several) and all together. The delay is the move of the key activity's early finish, in calendar days (live Excel formula) and working days of its own calendar.
   - Exit 5 with `UNIMPACTED_BASELINE_NOT_REPRODUCED` means the engine cannot reproduce this programme (for example heavily progressed schedules with out-of-sequence work). Do not present a TIA from it; ask the returned EITL question.
   - Exit 3 names a missing or unknown input (uncited fragnet, unknown activity code, unknown calendar).

## Reporting

Present per scenario: impacted key finish, delay in calendar and working days, which fragnet activities became critical, and the citations. A fragnet absorbed by float is a valid finding of zero delay. Concurrency, pacing and causation remain the Engineer's judgement; pass the accepted delay days to `../delay-quantum/SKILL.md`.
