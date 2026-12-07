---
name: delay-analysis-tia
description: "Time impact analysis on Primavera P6 XER programmes with a calendar-aware critical path engine that first proves it reproduces the early dates, late dates and total float P6 stored in the file. Use when inserting delay fragnets for instructions, late access or late information, and measuring extension of time to a completion milestone individually and cumulatively in calendar and working days, or for a contemporaneous windows analysis across successive programme updates. تحليل أثر التأخير الزمني على برنامج بريمافيرا بإدخال شبكات أحداث التأخير وحساب مدة التمديد المستحقة على المسار الحرج أو تحليل النوافذ الزمنية بين التحديثات المتتالية، مع التحقق من تطابق التواريخ والفائض الكلي مع بريمافيرا."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Delay Analysis: Time Impact Analysis and Windows (تحليل أثر التأخير الزمني)

Schedules Primavera P6 `.xer` programmes with `scripts/qs_cpm_engine.py`: integer working minutes on each activity's own P6 calendar (weekly periods plus dated exceptions), lags on the calendar named in the project's SCHEDOPTIONS, the progress semantics the file states (retained logic, progress override, lag from early start), ALAP and level-of-effort activities, and the project must-finish-by date for late dates when the file says so. The engine applies no setting the file does not state: an absent option, data date or calendar is a question, and a progress mode it does not reproduce (for example progress override or expected finish dates) is refused.

## The Fact Rule

Every value that changes a number is a Fact: `{"value", "source"}` with a document source (`file`, `locator`) or an engineer source (`question`, `answer`, `confirmed_at`). A bare value is refused. A missing Fact stops the run with exit 3 and a `NEEDS_ENGINEER` envelope: first look for the fact in the documents and cite it; only if it is not written there, ask the Engineer `ask_now` (one question, in their language), record the answer and re-run.

## Two-Pass Workflow

1. **Pass 1, Probe.** Run `scripts/run_delay_analysis.py --xer <programme.xer> --probe` (repeat `--xer` for several updates).
   - `p6_reproduction`: every early start, early finish, late start, late finish and total float compared with the value P6 stored. `mismatched_values` should be 0. Values that are the same working instant shown at a different clock time (17:00 versus next day 07:00) are counted separately and are not errors.
   - `data_date` (from `last_recalc_date`), `scheduling_options` (each cited to the SCHEDOPTIONS table), `calendars` (with weekly working minutes; watch for Friday and Saturday weekends), `key_date_candidates` and `lowest_float_activities`. No critical-float threshold is applied in the probe.
   - Calendars: work periods are read whatever order the export writes them in (`s|08:00|f|16:00` or `f|16:00|s|08:00`). A calendar whose text is truncated or has no week is listed with `problems`; if an activity uses it the run stops with one question naming the calendar (`xer_field_values.CALENDAR:<id>:clndr_data`: a fresh export, or the Engineer confirms the native calendar text). Every stop that needs a decision (project selection, data date, blank cells, logic loop, unsupported progress mode, missing key activity) is a `NEEDS_ENGINEER` envelope with an `impact` tag, never a bare message. A calendar date the exceptions state twice (working and non-working) or a field stated twice (a duplicated column or PROJECT row) is a `DOCUMENT_CONFLICT` with every cited statement; the ruling goes in `xer_field_values` (`"CALENDAR:<id>:exception:<YYYY-MM-DD>": "non-working"` or `"08:00-16:00"`, `"PROJECT:<proj_id>:plan_start_date"`).
   - Two or more updates of one project: `--compare-updates --xer <earlier> --xer <later>` lists activities added / deleted / edited, recorded actual dates re-written, removed or back-dated into a period already reported, completions reversed, calendar and logic changes, and whether each file still reproduces its own stored P6 dates. A windows analysis carries the same `programme_changes` per window.
   - Exit 3 when the XER lacks an option the progressed schedule needs (for example `sched_retained_logic`): cite it from the scheduling specification, or ask, and pass it with `--options-json` as `{"sched_retained_logic": {"value": "Y", "source": {...}}}`. A file with several projects needs `--proj-id`.
2. **Agent Brain, contract.** All under `facts` unless noted:
   - `analysis_method`: `TIA_PROSPECTIVE` or `WINDOWS_CONTEMPORANEOUS`, from the contract or the Engineer. The script never chooses.
   - `key_activity_code` (the probe offers `key_date_candidates` as options), `delay_reporting.decimals` and `delay_reporting.rounding_mode`.
   - `critical_float_threshold_hours` only when the programme does not state one: `PROJECT.critical_drtn_hr_cnt` is read and cited from each XER. A contract value that differs is a `DOCUMENT_CONFLICT`; an Engineer value is a ruling, ledgered with the file's own statement.
   - `working_day_hours` only when the key activity's calendar states no hours per day.
   - `unreproduced_programme_acceptance` only when `mismatched_values` is not 0: `ACCEPT_UNREPRODUCED_PROGRAMME` or `REJECT`, an engineer Fact only. It is DECISIVE and asked before anything else (even before the method): the two readings of the file (its stored dates, its logic recomputed) are the cited options.
   - `updates_are_same_project` for windows.
   - TIA only, `fragnets[]` (top level): `event_id`, `description`, a structured `source` (instruction, letter, diary), `event_date` (a Fact), `activities[]` (`code`, `name`, `calendar_id` and `duration_hours` as Facts), `links[]` (`pred`, `succ`, `type` and `lag_hours` as Facts).
   - Each event date is compared with the update's data date: an event dated before it is flagged `EVENT_BEFORE_DATA_DATE` and `update_selection` is asked (`USE_EARLIER_UPDATE`, `PROCEED_ON_THIS_UPDATE`, `STOP`). A fragnet without a logic tie into or out of the programme is flagged (`FRAGNET_HAS_NO_LOGIC`, `FRAGNET_NOT_TIED_OUT`, `FRAGNET_NOT_TIED_IN`) and `logic_ties_confirmed` is asked. Without `event_date` the flag `EVENT_DATE_NOT_STATED` is returned and the run continues.
   - Optional `scheduling_options` Facts when the XER lacks them.
   - Optional `xer_field_values` Facts (`"TASKPRED:<task_pred_id>:lag_hr_cnt"`, `"TASK:<task_code>:status_code"`, ...) only when the probe stops with `XER_FIELD_MISSING`: the engine never fills a blank status, type, duration, relationship type or lag with a P6 default. Ask the Engineer for a complete export first; otherwise record each confirmed cell as an Engineer fact.
3. **Pass 2.** Run `scripts/run_delay_analysis.py --xer <update.xer> [--xer <next update.xer> ...] --contract-json <contract.json> --out-xlsx Delay_Analysis.xlsx`.
   - TIA: each fragnet is run alone (when there are several) and all together. The delay is the move of the key activity's early finish, in calendar days (live Excel formula) and working days of its own calendar, rounded by the reporting Facts.
   - Windows: the updates are ordered by data date. Each window reports the key finish at the opening and closing update, its movement, and the opening critical-path activities that slipped. Causation is `NOT_ASSIGNED`.
   - Non-blocking: a pending question comes with `findings_so_far` (reproduction, the threshold the file states, progress integrity, event and fragnet flags) and, once the key activity and fragnets are known, a `PROVISIONAL_RESULT` in exact working hours and unrounded days. Rounding is PRESENTATION and never hides a delay figure.
   - Without `--contract-json` the run asks the first decisive question (programme acceptance, a calendar date or field the file states twice, then the method) with every flag the programmes establish.
   - Exit 5 with `REJECT`, or when the workbook does not reconcile in LibreOffice.

## Reporting

Present per scenario or window: the key finish, the delay in calendar and working days, the critical fragnet or slipped activities, the citations and the `provenance` ledger (also the `Provenance` sheet). A fragnet absorbed by float is a valid finding of zero delay. Concurrency, pacing and causation remain the Engineer's judgement; pass the accepted delay days to `../delay-quantum/SKILL.md`.
