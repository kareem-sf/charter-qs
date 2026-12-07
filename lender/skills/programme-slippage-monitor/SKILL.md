---
name: programme-slippage-monitor
description: "Lender's monitor programme slippage check between two schedule updates: reads previous and current Primavera P6 .xer or MS Project .xml files read-only, or key dates reported in two monthly monitoring reports, and reports each key date's slippage in calendar days, total float erosion and negative float, variance to contractual key dates, renamed or missing key activities, rewritten or removed actual dates, forecasts left before the data date and a data date that did not advance. Use for monthly project monitoring. مراقبة انزلاق التواريخ الرئيسية وتآكل الفائض الكلي بين تحديثين للبرنامج الزمني لصالح الممول."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Programme Slippage Monitor (مراقبة انزلاق البرنامج الزمني)

## Two input modes

1. **Programme files**: `--previous` and `--current` (`.xer` or `.xml`) parsed by the read-only CharterQS schedule
   engine. Each key date has `name`, `activity_code` (Fact), `field` START | FINISH (Fact) and optional
   `contract_date` (Fact). Dates are the actual date, else the file's forecast (P6 remaining dates); never early,
   target or baseline dates. When no key dates are given the engine offers the current update's milestones, each
   cited, and asks.
2. **Reported key dates**: `updates` (exactly two: previous, current), each with `label`, `data_date` and
   `dates: {key date name: Fact}`. Use `statements` when a report gives a date in both its text and a table.

## What the engine detects

- `KEY_DATE_SLIPPED` / `KEY_DATE_RECOVERED` (calendar days), `LATE_AGAINST_CONTRACT_DATE`, `FLOAT_ERODED`,
  `NEGATIVE_FLOAT` (working days in the file's own calendar), `CALENDAR_CHANGED`.
- `KEY_ACTIVITY_MISSING_IN_CURRENT` (asks which activity carries the key date), `KEY_ACTIVITY_NEW_IN_CURRENT`,
  `KEY_ACTIVITY_RENAMED`, `ACTUAL_DATE_REWRITTEN`, `ACTUAL_DATE_REMOVED`, `ACTUAL_AFTER_DATA_DATE`,
  `FORECAST_BEFORE_DATA_DATE`, `DATA_DATE_NOT_ADVANCED`.
- The same date stated differently (report text vs table): DOCUMENT_CONFLICT, asked first.
- Reported mode also takes `updates[].float_days` and the current report's own sentence about the movement
  (`stated_change`, signed calendar days): a sentence that contradicts the two cited dates is asked.
- Dates: every forecast field the file states is read and cited (P6 remaining AND early dates; MSP dates of
  unstarted tasks); agreeing fields are used, differing ones asked as a conflict, only absent ones asked as missing.
- Key activities are matched by code AND by name / WBS path: a missing code matched by exactly one activity with the
  same name and WBS is used and flagged `KEY_ACTIVITY_RECODED`; when the code and the name point to different
  activities, or several share the name, the engine asks with each candidate cited.
- MS Project baselines stored in the current file (`Task/Baseline`) are read: `LATE_AGAINST_BASELINE` per baseline.

## Workflow

1. Files: `scripts/monitor_programme_slippage.py --previous prev.xer --current cur.xer --config-json keydates.json --out Programme_Slippage.xlsx`.
   Reports: `scripts/monitor_programme_slippage.py --config-json reported.json --out Programme_Slippage.xlsx`.
2. Exit 3: ask `ask_now`. Exit 2: a programme file is unreadable. Exit 0: present slippage per key date and the flags.
3. Slippage is a measurement, not a delay analysis: entitlement goes to `claims-router`.
