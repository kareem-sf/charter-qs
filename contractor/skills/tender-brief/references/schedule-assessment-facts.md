# Schedule Assessment Facts (`audit_schedule_health.py`)

The schedule engine measures only what the file states. Everything that turns a measurement into a pass or fail is
a Fact. First ask the Engineer which assessment standard applies (for example a published schedule assessment
guide, a client's planning specification in the tender documents, or a company procedure). Then cite **that**
document for each value below (`{"type": "document", "file": "<standard>", "locator": "<page / table / clause>"}`).
If the document does not state a value, ask the Engineer for it. This file deliberately contains no values.

| Fact key | Kind | Meaning |
| :-- | :-- | :-- |
| `assessment_standard` | text | Standard name, edition and clause |
| `definitions.hard_constraint_types` | list | Constraint tokens counted as hard (the probe lists the types present) |
| `definitions.zero_duration_task_is_milestone` | bool | Whether zero-duration tasks leave the float / duration checks |
| `definitions.exempt_one_open_start_and_one_open_finish` | bool | Whether the project start / finish are exempt from missing logic |
| `definitions.start_activity` / `definitions.finish_activity` | choice | Asked only when the file has several open-start / open-finish candidates |
| `thresholds.high_float_working_days` | number | Float above this many working days is high float |
| `thresholds.high_duration_working_days` | number | Original duration above this many working days is high duration |
| `thresholds.missing_logic_max_pct` | percent | Limit for missing logic |
| `thresholds.leads_max_count` | integer | Limit for leads (negative lags) |
| `thresholds.lags_max_pct` | percent | Limit for positive lags |
| `thresholds.fs_relationships_min_pct` | percent | Minimum share of FS relationships |
| `thresholds.hard_constraints_max_pct` | percent | Limit for hard constraints |
| `thresholds.high_float_max_pct` | percent | Limit for high-float activities |
| `thresholds.negative_float_max_count` | integer | Limit for negative float |
| `thresholds.high_duration_max_pct` | percent | Limit for high-duration activities |
| `thresholds.invalid_dates_max_count` | integer | Limit for invalid dates |
| `thresholds.missing_resources_max_pct` | percent | Limit for activities without resources |
| `calendar_hours_per_day.<clndr_id>` | number | Only for calendars whose day length the file does not state |

Working-day thresholds are converted with each activity's own calendar day length; percentages are compared exactly.
Loops, dangling links, a truncated file, stored dates that contradict zero-lag logic, or an unmeasurable check make
the result `NOT_ASSESSABLE`: report the cause and request a rescheduled, complete export.
