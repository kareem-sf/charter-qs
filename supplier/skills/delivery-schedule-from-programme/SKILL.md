---
name: delivery-schedule-from-programme
description: "Supplier delivery planning from the project programme: reads a Primavera P6 .xer or MS Project .xml programme read-only and works back from the forecast start or finish of the activity that needs each material to the required-on-site date and the latest order date, using cited site buffer, transit, manufacturing lead time and submittal approval periods; flags orders already late against the data date. Use when a supplier or procurement team plans long-lead orders. تخطيط مواعيد توريد المواد من البرنامج الزمني بحساب تاريخ الوصول المطلوب للموقع وآخر موعد لإصدار أمر الشراء."
license: PolyForm-Noncommercial-1.0.0
compatibility: Works across Claude, ChatGPT, Gemini, Codex, Cursor, and Antigravity.
metadata:
  author: Kareem Safwat
  version: "0.0.1"
  domain: quantity-surveying
---

# Delivery Schedule from Programme (مواعيد التوريد من البرنامج الزمني)

`required on site = need date - site buffer` and `latest order = required on site - transit - lead time - approval`.

## The Fact Rule

- Which activity needs each material is a Fact. When it is missing the engine lists programme activities whose names
  share a word with the material, each cited to its `TASK` row, as options; it never picks one.
- START or FINISH need point, buffer, transit, lead time and approval periods are Facts from the quotation, the RFQ,
  the specification's submittal clause, or the Engineer. Weeks convert by 7; a period in working days names a cited
  working calendar (`calendars.<name>`: working weekdays, holidays with the period the list covers, counting rule) and
  is worked back step by step with live `WORKDAY.INTL` formulas; a count past the holiday list is asked.
- The need date is read from every forecast field the file states (P6 remaining and early dates), cited; differing
  fields are asked as a conflict.
- Non-blocking: a pending period leaves the later dates blank in `<out>_PROVISIONAL.xlsx`; the steps already known
  (required on site, leave supplier by ...) are returned with the question.
- The need date is the programme's own forecast date (P6 remaining dates, MS Project dates of unstarted tasks). When
  the file does not state it the engine asks for a rescheduled export or a confirmed date; early, target and baseline
  dates are never substituted. An activity with an actual start is flagged `ACTIVITY_ALREADY_PAST_NEED_POINT`.

## Workflow

1. Write the contract: `{"materials": [{"item", "activity_code", "need", "site_buffer_days", "transit_days",
   "lead_time": {"value", "unit", "calendar"}, "approval_days"}], "calendars": {...}}`, every value a Fact.
2. Run `scripts/plan_deliveries_from_programme.py --schedule <programme.xer|.xml> --config-json <deliveries.json> --out Delivery_Schedule.xlsx`.
3. Exit 3: ask `ask_now`. Exit 2: the programme file is unreadable. Exit 0: present `deliveries` and the
   `ORDER_DATE_ALREADY_PASSED` flags with the activity's total float from the file.
