#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""Fact-gated schedule-quality audit (e.g. DCMA 14-Point) of a Primavera `.xer` or MS Project `.xml` tender schedule.

Strict EITL rule: the engine reads only what the schedule file states. Which standard applies, every threshold
(high float / high duration in working days, every percentage or count limit), every definition (hard constraint
types, zero-duration tasks, open start / finish exemption) and every calendar day length the file does not state are
Facts in `--config-json`, each cited from the standard / company procedure or confirmed by the Engineer:

    {"assessment_standard": {"value": "...", "source": {"type": "document", "file": "...", "locator": "..."}},
     "definitions": {"hard_constraint_types": {"value": ["CS_MSO", ...], "source": {...}}, ...},
     "thresholds": {"high_float_working_days": {"value": "...", "source": {...}}, ...},
     "calendar_hours_per_day": {"<clndr_id>": {"value": "...", "source": {...}}}}

A missing Fact (or no `--config-json` at all) exits 3 with a NEEDS_ENGINEER envelope whose `ask_now` is the single next
question and whose `findings_so_far` lists every flag the file already establishes (integrity, out-of-sequence
progress, actuals after the data date, dates stated twice, contradictory calendar exceptions).
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_eitl import NeedsEngineer, emit_needs_engineer  # noqa: E402
from qs_schedule_engine import (  # noqa: E402
    assess_schedule_quality,
    compare_schedule_updates,
    parse_schedule_file,
    progress_integrity_warnings,
    schedule_findings,
)


def main() -> None:
    parser = argparse.ArgumentParser(description="Fact-gated schedule quality audit (XER / MSPDI).")
    parser.add_argument("--schedule", required=True, help="Path to the .xer or MSPDI .xml schedule")
    parser.add_argument("--config-json", help="Facts: standard, definitions, thresholds, calendar day lengths")
    parser.add_argument("--compare-with", help="Pass 1: an EARLIER programme of the same project; prints what changed "
                        "(activities, recorded actuals, calendars, logic) and the later file's self-consistency")
    parser.add_argument("--language", help="Engineer's language for the question envelope (ar | en)")
    parser.add_argument("--out", help="Optional path for the JSON result")
    args = parser.parse_args()

    sched = Path(args.schedule)
    if not sched.exists():
        print(f"[FAIL] Schedule not found: {sched}", file=sys.stderr)
        sys.exit(2)
    if args.compare_with:
        try:
            print(json.dumps(compare_schedule_updates(Path(args.compare_with), sched), ensure_ascii=False, indent=2))
        except ValueError as exc:
            print(f"[FAIL] {exc}", file=sys.stderr)
            sys.exit(2)
        return
    # No config is not a bare stop: every fact the standard needs is missing, so the engine asks for them in one
    # NEEDS_ENGINEER envelope (ask_now first) and returns every flag the file already establishes with it.
    cfg = json.loads(Path(args.config_json).read_text(encoding="utf-8-sig")) if args.config_json else {}
    try:
        parsed = parse_schedule_file(sched)
    except ValueError as exc:
        print(f"[FAIL] {exc}", file=sys.stderr)
        sys.exit(2)
    try:
        result = assess_schedule_quality(parsed, cfg)
    except NeedsEngineer as err:
        prov = getattr(err, "provisional", None)
        findings = schedule_findings(parsed) + ([{"flag": "PROVISIONAL_RESULT", "result": prov}] if prov else [])
        emit_needs_engineer(err, language=args.language or cfg.get("language"), findings=findings)
    result["file_metrics"] = parsed["dcma_14_health"]
    result["integrity_warnings"] = parsed.get("integrity_warnings", [])
    result["stored_dates_contradict_logic"] = parsed.get("stored_dates_contradict_logic", [])
    result["summary_task_links"] = parsed.get("summary_task_links", [])
    result["progress_integrity"] = progress_integrity_warnings(parsed)
    result["calendar_conversion_conflicts"] = [{k: v for k, v in c.items() if not k.startswith("_")}
                                               for c in parsed.get("calendars", []) + parsed.get("work_calendars", [])
                                               if c.get("conversion_conflicts")]
    out_txt = json.dumps(result, ensure_ascii=False, indent=2)
    if args.out:
        Path(args.out).write_text(out_txt, encoding="utf-8")
    print(out_txt)


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
