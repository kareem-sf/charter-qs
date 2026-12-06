#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""CharterQS fact helpers shared by the Supplier and Lender role packs (canonical copy; vendored by sync_skills.py).

Everything here enforces the strict EITL rule on top of `qs_eitl.FactBook`:

- `cited()` reads one Fact from a sub-object. Besides the normal `{"value", "source"}` form it accepts every value the
  documents state for the same fact: `{"stated": [{"value", "source"}, ...]}`. When the cited statements agree the fact
  is used and every source is kept in the provenance ledger; when they disagree the engine does not choose: the fact is
  recorded as missing with each cited value as an option, so `ask_now` is a DOCUMENT_CONFLICT question. An Engineer
  answer (`{"value", "source": {"type": "engineer", ...}, "stated": [...]}`) resolves the conflict and is recorded.
- `printed_check()` compares a figure the engine computed with the same figure printed in a document. A difference is
  never silently accepted: it becomes a DOCUMENT_CONFLICT question with both values (printed, and what the cited inputs
  give) unless the Engineer has already recorded which governs in `printed_resolution`.
- Workbook helpers style every sheet header with the role colour from brand/tokens/tokens.json (presentation only).
"""

from __future__ import annotations

from datetime import date
from decimal import Decimal, InvalidOperation
from typing import Any, Iterable

from openpyxl.styles import Font, PatternFill

from qs_eitl import FactBook, Question, _source_problem  # noqa: F401  (re-exported for the engines)
from qs_excel_engine import auto_fit_columns

# brand/tokens/tokens.json -> role.<name>.light.fg (text-safe on white); header text is white for contrast.
ROLE_FG = {"supplier": "5F6A00", "lender": "2E3FB5"}
FONT_HEAD = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
FONT_IN = Font(name="Calibri", size=10, color="0000FF")
FILL_IN = PatternFill("solid", fgColor="FFFDF0")
FILL_FLAG = PatternFill("solid", fgColor="FDE8E8")


class GateError(ValueError):
    """A structural problem in the contract JSON (not a missing fact): exit 3 with the message."""


def gate(cond: bool, msg: str) -> None:
    if not cond:
        raise GateError(f"[ZERO_ASSUMPTION_GATE] {msg}")


def dec(v: Any) -> Decimal | None:
    if v is None or isinstance(v, bool):
        return None
    try:
        d = Decimal(str(v).replace(",", "").strip())
    except (InvalidOperation, ValueError):
        return None
    return d if d.is_finite() else None


def src_text(src: Any) -> str:
    if not isinstance(src, dict):
        return str(src)
    if src.get("type") == "document":
        return f"[{src.get('file')} - {src.get('locator')}]"
    return f"[Engineer: {src.get('question')} -> {src.get('answer')}]"


def _norm(v: Any) -> str:
    d = dec(v)
    return str(d.normalize()) if d is not None else str(v).strip()


def cited(fb: FactBook, obj: Any, key: str, field: str, en: str, ar: str, *, why: str = "the result depends on it",
          kind: str = "decimal", impact: str | None = None, choices: Iterable[str] | None = None,
          minimum: Decimal | None = None, maximum: Decimal | None = None,
          candidates: Iterable[dict[str, Any]] | None = None) -> Any:
    """Read `obj[key]` as a Fact into `fb` (see module docstring for the `stated` conflict form)."""
    raw = obj.get(key) if isinstance(obj, dict) else None
    q = Question(field, why, en, ar)
    if impact is not None:
        q.impact = impact
    extra: list[dict[str, Any]] = []
    if isinstance(raw, dict) and "stated" in raw:
        stated = [s for s in (raw.get("stated") or []) if isinstance(s, dict) and "value" in s
                  and _source_problem(s.get("source")) is None]
        eng = isinstance(raw.get("source"), dict) and raw["source"].get("type") == "engineer" and "value" in raw
        distinct = {_norm(s["value"]) for s in stated}
        if eng:
            raw = {"value": raw["value"], "source": raw["source"]}
            extra = [{"field": f"{field} (document statement, resolved by the Engineer)", "value": str(s["value"]),
                      "source": s["source"]} for s in stated]
        elif len(distinct) == 1:
            raw, extra = {"value": stated[0]["value"], "source": stated[0]["source"]}, [
                {"field": f"{field} (corroborating statement)", "value": str(s["value"]), "source": s["source"]}
                for s in stated[1:]]
        elif len(distinct) >= 2:
            q.options = [{"value": s["value"], "source": s["source"]} for s in stated]
            q.en = (f"The documents state different values for '{field}': "
                    + "; ".join(f"{s['value']} {src_text(s['source'])}" for s in stated) + ". Which one governs? " + en)
            q.ar = ("تذكر المستندات قيمًا مختلفة للبند '" + field + "': "
                    + "؛ ".join(f"{s['value']} {src_text(s['source'])}" for s in stated) + ". أيها المعتمد؟ " + ar)
            fb.missing.append({"field": field, "reason": f"'{field}' is stated differently by the documents (DOCUMENT_CONFLICT)",
                               "question": q.as_dict()})
            return None
        else:
            raw = None
    sub = FactBook({"fact": raw} if raw is not None else {})  # keys may contain dots: never path-split them
    v = sub.get("fact", q, kind=kind, choices=choices, minimum=minimum, maximum=maximum, candidates=candidates)
    for u in sub.used:
        u["field"] = field
    fb.used.extend(sub.used)
    fb.used.extend(extra)
    fb.missing.extend(sub.missing)
    return v


def fact_source(obj: Any, key: str) -> Any:
    raw = obj.get(key) if isinstance(obj, dict) else None
    if isinstance(raw, dict):
        if isinstance(raw.get("source"), dict):
            return raw["source"]
        st = raw.get("stated") or []
        if st and isinstance(st[0], dict):
            return st[0].get("source")
    return None


def is_provisional(obj: Any, key: str) -> bool:
    raw = obj.get(key) if isinstance(obj, dict) else None
    return bool(isinstance(raw, dict) and raw.get("provisional") is True)


def parse_date(v: Any, where: str) -> date:
    try:
        return date.fromisoformat(str(v).strip()[:10])
    except ValueError:
        raise GateError(f"[ZERO_ASSUMPTION_GATE] {where} must be an ISO date YYYY-MM-DD, got {v!r}.") from None


def printed_decimals(v: Any) -> int:
    s = str(v).replace(",", "").strip()
    return len(s.split(".", 1)[1]) if "." in s else 0


def printed_check(fb: FactBook, cfg: dict[str, Any], key: str, label: str, computed: Decimal,
                  printed: dict[str, Any] | None, findings: list[dict[str, Any]], *, inputs_note: str,
                  impact: str = "DECISIVE") -> None:
    """Compare `computed` with a printed figure `{"value", "source"}` at the printed figure's own precision.

    A difference is a DOCUMENT_CONFLICT: the document prints one value and its own cited inputs give another. Unless the
    Engineer already recorded `printed_resolution.<key>` = INPUTS (the engine figure stands, the printed one is an error)
    or PRINTED (an input is wrong and must be corrected before re-running), the engine stops and asks.
    """
    if not isinstance(printed, dict) or "value" not in printed:
        return
    pv = dec(printed.get("value"))
    gate(pv is not None, f"printed figure '{key}' is not a number ({printed.get('value')!r}).")
    dp = printed_decimals(printed.get("value"))
    # consistent with the printed figure when within half a unit of its last printed decimal (display rounding)
    if abs(computed - pv) <= Decimal(1).scaleb(-dp) / 2:
        findings.append({"check": key, "label": label, "status": "MATCHES_PRINTED", "printed": str(pv),
                         "computed": str(computed), "source": printed.get("source")})
        return
    res = cited(fb, cfg.get("printed_resolution") or {}, key, f"printed_resolution.{key}",
                f"{label}: the document prints {pv} {src_text(printed.get('source'))} but its cited inputs give "
                f"{computed} ({inputs_note}). Which governs? INPUTS (the printed figure is an error) or PRINTED "
                f"(one of the inputs is wrong: name it and correct it).",
                f"{label}: يطبع المستند {pv} بينما تعطي مدخلاته الموثقة {computed}. أيهما المعتمد؟ INPUTS أم PRINTED؟",
                kind="enum", choices=["INPUTS", "PRINTED"], impact=impact,
                why="a printed figure contradicts the figure its own cited inputs give",
                candidates=[{"value": "PRINTED", "source": printed.get("source")},
                            {"value": "INPUTS", "source": {"type": "document", "file": "cited inputs",
                                                           "locator": inputs_note}}])
    findings.append({"check": key, "label": label, "status": "PRINTED_FIGURE_MISMATCH", "printed": str(pv),
                     "computed": str(computed), "difference": str(computed - pv), "source": printed.get("source"),
                     "resolution": res})
    gate(res != "PRINTED", f"{label}: the Engineer says the printed figure {pv} governs, so one of the cited inputs is "
                           "wrong. Correct that input (with its citation) and re-run.")


def style_header(ws: Any, ncols: int, role: str, row: int = 1) -> None:
    fill = PatternFill("solid", fgColor=ROLE_FG[role])
    for c in range(1, ncols + 1):
        ws.cell(row, c).font = FONT_HEAD
        ws.cell(row, c).fill = fill


def mark_input(cell: Any) -> None:
    cell.font = FONT_IN
    cell.fill = FILL_IN


def write_provenance(wb: Any, ledger: list[dict[str, Any]], role: str) -> None:
    pv = wb.create_sheet("Provenance")
    pv.append(["Fact", "Value", "Source"])
    style_header(pv, 3, role)
    for e in ledger:
        pv.append([e["field"], e["value"], src_text(e["source"])])
    auto_fit_columns(pv)


def write_flags(wb: Any, flags: list[dict[str, Any]], role: str) -> None:
    ws = wb.create_sheet("Flags")
    ws.append(["Flag", "Subject", "Detail", "Citation"])
    style_header(ws, 4, role)
    for f in flags:
        ws.append([f.get("flag"), f.get("subject", ""), f.get("detail", ""), src_text(f.get("source")) if f.get("source") else ""])
        ws.cell(ws.max_row, 1).fill = FILL_FLAG
    auto_fit_columns(ws)
