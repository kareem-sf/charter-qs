#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""CharterQS Engineer-in-the-Loop (EITL) fact gate: no default, no guess, no probability.

THE RULE (strict, no exceptions)
--------------------------------
Every value that can change a number or a decision enters an engine only as a *Fact* with provenance:

    {"value": 5, "source": {"type": "document", "file": "Contract.pdf", "locator": "Page 41, Clause 14.3(c)"}}
    {"value": 5, "source": {"type": "engineer", "question": "Retention rate?", "answer": "5%",
                            "confirmed_at": "2026-12-06T10:15:00Z"}}

There is no third source type. A bare value, a code default, a heuristic pick, a similarity score or a
"typical industry figure" is never a Fact. When a Fact is missing or unsourced the engine does not continue: it
exits with code 3 and prints a NEEDS_ENGINEER JSON envelope listing every missing Fact and the single question
the agent must ask next (one question per turn, in the Engineer's language).

Heuristics are still useful, but only to *propose*: `candidates` found in the documents (each with its own
citation) are shown to the Engineer as A / B / C options. An engine must never select a candidate itself.
"""

from __future__ import annotations

import json
import sys
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from typing import Any, Iterable

EXIT_NEEDS_ENGINEER = 3
SOURCE_TYPES = ("document", "engineer")
_DOC_REQUIRED = ("file", "locator")
_ENG_REQUIRED = ("question", "answer")


class NeedsEngineer(Exception):
    """Raised when one or more Facts are missing; carries the questions instead of a guessed value."""

    def __init__(self, missing: list[dict[str, Any]]) -> None:
        self.missing = missing
        super().__init__("; ".join(m["reason"] for m in missing))


@dataclass
class Question:
    """What the agent asks the Engineer when a Fact is missing. Options may only come from the documents.

    `impact` orders the questions so `ask_now` is the one that decides the result, not the first one the engine
    happened to read: DECISIVE (changes which bid wins, the amount due, whether a claim is barred, the critical path)
    before MATERIAL (changes a figure) before PRESENTATION (rounding, display units). A fact for which the documents
    themselves give two or more cited values is a document conflict and is asked first within its impact rank.
    """

    field: str
    why: str
    en: str
    ar: str
    options: list[dict[str, Any]] = field(default_factory=list)
    impact: str = "MATERIAL"

    def as_dict(self) -> dict[str, Any]:
        return {"field": self.field, "why": self.why, "question_en": self.en, "question_ar": self.ar,
                "options": self.options, "impact": self.impact}


IMPACT_ORDER = {"DOCUMENT_CONFLICT": 0, "DECISIVE": 1, "MATERIAL": 2, "PRESENTATION": 3}


def _ask_order(missing: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Stable order by impact (DECISIVE, MATERIAL, PRESENTATION); within an impact, document conflicts first."""
    def rank(m: dict[str, Any]) -> tuple[int, int]:
        q = m.get("question") or {}
        cited = {str(o.get("value")) for o in q.get("options") or []
                 if isinstance(o, dict) and _source_problem(o.get("source")) is None
                 and (o.get("source") or {}).get("type") == "document"}
        own = IMPACT_ORDER.get(str(q.get("impact") or "MATERIAL"), IMPACT_ORDER["MATERIAL"])
        # Impact decides first: a DECISIVE question (even a plain missing fact) is asked before a MATERIAL conflict.
        # Within the same impact, a fact the documents state twice with different cited values is asked first.
        return (own, 0 if len(cited) >= 2 else 1)
    return sorted(missing, key=rank)


def _source_problem(source: Any) -> str | None:
    if not isinstance(source, dict):
        return "has no source (cite [File - Page/Sheet/Row] or record the Engineer's confirmation)"
    kind = source.get("type")
    if kind not in SOURCE_TYPES:
        return f"source type {kind!r} is not allowed (only {', '.join(SOURCE_TYPES)})"
    need = _DOC_REQUIRED if kind == "document" else _ENG_REQUIRED
    empty = [k for k in need if not str(source.get(k) or "").strip()]
    if empty:
        return f"{kind} source is missing {', '.join(empty)}"
    return None


def _to_decimal(value: Any) -> Decimal | None:
    if isinstance(value, bool) or value is None:
        return None
    try:
        d = Decimal(str(value).strip().replace(",", ""))
    except (InvalidOperation, ValueError):
        return None
    return d if d.is_finite() else None


def _get_path(cfg: dict[str, Any], path: str) -> Any:
    """Resolve a dotted path. A key may itself contain dots (item code "2.1", a clause "14.3"): at each level the
    longest run of path segments that is an existing key wins, so such keys are reachable and never mis-split."""
    parts = path.split(".")
    cur: Any = cfg
    i = 0
    while i < len(parts):
        if not isinstance(cur, dict):
            return None
        for j in range(len(parts), i, -1):
            key = ".".join(parts[i:j])
            if key in cur:
                cur = cur[key]
                i = j
                break
        else:
            return None
    return cur


class FactBook:
    """Reads Facts from an engine's config, records provenance, and collects every missing Fact before stopping."""

    def __init__(self, cfg: dict[str, Any]) -> None:
        self.cfg = cfg
        self.used: list[dict[str, Any]] = []
        self.missing: list[dict[str, Any]] = []

    def _remembered(self, path: str, q: Question) -> dict[str, Any] | None:
        """The Engineer's earlier answer, so the same thing is never asked twice (CLAUDE.md section 0).

        Looks in `engineer_rulings` (answers given in this project, keyed by the question's field or the fact path),
        then `standing_instructions` (firm-level rules the Engineer confirmed once). Only an engineer-sourced Fact is
        accepted; anything else is ignored and the fact stays missing.
        """
        for bucket in ("engineer_rulings", "standing_instructions"):
            store = self.cfg.get(bucket)
            if not isinstance(store, dict):
                continue
            for key in (q.field, path):
                hit = store.get(key)
                if isinstance(hit, dict) and "value" in hit and (hit.get("source") or {}).get("type") == "engineer" \
                        and _source_problem(hit.get("source")) is None:
                    return {**hit, "remembered_from": bucket}
        return None

    def _miss(self, q: Question, reason: str, candidates: Iterable[dict[str, Any]] | None) -> None:
        opts = list(q.options)
        for c in candidates or []:
            if _source_problem(c.get("source")) is None:
                opts.append({"value": c.get("value"), "source": c["source"]})
        q.options = opts
        self.missing.append({"field": q.field, "reason": f"'{q.field}' {reason}", "question": q.as_dict()})

    def get(
        self,
        path: str,
        q: Question,
        *,
        kind: str = "decimal",
        choices: Iterable[str] | None = None,
        minimum: Decimal | None = None,
        maximum: Decimal | None = None,
        candidates: Iterable[dict[str, Any]] | None = None,
        impact: str | None = None,
    ) -> Any:
        """Return the Fact's value, or record a missing Fact and return None. Call `require_complete()` after.

        `impact` (DECISIVE | MATERIAL | PRESENTATION) overrides the Question's own rank for `ask_now` ordering."""
        if impact is not None:
            if impact not in IMPACT_ORDER or impact == "DOCUMENT_CONFLICT":
                raise ValueError(f"impact must be DECISIVE, MATERIAL or PRESENTATION, got {impact!r}")
            q.impact = impact
        raw = _get_path(self.cfg, path)
        if raw is None:
            raw = self._remembered(path, q)
        if raw is None:
            self._miss(q, "is not in the documents read so far and was not confirmed by the Engineer", candidates)
            return None
        if isinstance(raw, dict) and "statements" in raw:
            raw = self._resolve_statements(raw, q, candidates)
            if raw is None:
                return None
        if not isinstance(raw, dict) or "value" not in raw:
            self._miss(q, "was given as a bare value without provenance", candidates)
            return None
        problem = _source_problem(raw.get("source"))
        if problem:
            self._miss(q, problem, candidates)
            return None
        value = raw["value"]
        if kind in ("decimal", "percent"):
            d = _to_decimal(value)
            if d is None:
                self._miss(q, f"is not a number ({value!r})", candidates)
                return None
            lo = Decimal("0") if kind == "percent" and minimum is None else minimum
            hi = Decimal("100") if kind == "percent" and maximum is None else maximum
            if (lo is not None and d < lo) or (hi is not None and d > hi):
                self._miss(q, f"is outside {lo}..{hi} ({d})", candidates)
                return None
            value = d
        elif kind == "int":
            d = _to_decimal(value)
            if d is None or d != d.to_integral_value():
                self._miss(q, f"is not a whole number ({value!r})", candidates)
                return None
            value = int(d)
        elif kind == "enum":
            allowed = list(choices or [])
            if value not in allowed:
                self._miss(q, f"must be one of {allowed} ({value!r})", candidates)
                return None
        elif kind == "bool":
            if not isinstance(value, bool):
                self._miss(q, f"must be true or false ({value!r})", candidates)
                return None
        elif kind == "text":
            if not str(value).strip():
                self._miss(q, "is empty", candidates)
                return None
        else:
            raise ValueError(f"unknown fact kind {kind!r}")
        self.used.append({"field": q.field, "value": str(value), "source": raw["source"]})
        return value

    def _resolve_statements(
        self, raw: dict[str, Any], q: Question, candidates: Iterable[dict[str, Any]] | None
    ) -> dict[str, Any] | None:
        """A fact the documents state more than once: `{"statements": [{value, source}, ...], "ruling": {...}}`.

        Every statement needs its own citation. If they all agree, the first is used (all are ledgered). If they
        differ, only an Engineer `ruling` decides; without one the fact is a DOCUMENT_CONFLICT whose options are the
        cited statements, so the Engineer sees every reading and the engine never picks.
        """
        stmts = raw.get("statements")
        if not isinstance(stmts, list) or not stmts:
            self._miss(q, "has an empty `statements` list", candidates)
            return None
        bad = [i for i, st in enumerate(stmts) if not isinstance(st, dict) or "value" not in st or _source_problem(st.get("source"))]
        if bad:
            self._miss(q, f"has statements without a value or a valid source (index {bad})", candidates)
            return None
        def _norm(v: Any) -> str:
            d = _to_decimal(v)  # "5" and "5.0" are one value; text is compared as written
            return f"#{d.normalize()}" if d is not None else str(v).strip()
        values = {_norm(st["value"]) for st in stmts}
        if len(values) == 1:
            for st in stmts[1:]:
                self.used.append({"field": q.field, "value": str(st["value"]), "source": st["source"], "role": "corroborating"})
            return stmts[0]
        ruling = raw.get("ruling")
        if isinstance(ruling, dict) and "value" in ruling and (ruling.get("source") or {}).get("type") == "engineer" \
                and _source_problem(ruling.get("source")) is None:
            for st in stmts:
                self.used.append({"field": q.field, "value": str(st["value"]), "source": st["source"], "role": "conflicting_statement"})
            return ruling
        q.options = [{"value": st["value"], "source": st["source"]} for st in stmts] + list(q.options)
        self.missing.append({"field": q.field, "reason": f"'{q.field}' is stated {len(stmts)} times in the documents with "
                             f"different values ({[str(st['value']) for st in stmts]}); only the Engineer's ruling decides",
                             "question": q.as_dict()})
        return None

    def require_complete(self) -> None:
        if self.missing:
            raise NeedsEngineer(self.missing)

    def ledger(self) -> list[dict[str, Any]]:
        """Every Fact the result depends on, with its provenance, for the output JSON and a 'Provenance' sheet."""
        return list(self.used)


def confirmation_table(pending: list[dict[str, Any]], *, include_presentation: bool = False) -> dict[str, Any]:
    """One consolidated confirmation for the Engineer (the agentic-harness way to ask less, ask smarter).

    Every pending item becomes one row (impact first, conflicts first within an impact) with its cited options; the
    Engineer accepts or edits the rows in ONE reply, which counts as one question. PRESENTATION rows (rounding,
    display) are held back until every other row is settled. `proposal` is the single document-cited reading, offered
    for the Engineer to accept or change and never applied by the engine. Items marked `agent_review` are not for the
    Engineer: they are readings the agent makes and records itself first (a reading of words, a candidate pairing)."""
    ordered = _ask_order([m for m in pending or [] if not m.get("agent_review")])
    review = [{"field": m.get("field"), "task": (m.get("question") or {}).get("question_en"), "evidence": m.get("evidence")}
              for m in pending or [] if m.get("agent_review")]
    substantive = [m for m in ordered if (m.get("question") or {}).get("impact") != "PRESENTATION"]
    rows: list[dict[str, Any]] = []
    held: list[str] = []
    for m in ordered:
        q = m.get("question") or {}
        if q.get("impact") == "PRESENTATION" and substantive and not include_presentation:
            held.append(str(m.get("field")))
            continue
        cited = [o for o in q.get("options") or [] if isinstance(o, dict) and (o.get("source") or {}).get("type") == "document"]
        distinct = {str(o.get("value")) for o in cited}
        rows.append({
            "n": len(rows) + 1, "field": m.get("field"), "impact": q.get("impact"),
            "document_conflict": len(distinct) >= 2,
            "question_en": q.get("question_en"), "question_ar": q.get("question_ar"),
            "options": q.get("options") or [],
            "proposal": cited[0] if cited and len(distinct) < 2 else None,
        })
    return {
        "instruction_to_agent": (
            "Show these rows to the Engineer as ONE table in their language (A / B / C per row, the proposal marked); "
            "they accept or edit any rows in one reply. Record each answer as an engineer-sourced fact under "
            "engineer_rulings[field] and re-run. Rows not answered stay pending (the result stays PROVISIONAL)."),
        "rows": rows,
        "held_back_presentation": held,
        "for_agent_review": review,
    }


def emit_needs_engineer(err: NeedsEngineer, *, language: str | None = None,
                        findings: list[dict[str, Any]] | None = None,
                        provisional: dict[str, Any] | None = None, **result: Any) -> None:
    """Print the NEEDS_ENGINEER envelope and exit 3. The agent asks `ask_now` only, then re-runs.

    `findings` carries every flag the engine already established from cited facts (overpayment, over-retention,
    arithmetic errors...), so a pending question never hides what the documents already show. `provisional` is the
    result computed so far with every pending item left blank (never filled); `confirmation_table` lets the agent
    confirm every pending item in one turn. Extra keyword results (an engine's own report) are added unchanged.
    """
    ordered = _ask_order(err.missing)
    envelope = {
        "status": "NEEDS_ENGINEER",
        "exit_code": EXIT_NEEDS_ENGINEER,
        "rule": "No default, no guess, no probability: every fact is cited from the documents or confirmed by the Engineer.",
        "instruction_to_agent": (
            "First search the tender documents for each missing fact and cite it. Only if it is not written there, "
            "ask the Engineer ask_now, or every row of confirmation_table as ONE consolidated confirmation (one turn, "
            "in their language, options only from the documents), "
            "record the answer as an engineer-sourced fact, and re-run."
        ),
        "language": language,
        "missing_count": len(err.missing),
        "ask_now": ordered[0]["question"] if ordered else None,
        "missing": ordered,
        "findings_so_far": list(findings or []),
        "confirmation_table": confirmation_table(ordered),
        "provisional": provisional,
        **{k: v for k, v in result.items() if k not in ("status", "exit_code", "ask_now", "missing")},
    }
    _write_utf8(json.dumps(envelope, ensure_ascii=False, indent=2))
    sys.exit(EXIT_NEEDS_ENGINEER)


def _write_utf8(text: str) -> None:
    """Write UTF-8 even on a cp1252 Windows console, so an Arabic question can never crash the envelope."""
    buffer = getattr(sys.stdout, "buffer", None)
    if buffer is None:
        print(text)
        return
    sys.stdout.flush()
    buffer.write((text + "\n").encode("utf-8"))
    buffer.flush()
