#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""Commercial fact gate, Decimal money and LibreOffice value reconciliation for the Consultant and Client packs.

Canonical copy lives in consultant/skills/interim-valuation-certifier/scripts/ and is vendored byte-for-byte into the
other Consultant / Client skills by scripts/sync_skills.py (COMPANION_CLI_VENDORS).

Strict EITL rule: every value that can change a number or a decision is a Fact read through `qs_eitl.FactBook`
(cited from the documents or confirmed by the Engineer). Line records (BOQ items, certificates, change orders) carry
their own `source`. Nothing here has a default: rounding decimals and mode, percentages and thresholds are all Facts.
A missing Fact or an unreadable record stops the engine with exit 3 and the shared NEEDS_ENGINEER envelope.
"""

from __future__ import annotations

import json
import shutil
import subprocess
import sys
import tempfile
from decimal import ROUND_DOWN, ROUND_HALF_EVEN, ROUND_HALF_UP, ROUND_UP, Decimal
from pathlib import Path
from typing import Any, Callable, Iterable

import openpyxl

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from qs_eitl import EXIT_NEEDS_ENGINEER, FactBook, NeedsEngineer, Question, _ask_order, _write_utf8, emit_needs_engineer  # noqa: E402
from qs_excel_engine import find_soffice, to_decimal  # noqa: E402
from qs_rule_facts import (  # noqa: E402
    CARRY, ROUND, attach_findings, check_rule_record, conflict, get_rule, line_arithmetic, order_by_stake, parts_vs_total,
    confirmation_table, raise_conflict, read_stage, rule_source_problem, screen_engineer_sources, stated, statement_values, stop_with,
)

ROUNDING_MODES = {
    "half_up": ROUND_HALF_UP,
    "half_even": ROUND_HALF_EVEN,
    "down": ROUND_DOWN,
    "up": ROUND_UP,
}
NOT_APPLIED = "not_applied"
EXIT_ZERO_ASSUMPTION = EXIT_NEEDS_ENGINEER  # kept for callers written before the shared envelope existed

__all__ = [
    "EXIT_NEEDS_ENGINEER", "FactBook", "Money", "NOT_APPLIED", "NeedsEngineer", "Question", "ROUNDING_MODES",
    "add_provenance_sheet", "ask", "check_source", "dec", "gap", "money_from_facts", "pct", "reconcile_formulas",
    "rule_or_not_applied", "run_engine", "source_text", "stop", "get_rule", "conflict", "raise_conflict", "check_rule_record",
    "rule_source_problem", "ROUND", "CARRY", "begin", "stated", "statement_values", "stop_with", "attach_findings",
    "line_arithmetic", "parts_vs_total", "order_by_stake", "emit_provisional", "confirmation_table",
]


def begin(cfg: dict[str, Any]) -> list[dict[str, Any]]:
    """First step of every engine: refuse engineer sources that only repeat the task request (qs_rule_facts) and keep
    the refusals on the config so the envelope reports them in `findings_so_far`."""
    if not isinstance(cfg, dict):
        return []
    if "_engineer_source_refusals" not in cfg:
        cfg["_engineer_source_refusals"] = screen_engineer_sources(cfg)
    return list(cfg["_engineer_source_refusals"])


# --------------------------------------------------------------------------------------------- questions and gaps
def ask(field: str, en: str, ar: str, why: str = "", options: Iterable[dict[str, Any]] | None = None,
        impact: str = "MATERIAL") -> Question:
    """A bilingual EITL question. Options may only carry values found in the documents, each with its citation.
    `impact` is DECISIVE (changes who wins / what is due / who must approve), MATERIAL (changes a figure) or
    PRESENTATION (rounding, display)."""
    return Question(field, why or "needed to compute the result", en, ar, list(options or []), impact)


def gap(field: str, reason: str, en: str, ar: str, *, why: str = "", options: Iterable[dict[str, Any]] | None = None,
        impact: str = "MATERIAL") -> NeedsEngineer:
    """A single missing or unreadable Fact found while reading line records (raise it; the CLI prints the envelope)."""
    q = ask(field, en, ar, why, options, impact)
    return NeedsEngineer([{"field": field, "reason": f"'{field}' {reason}", "question": q.as_dict()}])


def stop(fb: FactBook, err: NeedsEngineer) -> NeedsEngineer:
    """Merge Facts already missing in the FactBook with a record-level gap, so every question is listed at once."""
    return NeedsEngineer(list(fb.missing) + [m for m in err.missing if m["field"] not in {x["field"] for x in fb.missing}])


def dec(value: Any, field: str, *, allow_negative: bool = True, required: bool = True, en: str | None = None, ar: str | None = None) -> Decimal | None:
    """Parse a number written in a cited record exactly; a missing or non-numeric required value is a NEEDS_ENGINEER stop."""
    d = to_decimal(value)
    if d is None:
        if required:
            raise gap(field, f"is missing or not numeric ({value!r})",
                      en or f"The value '{field}' is missing or unreadable in the documents. What is it, and where is it written?",
                      ar or f"القيمة '{field}' غير موجودة أو غير مقروءة في المستندات. ما هي قيمتها وأين وردت؟")
        return None
    if not allow_negative and d < 0:
        raise gap(field, f"must not be negative ({d})",
                  f"'{field}' reads as negative ({d}). Please confirm the correct figure from the documents.",
                  f"القيمة '{field}' سالبة ({d}). يرجى تأكيد الرقم الصحيح من المستندات.")
    return d


def pct(value: Any, field: str, *, required: bool = True) -> Decimal | None:
    d = dec(value, field, allow_negative=False, required=required)
    if d is not None and d > Decimal("100"):
        raise gap(field, f"is a percentage and must be within 0..100 ({d})",
                  f"'{field}' reads as {d}%, outside 0..100. What is the correct percentage in the documents?",
                  f"النسبة '{field}' تساوي {d}% خارج المدى 0..100. ما النسبة الصحيحة في المستندات؟")
    return d


def check_source(fb: FactBook, field: str, source: Any, en: str, ar: str) -> bool:
    """Validate a record's citation with the same rule as a Fact (document file+locator, or Engineer Q+A)."""
    sub = FactBook({"_r": {"value": "cited", "source": source}})
    ok = sub.get("_r", ask(field, en, ar, "every line record must be cited"), kind="text") is not None
    for m in sub.missing:
        m = dict(m)
        m["reason"] = m["reason"].replace("'_r'", f"'{field}'")
        fb.missing.append(m)
    return ok


def rule_or_not_applied(fb: FactBook, path: str, q: Question, *, rule: bool = True, **kw: Any) -> Any:
    """A threshold or optional contract rule: either a sourced value or a sourced decision that it does not apply.
    With `rule=True` (thresholds, limits) a document source must cite the words of the rule (qs_rule_facts); pass
    `rule=False` for an optional figure (for example a bid amount read from a report)."""
    if not rule:
        raw0 = fb.cfg
        for part in path.split("."):
            raw0 = raw0.get(part) if isinstance(raw0, dict) else None
        if isinstance(raw0, dict) and raw0.get("value") == NOT_APPLIED:
            return fb.get(path, q, kind="enum", choices=[NOT_APPLIED])
        return fb.get(path, q, **kw)
    raw = fb.cfg
    for part in path.split("."):
        raw = raw.get(part) if isinstance(raw, dict) else None
    if isinstance(raw, dict) and raw.get("value") == NOT_APPLIED:
        return get_rule(fb, path, q, kind="enum", choices=[NOT_APPLIED])
    return get_rule(fb, path, q, **kw)


def source_text(src: Any) -> str:
    """Human-readable citation for a workbook Source column."""
    if isinstance(src, dict):
        if src.get("type") == "document":
            return f"[{src.get('file')} - {src.get('locator')}]"
        if src.get("type") == "engineer":
            return f"[Engineer: {src.get('answer')} ({src.get('confirmed_at') or 'confirmed in chat'})]"
    return "" if src is None else str(src)


# --------------------------------------------------------------------------------------------- money
class Money:
    """Currency quantiser bound to the contract's minor unit and rounding rule. Both are Facts; there is no default.

    `stages` maps a rounding stage ("line_amounts", "subtotals", "percentage_amounts") to "round" or
    "carry_unrounded" (rule-type Facts read by `money_from_facts(..., stages=...)` or `Money.need_stage`). `at()`
    applies a stage; asking `at()` for a stage that was never read is a programming error, not a silent choice."""

    def __init__(self, decimals: int, rounding: str, stages: dict[str, str] | None = None) -> None:
        self.stages: dict[str, str] = dict(stages or {})
        if rounding not in ROUNDING_MODES:
            raise gap("rounding.mode", f"must be one of {sorted(ROUNDING_MODES)} ({rounding!r})",
                      "Which rounding rule does the contract / tender use for money?", "ما قاعدة تقريب المبالغ في العقد / المناقصة؟")
        if not 0 <= int(decimals) <= 4:
            raise gap("rounding.minor_unit_decimals", f"must be 0..4 ({decimals})",
                      "How many decimals does the contract currency use?", "كم عدد الكسور العشرية لعملة العقد؟")
        self.decimals = int(decimals)
        self.rounding = rounding
        self.quantum = Decimal(1).scaleb(-self.decimals)

    def q(self, value: Decimal) -> Decimal:
        return value.quantize(self.quantum, rounding=ROUNDING_MODES[self.rounding])

    def at(self, stage: str, value: Decimal) -> Decimal:
        """Round `value` if the cited convention rounds at this stage, else carry it unrounded."""
        if stage not in self.stages:
            raise KeyError(f"rounding stage {stage!r} was not read as a Fact")
        return self.q(value) if self.stages[stage] == ROUND else value

    def xl_at(self, stage: str, expr: str) -> str:
        """The same stage as an Excel formula fragment."""
        if stage not in self.stages:
            raise KeyError(f"rounding stage {stage!r} was not read as a Fact")
        return self.excel_round(expr) if self.stages[stage] == ROUND else f"({expr})"

    def need_stage(self, fb: FactBook, stage: str, prefix: str = "rounding") -> bool:
        """Read a stage only when the calculation reaches it. Returns False (and records the question) if missing."""
        if stage in self.stages:
            return True
        v = read_stage(fb, prefix, stage)
        if v is None:
            return False
        self.stages[stage] = v
        return True

    def excel_round(self, expr: str) -> str:
        """Excel formula that rounds like Money.q (ROUND is half away from zero, matching half_up for money)."""
        fn = {"half_up": "ROUND", "down": "ROUNDDOWN", "up": "ROUNDUP"}.get(self.rounding)
        if fn is None:
            # Excel has no native banker's rounding; keep the formula honest by emitting the unrounded expression.
            return f"({expr})"
        return f"{fn}({expr},{self.decimals})"

    @property
    def number_format(self) -> str:
        return "#,##0" if self.decimals == 0 else "#,##0." + "0" * self.decimals


def money_from_facts(fb: FactBook, prefix: str = "rounding", stages: Iterable[str] = ()) -> Money | None:
    """Read the currency minor unit and rounding mode as Facts (no default). Returns None when either is missing.
    The rounding mode and every requested rounding stage are rule-type Facts: cited to the words that state them or
    confirmed by the Engineer, never deduced from how a printed total was rounded."""
    d = fb.get(f"{prefix}.minor_unit_decimals", ask(
        f"{prefix}.minor_unit_decimals",
        "How many decimal places does the contract currency use for money (for example 2 for cents, 0 for whole units, 3 for fils)?",
        "كم عدد الخانات العشرية للمبالغ بعملة العقد (مثلا 2 للسنتات، 0 للوحدات الصحيحة، 3 للفلس)؟",
        "every money figure is rounded to the contract's minor unit"), kind="int", minimum=Decimal("0"), maximum=Decimal("4"), impact="PRESENTATION")
    mode = get_rule(fb, f"{prefix}.mode", ask(
        f"{prefix}.mode",
        "Which rounding rule applies to money: half_up (0.005 -> 0.01), half_even (banker's), down or up?",
        "ما قاعدة التقريب للمبالغ: half_up (0.005 تقرب لأعلى)، half_even (تقريب بنكي)، down أو up؟",
        "rounding changes every extended amount"), kind="enum", choices=sorted(ROUNDING_MODES), impact="PRESENTATION")
    read = {st: read_stage(fb, prefix, st) for st in stages}
    if d is None or mode is None or any(v is None for v in read.values()):
        return None
    return Money(int(d), str(mode), read)


# --------------------------------------------------------------------------------------------- provenance
def add_provenance_sheet(wb: Any, ledger: list[dict[str, Any]], title: str = "Provenance") -> None:
    """Write every Fact the result depends on, with its source, into the output workbook."""
    ws = wb.create_sheet(title)
    ws.append(["Fact", "Value", "Source type", "File / Question", "Locator / Answer", "Confirmed at"])
    for row in ledger:
        src = row.get("source") or {}
        if src.get("type") == "document":
            ws.append([row["field"], row["value"], "document", src.get("file"), src.get("locator"), None])
        else:
            ws.append([row["field"], row["value"], src.get("type"), src.get("question"), src.get("answer"), src.get("confirmed_at")])


def run_engine(fn: Callable[..., dict[str, Any]], cfg: dict[str, Any], *args: Any) -> None:
    """Run an engine; a NEEDS_ENGINEER stop prints the shared envelope and exits 3, otherwise print the JSON result."""
    begin(cfg)
    try:
        res = fn(cfg, *args)
    except NeedsEngineer as err:
        lang = cfg.get("engineer_language") if isinstance(cfg, dict) else None
        findings = list(getattr(err, "findings", []) or [])
        findings += [r for r in (cfg.get("_engineer_source_refusals") or []) if r not in findings] if isinstance(cfg, dict) else []
        emit_provisional(err, language=lang if lang in ("ar", "en") else None, findings=findings,
                         provisional=getattr(err, "provisional", None))
        return
    if isinstance(res, dict) and isinstance(cfg, dict) and cfg.get("_engineer_source_refusals"):
        res.setdefault("engineer_source_refusals", cfg["_engineer_source_refusals"])
    print(json.dumps(res, ensure_ascii=False, indent=2))


def emit_provisional(err: NeedsEngineer, *, language: str | None = None, findings: list[dict[str, Any]] | None = None,
                     provisional: dict[str, Any] | None = None) -> None:
    """The shared NEEDS_ENGINEER envelope (same keys and exit code 3 as qs_eitl.emit_needs_engineer) plus what a
    non-blocking engine already computed: `provisional` (the result with every pending item left blank, never filled)
    and `confirmation_table` (every pending item with its cited options, so one turn can confirm several facts;
    PRESENTATION items are deferred until the rest is settled)."""
    ordered = _ask_order(order_by_stake(list(err.missing)))
    envelope = {
        "status": "NEEDS_ENGINEER",
        "exit_code": EXIT_NEEDS_ENGINEER,
        "rule": "No default, no guess, no probability: every fact is cited from the documents or confirmed by the Engineer.",
        "instruction_to_agent": (
            "First search the tender documents for each missing fact and cite it. Only if it is not written there, ask the Engineer "
            "ask_now (or the confirm_now rows of confirmation_table in one cited table), record the answers as engineer-sourced facts, "
            "and re-run. The provisional result is not a certificate: its pending items are blank."),
        "language": language,
        "missing_count": len(err.missing),
        "ask_now": ordered[0]["question"] if ordered else None,
        "missing": ordered,
        "findings_so_far": list(findings or []),
        "confirmation_table": confirmation_table(ordered),
        "provisional": provisional,
    }
    _write_utf8(json.dumps(envelope, ensure_ascii=False, indent=2, default=str))
    sys.exit(EXIT_NEEDS_ENGINEER)


def load_config(path: str) -> dict[str, Any]:
    return json.loads(Path(path).read_text(encoding="utf-8-sig"))


# --------------------------------------------------------------------------------------------- LibreOffice reconciliation
def recalc_cell_values(xlsx_path: Path, cells: dict[str, tuple[str, str]], timeout_sec: int = 120) -> dict[str, Any]:
    """Recalculate the workbook in headless LibreOffice and read back the named cells' computed values."""
    soffice_bin = find_soffice()
    if not soffice_bin:
        return {"engine": "unavailable", "values": {}}
    with tempfile.TemporaryDirectory() as tmpdir:
        tmp = Path(tmpdir)
        src = tmp / xlsx_path.name
        shutil.copy2(xlsx_path, src)
        (tmp / "out").mkdir()
        cmd = [
            soffice_bin,
            f"-env:UserInstallation={(tmp / 'lo_profile').resolve().as_uri()}",
            "--headless", "--convert-to", "xlsx", "--outdir", str(tmp / "out"), str(src),
        ]
        try:
            proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=timeout_sec)
        except subprocess.TimeoutExpired:
            return {"engine": "libreoffice_timeout", "values": {}}
        out = tmp / "out" / xlsx_path.name
        if proc.returncode != 0 or not out.exists():
            return {"engine": "libreoffice_failed", "values": {}}
        wb = openpyxl.load_workbook(str(out), data_only=True)
        values = {label: wb[sheet][ref].value for label, (sheet, ref) in cells.items()}
        wb.close()
        return {"engine": "libreoffice_headless", "values": values}


def reconcile_formulas(xlsx_path: Path, expected: dict[str, Decimal], cells: dict[str, tuple[str, str]], money: Money) -> dict[str, Any]:
    """Prove the live Excel formulas recompute to exactly the Decimal engine's figures (tolerance 0 at the minor unit)."""
    res = recalc_cell_values(xlsx_path, cells)
    if res["engine"] != "libreoffice_headless":
        return {"status": "NOT_VERIFIED", "engine": res["engine"], "checked": 0, "mismatches": []}
    mismatches = []
    for label, exp in expected.items():
        got = res["values"].get(label)
        got_d = to_decimal(got)
        if got_d is None or money.q(got_d) != money.q(exp):
            mismatches.append({"cell": label, "sheet_ref": "!".join(cells[label]), "excel": None if got is None else str(got), "decimal_engine": str(exp)})
    return {
        "status": "ok" if not mismatches else "mismatch",
        "engine": res["engine"],
        "checked": len(expected),
        "mismatches": mismatches,
    }
