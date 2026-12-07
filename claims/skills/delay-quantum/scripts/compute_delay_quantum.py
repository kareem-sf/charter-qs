#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""CharterQS delay quantum calculator: head-office overhead, prolongation and productivity methods.

No formula is hard-coded and no method is chosen. The agent writes each method the contract, the governing
law or the Engineer prescribes as Facts (`qs_eitl`): the method's own source (`formula_source`), cited inputs
(`{"value", "source"}`), an ordered list of steps (`mul`, `div`, `add`, `sub`), each step's rounding as a Fact
(`round`: decimals and mode, or "NONE", with its source) and the step that is the result (`result_step`). The
engine:
- evaluates every step in Decimal at the declared precision and mode,
- writes one sheet per method with live ROUND/ROUNDDOWN/ROUNDUP formulas pointing at the input cells,
- recalculates the workbook in LibreOffice and reconciles every step cell against the Decimal engine,
- reports every method side by side: which one the claim relies on is the Engineer's decision.

Exit codes: 3 = NEEDS_ENGINEER / Zero-Assumption gate (missing or uncited fact, unknown reference,
division by zero, or no contract yet); a pending question carries every method already computable (unrounded where
only the rounding is pending), 5 = LibreOffice reconciliation mismatch.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment

sys.path.insert(0, str(Path(__file__).resolve().parent))
from qs_commercial_xlsx import ROUNDING_MODES, Rounding, reconcile_cells  # noqa: E402
from qs_eitl import FactBook, NeedsEngineer, Question, emit_needs_engineer  # noqa: E402
from qs_excel_engine import FILL_INPUT, FILL_NAVY, FONT_HEADER, FONT_INPUT, auto_fit_columns  # noqa: E402

OPS = {"mul", "div", "add", "sub"}
NAME_RE = re.compile(r"^[A-Za-z_][A-Za-z0-9_]{0,60}$")


class GateError(ValueError):
    """A contract state that needs a decision; the CLI renders it as one NEEDS_ENGINEER question."""

    def __init__(self, msg: str, *, field: str = "contract", en: str | None = None, ar: str | None = None,
                 options: list[dict[str, Any]] | None = None, impact: str = "DECISIVE") -> None:
        super().__init__(msg)
        self.field, self.en, self.ar, self.options, self.impact = field, en, ar, list(options or []), impact


def _gate(cond: bool, msg: str, **q: Any) -> None:
    if not cond:
        raise GateError(f"[ZERO_ASSUMPTION_GATE] {msg}", **q)


def _gate_question(exc: GateError) -> NeedsEngineer:
    en = exc.en or f"The quantum calculation stopped: {exc}. Please correct or confirm this point so it can be re-run."
    ar = exc.ar or f"توقف حساب قيمة المطالبة: {exc}. يرجى تصحيح هذه النقطة أو تأكيدها لإعادة التشغيل."
    q = Question(exc.field, str(exc), en, ar, exc.options, exc.impact)
    return NeedsEngineer([{"field": exc.field, "reason": f"'{exc.field}': {exc}", "question": q.as_dict()}])


def _dec(v: Any, where: str) -> Decimal:
    try:
        d = Decimal(str(v).replace(",", "").strip())
    except (InvalidOperation, AttributeError):
        raise GateError(f"[ZERO_ASSUMPTION_GATE] {where} must be numeric, got {v!r}.") from None
    _gate(d.is_finite(), f"{where} must be a finite number.")
    return d


def _fact(fb: FactBook, obj: dict[str, Any], key: str, field: str, en: str, ar: str, **kw: Any) -> Any:
    sub = FactBook({key: obj.get(key)} if obj.get(key) is not None else {})
    kw.setdefault("impact", "MATERIAL")
    v = sub.get(key, Question(field, "the quantum depends on it", en, ar), **kw)
    fb.used.extend(sub.used)
    fb.missing.extend(sub.missing)
    return v


def _rounding(fb: FactBook, st: dict[str, Any], field: str) -> Rounding | None | str:
    """Returns a Rounding, the string "NONE" (the cited method does not round here), or None if missing."""
    v = _fact(fb, st, "round", field, f"Does the cited method round at step '{field}', and to how many decimals?",
              f"هل تقرّب الطريقة المعتمدة عند الخطوة '{field}'، وإلى كم منزلة عشرية؟", kind="text",
              impact="PRESENTATION")
    if v is None:
        return None
    if v == "NONE":
        return "NONE"
    _gate(isinstance(v, dict) and set(v) == {"decimals", "mode"},
          f"{field}: round must be \"NONE\" or {{\"decimals\": n, \"mode\": one of {sorted(ROUNDING_MODES)}}}.",
          field=field, impact="PRESENTATION",
          en=f"How does the cited method round at '{field}'? A) It does not round  B) To n decimals, half up  "
             "C) To n decimals, down / up (state n)",
          ar=f"كيف تقرّب الطريقة المعتمدة عند '{field}'؟ أ) لا تقريب  ب) إلى n منازل نصف للأعلى  ج) للأسفل/للأعلى (حدد n)",
          options=[{"value": "NONE"}] + [{"value": {"decimals": "n", "mode": m}} for m in sorted(ROUNDING_MODES)])
    try:
        return Rounding(int(v["decimals"]), str(v["mode"]))
    except ValueError as exc:
        raise GateError(str(exc), field=field, impact="PRESENTATION") from None


def evaluate_method(fb: FactBook, m: dict[str, Any]) -> dict[str, Any] | None:
    name = str(m.get("method") or "")
    _gate(bool(name), "each method needs a 'method' label.")
    src = _fact(fb, m, "formula_source", f"methods[{name}].formula_source",
                f"Where is the '{name}' formula prescribed (contract clause, authority, or the Engineer's instruction)?",
                f"أين وردت معادلة '{name}' (بند العقد أو المرجع أو تعليمات المهندس)؟", kind="text", impact="DECISIVE")
    inputs = m.get("inputs") or {}
    _gate(bool(inputs), f"method '{name}' has no inputs.")
    vals: dict[str, Decimal] = {}
    srcs: dict[str, Any] = {}
    for k, spec in inputs.items():
        _gate(bool(NAME_RE.match(k)), f"method '{name}': input name '{k}' must be an identifier.")
        v = _fact(fb, inputs, k, f"methods[{name}].inputs.{k}",
                  f"What is '{(spec or {}).get('label') or k}' for the {name} calculation, and where is it recorded?",
                  f"ما قيمة '{(spec or {}).get('label') or k}' لحساب {name}، وأين وردت؟", kind="decimal")
        if v is not None:
            vals[k] = v
            srcs[k] = spec["source"]
    steps_out = []
    provisional = False
    complete = len(vals) == len(inputs) and src is not None
    known = set(inputs)
    for i, st in enumerate(m.get("steps") or [], start=1):
        sname = str(st.get("name") or "")
        _gate(bool(NAME_RE.match(sname)) and sname not in known, f"method '{name}' step {i}: name '{sname}' invalid or duplicate.")
        op = str(st.get("op") or "")
        _gate(op in OPS, f"method '{name}' step '{sname}': op must be one of {sorted(OPS)}.")
        args = [str(a) for a in (st.get("args") or [])]
        _gate(len(args) >= 2 and (op in ("mul", "add") or len(args) == 2),
              f"method '{name}' step '{sname}': {op} needs {'two' if op in ('div', 'sub') else 'two or more'} args.")
        later = {str(x.get("name")) for x in (m.get("steps") or [])[i:]}
        for a in args:
            _gate(a in known or a not in later, f"method '{name}' step '{sname}': '{a}' is a later step.")
            if a not in known:  # an input the formula needs but the contract does not state: ask for it
                _fact(fb, inputs, a, f"methods[{name}].inputs.{a}",
                      f"The {name} formula needs '{a}': what is its value and where is it recorded?",
                      f"معادلة {name} تحتاج '{a}': ما قيمته وأين ورد؟", kind="decimal")
                known.add(a)
        known.add(sname)
        rnd = _rounding(fb, st, f"methods[{name}].steps.{sname}.round")
        if any(a not in vals for a in args):
            complete = False
            continue
        if rnd is None:  # rounding is PRESENTATION: the step is still computed, unrounded, and marked provisional
            provisional = True
        nums = [vals[a] for a in args]
        if op == "mul":
            raw = Decimal(1)
            for n in nums:
                raw *= n
        elif op == "add":
            raw = sum(nums, Decimal(0))
        elif op == "sub":
            raw = nums[0] - nums[1]
        else:
            _gate(nums[1] != 0, f"method '{name}' step '{sname}': division by zero ('{args[1]}').",
                  field=f"methods[{name}].inputs.{args[1]}" if args[1] in inputs else f"methods[{name}].steps.{sname}",
                  en=(f"The {name} formula divides by '{args[1]}', which is zero. Is the recorded value right, and where "
                      "is the correct figure recorded?"),
                  ar=f"معادلة {name} تقسم على '{args[1]}' وقيمته صفر. هل القيمة المسجلة صحيحة، وأين ورد الرقم الصحيح؟",
                  impact="MATERIAL")
            raw = nums[0] / nums[1]
        vals[sname] = raw if rnd in ("NONE", None) else rnd.q(raw)
        steps_out.append({"name": sname, "op": op, "args": args, "round": None if rnd in ("NONE", None) else rnd,
                          "round_pending": rnd is None,
                          "value": vals[sname], "label": str(st.get("label") or sname)})
    _gate(bool(m.get("steps")), f"method '{name}' has no steps.")
    result = _fact(fb, m, "result_step", f"methods[{name}].result_step",
                   f"Which step of the {name} calculation is the amount claimed?",
                   f"أي خطوة في حساب {name} هي المبلغ المطالب به؟", kind="enum",
                   choices=[str(st.get("name")) for st in m.get("steps") or []], impact="DECISIVE")
    if result is None or result not in vals:
        return None
    return {"method": name, "basis": str(m.get("basis") or ""), "formula_source": src,
            "provisional": provisional or not complete,
            "inputs": {k: {"value": vals[k], "source": srcs[k], "label": str(v.get("label") or k)}
                       for k, v in inputs.items()},
            "steps": steps_out, "result_step": result, "result": vals[result]}


def _sheet_title(name: str, used: set[str]) -> str:
    base = re.sub(r"[\[\]:*?/\\]", "", name)[:28] or "Method"
    t, n = base, 2
    while t in used:
        t, n = f"{base[:25]}_{n}", n + 1
    used.add(t)
    return t


def _src_text(src: Any) -> str:
    if not isinstance(src, dict):
        return str(src)
    if src.get("type") == "document":
        return f"[{src.get('file')} - {src.get('locator')}]"
    return f"[Engineer: {src.get('question')} -> {src.get('answer')}]"


def write_workbook(out: Path, methods: list[dict[str, Any]], currency: str,
                   ledger: list[dict[str, Any]]) -> list[tuple[str, str, Decimal]]:
    wb = openpyxl.Workbook()
    summ = wb.active
    summ.title = "Quantum_Summary"
    summ.append(["Method", "Basis", f"Result ({currency})", "Result cell", "Formula source"])
    for c in range(1, 6):
        summ.cell(1, c).font = FONT_HEADER
        summ.cell(1, c).fill = FILL_NAVY
    expected: list[tuple[str, str, Decimal]] = []
    used: set[str] = {"Quantum_Summary"}
    sym = {"mul": "*", "add": "+", "sub": "-", "div": "/"}
    for idx, m in enumerate(methods, start=2):
        title = _sheet_title(m["method"], used)
        ws = wb.create_sheet(title)
        ws.append(["Item", "Value", "Formula / Op", "Citation"])
        for c in range(1, 5):
            ws.cell(1, c).font = FONT_HEADER
            ws.cell(1, c).fill = FILL_NAVY
        ref: dict[str, str] = {}
        for k, spec in m["inputs"].items():
            ws.append([spec["label"], float(spec["value"]), "input", _src_text(spec["source"])])
            r = ws.max_row
            ws.cell(r, 2).fill = FILL_INPUT
            ws.cell(r, 2).font = FONT_INPUT
            ref[k] = f"B{r}"
        for st in m["steps"]:
            expr = sym[st["op"]].join(ref[a] for a in st["args"])
            rnd = st["round"]
            formula = "=" + (rnd.xl(expr) if rnd is not None else expr)
            ws.append([st["label"], formula, f"{st['op']}({', '.join(st['args'])})"
                       + (f" {rnd.mode} {rnd.decimals} dp" if rnd is not None else " not rounded"), ""])
            r = ws.max_row
            ref[st["name"]] = f"B{r}"
            expected.append((title, f"B{r}", st["value"]))
        ws.column_dimensions["D"].width = 70
        auto_fit_columns(ws)
        res_cell = ref[m["result_step"]]
        summ.append([m["method"], m["basis"], f"='{title}'!{res_cell}", f"{title}!{res_cell}",
                     _src_text(m["formula_source"])])
        summ.cell(idx, 5).alignment = Alignment(wrap_text=True)
        expected.append(("Quantum_Summary", f"C{idx}", m["result"]))
    auto_fit_columns(summ)
    pv = wb.create_sheet("Provenance")
    pv.append(["Fact", "Value", "Source"])
    for c in range(1, 4):
        pv.cell(1, c).font = FONT_HEADER
        pv.cell(1, c).fill = FILL_NAVY
    for e in ledger:
        pv.append([e["field"], e["value"], _src_text(e["source"])])
    auto_fit_columns(pv)
    wb.save(str(out))
    return expected


def main() -> None:
    ap = argparse.ArgumentParser(description="Cited, step-by-step delay quantum (HOOH, prolongation, productivity).")
    ap.add_argument("--config-json")
    ap.add_argument("--out", default="Delay_Quantum.xlsx")
    args = ap.parse_args()
    cfg = json.loads(Path(args.config_json).read_text(encoding="utf-8-sig")) if args.config_json else {}
    if not cfg.get("methods"):
        q = Question("methods", "no quantum method is ever chosen or written by the engine",
                     "Which quantum method(s) does the contract, the governing law or your instruction prescribe for this "
                     "claim (e.g. a cited head-office overhead formula, prolongation from site records, measured mile)?",
                     "ما طريقة (طرق) حساب قيمة المطالبة التي يحددها العقد أو القانون الحاكم أو تعليماتك؟", impact="DECISIVE")
        emit_needs_engineer(NeedsEngineer([{"field": "methods", "reason": "'methods' is not stated yet",
                                            "question": q.as_dict()}]), language=cfg.get("language"))
        return
    fb = FactBook(cfg)
    try:
        currency = fb.get("currency", Question("currency", "the claim is stated in it",
                                               "In which currency is the claim stated under the contract?",
                                               "بأي عملة تُقدَّم المطالبة بموجب العقد؟"), kind="text", impact="MATERIAL")
        cur_dp = fb.get("currency_decimals", Question(
            "currency_decimals", "the precision results are stated and verified in",
            "How many decimal places does the contract currency use for amounts?",
            "كم منزلة عشرية تستخدم عملة العقد للمبالغ؟"), kind="int", minimum=Decimal(0), maximum=Decimal(4), impact="PRESENTATION")
        _gate(bool(cfg.get("methods")), "at least one method is required.")
        evaluated = [evaluate_method(fb, m) for m in cfg["methods"]]
        if fb.missing:
            # Non-blocking: every method whose inputs are known is computed (unrounded where a rounding is pending)
            # and returned with the questions; nothing pending is filled.
            err = NeedsEngineer(fb.missing)
            err.provisional = [{"method": m["method"], "result": str(m["result"]), "provisional": m["provisional"],  # type: ignore[attr-defined]
                                "steps": {st["name"]: {"value": str(st["value"]), "rounding_pending": st["round_pending"]}
                                          for st in m["steps"]}} for m in evaluated if m is not None]
            raise err
        methods = [m for m in evaluated if m is not None]
    except NeedsEngineer as err:
        prov = getattr(err, "provisional", None)
        emit_needs_engineer(err, language=cfg.get("language"),
                            findings=[{"flag": "PROVISIONAL_RESULT", "methods": prov}] if prov else [])
        return
    except GateError as exc:
        emit_needs_engineer(_gate_question(exc), language=cfg.get("language"))
        return
    out = Path(args.out)
    expected = write_workbook(out, methods, str(currency), fb.ledger())
    rec = reconcile_cells(out, expected, cur_dp)
    status = "ok" if rec["status"] in ("ok", "NOT_VERIFIED") else "RECONCILIATION_MISMATCH"
    res = {
        "status": status, "currency": currency, "workbook": str(out),
        "methods": [{"method": m["method"], "result": str(m["result"]),
                     "steps": {s["name"]: str(s["value"]) for s in m["steps"]}} for m in methods],
        "method_relied_on": "NOT_CHOSEN: every method is reported; the Engineer decides which the claim relies on.",
        "formula_verification": rec,
        "provenance": fb.ledger(),
        "eitl_next_question": "Which method will the claim rely on? A) The method the contract or governing law "
                              "prescribes  B) The method with the best contemporaneous records  C) Present the range",
    }
    print(json.dumps(res, ensure_ascii=False, indent=2))
    if status != "ok":
        sys.exit(5)


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
