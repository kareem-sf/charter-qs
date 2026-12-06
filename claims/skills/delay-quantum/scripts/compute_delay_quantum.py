#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""CharterQS delay quantum calculator: head-office overhead, prolongation and productivity methods.

No formula is hard-coded. The agent writes each method as cited inputs plus an ordered list of steps
(`mul`, `div`, `add`, `sub`, each with an optional `round_dp` exactly where the cited method or the
Engineer rounds), choosing from the recipe library in `references/quantum-recipes.md`. The engine:
- evaluates every step in Decimal with ROUND_HALF_UP at the declared precision,
- writes one sheet per method with live =ROUND() formulas pointing at the input cells,
- recalculates the workbook in LibreOffice and reconciles every step cell against the Decimal engine.

Exit codes: 3 = Zero-Assumption gate (uncited / missing / non-numeric input, unknown reference,
division by zero), 4 = no contract supplied, 5 = LibreOffice reconciliation mismatch.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment

sys.path.insert(0, str(Path(__file__).resolve().parent))
from qs_commercial_xlsx import reconcile_cells  # noqa: E402
from qs_excel_engine import FILL_INPUT, FILL_NAVY, FONT_HEADER, FONT_INPUT, auto_fit_columns  # noqa: E402

OPS = {"mul", "div", "add", "sub"}
NAME_RE = re.compile(r"^[A-Za-z_][A-Za-z0-9_]{0,60}$")


class GateError(ValueError):
    pass


def _gate(cond: bool, msg: str) -> None:
    if not cond:
        raise GateError(f"[ZERO_ASSUMPTION_GATE] {msg}")


def _dec(v: Any, where: str) -> Decimal:
    try:
        d = Decimal(str(v).replace(",", "").strip())
    except (InvalidOperation, AttributeError):
        raise GateError(f"[ZERO_ASSUMPTION_GATE] {where} must be numeric, got {v!r}.") from None
    _gate(d.is_finite(), f"{where} must be a finite number.")
    return d


def _round(v: Decimal, dp: int | None) -> Decimal:
    if dp is None:
        return v
    return v.quantize(Decimal(1).scaleb(-dp), rounding=ROUND_HALF_UP)


def evaluate_method(m: dict[str, Any]) -> dict[str, Any]:
    name = str(m.get("method") or "")
    _gate(bool(name), "each method needs a 'method' label.")
    inputs = m.get("inputs") or {}
    _gate(bool(inputs), f"method '{name}' has no inputs.")
    vals: dict[str, Decimal] = {}
    for k, spec in inputs.items():
        _gate(bool(NAME_RE.match(k)), f"method '{name}': input name '{k}' must be an identifier.")
        _gate(isinstance(spec, dict) and "value" in spec, f"method '{name}': input '{k}' needs a value.")
        _gate(bool(str(spec.get("citation") or "").strip()),
              f"method '{name}': input '{k}' needs a citation [File - Page] or an Engineer confirmation.")
        vals[k] = _dec(spec["value"], f"method '{name}' input '{k}'")
    steps_out = []
    for i, st in enumerate(m.get("steps") or [], start=1):
        sname = str(st.get("name") or "")
        _gate(bool(NAME_RE.match(sname)) and sname not in vals, f"method '{name}' step {i}: name '{sname}' invalid or duplicate.")
        op = str(st.get("op") or "")
        _gate(op in OPS, f"method '{name}' step '{sname}': op must be one of {sorted(OPS)}.")
        args = [str(a) for a in (st.get("args") or [])]
        _gate(len(args) >= 2 and (op in ("mul", "add") or len(args) == 2),
              f"method '{name}' step '{sname}': {op} needs {'two' if op in ('div', 'sub') else 'two or more'} args.")
        for a in args:
            _gate(a in vals, f"method '{name}' step '{sname}': unknown reference '{a}' (inputs and earlier steps only).")
        dp = st.get("round_dp")
        dp = None if dp is None else int(dp)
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
            _gate(nums[1] != 0, f"method '{name}' step '{sname}': division by zero ('{args[1]}').")
            raw = nums[0] / nums[1]
        vals[sname] = _round(raw, dp)
        steps_out.append({"name": sname, "op": op, "args": args, "round_dp": dp, "value": vals[sname],
                          "label": str(st.get("label") or sname)})
    _gate(bool(steps_out), f"method '{name}' has no steps.")
    result = str(m.get("result_step") or steps_out[-1]["name"])
    _gate(result in {s["name"] for s in steps_out}, f"method '{name}': result_step '{result}' is not a step.")
    return {"method": name, "basis": str(m.get("basis") or ""), "citation": str(m.get("citation") or ""),
            "inputs": {k: {"value": vals[k], "citation": str(v.get("citation")), "label": str(v.get("label") or k)}
                       for k, v in inputs.items()},
            "steps": steps_out, "result_step": result, "result": vals[result]}


def _sheet_title(name: str, used: set[str]) -> str:
    base = re.sub(r"[\[\]:*?/\\]", "", name)[:28] or "Method"
    t, n = base, 2
    while t in used:
        t, n = f"{base[:25]}_{n}", n + 1
    used.add(t)
    return t


def write_workbook(out: Path, methods: list[dict[str, Any]], currency: str) -> list[tuple[str, str, Decimal]]:
    wb = openpyxl.Workbook()
    summ = wb.active
    summ.title = "Quantum_Summary"
    summ.append(["Method", "Basis", f"Result ({currency})", "Result cell", "Citation"])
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
            ws.append([spec["label"], float(spec["value"]), "input", spec["citation"]])
            r = ws.max_row
            ws.cell(r, 2).fill = FILL_INPUT
            ws.cell(r, 2).font = FONT_INPUT
            ref[k] = f"B{r}"
        for st in m["steps"]:
            expr = sym[st["op"]].join(ref[a] for a in st["args"])
            formula = f"=ROUND({expr},{st['round_dp']})" if st["round_dp"] is not None else f"={expr}"
            ws.append([st["label"], formula, f"{st['op']}({', '.join(st['args'])})"
                       + (f" round {st['round_dp']} dp" if st["round_dp"] is not None else ""), ""])
            r = ws.max_row
            ref[st["name"]] = f"B{r}"
            expected.append((title, f"B{r}", st["value"]))
        ws.column_dimensions["D"].width = 70
        auto_fit_columns(ws)
        res_cell = ref[m["result_step"]]
        summ.append([m["method"], m["basis"], f"='{title}'!{res_cell}", f"{title}!{res_cell}", m["citation"]])
        summ.cell(idx, 5).alignment = Alignment(wrap_text=True)
        expected.append(("Quantum_Summary", f"C{idx}", m["result"]))
    auto_fit_columns(summ)
    wb.save(str(out))
    return expected


def main() -> None:
    ap = argparse.ArgumentParser(description="Cited, step-by-step delay quantum (HOOH, prolongation, productivity).")
    ap.add_argument("--config-json")
    ap.add_argument("--out", default="Delay_Quantum.xlsx")
    args = ap.parse_args()
    if not args.config_json:
        print("[AGENT_SCHEMA_REQUIRED] Write a QuantumContract (see references/quantum-recipes.md) and pass --config-json.",
              file=sys.stderr)
        sys.exit(4)
    cfg = json.loads(Path(args.config_json).read_text(encoding="utf-8-sig"))
    try:
        currency = str(cfg.get("currency") or "")
        _gate(bool(currency), "currency is required (as stated in the contract).")
        methods = [evaluate_method(m) for m in (cfg.get("methods") or [])]
        _gate(bool(methods), "at least one method is required.")
    except GateError as exc:
        print(str(exc), file=sys.stderr)
        sys.exit(3)
    out = Path(args.out)
    expected = write_workbook(out, methods, currency)
    rec = reconcile_cells(out, expected)
    status = "ok" if rec["status"] in ("ok", "NOT_VERIFIED") else "RECONCILIATION_MISMATCH"
    res = {
        "status": status, "currency": currency, "workbook": str(out),
        "methods": [{"method": m["method"], "result": str(m["result"]),
                     "steps": {s["name"]: str(s["value"]) for s in m["steps"]}} for m in methods],
        "formula_verification": rec,
        "eitl_next_question": "Which method will the claim rely on? Courts and boards differ on HOOH formulas. "
                              "A) The method the contract or governing law prescribes  B) The method with the best "
                              "contemporaneous records  C) Present the range and let the Engineer choose",
    }
    print(json.dumps(res, ensure_ascii=False, indent=2))
    if status != "ok":
        sys.exit(5)


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
