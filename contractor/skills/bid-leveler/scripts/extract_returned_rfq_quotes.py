#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""Extract returned subcontractor RFQ workbooks and flag every change a bidder made to the issued RFQ.

Layout is read, never guessed:
- An RFQ issued by `generate_rfq_packages.py` is recognised by its own definition (sheet `RFQ_BOQ_Pricing` whose
  first header cell is `Master_BOQ_ID`, columns in the order the packager writes them).
- Any other layout (a bidder's own template, a re-saved file, a client RFQ form) is read only through a declared
  `--layout-json` entry for that file: sheet, first data row and the column of each field; a workbook priced on several
  sheets declares them all under `sheets: [...]` (each with an optional `bill` label that pairs it with the issued
  sheet) and every one is read in the same run. A visible sheet holding numbers that no entry reads is flagged. A file whose layout is
  neither declared nor the issued one stops with exit 3 and one question (which sheet / columns hold the pricing),
  listing the workbook's sheets as options.

Every returned quote is compared EXACTLY with the issued RFQ: description, unit, quantity, item code, rows deleted,
rows added, rows hidden or un-hidden, hidden columns and hidden sheets holding numbers, and issued formulas the bidder
typed over. Each difference is a flag with both cells cited (the leveler and the Engineer decide what it means).

It never invents commercial facts: currency, FX, VAT basis, loadings and the plug rule are left for the Agent to
cite from each quotation (or confirm with the Engineer) in the leveling config. A line whose rate cannot be read
cleanly (one of supply / install blank, or a zero rate) is passed on with `extraction_flags`, so the leveler asks
for that rate instead of guessing it.
"""

from __future__ import annotations

import argparse
import json
import sys
from collections import Counter
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_eitl import NeedsEngineer, Question, emit_needs_engineer  # noqa: E402
from qs_excel_engine import _same_sheet_number  # noqa: E402
from qs_excel_engine import to_decimal as _to_decimal_config  # noqa: E402

ISSUED_SHEET = "RFQ_BOQ_Pricing"
ISSUED_FIRST_HEADER = "Master_BOQ_ID"
# The column order `generate_rfq_packages.py` writes (a definition of the issued file, not a guess about others).
ISSUED_LAYOUT = {
    "sheet": ISSUED_SHEET, "header_row": 1, "first_data_row": 2,
    "columns": {"master_boq_id": 1, "item_code": 2, "description": 3, "unit": 4, "quantity": 5, "supply_rate": 6,
                "install_rate": 7, "combined_rate": 8, "amount": 9, "brand": 10},
}
FIELDS = ("master_boq_id", "item_code", "description", "unit", "quantity", "supply_rate", "install_rate",
          "combined_rate", "amount", "brand")


def to_decimal(val: Any) -> Decimal | None:
    """Cell value from an external workbook. Numeric cells are exact; a number typed as text is parsed only when its
    decimal mark is unambiguous ("auto"): '1.250' or '1,250' returns None and is reported, never read as 1.25 or 1250."""
    return _to_decimal_config(val, None, "auto")


def _col(v: Any) -> int:
    if isinstance(v, int):
        return v
    s = str(v or "").strip()
    return int(s) if s.isdigit() else (column_index_from_string(s.upper()) if s else 0)


def _layout_question(path: Path, role: str, wb: Any) -> Question:
    opts = []
    for ws in wb.worksheets:
        first = next((" | ".join(str(c) for c in row if c is not None)[:80]
                      for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row or 1, 30), values_only=True)
                      if any(c is not None for c in row)), "")
        opts.append({"value": ws.title, "label": f"{ws.sheet_state}; first filled row: {first}",
                     "source": {"type": "document", "file": path.name, "locator": f"sheet '{ws.title}'"}})
    return Question(
        f"rfq_layout[{path.name}]",
        f"The {role} '{path.name}' is not in the issued RFQ layout, so its pricing columns cannot be read without a "
        "declaration (reading the wrong column would level the wrong prices).",
        f"Which sheet(s) of '{path.name}' hold the {role} pricing (every priced sheet is read in one run), and which "
        "columns hold the line key (Master BOQ ID or item code), description, unit, quantity and rate(s)? (The Agent "
        "records it in --layout-json, one entry per sheet under `sheets`.)",
        f"أي ورقة في '{path.name}' تحتوي التسعير، وما الأعمدة التي تحمل مفتاح البند (رقم البند) والوصف والوحدة والكمية "
        "والسعر؟ (يسجلها الوكيل في --layout-json.)",
        opts,
        "DECISIVE",
    )


def _one_sheet_layout(path: Path, role: str, declared: dict[str, Any], wb_f: Any) -> dict[str, Any]:
    cols = {k: _col(v) for k, v in (declared.get("columns") or {}).items() if k in FIELDS and v}
    sheet = declared.get("sheet")
    missing = [k for k in ("description", "unit", "quantity") if not cols.get(k)]
    if not cols.get("master_boq_id") and not cols.get("item_code"):
        missing.append("master_boq_id or item_code")
    if not any(cols.get(k) for k in ("supply_rate", "install_rate", "combined_rate")) and role != "issued RFQ":
        missing.append("a rate column")
    if sheet not in wb_f.sheetnames or not declared.get("first_data_row") or missing:
        q = _layout_question(path, role, wb_f)
        raise NeedsEngineer([{"field": q.field, "question": q.as_dict(),
                              "reason": f"'{q.field}' declaration is incomplete (sheet {sheet!r}, first_data_row "
                                        f"{declared.get('first_data_row')!r}, missing {missing})"}])
    return {"sheet": sheet, "bill": str(declared.get("bill") or sheet), "first_data_row": int(declared["first_data_row"]),
            "last_data_row": int(declared["last_data_row"]) if declared.get("last_data_row") else None,
            "columns": cols, "declared": True}


def _resolve_layout(path: Path, role: str, declared: dict[str, Any] | None, wb_f: Any) -> list[dict[str, Any]]:
    """Every priced sheet of this file: the declared layout (one sheet, or `sheets: [...]` for a workbook priced on
    several sheets), or the issued layout when the file is the issued format; else exit 3 with the sheets as options."""
    if declared:
        entries = declared.get("sheets") if isinstance(declared.get("sheets"), list) else [declared]
        out = [_one_sheet_layout(path, role, e, wb_f) for e in entries]
        bills = Counter(o["bill"] for o in out)
        if any(n > 1 for n in bills.values()):
            q = _layout_question(path, role, wb_f)
            raise NeedsEngineer([{"field": q.field, "question": q.as_dict(),
                                  "reason": f"'{q.field}' declares the same bill label twice ({dict(bills)})"}])
        return out
    if ISSUED_SHEET in wb_f.sheetnames and str(wb_f[ISSUED_SHEET].cell(1, 1).value or "").strip() == ISSUED_FIRST_HEADER:
        return [{**ISSUED_LAYOUT, "bill": ISSUED_SHEET, "last_data_row": None, "declared": False}]
    q = _layout_question(path, role, wb_f)
    raise NeedsEngineer([{"field": q.field, "question": q.as_dict(),
                          "reason": f"'{q.field}' is not declared and the file is not in the issued RFQ layout"}])


def _read_all(layouts: list[dict[str, Any]], wb_v: Any, wb_f: Any) -> dict[str, Any]:
    """Lines of every declared sheet in one pass. With more than one sheet the line key is `bill::key`, so item numbers
    that restart per bill never collide; a sheet's layout is kept on each line for its cell citations."""
    multi = len(layouts) > 1
    lines: list[dict[str, Any]] = []
    hidden_cols: list[str] = []
    keyless: list[str] = []
    got: dict[str, Any] = {}
    for lay in layouts:
        got = _read_lines(lay, wb_v, wb_f)
        keyless.extend(got["keyless_lines"])
        for ln in got["lines"]:
            if multi and not ln["master_boq_id"]:
                ln["key"] = f"{lay['bill']}::{ln['key']}"
            ln["layout"] = lay
            lines.append(ln)
        hidden_cols.extend(got["hidden_column_numbers"])
    read = {lay["sheet"] for lay in layouts}
    # Every other visible sheet that holds numbers beside text is reported: a second priced sheet is never skipped
    # silently (the Agent declares it under `sheets`, or the Engineer confirms it is not pricing).
    unread = []
    for ws in wb_v.worksheets:
        if ws.title in read or ws.sheet_state != "visible":
            continue
        nums = sum(1 for row in ws.iter_rows(values_only=True) for x in row
                   if isinstance(x, (int, float)) and not isinstance(x, bool) and x != 0)
        if nums:
            unread.append({"sheet": ws.title, "non_zero_numbers": nums})
    return {"lines": lines, "hidden_column_numbers": hidden_cols, "hidden_sheets": got.get("hidden_sheets", []),
            "unread_sheets_with_numbers": unread, "keyless_lines": keyless}


def _read_lines(layout: dict[str, Any], wb_v: Any, wb_f: Any) -> dict[str, Any]:
    ws_v = wb_v[layout["sheet"]]
    ws_f = wb_f[layout["sheet"]]
    cols = layout["columns"]
    last = layout.get("last_data_row") or ws_v.max_row
    lines: list[dict[str, Any]] = []
    keyless: list[str] = []
    for r in range(int(layout["first_data_row"]), last + 1):
        def v(fld: str, _r: int = r) -> Any:
            c = cols.get(fld)
            return ws_v.cell(_r, c).value if c else None

        def f(fld: str, _r: int = r) -> Any:
            c = cols.get(fld)
            return ws_f.cell(_r, c).value if c else None

        mid = str(v("master_boq_id") or "").strip()
        code = str(v("item_code") or "").strip()
        key = mid or (code if not cols.get("master_boq_id") else "")
        if not key:
            # A line with a quantity or a rate but no key cannot be paired; it is reported, never dropped silently.
            nums = [fld for fld in ("quantity", "supply_rate", "install_rate", "combined_rate", "amount")
                    if isinstance(v(fld), (int, float)) and not isinstance(v(fld), bool) and v(fld) != 0]
            if nums and str(v("description") or "").strip():
                keyless.append(f"{layout['sheet']}!R{r} ({', '.join(nums)}): {str(v('description'))[:60]!r}")
            continue
        rd = ws_f.row_dimensions.get(r)
        lines.append({
            "row": r, "key": key, "master_boq_id": mid, "item_code": code,
            "description": str(v("description") or "").strip(), "unit": str(v("unit") or "").strip(),
            "quantity": to_decimal(v("quantity")),
            "supply": v("supply_rate"), "install": v("install_rate"), "combined": v("combined_rate"),
            "combined_formula": f("combined_rate"), "amount": v("amount"), "amount_formula": f("amount"),
            "brand": str(v("brand") or "").strip(), "hidden": bool(rd and rd.hidden),
        })
    hidden_cols: list[int] = []
    for key_c, dim in ws_f.column_dimensions.items():
        if dim.hidden:
            lo = int(dim.min or column_index_from_string(key_c))
            hidden_cols.extend(range(lo, int(dim.max or lo) + 1))
    hidden_col_numbers = []
    for c in sorted(set(hidden_cols)):
        for r in range(1, (ws_v.max_row or 0) + 1):
            val = ws_v.cell(r, c).value
            if isinstance(val, (int, float)) and not isinstance(val, bool) and val != 0:
                hidden_col_numbers.append(f"{layout['sheet']}!{get_column_letter(c)}{r}={val}")
    hidden_sheets = []
    for ws in wb_v.worksheets:
        if ws.sheet_state != "visible":
            nums = sum(1 for row in ws.iter_rows(values_only=True) for x in row
                       if isinstance(x, (int, float)) and not isinstance(x, bool) and x != 0)
            hidden_sheets.append({"sheet": ws.title, "state": ws.sheet_state, "non_zero_numbers": nums})
    return {"lines": lines, "hidden_column_numbers": hidden_col_numbers, "hidden_sheets": hidden_sheets,
            "keyless_lines": keyless}


def extract_quotes(
    master_rfq_xlsx: Path,
    vendor_files: list[tuple[str, Path]],
    package_code: str,
    layouts: dict[str, Any] | None = None,
) -> dict[str, Any]:
    layouts = layouts or {}
    wb_m = openpyxl.load_workbook(str(master_rfq_xlsx), data_only=True)
    wb_mf = openpyxl.load_workbook(str(master_rfq_xlsx), data_only=False)
    try:
        base_layouts = _resolve_layout(master_rfq_xlsx, "issued RFQ", layouts.get(master_rfq_xlsx.name), wb_mf)
        base = _read_all(base_layouts, wb_m, wb_mf)
    finally:
        wb_m.close()
        wb_mf.close()

    # Lines are paired by their key. A key that repeats (item numbers restarting per bill, a page header row) is
    # completed by the line's own content (description + unit); a line still ambiguous is NOT paired by order: it is
    # left out of the levelling and returned as a pending item with its cells (the run continues for every other line).
    def _content_key(ln: dict[str, Any]) -> str:
        return f"{ln['key']}#{' '.join(ln['description'].split()).casefold()}|{ln['unit'].strip().casefold()}"

    key_count = Counter(ln["key"] for ln in base["lines"])
    dup_keys = {k for k, n in key_count.items() if n > 1}
    for ln in base["lines"]:
        if ln["key"] in dup_keys:
            ln["key"] = _content_key(ln)
    c2 = Counter(ln["key"] for ln in base["lines"])
    ambiguous = [ln for ln in base["lines"] if c2[ln["key"]] > 1]
    base["lines"] = [ln for ln in base["lines"] if c2[ln["key"]] == 1]
    pending: list[dict[str, Any]] = []
    if ambiguous:
        q = _layout_question(master_rfq_xlsx, "issued RFQ", openpyxl.load_workbook(str(master_rfq_xlsx), read_only=False))
        q.field = f"rfq_layout[{master_rfq_xlsx.name}].key"
        cells_txt = ", ".join(f"{ln['layout']['sheet']}!R{ln['row']}" for ln in ambiguous[:10])
        q.en = (f"{len(ambiguous)} lines of '{master_rfq_xlsx.name}' repeat both their key and their content ({cells_txt}"
                f"{' ...' if len(ambiguous) > 10 else ''}), so they are not levelled. Which column holds a key that is "
                "unique per line (e.g. Master_BOQ_ID), or are these rows not priceable lines (a page header)?")
        q.ar = (f"{len(ambiguous)} بنداً في '{master_rfq_xlsx.name}' تكرر مفتاحها ومحتواها ({cells_txt})، فلم تُقارن. أي عمود "
                "يحمل مفتاحاً فريداً لكل بند، أم أن هذه الصفوف ليست بنوداً (ترويسة صفحة)؟")
        q.impact = "MATERIAL"
        pending.append({"field": q.field, "question": q.as_dict(),
                        "reason": f"'{q.field}' repeats for {len(ambiguous)} lines"})
    boq_items: list[dict[str, Any]] = []
    baseline_by_key: dict[str, dict[str, Any]] = {}
    lines_without_quantity: list[str] = []
    for ln in base["lines"]:
        baseline_by_key[ln["key"]] = ln
        if ln["quantity"] is None:
            lines_without_quantity.append(ln["key"])  # rate-only line: reported, cannot be levelled on a total
            continue
        boq_items.append({"master_boq_id": ln["key"], "item_code": ln["item_code"], "description": ln["description"],
                          "unit": ln["unit"], "quantity": str(ln["quantity"])})

    bidders: list[dict[str, Any]] = []
    log: list[dict[str, Any]] = []

    def _cell(p: Path, ln: dict[str, Any], fld: str) -> str:
        lay = ln["layout"]
        c = lay["columns"].get(fld)
        return f"{p.name} {lay['sheet']}!{get_column_letter(c)}{ln['row']}" if c else f"{p.name} {lay['sheet']}!R{ln['row']}"

    def bcell(fld: str, ln: dict[str, Any]) -> str:
        return _cell(master_rfq_xlsx, ln, fld)

    for v_name, v_path in vendor_files:
        wb_vf = openpyxl.load_workbook(str(v_path), data_only=False)
        wb_v = openpyxl.load_workbook(str(v_path), data_only=True)
        try:
            v_layouts = _resolve_layout(v_path, f"returned quote of {v_name}",
                                        layouts.get(v_path.name) or layouts.get(v_name), wb_vf)
            got = _read_all(v_layouts, wb_v, wb_vf)
        finally:
            wb_v.close()
            wb_vf.close()

        def vcell(fld: str, ln: dict[str, Any], _p: Path = v_path) -> str:
            return _cell(_p, ln, fld)

        def alert(kind: str, key: str, _v: str = v_name, **kw: Any) -> None:
            log.append({"bidder": _v, "master_boq_id": key, "type": kind, **kw})

        for ln in got["lines"]:
            if ln["key"] in dup_keys:
                ln["key"] = _content_key(ln)
        amb_keys = {ln["key"] for ln in ambiguous}
        got["lines"] = [ln for ln in got["lines"] if ln["key"] not in amb_keys]
        by_key: dict[str, dict[str, Any]] = {}
        for ln in got["lines"]:
            if ln["key"] in by_key:
                alert("ROW_DUPLICATED", ln["key"], vendor_cells=[vcell("description", by_key[ln["key"]]),
                                                                  vcell("description", ln)])
                continue
            by_key[ln["key"]] = ln
        for key, b in baseline_by_key.items():
            if key not in by_key:
                alert("ROW_DELETED", key, baseline_cell=bcell("description", b),
                      detail="The issued line is missing from the returned quote.")
        quoted_items: list[dict[str, Any]] = []
        for key, ln in by_key.items():
            b = baseline_by_key.get(key)
            if b is None:
                alert("ROW_ADDED", key, vendor_cell=vcell("description", ln),
                      detail=f"Line not in the issued RFQ: {ln['description'][:80]!r}")
                continue
            # Exact comparisons; they only flag (the Engineer decides what a difference means).
            if ln["unit"] != b["unit"]:
                alert("UNIT_TAMPERED", key, baseline=b["unit"], vendor=ln["unit"],
                      baseline_cell=bcell("unit", b), vendor_cell=vcell("unit", ln))
            if ln["description"] != b["description"]:
                alert("DESCRIPTION_TAMPERED", key, baseline=b["description"], vendor=ln["description"],
                      baseline_cell=bcell("description", b), vendor_cell=vcell("description", ln),
                      whitespace_only=" ".join(ln["description"].split()) == " ".join(b["description"].split()))
            q_l, q_b = ln["quantity"], b["quantity"]
            same_q = (q_l is None and q_b is None) or (q_l is not None and q_b is not None and _same_sheet_number(q_l, q_b))
            if not same_q:  # includes a quantity written on a line issued without one (stored doubles at 15 digits)
                alert("QTY_TAMPERED", key, baseline=str(b["quantity"]),
                      vendor=None if ln["quantity"] is None else str(ln["quantity"]),
                      baseline_cell=bcell("quantity", b), vendor_cell=vcell("quantity", ln))
            if b["item_code"] and ln["layout"]["columns"].get("item_code") and ln["item_code"] != b["item_code"]:
                alert("ITEM_CODE_CHANGED", key, baseline=b["item_code"], vendor=ln["item_code"],
                      baseline_cell=bcell("item_code", b), vendor_cell=vcell("item_code", ln))
            if ln["hidden"] != b["hidden"]:
                alert("ROW_HIDDEN_IN_QUOTE" if ln["hidden"] else "ROW_UNHIDDEN_IN_QUOTE", key,
                      vendor_cell=vcell("description", ln), baseline_cell=bcell("description", b))
            if isinstance(b["amount_formula"], str) and b["amount_formula"].startswith("=") and not (
                    isinstance(ln["amount_formula"], str) and ln["amount_formula"].startswith("=")) \
                    and ln["amount"] is not None:
                alert("ISSUED_FORMULA_OVERTYPED", key, baseline=b["amount_formula"], vendor=ln["amount"],
                      vendor_cell=vcell("amount", ln))

            sup_r, ins_r = to_decimal(ln["supply"]), to_decimal(ln["install"])
            comb_r = to_decimal(ln["combined"])
            comb_typed = not (isinstance(ln["combined_formula"], str) and ln["combined_formula"].startswith("="))
            raw_cell = ln["combined"] if (sup_r is None and ins_r is None and comb_typed) else None
            raw_rate: Decimal | str | None = None
            flags: list[str] = []
            if sup_r is not None and ins_r is not None:
                raw_rate = sup_r + ins_r
            elif sup_r is not None or ins_r is not None:
                if ln["layout"]["columns"].get("supply_rate") and ln["layout"]["columns"].get("install_rate"):
                    flags.append("SUPPLY_RATE_BLANK" if sup_r is None else "INSTALL_RATE_BLANK")
                else:
                    raw_rate = sup_r if sup_r is not None else ins_r  # the declared layout has one rate column
            elif comb_typed and comb_r is not None:
                raw_rate = comb_r
            elif raw_cell not in (None, ""):
                raw_rate = str(raw_cell)  # text such as "Incl." / "N/A": the leveler asks what it means
            texts = [str(x).strip() for x in (ln["supply"], ln["install"])
                     if isinstance(x, str) and x.strip() and to_decimal(x) is None]
            if texts:
                # "Incl." typed in the supply or install column: the leveler asks for the rate, never reads it as 0
                raw_rate = None
                flags = [f"NON_NUMERIC_RATE_TEXT: {' | '.join(texts)}"]
            if isinstance(raw_rate, Decimal) and raw_rate == 0:
                flags.append("ZERO_RATE")
            prt_amt = to_decimal(ln["amount"])
            item = {
                "master_boq_id": key,
                "quoted_item_code": ln["item_code"],
                "quoted_description": ln["description"],
                "quoted_unit": ln["unit"],
                "quoted_qty": None if ln["quantity"] is None else str(ln["quantity"]),
                "raw_rate": None if raw_rate is None else str(raw_rate),
                "supply_rate": None if sup_r is None else str(sup_r),
                "install_rate": None if ins_r is None else str(ins_r),
                "printed_amount": None if prt_amt is None else str(prt_amt),
                "printed_amount_is_formula": isinstance(ln["amount_formula"], str) and ln["amount_formula"].startswith("="),
                "proposed_brand": ln["brand"],
                "source_cell": vcell("description", ln),
                "hidden_row": ln["hidden"],
            }
            if flags:
                item["extraction_flags"] = flags
            quoted_items.append(item)
        for cell in got["hidden_column_numbers"]:
            alert("HIDDEN_COLUMN_WITH_NUMBERS", "", vendor_cell=f"{v_path.name} {cell}")
        for kl in got["keyless_lines"]:
            alert("LINE_WITHOUT_KEY_NOT_PAIRED", "", vendor_cell=f"{v_path.name} {kl}",
                  detail="A priced line with no item key cannot be paired with the issued RFQ; confirm what it is.")
        for us in got["unread_sheets_with_numbers"]:
            alert("SHEET_WITH_NUMBERS_NOT_READ", "", vendor_cell=f"{v_path.name} sheet '{us['sheet']}'",
                  detail=(f"{us['non_zero_numbers']} non-zero numbers on a sheet the declared layout does not read; "
                          "declare it under `sheets` if it holds pricing, or confirm it does not."))
        for hs in got["hidden_sheets"]:
            if hs["non_zero_numbers"]:
                alert("HIDDEN_SHEET_WITH_NUMBERS", "", vendor_cell=f"{v_path.name} sheet '{hs['sheet']}' ({hs['state']})",
                      detail=f"{hs['non_zero_numbers']} non-zero numbers")

        # currency / fx_to_base / prices_include_vat / loadings are Facts the Agent cites from this quotation.
        bidders.append({
            "name": v_name,
            "source_file": v_path.name,
            "layout": {"sheets": [lay["sheet"] for lay in v_layouts], "declared": all(lay["declared"] for lay in v_layouts)},
            "sheets_read": [{"sheet": lay["sheet"], "bill": lay["bill"],
                             "lines": sum(1 for x in got["lines"] if x["layout"] is lay)} for lay in v_layouts],
            "quoted_items": quoted_items,
        })

    return {
        "package_code": package_code,
        "boq_items": boq_items,
        "bidders": bidders,
        "stealth_rfq_tampering_alerts": log,
        "lines_without_quantity_not_levelled": lines_without_quantity,
        "issued_lines_without_key_not_levelled": base.get("keyless_lines", []),
        "issued_lines_with_ambiguous_key_not_levelled": [f"{ln['layout']['sheet']}!R{ln['row']} {ln['key'][:60]!r}"
                                                         for ln in ambiguous],
        "result_status": "PROVISIONAL" if pending else "COMPLETE",
        "pending_confirmations": pending,
        "issued_sheets_read": [{"sheet": lay["sheet"], "bill": lay["bill"]} for lay in base_layouts],
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Extract returned subcontractor RFQ .xlsx files into leveling JSON.")
    parser.add_argument("--baseline-rfq", required=True, help="RFQ .xlsx as issued (from boq-packager or the client)")
    parser.add_argument("--vendor", action="append", required=True, help="VendorName=path/to/returned_rfq.xlsx (repeatable)")
    parser.add_argument("--package-code", required=True)
    parser.add_argument("--out-json", required=True)
    parser.add_argument("--layout-json", help="Declared layout per file name (or vendor name): sheet, first_data_row, "
                                              "columns {master_boq_id|item_code, description, unit, quantity, "
                                              "supply_rate, install_rate, combined_rate, amount, brand}")
    parser.add_argument("--language", choices=["en", "ar"], help="Engineer's language for the NEEDS_ENGINEER envelope")
    args = parser.parse_args()

    v_list: list[tuple[str, Path]] = []
    for v_arg in args.vendor:
        if "=" not in v_arg:
            print(f"[FAIL] --vendor must be 'VendorName=path.xlsx', got: {v_arg}", file=sys.stderr)
            sys.exit(2)
        nm, p_s = v_arg.split("=", 1)
        v_list.append((nm.strip(), Path(p_s.strip())))
    layouts = json.loads(Path(args.layout_json).read_text(encoding="utf-8-sig")) if args.layout_json else {}

    try:
        payload = extract_quotes(Path(args.baseline_rfq), v_list, args.package_code, layouts)
    except NeedsEngineer as err:
        emit_needs_engineer(err, language=args.language)
    out_p = Path(args.out_json)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    out_p.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    alerts = payload["stealth_rfq_tampering_alerts"]
    print(json.dumps({"status": "ok", "leveling_json": str(out_p), "vendors_parsed": len(v_list),
                      "tampering_alerts": len(alerts),
                      "alerts_by_type": {t: sum(1 for a in alerts if a["type"] == t) for t in sorted({a["type"] for a in alerts})}},
                     indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
