#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""CharterQS Subcontractor RFQ Workbook Schema Contract (Pass 2 reader).

Zero-hardcode rule: a Main Contractor's RFQ can have any sheet names, header rows, column order,
languages and quantity tokens. The Host Agent inspects the Pass-1 structural X-ray
(`--probe`) and synthesizes an `RfqWorkbookContract` JSON. This module only executes that contract.

The single exception is CharterQS's OWN `boq-packager` RFQ output, whose layout is defined by this
repository (sheet `RFQ_BOQ_Pricing`, header cell A1 `Master_BOQ_ID`). That layout is recognised by its
structural signature, never by guessing a third-party template.

Columns may be given as 1-based numbers (5) or as Excel column letters ("E", "AA"); anything else is refused with a
clear [AGENT_SCHEMA_REQUIRED] message naming the key, never read as column 0.

Hidden structure is reported in every pass: rows hidden in the RFQ (and hidden sheets / columns the contract reads)
are listed by `hidden_structure()` for the probe and flagged `HIDDEN_ROW` on every pricing row they hold, so a priced
line the Main Contractor has hidden is never silently priced or silently skipped.

Contract shape (column numbers are 1-based, or Excel letters):
{
  "pricing": {
    "sheets": [{"sheet_name": "Bill2", "first_data_row": 5, "last_data_row": null,
                "columns": {"id_col": 1, "code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4,
                            "supply_rate_col": null, "install_rate_col": null, "rate_col": 5,
                            "amount_col": 6, "brand_col": null}}],
    "lump_sum_qty_tokens": ["Item"],          # quantity cells that mean "one lump sum" (agent-confirmed)
    "row_kind_overrides": {"24.01": "PROVISIONAL_SUM"}
  },
  "attendance": {...}   # optional, see audit_main_contractor_rfq.py
}
"""

from __future__ import annotations

import json
import re
import unicodedata
from dataclasses import asdict, dataclass, field
from decimal import Decimal
from pathlib import Path
from typing import Any

from openpyxl.utils import column_index_from_string, get_column_letter

from qs_excel_engine import to_decimal as _to_decimal_config


def to_decimal(val):  # noqa: F811
    """Cell value from an external workbook. Numeric cells are exact; a number typed as text is parsed only when its
    decimal mark is unambiguous ("auto"): '1.250' or '1,250' returns None and is reported, never read as 1.25 or 1250."""
    return _to_decimal_config(val, None, "auto")

ROW_KINDS = (
    "MEASURED",
    "LUMP_SUM",
    "RATE_ONLY",
    "PROVISIONAL_SUM",
    "PERCENTAGE_ADJUSTMENT",
    "DAYWORK",
    "EXCLUDED",
)
NATIVE_SHEET = "RFQ_BOQ_Pricing"
NATIVE_ATT_SHEET = "Instructions_&_Attendance"
NATIVE_SIGNATURE = "Master_BOQ_ID"


class AgentSchemaRequired(Exception):
    """Raised when a third-party workbook is supplied without an agent-synthesized contract."""


def norm_text(val: Any) -> str:
    """Unicode-normalised, whitespace-collapsed, case-folded text (language-agnostic comparison key)."""
    s = unicodedata.normalize("NFKC", str(val or ""))
    return re.sub(r"\s+", " ", s).strip().casefold()


@dataclass
class RfqRow:
    sheet: str
    row: int
    item_code: str
    line_key: str
    description: str
    unit: str
    qty_raw: Any
    quantity: str | None
    row_kind: str
    prefilled_rate: str | None = None
    prefilled_amount: str | None = None
    rate_cells_with_formulas: list[str] = field(default_factory=list)
    amount_formula: str = ""
    flags: list[str] = field(default_factory=list)

    def citation(self, file_name: str) -> str:
        return f"[{file_name} - Sheet {self.sheet} - Row {self.row}]"

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def native_contract(wb: Any) -> dict[str, Any] | None:
    """Return the contract for CharterQS's own boq-packager RFQ layout, or None for any other workbook."""
    if NATIVE_SHEET not in wb.sheetnames:
        return None
    if str(wb[NATIVE_SHEET].cell(1, 1).value or "").strip() != NATIVE_SIGNATURE:
        return None
    contract: dict[str, Any] = {
        "pricing": {
            "sheets": [
                {
                    "sheet_name": NATIVE_SHEET,
                    "first_data_row": 2,
                    "last_data_row": None,
                    "columns": {
                        "id_col": 1, "code_col": 2, "description_col": 3, "unit_col": 4, "qty_col": 5,
                        "supply_rate_col": 6, "install_rate_col": 7, "rate_col": None,
                        "amount_col": 9, "brand_col": 10,
                    },
                }
            ],
            "lump_sum_qty_tokens": [],
            "row_kind_overrides": {},
            # The tax basis of the rates is never assumed from the layout: these header cells are shown to the
            # agent, who cites them (or asks the Engineer) for the `rates_tax_basis` Fact.
            "rates_tax_basis_evidence_cells": [f"{NATIVE_SHEET}!F1", f"{NATIVE_SHEET}!G1"],
        }
    }
    if NATIVE_ATT_SHEET in wb.sheetnames:
        contract["attendance"] = {
            "kind": "xlsx_allocation_text",
            "sheet_name": NATIVE_ATT_SHEET,
            "header_cell_values": ["Responsibility / Attendance Item", "Attendance Item"],
            "item_col": 1,
            "allocation_col": 2,
        }
    return contract


def load_contract(schema_json: Path | None, wb: Any) -> tuple[dict[str, Any], str]:
    if schema_json is not None:
        return json.loads(Path(schema_json).read_text(encoding="utf-8-sig")), "agent_schema"
    nat = native_contract(wb)
    if nat is not None:
        return nat, "charterqs_native_layout"
    raise AgentSchemaRequired(
        "[AGENT_SCHEMA_REQUIRED] This RFQ is not a CharterQS boq-packager workbook. Run with --probe, "
        "read the structural X-ray, and pass an RfqWorkbookContract via --schema-json."
    )


def col_index(value: Any, key: str = "column", where: str = "") -> int:
    """1-based column index from a number (5, "5") or an Excel column letter ("E", "aa"). None / "" -> 0 (not mapped).
    Anything else raises AgentSchemaRequired naming the key, so a typo is never read as 'no column'."""
    if value is None or (isinstance(value, str) and not value.strip()):
        return 0
    if isinstance(value, bool):
        raise AgentSchemaRequired(f"[AGENT_SCHEMA_REQUIRED] {where}{key} = {value!r} is not a column: give a 1-based number or an Excel letter (A, B, AA).")
    if isinstance(value, int):
        n = value
    else:
        txt = str(value).strip()
        if re.fullmatch(r"\d+", txt):
            n = int(txt)
        elif re.fullmatch(r"[A-Za-z]{1,3}", txt):
            try:
                n = column_index_from_string(txt.upper())
            except ValueError:
                n = -1
        else:
            n = -1
    if n < 1 or n > 16384:
        raise AgentSchemaRequired(f"[AGENT_SCHEMA_REQUIRED] {where}{key} = {value!r} is not a column: give a 1-based number (1..16384) "
                                  "or an Excel column letter (A, B, AA).")
    return n


def _col(cols: dict[str, Any], key: str, where: str = "") -> int:
    return col_index(cols.get(key), f"columns.{key}", where)


def row_hidden(ws: Any, r: int) -> bool:
    dim = ws.row_dimensions.get(r) if hasattr(ws.row_dimensions, "get") else None
    return bool(dim is not None and (dim.hidden or (dim.height is not None and float(dim.height) == 0.0)))


def hidden_structure(wb: Any) -> dict[str, Any]:
    """Hidden sheets, rows and columns of a workbook (formula view), for the probe and every later pass."""
    out: dict[str, Any] = {"hidden_sheets": [], "hidden_rows": {}, "hidden_columns": {}}
    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            out["hidden_sheets"].append({"sheet": ws.title, "state": ws.sheet_state})
        rows = sorted(r for r, d in ws.row_dimensions.items() if d.hidden or (d.height is not None and float(d.height) == 0.0))
        if rows:
            out["hidden_rows"][ws.title] = rows
        cols = sorted(k for k, d in ws.column_dimensions.items() if d.hidden)
        if cols:
            out["hidden_columns"][ws.title] = cols
    return out


def _cell_is_formula(v: Any) -> bool:
    return isinstance(v, str) and v.startswith("=")


def read_pricing_rows(wb_f: Any, wb_v: Any, contract: dict[str, Any]) -> tuple[list[RfqRow], dict[str, Any]]:
    """Execute the pricing block of the contract. Returns rows plus structural diagnostics."""
    pricing = contract.get("pricing") or {}
    sheets = pricing.get("sheets") or []
    if not sheets:
        raise AgentSchemaRequired("[AGENT_SCHEMA_REQUIRED] contract.pricing.sheets must list at least one priced sheet.")
    lump_tokens = {norm_text(t) for t in (pricing.get("lump_sum_qty_tokens") or []) if norm_text(t)}
    overrides = {str(k).strip(): str(v).strip().upper() for k, v in (pricing.get("row_kind_overrides") or {}).items()}
    blank_kind = str(pricing.get("blank_qty_kind") or "").strip().upper()
    if blank_kind and blank_kind not in ROW_KINDS:
        raise ValueError(f"blank_qty_kind {blank_kind!r} is not one of {list(ROW_KINDS)}")
    bad_kinds = sorted({v for v in overrides.values() if v not in ROW_KINDS})
    if bad_kinds:
        raise ValueError(f"row_kind_overrides uses unknown kinds {bad_kinds}; allowed: {list(ROW_KINDS)}")

    rows: list[RfqRow] = []
    unmapped_qty_tokens: dict[str, int] = {}
    missing_sheets: list[str] = []
    hidden_cols_used: dict[str, list[str]] = {}
    hidden_sheets_used: list[str] = []
    for spec in sheets:
        sname = str(spec.get("sheet_name") or "")
        if sname not in wb_f.sheetnames:
            missing_sheets.append(sname)
            continue
        ws_f, ws_v = wb_f[sname], wb_v[sname]
        cols = spec.get("columns") or {}
        where = f"pricing.sheets['{sname}']."
        id_c = _col(cols, "id_col", where) or _col(cols, "code_col", where)
        code_c = _col(cols, "code_col", where) or id_c
        desc_c, unit_c, qty_c = _col(cols, "description_col", where), _col(cols, "unit_col", where), _col(cols, "qty_col", where)
        rate_cols = [c for c in (_col(cols, "supply_rate_col", where), _col(cols, "install_rate_col", where), _col(cols, "rate_col", where)) if c]
        amt_c = _col(cols, "amount_col", where)
        hid_cols = {k for k, d in ws_f.column_dimensions.items() if d.hidden}
        used_hidden = sorted({get_column_letter(c) for c in [id_c, desc_c, qty_c, amt_c, *rate_cols] if c} & hid_cols)
        if used_hidden:
            hidden_cols_used[sname] = used_hidden
        if ws_f.sheet_state != "visible":
            hidden_sheets_used.append(sname)
        if not id_c or not qty_c or not rate_cols:
            raise ValueError(f"Sheet '{sname}': columns.id_col/code_col, qty_col and at least one rate column are required.")
        if spec.get("first_data_row") is None:
            raise AgentSchemaRequired(f"[AGENT_SCHEMA_REQUIRED] Sheet '{sname}': first_data_row must be stated in the "
                                      "contract (read it from the probe); there is no default header depth.")
        first = int(spec["first_data_row"])
        last = int(spec.get("last_data_row") or ws_f.max_row)
        for r in range(first, min(last, ws_f.max_row) + 1):
            code = str(ws_v.cell(r, id_c).value if ws_v.cell(r, id_c).value is not None else "").strip()
            if not code:
                continue
            item_code = str(ws_v.cell(r, code_c).value or code).strip()
            desc = str(ws_v.cell(r, desc_c).value or "").strip() if desc_c else ""
            unit = str(ws_v.cell(r, unit_c).value or "").strip() if unit_c else ""
            qraw = ws_v.cell(r, qty_c).value
            qdec = to_decimal(qraw)
            flags: list[str] = []
            if code in overrides:
                kind = overrides[code]
            elif qdec is not None and qdec > 0:
                kind = "MEASURED"
            elif isinstance(qraw, str) and norm_text(qraw) in lump_tokens:
                kind = "LUMP_SUM"
                qdec = Decimal("1")
            elif isinstance(qraw, str) and qraw.strip() and qdec is None:
                # A quantity token the contract does not map (e.g. "Item", "Sum", "Rate"): never guessed.
                kind = "UNCLASSIFIED"
                tok = qraw.strip()
                unmapped_qty_tokens[tok] = unmapped_qty_tokens.get(tok, 0) + 1
                flags.append(f"QTY_TOKEN_UNMAPPED:{tok}")
            elif blank_kind:
                kind = blank_kind  # the contract's own, cited rule for rows with a blank or zero quantity
            else:
                kind = "UNCLASSIFIED"
                flags.append("QTY_BLANK_KIND_NOT_DECLARED")
            if kind == "LUMP_SUM" and qdec is None:
                qdec = Decimal("1")
            pre_rate = None
            rate_formula_cells: list[str] = []
            for rc in rate_cols:
                fv = ws_f.cell(r, rc).value
                if _cell_is_formula(fv):
                    rate_formula_cells.append(ws_f.cell(r, rc).coordinate)
                    continue
                dv = to_decimal(ws_v.cell(r, rc).value)
                if dv is not None and dv != 0:
                    pre_rate = str(dv)
            pre_amt = None
            amt_formula = ""
            if amt_c:
                fa = ws_f.cell(r, amt_c).value
                if _cell_is_formula(fa):
                    amt_formula = fa
                else:
                    da = to_decimal(ws_v.cell(r, amt_c).value)
                    if da is not None and da != 0:
                        pre_amt = str(da)
            if pre_rate or pre_amt:
                flags.append("PREFILLED_BY_MAIN_CONTRACTOR")
            if row_hidden(ws_f, r):
                flags.append("HIDDEN_ROW")
            rows.append(
                RfqRow(
                    sheet=sname, row=r, item_code=item_code, line_key=code, description=desc, unit=unit,
                    qty_raw=qraw if not isinstance(qraw, Decimal) else str(qraw),
                    quantity=str(qdec) if qdec is not None else None, row_kind=kind,
                    prefilled_rate=pre_rate, prefilled_amount=pre_amt,
                    rate_cells_with_formulas=rate_formula_cells, amount_formula=amt_formula, flags=flags,
                )
            )

    # Line keys must be unique; when the same code repeats across sheets, qualify it with the sheet name.
    by_key: dict[str, list[RfqRow]] = {}
    for rw in rows:
        by_key.setdefault(rw.line_key, []).append(rw)
    duplicate_within_sheet: list[str] = []
    for key, grp in by_key.items():
        if len(grp) > 1:
            seen_sheets: dict[str, int] = {}
            for rw in grp:
                seen_sheets[rw.sheet] = seen_sheets.get(rw.sheet, 0) + 1
                rw.line_key = f"{rw.sheet}::{key}"
            for s, n in seen_sheets.items():
                if n > 1:
                    duplicate_within_sheet.append(f"{s}::{key}")
                    for rw in grp:
                        if rw.sheet == s:
                            rw.flags.append("DUPLICATE_ITEM_CODE_IN_SHEET")
                            rw.line_key = f"{rw.sheet}::{key}@R{rw.row}"
    diagnostics = {
        "missing_sheets": missing_sheets,
        "unmapped_qty_tokens": unmapped_qty_tokens,
        "duplicate_item_codes_within_sheet": sorted(duplicate_within_sheet),
        "hidden_pricing_rows": [{"line_key": rw.line_key, "sheet": rw.sheet, "row": rw.row, "row_kind": rw.row_kind}
                                for rw in rows if "HIDDEN_ROW" in rw.flags],
        "hidden_columns_read": hidden_cols_used,
        "hidden_sheets_read": hidden_sheets_used,
    }
    return rows, diagnostics
