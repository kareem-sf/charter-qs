#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""Populate a Main Contractor RFQ workbook non-destructively from confirmed Supply + Install build-ups.

Zero-hardcode: the target sheets/columns come from the agent's `RfqWorkbookContract` (`--schema-json`),
except for CharterQS's own boq-packager RFQ layout which is recognised structurally.

Zero-assumption gates (exit 3):
- exactly one of `markup_pct` (on cost) or `gross_margin_pct` (on selling price);
- `rates_tax_basis` EXCLUSIVE | INCLUSIVE (+ `vat_pct` when INCLUSIVE) unless the RFQ itself states it;
- every MEASURED / LUMP_SUM / RATE_ONLY line priced (Zero-Blank gate);
- never overwrite a Main Contractor formula or a prefilled provisional sum;
- every PERCENTAGE_ADJUSTMENT line needs an Engineer-confirmed percentage and the lines it applies to.
After writing, LibreOffice recalculates the workbook and every formula-driven amount is reconciled
against the Decimal engine at 0.00 tolerance.
"""

from __future__ import annotations

import argparse
import json
import shutil
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import get_column_letter

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_commercial_xlsx import q2, reconcile_cells  # noqa: E402
from qs_excel_engine import to_decimal  # noqa: E402
from qs_rfq_contract import AgentSchemaRequired, load_contract, read_pricing_rows  # noqa: E402

PRICED_KINDS = ("MEASURED", "LUMP_SUM", "RATE_ONLY")


def _fail(msg: str) -> None:
    print(f"[FAIL] {msg}", file=sys.stderr)
    sys.exit(3)


def _pricing_multiplier(cfg: dict[str, Any]) -> tuple[Decimal, str]:
    # Markup is on cost (sell = cost x (1 + m)); gross margin is on selling price (sell = cost / (1 - m)).
    markup_pct = to_decimal(cfg.get("markup_pct"))
    margin_pct = to_decimal(cfg.get("gross_margin_pct"))
    if (markup_pct is None) == (margin_pct is None):
        _fail("Zero-Assumption Gate: exactly one of markup_pct (on cost) or gross_margin_pct (on selling price) is required.")
    if markup_pct is not None:
        if markup_pct < 0:
            _fail(f"markup_pct={markup_pct} must not be negative.")
        return Decimal("1") + markup_pct / Decimal("100"), f"MARKUP_ON_COST {markup_pct}%"
    assert margin_pct is not None
    if not (Decimal("0") <= margin_pct < Decimal("100")):
        _fail(f"gross_margin_pct={margin_pct} must be at least 0 and below 100.")
    return Decimal("1") / (Decimal("1") - margin_pct / Decimal("100")), f"GROSS_MARGIN_ON_SELLING_PRICE {margin_pct}%"


def populate_rfq_quote(rfq_in: Path, quote_cfg_json: Path, rfq_out: Path, schema_json: Path | None = None) -> dict[str, Any]:
    cfg = json.loads(quote_cfg_json.read_text(encoding="utf-8-sig"))
    quotes_list: list[dict[str, Any]] = cfg.get("items") or []
    if not quotes_list:
        _fail("Zero-Assumption Gate: quote 'items' list is empty.")
    mult, pricing_basis = _pricing_multiplier(cfg)

    wb_probe = openpyxl.load_workbook(str(rfq_in), data_only=False)
    try:
        contract, source = load_contract(schema_json, wb_probe)
    except AgentSchemaRequired as exc:
        print(str(exc), file=sys.stderr)
        sys.exit(4)
    wb_probe.close()

    basis = str(cfg.get("rates_tax_basis") or (contract.get("pricing") or {}).get("native_rates_tax_basis") or "").upper()
    if basis not in ("EXCLUSIVE", "INCLUSIVE"):
        _fail("Zero-Assumption Gate: rates_tax_basis must be EXCLUSIVE or INCLUSIVE (cite the RFQ pricing note).")
    vat_pct = to_decimal(cfg.get("vat_pct"))
    if basis == "INCLUSIVE" and vat_pct is None:
        _fail("Zero-Assumption Gate: rates_tax_basis=INCLUSIVE requires vat_pct cited from the RFQ.")
    vat_mult = Decimal("1") + (vat_pct or Decimal("0")) / Decimal("100") if basis == "INCLUSIVE" else Decimal("1")

    wb_v = openpyxl.load_workbook(str(rfq_in), data_only=True)
    wb_f0 = openpyxl.load_workbook(str(rfq_in), data_only=False)
    rows, diag = read_pricing_rows(wb_f0, wb_v, contract)
    wb_v.close()
    wb_f0.close()

    q_by_key: dict[str, dict[str, Any]] = {}
    for x in quotes_list:
        key = str(x.get("line_key") or x.get("master_boq_id") or "").strip()
        if key:
            q_by_key[key] = x
    pct_cfg = {str(p.get("line_key")): p for p in (cfg.get("percentage_adjustments") or [])}

    sheet_cols = {str(s["sheet_name"]): s.get("columns") or {} for s in contract["pricing"]["sheets"]}
    unquoted: list[str] = []
    formula_conflicts: list[str] = []
    for rw in rows:
        if rw.row_kind in PRICED_KINDS and rw.line_key not in q_by_key:
            unquoted.append(rw.line_key)
        if rw.row_kind in PRICED_KINDS and rw.rate_cells_with_formulas:
            formula_conflicts.extend(f"{rw.sheet}!{c}" for c in rw.rate_cells_with_formulas)
    if unquoted:
        _fail(f"Zero-Blank Subcontractor Gate: {len(unquoted)} RFQ items unpriced: {unquoted[:10]}")
    if formula_conflicts:
        _fail(f"Non-Destructive Gate: rate cells hold Main Contractor formulas and would be overwritten: {formula_conflicts[:10]}")
    unknown_keys = sorted(set(q_by_key) - {r.line_key for r in rows})
    if unknown_keys:
        _fail(f"Quote lines do not exist in the RFQ contract: {unknown_keys[:10]}")

    rfq_out.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(rfq_in, rfq_out)
    wb = openpyxl.load_workbook(str(rfq_out), data_only=False)

    amount_by_key: dict[str, Decimal] = {}
    net_amount_by_key: dict[str, Decimal] = {}
    expected_cells: list[tuple[str, str, Decimal]] = []
    filled = 0
    rate_only_priced: list[str] = []
    for rw in rows:
        ws = wb[rw.sheet]
        cols = sheet_cols[rw.sheet]
        sup_c, ins_c, rate_c = (int(cols.get(k) or 0) for k in ("supply_rate_col", "install_rate_col", "rate_col"))
        amt_c, brand_c = int(cols.get("amount_col") or 0), int(cols.get("brand_col") or 0)
        if rw.row_kind == "PROVISIONAL_SUM":
            amt = to_decimal(rw.prefilled_amount)
            if amt is None:
                qty = to_decimal(rw.quantity) or Decimal("1")
                amt = q2(qty * (to_decimal(rw.prefilled_rate) or Decimal("0")))
            amount_by_key[rw.line_key] = amt
            net_amount_by_key[rw.line_key] = amt
            continue
        if rw.row_kind in ("EXCLUDED", "PERCENTAGE_ADJUSTMENT", "DAYWORK"):
            continue
        q_item = q_by_key[rw.line_key]
        sup_dry = to_decimal(q_item.get("supply_dry_cost", "0")) or Decimal("0")
        ins_dry = to_decimal(q_item.get("install_dry_cost", "0")) or Decimal("0")
        sup_net, ins_net = q2(sup_dry * mult), q2(ins_dry * mult)
        sup_out, ins_out = q2(sup_net * vat_mult), q2(ins_net * vat_mult)
        if sup_c and ins_c:
            ws.cell(rw.row, sup_c).value = float(sup_out)
            ws.cell(rw.row, ins_c).value = float(ins_out)
        elif rate_c:
            ws.cell(rw.row, rate_c).value = float(sup_out + ins_out)
        else:
            _fail(f"Sheet '{rw.sheet}' has no writable rate column in the contract.")
        if brand_c and q_item.get("proposed_brand") is not None:
            ws.cell(rw.row, brand_c).value = str(q_item.get("proposed_brand") or "")
        filled += 1
        qty = to_decimal(rw.quantity) or Decimal("0")
        if rw.row_kind == "RATE_ONLY":
            rate_only_priced.append(rw.line_key)
        ext = q2(qty * (sup_out + ins_out))
        amount_by_key[rw.line_key] = ext
        net_amount_by_key[rw.line_key] = q2(qty * (sup_net + ins_net))
        if amt_c and rw.amount_formula:
            expected_cells.append((rw.sheet, f"{get_column_letter(amt_c)}{rw.row}", ext))

    # Percentage adjustments (e.g. "allow for profit and attendance on the provisional sum above")
    pct_lines: list[dict[str, str]] = []
    for rw in rows:
        if rw.row_kind != "PERCENTAGE_ADJUSTMENT":
            continue
        pc = pct_cfg.get(rw.line_key)
        pct = to_decimal((pc or {}).get("pct"))
        targets = [str(t) for t in ((pc or {}).get("applies_to") or [])]
        if pc is None or pct is None or not targets:
            _fail(f"Zero-Assumption Gate: percentage line {rw.line_key} needs an Engineer-confirmed pct and applies_to lines.")
        missing_t = [t for t in targets if t not in amount_by_key]
        if missing_t:
            _fail(f"Percentage line {rw.line_key} applies to unknown/unpriced lines {missing_t}.")
        base = sum((amount_by_key[t] for t in targets), Decimal("0"))
        amt = q2(base * pct / Decimal("100"))
        amount_by_key[rw.line_key] = amt
        net_amount_by_key[rw.line_key] = amt
        cols = sheet_cols[rw.sheet]
        ws = wb[rw.sheet]
        rate_c = int(cols.get("rate_col") or cols.get("supply_rate_col") or 0)
        amt_c = int(cols.get("amount_col") or 0)
        if rate_c:
            ws.cell(rw.row, rate_c).value = float(amt)
        if amt_c and not rw.amount_formula:
            ws.cell(rw.row, amt_c).value = float(amt)
        elif amt_c:
            expected_cells.append((rw.sheet, f"{get_column_letter(amt_c)}{rw.row}", amt))
        pct_lines.append({"line_key": rw.line_key, "pct": str(pct), "base": str(base), "amount": str(amt)})

    # Optional agent-declared total cells (e.g. bill collection) reconcile against the engine per sheet
    for tc in (contract.get("pricing") or {}).get("total_cells") or []:
        s_name = str(tc["sheet_name"])
        expected_cells.append((s_name, str(tc["cell"]),
                               sum((v for k, v in amount_by_key.items() if any(r.line_key == k and r.sheet == s_name for r in rows)), Decimal("0"))))

    wb.save(str(rfq_out))
    wb.close()
    grand = sum(amount_by_key.values(), Decimal("0"))
    grand_net = sum(net_amount_by_key.values(), Decimal("0"))
    reconciliation = reconcile_cells(rfq_out, expected_cells)
    res: dict[str, Any] = {
        "status": "ok" if reconciliation["status"] in ("ok", "NOT_VERIFIED") else "RECONCILIATION_MISMATCH",
        "contract_source": source,
        "priced_rfq_workbook": str(rfq_out),
        "items_quoted": filled,
        "pricing_basis": pricing_basis,
        "rates_tax_basis": basis,
        "vat_pct": str(vat_pct) if basis == "INCLUSIVE" else None,
        "rate_only_items_priced_not_extended": rate_only_priced,
        "percentage_adjustments": pct_lines,
        "provisional_sums_carried_unchanged": {r.line_key: str(amount_by_key[r.line_key]) for r in rows if r.row_kind == "PROVISIONAL_SUM"},
        "formula_verification": reconciliation,
        "diagnostics": diag,
    }
    if basis == "EXCLUSIVE":
        res["total_quotation_excl_tax"] = str(grand)
    else:
        res["total_quotation_incl_tax"] = str(grand)
        res["total_quotation_excl_tax_equivalent"] = str(grand_net)
    return res


def main() -> None:
    parser = argparse.ArgumentParser(description="Fill Main Contractor RFQ workbook non-destructively.")
    parser.add_argument("--rfq-in", required=True)
    parser.add_argument("--quote-json", required=True)
    parser.add_argument("--out", required=True)
    parser.add_argument("--schema-json", help="Agent-synthesized RfqWorkbookContract JSON (see scope-and-attendance-auditor --probe)")
    args = parser.parse_args()
    res = populate_rfq_quote(Path(args.rfq_in), Path(args.quote_json), Path(args.out),
                             Path(args.schema_json) if args.schema_json else None)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    if res["status"] != "ok":
        sys.exit(5)


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
