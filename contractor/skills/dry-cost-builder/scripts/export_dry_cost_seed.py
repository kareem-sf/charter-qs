#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""Export active BOQ items and confirmed leveled subcontract rates from `tender_graph.db` into Dry Cost Seed JSON.

Every value the seed carries traces to one cell that holds it:
- a quantity, unit rate or provisional-sum amount read from the client bill cites the bill cell it was read from;
- a subcontract rate cites the cell of the bid comparison workbook the leveler wrote it to, and that cell is opened
  and compared before the rate is carried.
A value that cannot be traced (no cell recorded, workbook missing, cell holding another value) is NOT carried: the
line's route stays open and the reason is listed, so the dry-cost builder asks for it. Nothing is cited to a file
that does not contain the value.
"""

from __future__ import annotations

import argparse
import json
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_excel_engine import _same_sheet_number, to_decimal  # noqa: E402
from qs_graph_db import TenderGraphDB  # noqa: E402


def _cell_value(path: Path, locator: str) -> Any:
    import openpyxl

    sheet, _, ref = locator.rpartition("!")
    wb = openpyxl.load_workbook(str(path), data_only=True, read_only=True)
    try:
        return wb[sheet.strip("'")][ref].value if sheet.strip("'") in wb.sheetnames else None
    finally:
        wb.close()


def _trace_quote(meta: dict[str, Any], unit_rate: Any, db_path: Path) -> tuple[dict[str, Any] | None, str]:
    """(citation, '') when the leveled rate is in the cell the leveler recorded, else (None, reason)."""
    src = meta.get("quoted_rate_source") or {}
    if not src.get("file") or not src.get("locator"):
        return None, "no comparison-workbook cell recorded for the selected rate (re-run the leveler with --db)"
    cands = [Path(src["path"])] if src.get("path") else []
    cands.append(db_path.parent / src["file"])
    wb_path = next((c for c in cands if c.exists()), None)
    if wb_path is None:
        return None, f"comparison workbook {src['file']} not found"
    cell = to_decimal(_cell_value(wb_path, src["locator"]))
    want = to_decimal(unit_rate)
    if cell is None or want is None or not _same_sheet_number(cell, want):
        return None, f"{src['file']} {src['locator']} holds {cell}, not the graph rate {unit_rate}"
    return {"type": "document", "file": src["file"],
            "locator": f"{src['locator']} (selected leveled net rate of {src.get('bidder')})"}, ""


# Bill findings that make a line SUSPECT for pricing (set by the bill parse and carried in the graph). A suspect line is
# exported with its evidence and an alert, never silently: its quantity, unit or scope is awaiting the Engineer.
_SUSPECT_PREFIXES = (
    "MATCHED_IN_HIDDEN_SHEET", "UNIT_INCONSISTENT_WITH_FAMILY", "UNIT_INCONSISTENT_WITH_SIBLINGS",
    "UNIT_CONTRADICTS_DESCRIPTION", "QUANTITY_ORDER_OF_MAGNITUDE_OUTLIER", "DUPLICATE_MEASURED_ITEM",
    "DUPLICATE_PROVISIONAL_SUM", "HIDDEN_ROW", "MATH_MISMATCH", "STATED_VALUE_CONFLICT", "WORDS_VS_FIGURES_CONFLICT",
    "NON_NUMERIC_QTY_TEXT",
)


def _suspect_flags(anomalies: list[Any]) -> list[str]:
    return [str(a) for a in anomalies or [] if str(a).startswith(_SUSPECT_PREFIXES)]


def export_seed(db_path: Path, out_json: Path) -> dict[str, object]:
    db = TenderGraphDB(db_path)
    rows = [
        dict(r)
        for r in db.conn.execute(
            "SELECT * FROM nodes WHERE node_type='BOQ_ITEM' AND change_status != 'DELETED' ORDER BY rowid"
        ).fetchall()
    ]
    db.close()

    seed_items = []
    ready_cnt = 0
    needs_eitl_cnt = 0
    untraced: list[dict[str, Any]] = []
    suspect: list[dict[str, Any]] = []
    for r in rows:
        meta = json.loads(r["metadata_json"] or "{}")
        cells = meta.get("cells") or {}
        stg = r["tracking_stage"]
        bill = r["source_file"]
        loc = r["source_locator"] or r["node_id"]

        def bill_cell(field: str, _c: dict[str, Any] = cells, _l: str = loc) -> str:
            return _c.get(field) or f"{_l} ({field} column)"

        item: dict[str, Any] = {
            "master_boq_id": r["node_id"],
            "item_code": meta.get("item_code", ""),
            "description": meta.get("raw_description") or r["title"],
            "discipline": r["discipline"],
            "unit": r["unit"],
            # A missing quantity stays missing: build_dry_cost_workbook asks for it, it is never seeded as 0.
            "quantity": r["quantity"],
            "package_code": r["package_code"],
            "cost_route": None,
            "unit_rate": None,
        }
        if r["quantity"] is not None:
            item["quantity_source"] = {"type": "document", "file": bill, "locator": bill_cell("qty")}
        reason = ""
        if stg == "PROVISIONAL_SUM":
            q, rate, amt = to_decimal(r["quantity"]), to_decimal(r["unit_rate"]), to_decimal(r["total_amount"])
            if q is not None and rate is not None:
                # The bill states quantity and rate: carry the rate cell (never the amount as if it were a rate).
                item.update(cost_route="PROVISIONAL_SUM", unit_rate=r["unit_rate"],
                            rate_card_source={"type": "document", "file": bill, "locator": bill_cell("rate")})
            elif amt is not None and q is None:
                item.update(cost_route="PROVISIONAL_SUM", amount=r["total_amount"],
                            rate_card_source={"type": "document", "file": bill, "locator": bill_cell("amount")})
            elif amt is not None and q == Decimal("1"):
                # One unit: the amount cell is the price of that unit (the bill's own arithmetic, no conversion).
                item.update(cost_route="PROVISIONAL_SUM", unit_rate=r["total_amount"],
                            rate_card_source={"type": "document", "file": bill,
                                              "locator": f"{bill_cell('amount')} (quantity 1 at {bill_cell('qty')})"})
            elif amt is not None:
                reason = (f"provisional sum amount {r['total_amount']} at {bill_cell('amount')} is for quantity "
                          f"{r['quantity']} and the bill states no rate; the per-unit value is not in the document")
            else:
                reason = f"provisional sum at {loc} carries no amount in the bill"
        elif stg == "QUOTED" and r["unit_rate"]:
            cite, reason = _trace_quote(meta, r["unit_rate"], db_path)
            if cite is not None:
                item.update(cost_route="SUBCONTRACT", unit_rate=r["unit_rate"], rate_card_source=cite)
        flags = _suspect_flags(meta.get("anomalies") or [])
        if flags:
            item["suspect_flags"] = flags
            item["rfi_flag"] = ("SUSPECT (" + "; ".join(flags) + ")" + (f" | {item['rfi_flag']}" if item.get("rfi_flag") else ""))
            suspect.append({"master_boq_id": r["node_id"], "locator": loc, "flags": flags,
                            "carried_route": item["cost_route"]})
        if item["cost_route"]:
            ready_cnt += 1
        else:
            needs_eitl_cnt += 1
            if reason:
                item["rfi_flag"] = f"NOT_CARRIED: {reason}" + (f" | {item['rfi_flag']}" if item.get("rfi_flag") else "")
                untraced.append({"master_boq_id": r["node_id"], "reason": reason})
        seed_items.append(item)

    payload = {"boq_cost_items": seed_items, "pricing_assumptions": []}
    out_json.parent.mkdir(parents=True, exist_ok=True)
    out_json.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return {
        "status": "ok",
        "seed_json": str(out_json),
        "total_active_items": len(seed_items),
        "auto_populated_quoted_or_ps": ready_cnt,
        "awaiting_engineer_rate_cards": needs_eitl_cnt,
        "values_not_carried_untraceable": untraced,
        # Lines the bill parse flagged (hidden-sheet copy, unit conflict, quantity outlier, duplicate, hidden row...):
        # exported with an alert and their evidence tags, for the Engineer to confirm before the dry cost is closed.
        "suspect_lines_count": len(suspect),
        "suspect_lines": suspect,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Export Dry Cost seed JSON from TenderGraphDB.")
    parser.add_argument("--db", required=True)
    parser.add_argument("--out", required=True)
    args = parser.parse_args()
    print(json.dumps(export_seed(Path(args.db), Path(args.out)), ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
