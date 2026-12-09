#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""Export Active BOQ Items & Confirmed Leveled Subcontract Rates from `tender_graph.db` into Dry Cost Seed JSON."""

from __future__ import annotations

import argparse
import json
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_core_math import to_decimal  # noqa: E402
from qs_graph_db import TenderGraphDB  # noqa: E402


def _resolve_row_kind(row: dict[str, Any], meta: dict[str, Any]) -> str:
    rk = str(meta.get("row_kind") or "").strip().upper()
    if rk in ("MEASURED_ITEM", "PROVISIONAL_SUM", "RATE_ONLY"):
        return rk
    stg = str(row.get("tracking_stage") or "").strip().upper()
    if stg == "PROVISIONAL_SUM":
        return "PROVISIONAL_SUM"
    if stg == "RATE_ONLY":
        return "RATE_ONLY"
    anomalies = meta.get("anomalies") or []
    if row.get("quantity") is None and "ZERO_OR_RATE_ONLY_QTY" in anomalies:
        return "RATE_ONLY"
    return "MEASURED_ITEM"


def export_seed(db_path: Path, out_json: Path, include_hidden: bool = False) -> dict[str, Any]:
    if not db_path.exists():
        print(f"[FAIL] Graph database not found: {db_path}", file=sys.stderr)
        sys.exit(2)

    db = TenderGraphDB(db_path)
    rows = [
        dict(r)
        for r in db.conn.execute(
            "SELECT * FROM nodes WHERE node_type='BOQ_ITEM' AND change_status != 'DELETED' ORDER BY rowid"
        ).fetchall()
    ]
    db.close()

    seed_items: list[dict[str, Any]] = []
    unpriced_provisional_sums: list[str] = []
    ready_cnt = 0
    needs_eitl_cnt = 0
    hidden_excluded_cnt = 0

    for r in rows:
        meta = json.loads(r["metadata_json"] or "{}")
        if bool(meta.get("is_hidden_row", False)) and not include_hidden:
            hidden_excluded_cnt += 1
            continue

        row_kind = _resolve_row_kind(r, meta)
        stg = str(r.get("tracking_stage") or "").strip().upper()
        mid = str(r["node_id"])

        if row_kind == "PROVISIONAL_SUM":
            raw_q = r.get("quantity")
            q_dec = to_decimal(raw_q)
            qty_out = str(raw_q) if (raw_q is not None and str(raw_q).strip() != "" and q_dec not in (None, Decimal("0"))) else "1"

            ps_dec = to_decimal(r.get("total_amount"))
            if ps_dec is None or ps_dec <= Decimal("0"):
                ur_d = to_decimal(r.get("unit_rate"))
                if ur_d is not None and ur_d > Decimal("0"):
                    ps_dec = (q_dec if (q_dec is not None and q_dec > Decimal("0")) else Decimal("1")) * ur_d

            if ps_dec is not None and ps_dec > Decimal("0"):
                ps_amt_str: str | None = str(ps_dec)
                ur_out = (
                    str(r["unit_rate"])
                    if (r.get("unit_rate") is not None and to_decimal(r["unit_rate"]) is not None)
                    else (ps_amt_str if to_decimal(qty_out) == Decimal("1") else None)
                )
                ready_cnt += 1
            else:
                ps_amt_str = None
                ur_out = None
                unpriced_provisional_sums.append(mid)
                needs_eitl_cnt += 1

            seed_items.append(
                {
                    "master_boq_id": mid,
                    "row_kind": "PROVISIONAL_SUM",
                    "pricing_method": "PROVISIONAL_SUM",
                    "item_code": meta.get("item_code", ""),
                    "description": meta.get("raw_description") or r["title"],
                    "discipline": r["discipline"],
                    "unit": r["unit"],
                    "quantity": qty_out,
                    "package_code": r["package_code"],
                    "cost_route": "PROVISIONAL_SUM",
                    "unit_rate": ur_out,
                    "subcontract_unit_rate": None,
                    "provisional_sum_amount": ps_amt_str,
                }
            )
            continue

        ur_dec = to_decimal(r.get("unit_rate"))
        is_stale_quote = stg == "STALE_QUOTE_NEEDS_RECHECK"
        is_quoted = (not is_stale_quote) and stg in ("QUOTED", "PRICED_DRY_COST") and ur_dec is not None

        if row_kind == "RATE_ONLY":
            qty_out = "0"
            if is_stale_quote:
                route: str | None = None
                pricing_method = ""
                needs_eitl_cnt += 1
            elif is_quoted:
                route = "SUBCONTRACT"
                pricing_method = "SUBCONTRACT"
                ready_cnt += 1
            else:
                route = None
                pricing_method = "RATE_ONLY"
                needs_eitl_cnt += 1
        else:
            raw_q = r.get("quantity")
            qty_out = str(raw_q) if (raw_q is not None and str(raw_q).strip() != "") else "0"
            if is_stale_quote:
                route = None
                pricing_method = ""
                needs_eitl_cnt += 1
            elif is_quoted:
                route = "SUBCONTRACT"
                pricing_method = "SUBCONTRACT"
                ready_cnt += 1
            else:
                route = None
                pricing_method = ""
                needs_eitl_cnt += 1

        entry: dict[str, Any] = {
            "master_boq_id": mid,
            "row_kind": row_kind,
            "pricing_method": "" if is_stale_quote else (pricing_method or route),
            "item_code": meta.get("item_code", ""),
            "description": meta.get("raw_description") or r["title"],
            "discipline": r["discipline"],
            "unit": r["unit"],
            "quantity": qty_out,
            "package_code": r["package_code"],
            "cost_route": route,
            "unit_rate": str(r["unit_rate"]) if is_quoted else None,
            "subcontract_unit_rate": str(r["unit_rate"]) if is_quoted else None,
            "provisional_sum_amount": None,
        }
        if is_stale_quote:
            raw_prev_ur = r.get("unit_rate")
            entry["stale_quote_requires_reconfirmation"] = True
            entry["previous_unit_rate"] = (
                str(raw_prev_ur) if (raw_prev_ur is not None and str(raw_prev_ur).strip() != "") else None
            )
        seed_items.append(entry)

    payload = {
        "boq_cost_items": seed_items,
        "unpriced_provisional_sums": unpriced_provisional_sums,
        "pricing_assumptions": [],
    }
    out_json.parent.mkdir(parents=True, exist_ok=True)
    out_json.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return {
        "status": "ok",
        "seed_json": str(out_json),
        "total_active_items": len(seed_items),
        "excluded_hidden_rows": hidden_excluded_cnt,
        "auto_populated_quoted_or_ps": ready_cnt,
        "awaiting_engineer_rate_cards": needs_eitl_cnt,
        "unpriced_provisional_sums": unpriced_provisional_sums,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Export Dry Cost seed JSON from TenderGraphDB.")
    parser.add_argument("--db", required=True)
    parser.add_argument("--out", required=True)
    parser.add_argument("--include-hidden", action="store_true", help="Include hidden BOQ rows in exported seed")
    args = parser.parse_args()
    print(
        json.dumps(
            export_seed(Path(args.db), Path(args.out), include_hidden=args.include_hidden),
            ensure_ascii=False,
            indent=2,
        )
    )


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
