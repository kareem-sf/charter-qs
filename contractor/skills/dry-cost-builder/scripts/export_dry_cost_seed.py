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
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_graph_db import TenderGraphDB  # noqa: E402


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
    for r in rows:
        meta = json.loads(r["metadata_json"] or "{}")
        stg = r["tracking_stage"]
        if stg == "PROVISIONAL_SUM":
            route = "PROVISIONAL_SUM"
            ready_cnt += 1
        elif stg == "QUOTED" and r["unit_rate"]:
            route = "SUBCONTRACT"
            ready_cnt += 1
        else:
            route = None
            needs_eitl_cnt += 1

        item = {
            "master_boq_id": r["node_id"],
            "item_code": meta.get("item_code", ""),
            "description": meta.get("raw_description") or r["title"],
            "discipline": r["discipline"],
            "unit": r["unit"],
            # A missing quantity stays missing: build_dry_cost_workbook asks for it, it is never seeded as 0.
            "quantity": r["quantity"],
            "package_code": r["package_code"],
            "cost_route": route,
            "unit_rate": r["unit_rate"] if route == "SUBCONTRACT" else (r["total_amount"] if route == "PROVISIONAL_SUM" else None),
        }
        if route:
            # Provenance of the seeded rate: the graph node the leveler (selected bidder) or the bill (PS) wrote.
            item["rate_card_source"] = {
                "type": "document",
                "file": r["source_file"] or db_path.name,
                "locator": f"{r['source_locator'] or r['node_id']} ({'selected leveled bid rate' if route == 'SUBCONTRACT' else 'provisional sum amount in the bill'}; graph node {r['node_id']})",
            }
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
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Export Dry Cost seed JSON from TenderGraphDB.")
    parser.add_argument("--db", required=True)
    parser.add_argument("--out", required=True)
    args = parser.parse_args()
    print(json.dumps(export_seed(Path(args.db), Path(args.out)), indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
