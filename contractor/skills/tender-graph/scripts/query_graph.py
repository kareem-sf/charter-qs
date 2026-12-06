#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""Query CharterQS SQLite FTS5 Knowledge Graph (search, node neighborhood, orphan audit).

Usage:
    uv run --no-project scripts/query_graph.py --db .tender/tender_graph.db --search "acoustic ceiling"
    uv run --no-project scripts/query_graph.py --db .tender/tender_graph.db --node BOQ-BILL02AR-R0014
    uv run --no-project scripts/query_graph.py --db .tender/tender_graph.db --orphans
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_graph_db import TenderGraphDB  # noqa: E402


def main() -> None:
    parser = argparse.ArgumentParser(description="Query SQLite FTS5 Tender Knowledge Graph.")
    parser.add_argument("--db", required=True, help="Path to tender_graph.db")
    parser.add_argument("--search", help="BM25 full-text query (Arabic or English)")
    parser.add_argument("--node", help="Inspect exact node_id and all 1-hop edges")
    parser.add_argument("--orphans", action="store_true", help="List BOQ items lacking Spec/Drawing links")
    parser.add_argument("--stats", action="store_true", help="Return graph summary metrics")
    parser.add_argument("--limit", type=int, default=None,
                        help="Optional display cap (omitted = every hit); totals are always reported")
    args = parser.parse_args()

    db_path = Path(args.db)
    if not db_path.exists():
        print(f"[FAIL] Database not found: {db_path}", file=sys.stderr)
        sys.exit(2)

    db = TenderGraphDB(db_path)
    out: dict[str, object] = {}
    if args.search:
        hits = db.search_fts(args.search, limit=None)
        out["search_total_hits"] = len(hits)
        out["search_results"] = hits if args.limit is None else hits[: args.limit]
    if args.node:
        row = db.conn.execute("SELECT * FROM nodes WHERE node_id = ?", (args.node,)).fetchone()
        edges = [
            dict(r)
            for r in db.conn.execute(
                "SELECT * FROM edges WHERE source_id = ? OR target_id = ?", (args.node, args.node)
            ).fetchall()
        ]
        out["node"] = dict(row) if row else None
        out["connected_edges"] = edges
    if args.orphans:
        orphans = db.find_orphan_boq_items()
        out["orphan_boq_items_total"] = len(orphans)
        out["orphan_boq_items"] = orphans if args.limit is None else orphans[: args.limit]
    if args.stats or not out:
        out["summary"] = db.summary_stats()

    db.close()
    print(json.dumps(out, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
