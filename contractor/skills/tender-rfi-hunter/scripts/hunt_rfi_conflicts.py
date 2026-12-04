#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""CharterQS v2.0 Zero-Hardcode Graph Conflict, Scanned-Page & Agentic Semantic Probe Hunter.

Zero hardcoded linguistic or annex regexes in Python:
1. Deterministic Graph Anomalies: surfaces all math mismatches, zeroed extensions, hardcoded subtotals,
   and zero/rate-only items flagged during schema-bound ingestion.
2. Scanned Pages Pending Vision: surfaces all `DOCUMENT_PAGE` nodes in `SCANNED_NEEDS_VISION` mode.
3. Agentic Semantic Probes (`--probes-json`): executes project-specific FTS5 queries and missing-file
   verification checks synthesized dynamically by the Agent in the project's native language!
4. Orphan Scope Items: surfaces BOQ items lacking Spec/Drawing links.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_graph_db import TenderGraphDB  # noqa: E402


def hunt_conflicts(db_path: Path, agent_probes: dict[str, Any] | None = None) -> dict[str, Any]:
    if not db_path.exists():
        print(f"[FAIL] Graph DB not found: {db_path}. Run ingest_tender.py first.", file=sys.stderr)
        sys.exit(2)

    db = TenderGraphDB(db_path)
    manifest_rows = [dict(r) for r in db.conn.execute("SELECT * FROM file_manifest").fetchall()]
    present_files_blob = " | ".join((m.get("file_path") or "").lower() for m in manifest_rows)

    orphans = db.find_orphan_boq_items()
    flagged_boq = [
        dict(r)
        for r in db.conn.execute(
            "SELECT * FROM nodes WHERE node_type='BOQ_ITEM' AND status_flag='RFI_CONFLICT'"
        ).fetchall()
    ]
    scanned_pages = [
        dict(r)
        for r in db.conn.execute(
            "SELECT * FROM nodes WHERE node_type='DOCUMENT_PAGE' AND status_flag='RFI_CONFLICT'"
        ).fetchall()
    ]

    precedence_queries: list[str] = (agent_probes or {}).get("precedence_fts_queries") or []
    precedence_hits: list[dict[str, Any]] = []
    for pq in precedence_queries:
        for h in db.search_fts(pq, limit=8):
            if not any(x["node_id"] == h["node_id"] for x in precedence_hits):
                precedence_hits.append(h)

    candidates: list[dict[str, Any]] = []

    # 1. Execute Agent-synthesized semantic probes (missing referenced reports, contradictory specs, etc.)
    for probe in (agent_probes or {}).get("missing_document_probes") or []:
        fts_q = str(probe.get("fts_query") or "").strip()
        file_tokens = [str(t).lower() for t in (probe.get("expected_file_tokens") or []) if str(t).strip()]
        label = str(probe.get("document_label") or fts_q)
        if not fts_q:
            continue
        hits = db.search_fts(fts_q, limit=5)
        if hits and file_tokens and not any(tok in present_files_blob for tok in file_tokens):
            top = hits[0]
            candidates.append(
                {
                    "candidate_type": "MISSING_REFERENCED_DOCUMENT",
                    "master_boq_id": top["node_id"],
                    "title": f"Missing Referenced Document: '{label}'",
                    "source_locator": f"{top['source_file']} ({top['source_locator']})",
                    "evidence": top["body"][:280],
                }
            )

    for cprobe in (agent_probes or {}).get("conflict_fts_probes") or []:
        fts_q = str(cprobe.get("fts_query") or "").strip()
        if not fts_q:
            continue
        hits = db.search_fts(fts_q, limit=6)
        if hits:
            candidates.append(
                {
                    "candidate_type": "AGENT_SEMANTIC_PROBE_HIT",
                    "probe_topic": cprobe.get("topic", fts_q),
                    "matches": [
                        {
                            "node_id": h["node_id"],
                            "title": h["title"],
                            "source": f"{h['source_file']} ({h['source_locator']})",
                            "excerpt": h["body"][:240],
                        }
                        for h in hits
                    ],
                }
            )

    db.close()

    # 2. Scanned pages requiring visual verification
    for sp in scanned_pages:
        meta = json.loads(sp.get("metadata_json") or "{}")
        candidates.append(
            {
                "candidate_type": "SCANNED_PAGE_REQUIRES_VISION",
                "node_id": sp["node_id"],
                "title": sp["title"],
                "source_locator": f"{sp['source_file']} ({sp['source_locator']})",
                "crop_png": meta.get("crop_png", ""),
            }
        )

    # 3. Deterministic BOQ math/subtotal/rate-only anomalies
    for f in flagged_boq:
        meta = json.loads(f.get("metadata_json") or "{}")
        candidates.append(
            {
                "candidate_type": "BOQ_ANOMALY_OR_RATE_ONLY",
                "master_boq_id": f["node_id"],
                "title": f["title"],
                "source_locator": f"{f['source_file']} ({f['source_locator']})",
                "anomalies": meta.get("anomalies", []),
            }
        )

    # 4. Unlinked BOQ Scope Items
    for o in orphans:
        candidates.append(
            {
                "candidate_type": "UNLINKED_SPEC_OR_DRAWING_SCOPE",
                "master_boq_id": o["node_id"],
                "title": o["title"],
                "source_locator": f"{o['source_file']} ({o['source_locator']})",
                "note": "No Spec Section or Drawing callout linked; verify via FTS5 against General Notes/Preambles.",
            }
        )

    return {
        "status": "ok",
        "self_answer_precedence_context_count": len(precedence_hits),
        "precedence_excerpts": [
            {"node_id": g["node_id"], "title": g["title"], "excerpt": g["body"][:300]}
            for g in precedence_hits
        ],
        "candidate_discrepancies_count": len(candidates),
        "total_rfi_candidates": len(candidates),
        "candidates": candidates[:250],
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Zero-Hardcode Graph Conflict & Agentic Semantic Probe Hunter.")
    parser.add_argument("--db", required=True, help="Path to tender_graph.db")
    parser.add_argument(
        "--probes-json",
        help="Optional JSON file of Agent-synthesized FTS5 semantic probes (missing_document_probes, precedence_fts_queries, conflict_fts_probes)",
    )
    args = parser.parse_args()

    probes = None
    if args.probes_json:
        probes = json.loads(Path(args.probes_json).read_text(encoding="utf-8-sig"))
    print(json.dumps(hunt_conflicts(Path(args.db), probes), ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
