#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""CharterQS Graph Conflict, Scanned-Page & Agent FTS5 Probe Hunter (exact comparisons only).

1. Deterministic Graph Anomalies: every BOQ item flagged during schema-bound ingestion (math mismatches, zeroed
   extensions, hardcoded subtotals, zero / rate-only items), grouped as ONE candidate per finding type with every
   affected line cited (the number of candidates scales with the kinds of problem, not with the bill's length).
2. Scanned Pages Pending Vision: every `DOCUMENT_PAGE` node in `SCANNED_NEEDS_VISION` mode.
3. Agent FTS5 Probes (`--probes-json`): queries the Agent writes in the project's language. Each probe states its
   own `match` ("all" | "any") and `prefix` (true | false); nothing is defaulted and nothing falls back silently.
   Every hit is returned as evidence (no top-N, no rank threshold). A referenced document is reported missing only
   when no file name in the manifest contains any of the Agent-declared `expected_file_tokens` (exact,
   case-insensitive substring per file name).
4. Orphan Scope Items: BOQ items with no SPECIFIES / DRAWN_ON edge (CANDIDATE_LINK edges do not count: they are
   unconfirmed proposals), as one grouped candidate, and only when the pack holds a document they could link to;
   a pack of bills only gives one PACK_HOLDS_NO_SPECIFICATION_OR_DRAWINGS candidate.

Every candidate is a proposal for the Engineer's triage; this script decides nothing.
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

EXCERPT_CHARS = 300  # display length of an excerpt; the full text stays in the graph under node_id


def _probe_mode(probe: Any, group: str, idx: int) -> tuple[str, str, bool]:
    if not isinstance(probe, dict):
        print(f"[FAIL] {group}[{idx}] must be an object with fts_query, match ('all'|'any') and prefix (true|false).",
              file=sys.stderr)
        sys.exit(2)
    q = str(probe.get("fts_query") or "").strip()
    match, prefix = probe.get("match"), probe.get("prefix")
    if not q or match not in ("all", "any") or not isinstance(prefix, bool):
        print(f"[FAIL] {group}[{idx}] needs a non-empty fts_query, match 'all' | 'any' and boolean prefix; "
              "the search mode is never defaulted.", file=sys.stderr)
        sys.exit(2)
    return q, match, prefix


def _hit(h: dict[str, Any]) -> dict[str, Any]:
    body = h.get("body") or ""
    return {"node_id": h["node_id"], "node_type": h.get("node_type"), "title": h["title"],
            "source": f"{h['source_file']} ({h['source_locator']})", "excerpt": body[:EXCERPT_CHARS],
            "body_chars": len(body), "match_mode": h["match_mode"]}


def hunt_conflicts(db_path: Path, agent_probes: dict[str, Any] | None = None) -> dict[str, Any]:
    if not db_path.exists():
        print(f"[FAIL] Graph DB not found: {db_path}. Run ingest_tender.py first.", file=sys.stderr)
        sys.exit(2)
    probes = agent_probes or {}
    db = TenderGraphDB(db_path)
    file_names = [str(m["file_path"] or "") for m in db.conn.execute("SELECT file_path FROM file_manifest").fetchall()]

    orphans = db.find_orphan_boq_items()
    by_node_type = {r["node_type"]: r["n"] for r in db.conn.execute(
        "SELECT node_type, COUNT(*) AS n FROM nodes GROUP BY node_type").fetchall()}
    bill_files = {r["source_file"] for r in db.conn.execute(
        "SELECT DISTINCT source_file FROM nodes WHERE node_type='BOQ_ITEM'").fetchall()}
    non_bill_docs = [f for f in file_names if Path(f).name not in bill_files]
    # What the pack holds decides how many questions it can raise.
    pack = {"files": [Path(f).name for f in file_names], "bill_files": sorted(bill_files),
            "node_types": by_node_type,
            "linkable_documents": bool(non_bill_docs) and any(by_node_type.get(t) for t in
                                                             ("DRAWING", "CONTRACT_CLAUSE", "DOCUMENT_PAGE", "SPEC_SECTION"))}
    flagged_boq = [dict(r) for r in db.conn.execute(
        "SELECT * FROM nodes WHERE node_type='BOQ_ITEM' AND status_flag='RFI_CONFLICT' ORDER BY node_id").fetchall()]
    scanned_pages = [dict(r) for r in db.conn.execute(
        "SELECT * FROM nodes WHERE node_type='DOCUMENT_PAGE' AND status_flag='RFI_CONFLICT' ORDER BY node_id").fetchall()]

    precedence: list[dict[str, Any]] = []
    for i, pq in enumerate(probes.get("precedence_fts_queries") or []):
        q, match, prefix = _probe_mode(pq, "precedence_fts_queries", i)
        precedence.append({"fts_query": q, "match": match, "prefix": prefix,
                           "hits": [_hit(h) for h in db.search_fts_exact(q, match=match, prefix=prefix, limit=None)]})

    candidates: list[dict[str, Any]] = []
    probe_report: list[dict[str, Any]] = []
    for i, probe in enumerate(probes.get("missing_document_probes") or []):
        q, match, prefix = _probe_mode(probe, "missing_document_probes", i)
        tokens = [str(t).lower() for t in (probe.get("expected_file_tokens") or []) if str(t).strip()]
        label = str(probe.get("document_label") or q)
        hits = db.search_fts_exact(q, match=match, prefix=prefix, limit=None)
        files_matching = {t: [f for f in file_names if t in Path(f).name.lower()] for t in tokens}
        present = sorted({f for fs in files_matching.values() for f in fs})
        status = ("NO_REFERENCE_FOUND" if not hits else "NO_FILE_TOKENS_DECLARED" if not tokens
                  else "REFERENCED_FILE_PRESENT" if present else "REFERENCED_FILE_NOT_FOUND")
        probe_report.append({"probe": label, "status": status, "hit_count": len(hits), "files_matching_tokens": files_matching})
        if status == "REFERENCED_FILE_NOT_FOUND":
            candidates.append({
                "candidate_type": "MISSING_REFERENCED_DOCUMENT",
                "title": f"Missing Referenced Document: '{label}'",
                "expected_file_tokens": tokens,
                "references": [_hit(h) for h in hits],
            })

    for i, cprobe in enumerate(probes.get("conflict_fts_probes") or []):
        q, match, prefix = _probe_mode(cprobe, "conflict_fts_probes", i)
        hits = db.search_fts_exact(q, match=match, prefix=prefix, limit=None)
        probe_report.append({"probe": str(cprobe.get("topic") or q), "status": "HITS" if hits else "NO_HITS",
                             "hit_count": len(hits)})
        if hits:
            candidates.append({"candidate_type": "AGENT_PROBE_HITS", "probe_topic": cprobe.get("topic", q),
                               "matches": [_hit(h) for h in hits]})
    db.close()

    for sp in scanned_pages:
        meta = json.loads(sp.get("metadata_json") or "{}")
        candidates.append({"candidate_type": "SCANNED_PAGE_REQUIRES_VISION", "node_id": sp["node_id"],
                           "title": sp["title"], "source_locator": f"{sp['source_file']} ({sp['source_locator']})",
                           "crop_png": meta.get("crop_png", "")})
    # BOQ findings: ONE candidate per finding type, listing every line it affects (a bill with 300 rate-only lines is
    # one RFI topic with 300 cited lines, not 300 RFIs).
    by_type: dict[str, list[dict[str, Any]]] = {}
    for f in flagged_boq:
        meta = json.loads(f.get("metadata_json") or "{}")
        for a in meta.get("anomalies") or ["UNSPECIFIED_ANOMALY"]:
            kind = str(a).split(":", 1)[0]
            by_type.setdefault(kind, []).append({"master_boq_id": f["node_id"], "title": f["title"],
                                                 "source_locator": f"{f['source_file']} ({f['source_locator']})",
                                                 "evidence": str(a)})
    for kind, lines in sorted(by_type.items(), key=lambda kv: -len(kv[1])):
        candidates.append({"candidate_type": "BOQ_FINDING_GROUP", "finding": kind, "lines_count": len(lines),
                           "lines": lines})
    # Orphan scope: only meaningful when the pack holds documents a bill line could be linked to. A pack that holds
    # only bills gives ONE candidate (the specification / drawings are not in the pack), not one per bill line.
    if orphans:
        if pack["linkable_documents"]:
            candidates.append({"candidate_type": "UNLINKED_SPEC_OR_DRAWING_SCOPE", "lines_count": len(orphans),
                               "lines": [{"master_boq_id": o["node_id"], "title": o["title"],
                                          "source_locator": f"{o['source_file']} ({o['source_locator']})"} for o in orphans],
                               "note": "No confirmed Spec Section or Drawing link; verify against General Notes / "
                                       "Preambles, or confirm links as explicit_edges."})
        else:
            candidates.append({"candidate_type": "PACK_HOLDS_NO_SPECIFICATION_OR_DRAWINGS",
                               "bill_lines_unlinkable": len(orphans), "files_in_pack": pack["files"],
                               "note": "The documents read are bills only: no bill line can be checked against a "
                                       "specification or drawing. Ask for the missing documents once, not per line."})

    return {
        "status": "ok",
        "self_answer_precedence_context_count": sum(len(p["hits"]) for p in precedence),
        "precedence_excerpts": precedence,
        "probe_report": probe_report,
        "pack_contents": pack,
        "candidate_discrepancies_count": len(candidates),
        "total_rfi_candidates": len(candidates),
        "excerpt_note": f"Excerpts show the first {EXCERPT_CHARS} characters; body_chars gives the full length.",
        "candidates": candidates,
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
