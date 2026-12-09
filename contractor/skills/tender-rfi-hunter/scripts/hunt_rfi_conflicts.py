#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""CharterQS v0.0.1 Zero-Hardcode Graph Conflict, RFI/Schedule Anomaly, Scanned-Page & Semantic Probe Hunter.

Zero hardcoded linguistic or annex regexes in Python:
1. Deterministic Graph Anomalies: surfaces `node_type='RFI'` QA/addendum flags, `BOQ_ITEM` math/hidden/PDF-qty
   anomalies, and `SCHEDULE_ACTIVITY` DCMA-14 conflicts (`status_flag='RFI_CONFLICT'`).
2. Agentic Semantic Probes (`--probes-json`): executes project-specific FTS5 queries and per-filename missing-file
   verification checks synthesized dynamically by the Agent in the project's native language.
3. Orphan Scope Items: surfaces BOQ items lacking Spec/Drawing links.
4. Consolidated Scanned-PDF Alerts: groups `SCANNED_NEEDS_VISION` pages by `file_name` after all commercial/technical
   conflicts so a 300-page scanned PDF never crowds out real BOQ, RFI, or Schedule findings.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_graph_db import TenderGraphDB  # noqa: E402


def _tokenize_words(text: str) -> list[str]:
    return re.findall(r"[a-z0-9\u0600-\u06FF]+", text.lower())


def _file_tokens_present_per_manifest_row(file_tokens: list[str], manifest_rows: list[dict[str, Any]]) -> bool:
    clean_toks = [t.strip().lower() for t in file_tokens if t and t.strip()]
    if not clean_toks:
        return True
    for m in manifest_rows:
        fname = str(m.get("file_name") or "")
        fpath = str(m.get("file_path") or "")
        base_stem = re.split(r"[/\\]", fpath)[-1]
        words = _tokenize_words(f"{fname} {base_stem}")
        if not words:
            continue
        if len(clean_toks) == 1:
            tw_list = _tokenize_words(clean_toks[0])
            if tw_list and all(any(sw == tw or (len(tw) >= 4 and sw.startswith(tw)) for sw in words) for tw in tw_list):
                return True
        else:
            matched_cnt = 0
            for tok in clean_toks:
                tw_list = _tokenize_words(tok)
                if tw_list and all(any(sw == tw or (len(tw) >= 4 and sw.startswith(tw)) for sw in words) for tw in tw_list):
                    matched_cnt += 1
            if matched_cnt >= min(2, len(clean_toks)):
                return True
    return False


def _format_page_ranges(pages: list[int]) -> str:
    if not pages:
        return ""
    uniq = sorted(set(pages))
    ranges: list[str] = []
    start = prev = uniq[0]
    for p in uniq[1:]:
        if p == prev + 1:
            prev = p
        else:
            ranges.append(f"{start}" if start == prev else f"{start}-{prev}")
            start = prev = p
    ranges.append(f"{start}" if start == prev else f"{start}-{prev}")
    return ", ".join(ranges)


def hunt_conflicts(
    db_path: Path,
    agent_probes: dict[str, Any] | None = None,
    limit: int = 500,
) -> dict[str, Any]:
    if not db_path.exists():
        print(f"[FAIL] Graph DB not found: {db_path}. Run ingest_tender.py first.", file=sys.stderr)
        sys.exit(2)

    eff_limit = max(1, int(limit))
    db = TenderGraphDB(db_path)
    manifest_rows = [dict(r) for r in db.conn.execute("SELECT * FROM file_manifest").fetchall()]

    orphans = db.find_orphan_boq_items()
    graph_rfis = [
        dict(r)
        for r in db.conn.execute(
            "SELECT * FROM nodes WHERE node_type='RFI' AND change_status != 'DELETED' ORDER BY node_id"
        ).fetchall()
    ]
    flagged_boq = [
        dict(r)
        for r in db.conn.execute(
            "SELECT * FROM nodes WHERE node_type='BOQ_ITEM' AND status_flag='RFI_CONFLICT' AND change_status != 'DELETED' ORDER BY node_id"
        ).fetchall()
    ]
    flagged_schedule = [
        dict(r)
        for r in db.conn.execute(
            "SELECT * FROM nodes WHERE node_type='SCHEDULE_ACTIVITY' AND status_flag='RFI_CONFLICT' AND change_status != 'DELETED' ORDER BY node_id"
        ).fetchall()
    ]
    scanned_pages = [
        dict(r)
        for r in db.conn.execute(
            "SELECT * FROM nodes WHERE node_type='DOCUMENT_PAGE' AND (status_flag='RFI_CONFLICT' OR tracking_stage='PENDING_VISION') ORDER BY source_file, node_id"
        ).fetchall()
    ]

    precedence_queries: list[str] = (agent_probes or {}).get("precedence_fts_queries") or []
    precedence_hits: list[dict[str, Any]] = []
    for pq in precedence_queries:
        for h in db.search_fts(pq, limit=8):
            if not any(x["node_id"] == h["node_id"] for x in precedence_hits):
                precedence_hits.append(h)

    candidates: list[dict[str, Any]] = []

    # 1. Missing referenced documents (Agent-synthesized probes)
    for probe in (agent_probes or {}).get("missing_document_probes") or []:
        fts_q = str(probe.get("fts_query") or probe.get("fts_trigger") or probe.get("query") or "").strip()
        file_tokens = [
            str(t).lower()
            for t in (probe.get("expected_file_tokens") or probe.get("file_match_tokens") or [])
            if str(t).strip()
        ]
        label = str(probe.get("document_label") or probe.get("label") or fts_q)
        if not fts_q:
            continue
        hits = db.search_fts(fts_q, limit=5)
        if hits and file_tokens and not _file_tokens_present_per_manifest_row(file_tokens, manifest_rows):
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

    # 2. Graph RFI & Workbook QA nodes (`node_type='RFI'`)
    for rfi_n in graph_rfis:
        meta = json.loads(rfi_n.get("metadata_json") or "{}")
        candidates.append(
            {
                "candidate_type": "GRAPH_RFI_OR_QA_FLAG",
                "node_id": rfi_n["node_id"],
                "title": rfi_n["title"],
                "discipline": rfi_n.get("discipline", "General"),
                "source_locator": f"{rfi_n['source_file']} ({rfi_n['source_locator']})",
                "detail": (rfi_n.get("body") or "")[:350],
                "metadata": meta,
            }
        )

    # 3. Deterministic BOQ math/subtotal/rate-only/unverified-PDF-qty anomalies
    for f in flagged_boq:
        meta = json.loads(f.get("metadata_json") or "{}")
        candidates.append(
            {
                "candidate_type": "BOQ_ANOMALY_OR_RATE_ONLY",
                "master_boq_id": f["node_id"],
                "title": f["title"],
                "discipline": f.get("discipline", "General"),
                "source_locator": f"{f['source_file']} ({f['source_locator']})",
                "anomalies": meta.get("anomalies", []),
            }
        )

    # 4. Schedule DCMA-14 / negative float / missing logic / constraint conflicts (`SCHEDULE_ACTIVITY`)
    for sa in flagged_schedule:
        meta = json.loads(sa.get("metadata_json") or "{}")
        candidates.append(
            {
                "candidate_type": "SCHEDULE_LOGIC_OR_DCMA_CONFLICT",
                "node_id": sa["node_id"],
                "title": sa["title"],
                "discipline": sa.get("discipline", "Project Controls & Planning"),
                "source_locator": f"{sa['source_file']} ({sa['source_locator']})",
                "detail": (sa.get("body") or "")[:300],
                "metadata": meta,
            }
        )

    # 5. Agent-synthesized FTS5 semantic conflict probes
    for cprobe in (agent_probes or {}).get("conflict_fts_probes") or []:
        fts_q = str(cprobe.get("fts_query") or cprobe.get("query") or "").strip()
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

    # 6. Unlinked BOQ Scope Items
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

    # 7. Scanned PDF pages grouped cleanly by `file_name` (placed AFTER all real BOQ/RFI/Schedule/FTS/Orphan findings!)
    scanned_by_file: dict[str, list[dict[str, Any]]] = {}
    for sp in scanned_pages:
        fn = str(sp.get("source_file") or "Unknown.pdf")
        scanned_by_file.setdefault(fn, []).append(sp)

    for fn, sp_list in scanned_by_file.items():
        pnums: list[int] = []
        crops: list[str] = []
        for sp in sp_list:
            meta = json.loads(sp.get("metadata_json") or "{}")
            p_raw = meta.get("page")
            if isinstance(p_raw, int):
                pnums.append(p_raw)
            else:
                m_p = re.search(r"(\d+)", str(sp.get("source_locator") or ""))
                if m_p:
                    pnums.append(int(m_p.group(1)))
            cp = str(meta.get("crop_png") or "").strip()
            if cp:
                crops.append(cp)

        p_range = _format_page_ranges(pnums)
        loc_str = f"Pages {p_range}" if len(pnums) > 1 else (f"Page {pnums[0]}" if pnums else str(sp_list[0].get("source_locator") or ""))
        candidates.append(
            {
                "candidate_type": "SCANNED_PAGE_REQUIRES_VISION",
                "file_name": fn,
                "node_id": sp_list[0]["node_id"],
                "title": (
                    f"{fn} - {len(sp_list)} scanned page(s) ({loc_str}) [SCANNED - NEEDS VISION]"
                    if len(sp_list) > 1
                    else sp_list[0]["title"]
                ),
                "source_locator": f"{fn} ({loc_str})",
                "scanned_pages_count": len(sp_list),
                "pages": sorted(set(pnums)),
                "crop_png": crops[0] if crops else "",
                "crop_pngs": crops,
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
        "scanned_pages_total": len(scanned_pages),
        "candidates_truncated": len(candidates) > eff_limit,
        "candidates": candidates[:eff_limit],
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Zero-Hardcode Graph Conflict & Agentic Semantic Probe Hunter.")
    parser.add_argument("--db", required=True, help="Path to tender_graph.db")
    parser.add_argument(
        "--probes-json",
        help="Optional JSON file of Agent-synthesized FTS5 semantic probes (missing_document_probes, precedence_fts_queries, conflict_fts_probes)",
    )
    parser.add_argument(
        "--limit",
        type=int,
        default=500,
        help="Maximum candidate discrepancies to return (default: 500)",
    )
    parser.add_argument("--out", help="Optional path to write JSON conflict report")
    args = parser.parse_args()

    probes = None
    if args.probes_json:
        pp = Path(args.probes_json)
        if not pp.exists():
            print(f"[FAIL] Probes JSON not found: {pp}", file=sys.stderr)
            sys.exit(2)
        probes = json.loads(pp.read_text(encoding="utf-8-sig"))
    res = hunt_conflicts(Path(args.db), probes, limit=args.limit)
    out_json = json.dumps(res, ensure_ascii=False, indent=2)
    if args.out:
        out_p = Path(args.out)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(out_json, encoding="utf-8")
    print(out_json)


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
