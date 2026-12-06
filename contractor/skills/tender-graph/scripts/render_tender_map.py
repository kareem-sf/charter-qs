#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""CharterQS v2.1 — Render Full-Detail, Connected, Searchable & Versioned Tender Intelligence Hub HTML.

Zero text truncation: exports 100% of nodes, edges, file_manifest, revisions, file_revisions,
revision_diffs, scanned_pages, and eitl_decisions into a standalone offline HTML application.
Automatically switches to native browser GZIP (`DecompressionStream('gzip')`) when raw JSON exceeds 4.5 MB.
"""

from __future__ import annotations

import argparse
import base64
import gzip
import json
import sqlite3
import sys
from pathlib import Path

_SCRIPT_SAFE_JSON = str.maketrans(
    {"<": "\\u003c", ">": "\\u003e", "&": "\\u0026", "\u2028": "\\u2028", "\u2029": "\\u2029"}
)


def render_map(
    db_path: Path,
    out_html: Path,
    project_name: str,
    max_nodes: int | None = None,
    scanned_pages: list[dict[str, object]] | None = None,
) -> dict[str, object]:
    if not db_path.exists():
        print(f"[FAIL] Graph DB not found: {db_path}", file=sys.stderr)
        sys.exit(2)

    template_path = Path(__file__).resolve().parent.parent / "assets" / "tender_map_template.html"
    if not template_path.exists():
        print(f"[FAIL] Missing HTML template: {template_path}", file=sys.stderr)
        sys.exit(2)

    conn = sqlite3.connect(str(db_path))
    conn.row_factory = sqlite3.Row

    # Export 100% UNTRUNCATED node bodies & metadata!
    # max_nodes is a technical page-size cap only; None (the CLI default) renders every node. A stated cap is
    # disclosed in the result (nodes_total / nodes_omitted), never applied silently.
    nodes_total = conn.execute("SELECT COUNT(*) FROM nodes").fetchone()[0]
    if max_nodes is None:
        nodes = [dict(r) for r in conn.execute("SELECT * FROM nodes ORDER BY node_id").fetchall()]
    else:
        nodes = [dict(r) for r in conn.execute("SELECT * FROM nodes ORDER BY node_id LIMIT ?", (max_nodes,)).fetchall()]
    if not nodes:
        print("[FAIL] Graph DB has zero nodes; run ingest_tender.py first.", file=sys.stderr)
        sys.exit(2)

    node_ids = {n["node_id"] for n in nodes}
    edges = [
        dict(r)
        for r in conn.execute("SELECT * FROM edges").fetchall()
        if r["source_id"] in node_ids and r["target_id"] in node_ids
    ]
    manifest = [dict(r) for r in conn.execute("SELECT * FROM file_manifest ORDER BY file_path").fetchall()]

    # Graceful table reads if opening an older DB
    def _safe_query(sql: str) -> list[dict[str, object]]:
        try:
            return [dict(r) for r in conn.execute(sql).fetchall()]
        except sqlite3.OperationalError:
            return []

    revisions = _safe_query("SELECT * FROM revisions ORDER BY revision_id")
    file_revisions = _safe_query("SELECT * FROM file_revisions ORDER BY id")
    revision_diffs = _safe_query("SELECT * FROM revision_diffs ORDER BY diff_id")
    eitl = _safe_query("SELECT * FROM eitl_decisions ORDER BY decision_id")
    conn.close()

    if scanned_pages is None:
        scanned_pages = []
        for n in nodes:
            if n.get("node_type") == "DOCUMENT_PAGE" and n.get("tracking_stage") == "PENDING_VISION":
                scanned_pages.append({"file": n.get("source_file", ""), "page": n.get("source_locator", ""), "node_id": n["node_id"]})
        if not scanned_pages:
            crops_dir = db_path.parent / "vision_crops"
            if crops_dir.exists():
                for png in sorted(crops_dir.rglob("*.png")):
                    pnum_str = png.stem.split("_")[1] if "_" in png.stem else "1"
                    scanned_pages.append({"file": f"{png.parent.name}.pdf", "page": int(pnum_str) if pnum_str.isdigit() else pnum_str})

    payload = {
        "project_meta": {
            "project_name": project_name,
            "db_source": db_path.name,
            "latest_revision": revisions[-1]["revision_code"] if revisions else "REV-00",
            "latest_revision_label": revisions[-1]["revision_label"] if revisions else "Baseline",
        },
        "revisions": revisions,
        "file_revisions": file_revisions,
        "revision_diffs": revision_diffs,
        "file_manifest": manifest,
        "scanned_pages": scanned_pages,
        "nodes": nodes,
        "edges": edges,
        "eitl_decisions": eitl,
    }

    # Escape every HTML-significant character as a JSON unicode escape. "<" never occurs outside JSON
    # strings, so this is lossless and blocks any </script>, <!-- or case-variant breakout.
    raw_json = json.dumps(payload, ensure_ascii=False).translate(_SCRIPT_SAFE_JSON)
    raw_bytes = raw_json.encode("utf-8")

    # Inline uncompressed JSON under 4.5 MB for zero-latency sync boot; GZIP base64 above 4.5 MB for mega-projects
    if len(raw_bytes) <= 4_500_000:
        boot_payload_script = f"window.__CHARTER_DATA_RAW__ = {raw_json};\nwindow.__CHARTER_DATA_GZIP_B64__ = null;"
    else:
        gz_b64 = base64.b64encode(gzip.compress(raw_bytes, compresslevel=6)).decode("ascii")
        boot_payload_script = f'window.__CHARTER_DATA_RAW__ = null;\nwindow.__CHARTER_DATA_GZIP_B64__ = "{gz_b64}";'

    html_text = template_path.read_text(encoding="utf-8").replace("__TENDER_GRAPH_PAYLOAD_SCRIPT__", boot_payload_script)

    out_html.parent.mkdir(parents=True, exist_ok=True)
    out_html.write_text(html_text, encoding="utf-8")
    return {
        "status": "ok",
        "output_html": str(out_html),
        "nodes_rendered": len(nodes),
        "nodes_total": nodes_total,
        "nodes_omitted": nodes_total - len(nodes),
        "edges_rendered": len(edges),
        "revisions_rendered": len(revisions),
        "diffs_rendered": len(revision_diffs),
        "manifest_files": len(manifest),
        "scanned_pages_flagged": len(scanned_pages),
        "compressed_mode": len(raw_bytes) > 4_500_000,
        "size_kb": round(out_html.stat().st_size / 1024, 1),
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Render CharterQS Project Intelligence, Tracking & Versioning Hub HTML.")
    parser.add_argument("--db", required=True, help="Path to tender_graph.db")
    parser.add_argument("--out", default="tender-map.html", help="Output standalone HTML file")
    parser.add_argument("--title", default="CharterQS - Project Intelligence & Tracking Hub", help="Project title")
    parser.add_argument("--max-nodes", type=int, default=None,
                        help="Optional technical cap on rendered nodes (omitted = all; omissions are reported)")
    parser.add_argument("--json", action="store_true")
    args = parser.parse_args()

    res = render_map(Path(args.db), Path(args.out), args.title, max_nodes=args.max_nodes)
    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
    else:
        print(
            f"[OK] Rendered {res['output_html']} ({res['nodes_rendered']} nodes, {res['edges_rendered']} links, "
            f"{res['revisions_rendered']} revisions, {res['diffs_rendered']} diffs, {res['size_kb']} KB)"
        )


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
