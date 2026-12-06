#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "ezdxf>=1.3.0",
#     "shapely>=2.0.0",
#     "python-docx>=1.1.0",
# ]
# ///
"""CharterQS v2.1 — Versioned Project Knowledge Graph, Lifecycle Tracker & Addendum Diff Core.

100% Zero-Hardcode Architecture + Git-Style Tender Versioning:
- Multi-layer connected entities (`DOCUMENT -> BOQ_SECTION -> PREAMBLE / BOQ_ITEM <-> SYSTEM_SCOPE <-> SPEC / PAGE / DRAWING / BIM / PACKAGE / QUOTE / RFI`).
- Lifecycle `tracking_stage` (`UNASSIGNED` -> `PACKAGED_RFQ` / `SELF_PERFORM_PENDING` -> `QUOTED` -> `PRICED_DRY_COST`).
- Full Revision & Addendum Diff Engine (`REV-00` -> `REV-01`...) tracking added/modified/superseded files,
  item-by-item quantity/unit/description/rate diffs, and automatic `STALE_PACKAGE_ALERT` warnings when
  an Addendum modifies items inside an already-issued RFQ package.
"""

from __future__ import annotations

import hashlib
import json
import math
import re
import sqlite3
from dataclasses import dataclass, field
from datetime import datetime, timezone
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, Iterable, Iterator

CONFIDENCE_MODES = frozenset(
    {"EXTRACTED_CODE", "VISION_OCR", "ENGINEER_CONFIRMED", "PLUG_ESTIMATE", "SEMANTIC_MATCH"}
)
STATUS_FLAGS = frozenset(
    {"OK", "RFI_CONFLICT", "ORPHAN", "OUTLIER", "MISSING_DOC", "SUPERSEDED", "STALE_PACKAGE"}
)

CHUNK_SIZE = 65536  # 64 KB streaming hash chunks — < 1 MB RAM on 50 GB BIM files
_ISO_STEP21_LINE_RE = re.compile(r"^#(\d+)\s*=\s*([A-Z0-9_]+)\((.*)\);\s*$")
_ISO_STEP21_STMT_RE = re.compile(r"^#(\d+)\s*=\s*([A-Za-z0-9_]+)\s*\((.*)\)\s*$", re.DOTALL)
_STEP21_TOKEN_RE = re.compile(r"'|;|/\*|\*/")
_STEP21_ESC_RE = re.compile(
    r"\\\\"
    r"|\\X2\\([0-9A-Fa-f]+)\\X0\\"
    r"|\\X4\\([0-9A-Fa-f]+)\\X0\\"
    r"|\\X\\([0-9A-Fa-f]{2})"
    r"|\\S\\(.)"
)

# Standard AutoCAD DXF $INSUNITS codes -> (human name, linear multiplier to meters)
_DXF_INSUNITS_MAP: dict[int, tuple[str, Decimal]] = {
    0: ("Unitless", Decimal("1")),
    1: ("Inches", Decimal("0.0254")),
    2: ("Feet", Decimal("0.3048")),
    3: ("Miles", Decimal("1609.344")),
    4: ("Millimeters", Decimal("0.001")),
    5: ("Centimeters", Decimal("0.01")),
    6: ("Meters", Decimal("1")),
    7: ("Kilometers", Decimal("1000")),
    8: ("Microinches", Decimal("0.0000000254")),
    9: ("Mils", Decimal("0.0000254")),
    10: ("Yards", Decimal("0.9144")),
    11: ("Angstroms", Decimal("1e-10")),
    12: ("Nanometers", Decimal("1e-9")),
    13: ("Microns", Decimal("1e-6")),
    14: ("Decimeters", Decimal("0.1")),
    15: ("Decameters", Decimal("10")),
    16: ("Hectometers", Decimal("100")),
    17: ("Gigameters", Decimal("1e9")),
    21: ("US Survey Feet", Decimal("0.3048006096012192")),
}


def compute_file_sha256(path: Path) -> str:
    """Compute SHA-256 in 64 KB streaming chunks for constant memory usage."""
    digest = hashlib.sha256()
    with path.open("rb") as fh:
        while chunk := fh.read(CHUNK_SIZE):
            digest.update(chunk)
    return digest.hexdigest()


def _safe_dec(val: str | None) -> Decimal | None:
    if val is None or val == "":
        return None
    try:
        return Decimal(str(val))
    except InvalidOperation:
        return None


@dataclass
class GraphNode:
    node_id: str
    node_type: str  # DOCUMENT | DOCUMENT_PAGE | SYSTEM_SCOPE | BOQ_SECTION | CONTRACT_CLAUSE | SPEC_SECTION | DRAWING | BIM_ELEMENT | BOQ_ITEM | VENDOR | PACKAGE | RFI | QUOTE
    title: str
    body: str = ""
    discipline: str = "General"
    system_code: str = ""
    zone_or_building: str = ""
    package_code: str = ""
    tracking_stage: str = "REFERENCE_DOC"
    logical_key: str = ""
    first_seen_rev: str = "REV-00"
    last_modified_rev: str = "REV-00"
    change_status: str = "BASELINE"  # BASELINE | ADDED | MODIFIED | DELETED
    quantity: str | None = None
    unit: str = ""
    unit_rate: str | None = None
    total_amount: str | None = None
    confidence_mode: str = "EXTRACTED_CODE"
    status_flag: str = "OK"
    source_file: str = ""
    source_locator: str = ""
    metadata: dict[str, Any] = field(default_factory=dict)


@dataclass
class GraphEdge:
    source_id: str
    target_id: str
    edge_type: str  # CONTAINS_SECTION | CONTAINS_ITEM | GOVERNED_BY_PREAMBLE | BELONGS_TO_SYSTEM | SPECIFIES | DRAWN_ON | APPROVED_VENDOR | BELONGS_TO_PACKAGE | CONFLICTS_WITH | QUOTED_BY | INHERITS_CONTEXT | SUPERSEDES
    reason: str
    confidence_mode: str = "EXTRACTED_CODE"
    source_locator: str = ""


class TenderGraphDB:
    """SQLite WAL + External-Content FTS5 + Multi-Revision Diff & Tracking Knowledge Base."""

    def __init__(self, db_path: str | Path) -> None:
        self.db_path = Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self.conn = sqlite3.connect(str(self.db_path))
        self.conn.row_factory = sqlite3.Row
        self._configure_pragmas()
        self._init_schema()

    def _configure_pragmas(self) -> None:
        self.conn.execute("PRAGMA journal_mode=WAL;")
        self.conn.execute("PRAGMA synchronous=NORMAL;")
        self.conn.execute("PRAGMA temp_store=MEMORY;")
        self.conn.execute("PRAGMA cache_size=-65536;")
        self.conn.execute("PRAGMA foreign_keys=ON;")

    def _init_schema(self) -> None:
        self.conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS file_manifest (
                file_path TEXT PRIMARY KEY,
                file_name TEXT NOT NULL DEFAULT '',
                sha256 TEXT NOT NULL,
                size_bytes INTEGER NOT NULL,
                mtime_ns INTEGER NOT NULL,
                file_format TEXT NOT NULL,
                indexed_at TEXT NOT NULL,
                parse_status TEXT NOT NULL,
                last_revision TEXT NOT NULL DEFAULT 'REV-00',
                change_type TEXT NOT NULL DEFAULT 'NEW_FILE',
                notes TEXT DEFAULT ''
            );

            CREATE TABLE IF NOT EXISTS revisions (
                revision_id INTEGER PRIMARY KEY AUTOINCREMENT,
                revision_code TEXT UNIQUE NOT NULL,
                revision_label TEXT NOT NULL,
                created_at TEXT NOT NULL,
                files_added INTEGER NOT NULL DEFAULT 0,
                files_modified INTEGER NOT NULL DEFAULT 0,
                items_added INTEGER NOT NULL DEFAULT 0,
                items_modified INTEGER NOT NULL DEFAULT 0,
                items_deleted INTEGER NOT NULL DEFAULT 0,
                stale_packages INTEGER NOT NULL DEFAULT 0,
                notes TEXT NOT NULL DEFAULT ''
            );

            CREATE TABLE IF NOT EXISTS file_revisions (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                revision_code TEXT NOT NULL,
                file_name TEXT NOT NULL,
                file_path TEXT NOT NULL,
                sha256 TEXT NOT NULL,
                size_bytes INTEGER NOT NULL,
                change_type TEXT NOT NULL,
                notes TEXT NOT NULL DEFAULT ''
            );

            CREATE TABLE IF NOT EXISTS revision_diffs (
                diff_id INTEGER PRIMARY KEY AUTOINCREMENT,
                revision_code TEXT NOT NULL,
                entity_id TEXT NOT NULL,
                entity_title TEXT NOT NULL DEFAULT '',
                entity_type TEXT NOT NULL,
                diff_kind TEXT NOT NULL,
                field_name TEXT NOT NULL DEFAULT '',
                old_value TEXT NOT NULL DEFAULT '',
                new_value TEXT NOT NULL DEFAULT '',
                delta_summary TEXT NOT NULL DEFAULT '',
                impact_alert TEXT NOT NULL DEFAULT '',
                source_locator TEXT NOT NULL DEFAULT ''
            );

            CREATE INDEX IF NOT EXISTS idx_diffs_rev ON revision_diffs(revision_code);
            CREATE INDEX IF NOT EXISTS idx_diffs_entity ON revision_diffs(entity_id);

            CREATE TABLE IF NOT EXISTS nodes (
                node_id TEXT PRIMARY KEY,
                node_type TEXT NOT NULL,
                title TEXT NOT NULL,
                body TEXT NOT NULL DEFAULT '',
                discipline TEXT NOT NULL DEFAULT 'General',
                system_code TEXT NOT NULL DEFAULT '',
                zone_or_building TEXT NOT NULL DEFAULT '',
                package_code TEXT NOT NULL DEFAULT '',
                tracking_stage TEXT NOT NULL DEFAULT 'REFERENCE_DOC',
                logical_key TEXT NOT NULL DEFAULT '',
                first_seen_rev TEXT NOT NULL DEFAULT 'REV-00',
                last_modified_rev TEXT NOT NULL DEFAULT 'REV-00',
                change_status TEXT NOT NULL DEFAULT 'BASELINE',
                quantity TEXT,
                unit TEXT NOT NULL DEFAULT '',
                unit_rate TEXT,
                total_amount TEXT,
                confidence_mode TEXT NOT NULL DEFAULT 'EXTRACTED_CODE',
                status_flag TEXT NOT NULL DEFAULT 'OK',
                source_file TEXT NOT NULL DEFAULT '',
                source_locator TEXT NOT NULL DEFAULT '',
                metadata_json TEXT NOT NULL DEFAULT '{}'
            );

            CREATE INDEX IF NOT EXISTS idx_nodes_type ON nodes(node_type);
            CREATE INDEX IF NOT EXISTS idx_nodes_discipline ON nodes(discipline);
            CREATE INDEX IF NOT EXISTS idx_nodes_system ON nodes(system_code);
            CREATE INDEX IF NOT EXISTS idx_nodes_package ON nodes(package_code);
            CREATE INDEX IF NOT EXISTS idx_nodes_stage ON nodes(tracking_stage);
            CREATE INDEX IF NOT EXISTS idx_nodes_status ON nodes(status_flag);
            CREATE INDEX IF NOT EXISTS idx_nodes_lkey ON nodes(logical_key);

            CREATE VIRTUAL TABLE IF NOT EXISTS nodes_fts USING fts5(
                title,
                body,
                discipline,
                source_locator,
                content='nodes',
                content_rowid='rowid',
                tokenize='unicode61'
            );

            CREATE TRIGGER IF NOT EXISTS nodes_ai AFTER INSERT ON nodes BEGIN
                INSERT INTO nodes_fts(rowid, title, body, discipline, source_locator)
                VALUES (new.rowid, new.title, new.body, new.discipline, new.source_locator);
            END;

            CREATE TRIGGER IF NOT EXISTS nodes_ad AFTER DELETE ON nodes BEGIN
                INSERT INTO nodes_fts(nodes_fts, rowid, title, body, discipline, source_locator)
                VALUES ('delete', old.rowid, old.title, old.body, old.discipline, old.source_locator);
            END;

            CREATE TRIGGER IF NOT EXISTS nodes_au AFTER UPDATE OF title, body, discipline, source_locator ON nodes BEGIN
                INSERT INTO nodes_fts(nodes_fts, rowid, title, body, discipline, source_locator)
                VALUES ('delete', old.rowid, old.title, old.body, old.discipline, old.source_locator);
                INSERT INTO nodes_fts(rowid, title, body, discipline, source_locator)
                VALUES (new.rowid, new.title, new.body, new.discipline, new.source_locator);
            END;

            CREATE TABLE IF NOT EXISTS edges (
                edge_id INTEGER PRIMARY KEY AUTOINCREMENT,
                source_id TEXT NOT NULL,
                target_id TEXT NOT NULL,
                edge_type TEXT NOT NULL,
                reason TEXT NOT NULL,
                confidence_mode TEXT NOT NULL DEFAULT 'EXTRACTED_CODE',
                source_locator TEXT NOT NULL DEFAULT '',
                UNIQUE(source_id, target_id, edge_type)
            );

            CREATE INDEX IF NOT EXISTS idx_edges_src ON edges(source_id);
            CREATE INDEX IF NOT EXISTS idx_edges_tgt ON edges(target_id);
            CREATE INDEX IF NOT EXISTS idx_edges_type ON edges(edge_type);

            CREATE TABLE IF NOT EXISTS eitl_decisions (
                decision_id INTEGER PRIMARY KEY AUTOINCREMENT,
                skill_name TEXT NOT NULL,
                checkpoint_key TEXT NOT NULL,
                question_asked TEXT NOT NULL,
                engineer_answer TEXT NOT NULL,
                recorded_at TEXT NOT NULL,
                UNIQUE(skill_name, checkpoint_key)
            );
            """
        )
        self.conn.commit()

    def close(self) -> None:
        self.conn.close()

    def current_or_next_revision_code(self, explicit_code: str = "", create_new: bool = False) -> str:
        if explicit_code:
            return explicit_code
        row = self.conn.execute("SELECT COUNT(*) AS cnt FROM revisions").fetchone()
        cnt = int(row["cnt"]) if row else 0
        if cnt == 0:
            return "REV-00"
        return f"REV-{cnt:02d}" if create_new else f"REV-{cnt - 1:02d}"

    def upsert_revision(
        self,
        revision_code: str,
        revision_label: str,
        files_added: int = 0,
        files_modified: int = 0,
        items_added: int = 0,
        items_modified: int = 0,
        items_deleted: int = 0,
        stale_packages: int = 0,
        notes: str = "",
    ) -> None:
        now = datetime.now(timezone.utc).isoformat()
        with self.conn:
            self.conn.execute(
                """
                INSERT INTO revisions(
                    revision_code, revision_label, created_at,
                    files_added, files_modified, items_added, items_modified, items_deleted, stale_packages, notes
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(revision_code) DO UPDATE SET
                    revision_label=excluded.revision_label,
                    files_added=revisions.files_added + excluded.files_added,
                    files_modified=revisions.files_modified + excluded.files_modified,
                    items_added=revisions.items_added + excluded.items_added,
                    items_modified=revisions.items_modified + excluded.items_modified,
                    items_deleted=revisions.items_deleted + excluded.items_deleted,
                    stale_packages=revisions.stale_packages + excluded.stale_packages,
                    notes=CASE WHEN excluded.notes != '' THEN excluded.notes ELSE revisions.notes END
                """,
                (
                    revision_code,
                    revision_label,
                    now,
                    files_added,
                    files_modified,
                    items_added,
                    items_modified,
                    items_deleted,
                    stale_packages,
                    notes,
                ),
            )

    def record_diff(
        self,
        revision_code: str,
        entity_id: str,
        entity_title: str,
        entity_type: str,
        diff_kind: str,
        field_name: str = "",
        old_value: str = "",
        new_value: str = "",
        delta_summary: str = "",
        impact_alert: str = "",
        source_locator: str = "",
    ) -> None:
        with self.conn:
            self.conn.execute(
                """
                INSERT INTO revision_diffs(
                    revision_code, entity_id, entity_title, entity_type, diff_kind,
                    field_name, old_value, new_value, delta_summary, impact_alert, source_locator
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    revision_code,
                    entity_id,
                    entity_title,
                    entity_type,
                    diff_kind,
                    field_name,
                    old_value,
                    new_value,
                    delta_summary,
                    impact_alert,
                    source_locator,
                ),
            )

    def diff_and_prepare_boq_revision(
        self,
        revision_code: str,
        new_boq_nodes: list[GraphNode],
        previous_source_files: list[str],
    ) -> dict[str, int]:
        """Compare incoming BOQ items against prior active BOQ items using 4-pass renumbering-resilient alignment."""
        stats = {"added": 0, "modified": 0, "deleted": 0, "stale_packages": 0, "ambiguous_matches": 0}
        if not previous_source_files:
            for n in new_boq_nodes:
                n.first_seen_rev = revision_code
                n.last_modified_rev = revision_code
                n.change_status = "BASELINE" if revision_code == "REV-00" else "ADDED"
            return stats

        placeholders = ",".join("?" for _ in previous_source_files)
        old_rows = [
            dict(r)
            for r in self.conn.execute(
                f"SELECT * FROM nodes WHERE node_type='BOQ_ITEM' AND source_file IN ({placeholders}) AND change_status != 'DELETED'",
                tuple(previous_source_files),
            ).fetchall()
        ]
        if not old_rows:
            for n in new_boq_nodes:
                n.first_seen_rev = revision_code
                n.last_modified_rev = revision_code
                n.change_status = "BASELINE" if revision_code == "REV-00" else "ADDED"
            return stats

        def _norm_ws(val: Any) -> str:
            return " ".join(str(val or "").lower().split())

        def _norm_unit(val: Any) -> str:
            return "".join(str(val or "").lower().split())

        old_sigs: list[dict[str, Any]] = []
        for idx, r in enumerate(old_rows):
            meta = json.loads(r["metadata_json"] or "{}")
            zone = (r["zone_or_building"] or "").strip()
            sec = _norm_ws(meta.get("parent_heading") or zone)
            code = str(meta.get("item_code") or "").strip()
            raw_d = str(meta.get("raw_description") or r["title"]).strip()
            old_sigs.append(
                {
                    "idx": idx,
                    "row": r,
                    "zone": zone,
                    "sec": sec,
                    "code": code,
                    "raw_desc": raw_d,
                    "norm_desc": _norm_ws(raw_d),
                    "qty": _safe_dec(r["quantity"]),
                    "unit": _norm_unit(r["unit"]),
                    "rate": _safe_dec(r["unit_rate"]),
                }
            )

        new_sigs: list[dict[str, Any]] = []
        for idx, n in enumerate(new_boq_nodes):
            meta = n.metadata or {}
            zone = (n.zone_or_building or "").strip()
            sec = _norm_ws(meta.get("parent_heading") or zone)
            code = str(meta.get("item_code") or "").strip()
            raw_d = str(meta.get("raw_description") or n.title).strip()
            new_sigs.append(
                {
                    "idx": idx,
                    "node": n,
                    "zone": zone,
                    "sec": sec,
                    "code": code,
                    "raw_desc": raw_d,
                    "norm_desc": _norm_ws(raw_d),
                    "qty": _safe_dec(n.quantity),
                    "unit": _norm_unit(n.unit),
                    "rate": _safe_dec(n.unit_rate),
                }
            )

        matched_old: set[int] = set()
        pair_for_new: dict[int, int] = {}
        ambiguous_new: dict[int, list[int]] = {}  # new idx -> candidate old idxs (never paired by order or guess)
        reserved_old: set[int] = set()            # old rows named as candidates of an ambiguous new item

        def _pass(key_fn: Any, *, pair_in_order: bool = False, needs_code: bool = False) -> None:
            """Pair new and old items that share ``key_fn``. A key is paired only when exactly one unmatched new
            item and one unmatched old item carry it; otherwise every new item of that key is reported as an
            AMBIGUOUS_MATCH with its cited candidates. ``pair_in_order`` is used only for the exact pass, where the
            grouped rows are identical in every compared field, so any pairing gives the same diff."""
            olds: dict[Any, list[int]] = {}
            for osig in old_sigs:
                if osig["idx"] not in matched_old and osig["idx"] not in reserved_old and (osig["code"] or not needs_code):
                    olds.setdefault(key_fn(osig), []).append(osig["idx"])
            news: dict[Any, list[int]] = {}
            for ns in new_sigs:
                if ns["idx"] not in pair_for_new and ns["idx"] not in ambiguous_new and (ns["code"] or not needs_code):
                    news.setdefault(key_fn(ns), []).append(ns["idx"])
            for key, n_idx in news.items():
                o_idx = olds.get(key)
                if not o_idx:
                    continue
                same_lineage = len({(old_sigs[i]["row"]["package_code"], old_sigs[i]["row"]["tracking_stage"])
                                    for i in o_idx}) == 1  # identical rows already on different packages differ
                if (pair_in_order and same_lineage) or (len(n_idx) == 1 and len(o_idx) == 1):
                    for ni, oi in zip(n_idx, o_idx):
                        pair_for_new[ni] = oi
                        matched_old.add(oi)
                    if pair_in_order and len(n_idx) > len(o_idx):
                        continue  # surplus identical new rows fall through to the next passes
                else:
                    for ni in n_idx:
                        ambiguous_new[ni] = list(o_idx)
                    reserved_old.update(o_idx)

        # Pass 1: exact (zone, sec, code, desc, qty) - unchanged items
        _pass(lambda x: (x["zone"], x["sec"], x["code"], x["norm_desc"], x["qty"], x["unit"], x["rate"]),
              pair_in_order=True)
        # Pass 2: same code and description (qty / unit / rate changed), same section first
        _pass(lambda x: (x["zone"], x["sec"], x["code"], x["norm_desc"]))
        _pass(lambda x: (x["zone"], x["code"], x["norm_desc"]))
        # Pass 3: renumbered items - same description, code shifted
        _pass(lambda x: (x["zone"], x["sec"], x["norm_desc"]))
        _pass(lambda x: (x["zone"], x["norm_desc"]))
        # Pass 4: description edited on the same code
        _pass(lambda x: (x["zone"], x["sec"], x["code"]), needs_code=True)
        _pass(lambda x: (x["zone"], x["code"]), needs_code=True)
        stats["ambiguous_matches"] = len(ambiguous_new)

        stale_pkgs_triggered: set[str] = set()

        for ns in new_sigs:
            n = ns["node"]
            old_idx = pair_for_new.get(ns["idx"])
            if ns["idx"] in ambiguous_new:
                cands = [old_sigs[i]["row"] for i in ambiguous_new[ns["idx"]]]
                n.first_seen_rev = revision_code
                n.last_modified_rev = revision_code
                n.change_status = "AMBIGUOUS_MATCH"
                n.status_flag = "RFI_CONFLICT"
                n.metadata["ambiguous_match_candidates"] = [c["node_id"] for c in cands]
                self.record_diff(
                    revision_code=revision_code,
                    entity_id=n.node_id,
                    entity_title=n.title,
                    entity_type="BOQ_ITEM",
                    diff_kind="AMBIGUOUS_MATCH",
                    field_name="item",
                    old_value=" | ".join(f"{c['node_id']} ({c['source_locator']}): Qty {c['quantity']} {c['unit']}"
                                         for c in cands),
                    new_value=f"Qty: {n.quantity or 'N/A'} {n.unit} | {n.title}",
                    delta_summary=f"{len(cands)} prior items match this item equally; the Engineer must say which "
                                  "one it revises (no pairing by order or similarity).",
                    source_locator=n.source_locator,
                )
                continue
            if old_idx is None:
                n.first_seen_rev = revision_code
                n.last_modified_rev = revision_code
                n.change_status = "ADDED"
                stats["added"] += 1
                self.record_diff(
                    revision_code=revision_code,
                    entity_id=n.node_id,
                    entity_title=n.title,
                    entity_type="BOQ_ITEM",
                    diff_kind="ADDED_ITEM",
                    field_name="item",
                    old_value="",
                    new_value=f"Qty: {n.quantity or 'N/A'} {n.unit} | {n.title}",
                    delta_summary=f"New BOQ item added in {revision_code} ({n.quantity or 'Rate-Only'} {n.unit})",
                    source_locator=n.source_locator,
                )
                continue

            osig = old_sigs[old_idx]
            old = osig["row"]
            n.node_id = old["node_id"]
            n.first_seen_rev = old["first_seen_rev"]
            n.package_code = old["package_code"] or n.package_code
            if old["tracking_stage"] not in ("UNASSIGNED", "REFERENCE_DOC"):
                n.tracking_stage = old["tracking_stage"]

            renum_note = f" [Renumbered {osig['code']} -> {ns['code']}]" if (osig["code"] and ns["code"] and osig["code"] != ns["code"]) else ""
            changes_found: list[str] = []
            old_q, new_q = osig["qty"], ns["qty"]
            if old_q != new_q:
                if old_q is not None and new_q is not None:
                    diff_q = new_q - old_q
                    pct = f" ({(diff_q / old_q * Decimal('100')):+.1f}%)" if old_q != Decimal("0") else ""
                    delta_str = f"Qty {old_q} -> {new_q} {n.unit} (Delta: {diff_q:+}{pct}){renum_note}"
                else:
                    delta_str = f"Qty {old['quantity']} -> {n.quantity}{renum_note}"
                changes_found.append(delta_str)
                pkg_alert = ""
                if n.package_code:
                    pkg_alert = f"STALE_PACKAGE: Item belongs to {n.package_code} — update subcontractor RFQ/quote!"
                    stale_pkgs_triggered.add(n.package_code)
                self.record_diff(
                    revision_code=revision_code,
                    entity_id=n.node_id,
                    entity_title=n.title,
                    entity_type="BOQ_ITEM",
                    diff_kind="QTY_CHANGED",
                    field_name="quantity",
                    old_value=str(old["quantity"] or ""),
                    new_value=str(n.quantity or ""),
                    delta_summary=delta_str,
                    impact_alert=pkg_alert,
                    source_locator=n.source_locator,
                )

            if _norm_unit(old["unit"]) != _norm_unit(n.unit):
                u_msg = f"Unit '{old['unit']}' -> '{n.unit}'{renum_note}"
                changes_found.append(u_msg)
                pkg_alert = f"STALE_PACKAGE: {n.package_code}" if n.package_code else ""
                if n.package_code:
                    stale_pkgs_triggered.add(n.package_code)
                self.record_diff(
                    revision_code=revision_code,
                    entity_id=n.node_id,
                    entity_title=n.title,
                    entity_type="BOQ_ITEM",
                    diff_kind="UNIT_CHANGED",
                    field_name="unit",
                    old_value=old["unit"],
                    new_value=n.unit,
                    delta_summary=u_msg,
                    impact_alert=pkg_alert,
                    source_locator=n.source_locator,
                )

            if ns["norm_desc"] != osig["norm_desc"]:
                d_msg = f"Item specification / description text modified{renum_note}"
                changes_found.append(d_msg)
                pkg_alert = f"STALE_PACKAGE: {n.package_code} spec modified!" if n.package_code else ""
                if n.package_code:
                    stale_pkgs_triggered.add(n.package_code)
                self.record_diff(
                    revision_code=revision_code,
                    entity_id=n.node_id,
                    entity_title=n.title,
                    entity_type="BOQ_ITEM",
                    diff_kind="DESCRIPTION_CHANGED",
                    field_name="description",
                    old_value=osig["raw_desc"],
                    new_value=ns["raw_desc"],
                    delta_summary=d_msg,
                    impact_alert=pkg_alert,
                    source_locator=n.source_locator,
                )

            old_r, new_r = _safe_dec(old["unit_rate"]), _safe_dec(n.unit_rate)
            if new_r is not None and old_r is not None and old_r != new_r:
                r_msg = f"Rate {old_r} -> {new_r}{renum_note}"
                changes_found.append(r_msg)
                self.record_diff(
                    revision_code=revision_code,
                    entity_id=n.node_id,
                    entity_title=n.title,
                    entity_type="BOQ_ITEM",
                    diff_kind="RATE_CHANGED",
                    field_name="unit_rate",
                    old_value=str(old_r),
                    new_value=str(new_r),
                    delta_summary=r_msg,
                    source_locator=n.source_locator,
                )

            if changes_found:
                n.last_modified_rev = revision_code
                n.change_status = "MODIFIED"
                n.metadata["revision_changes"] = changes_found
                stats["modified"] += 1
            else:
                n.last_modified_rev = old["last_modified_rev"]
                n.change_status = old["change_status"]
                if renum_note:
                    n.metadata["renumbered_from"] = osig["code"]

        # Detect items deleted in the revised BOQ
        for osig in old_sigs:
            if osig["idx"] in reserved_old and osig["idx"] not in matched_old:
                with self.conn:  # candidate of an ambiguous match: neither deleted nor paired until confirmed
                    self.conn.execute("UPDATE nodes SET status_flag='AMBIGUOUS_MATCH' WHERE node_id=?",
                                      (osig["row"]["node_id"],))
                continue
            if osig["idx"] not in matched_old:
                old = osig["row"]
                stats["deleted"] += 1
                pkg_code = old["package_code"]
                pkg_alert = ""
                if pkg_code:
                    pkg_alert = f"STALE_PACKAGE: Deleted item was assigned to {pkg_code}!"
                    stale_pkgs_triggered.add(pkg_code)
                with self.conn:
                    self.conn.execute(
                        "UPDATE nodes SET change_status='DELETED', status_flag='SUPERSEDED', tracking_stage='SUPERSEDED', last_modified_rev=? WHERE node_id=?",
                        (revision_code, old["node_id"]),
                    )
                self.record_diff(
                    revision_code=revision_code,
                    entity_id=old["node_id"],
                    entity_title=old["title"],
                    entity_type="BOQ_ITEM",
                    diff_kind="DELETED_ITEM",
                    field_name="item",
                    old_value=f"Qty: {old['quantity']} {old['unit']} | {old['title']}",
                    new_value="(Removed in Addendum)",
                    delta_summary=f"BOQ item omitted/deleted in {revision_code}",
                    impact_alert=pkg_alert,
                    source_locator=old["source_locator"],
                )

        # Mark affected Work Packages with STALE_PACKAGE status
        for pkg_c in stale_pkgs_triggered:
            stats["stale_packages"] += 1
            with self.conn:
                self.conn.execute(
                    "UPDATE nodes SET status_flag='STALE_PACKAGE', last_modified_rev=? WHERE node_type='PACKAGE' AND package_code=?",
                    (revision_code, pkg_c),
                )
            self.record_diff(
                revision_code=revision_code,
                entity_id=f"PKG:{pkg_c}",
                entity_title=f"Package {pkg_c}",
                entity_type="PACKAGE",
                diff_kind="STALE_PACKAGE_ALERT",
                field_name="package_scope",
                old_value="Issued on prior revision",
                new_value=f"Scope modified in {revision_code}",
                delta_summary=f"Package {pkg_c} contains BOQ items modified/deleted in {revision_code}",
                impact_alert=f"ACTION REQUIRED: Issue Addendum RFQ update to {pkg_c} subcontractors!",
                source_locator=pkg_c,
            )

        return stats

    def needs_reindexing(self, path: Path) -> tuple[bool, str]:
        stat = path.stat()
        rel = str(path)
        row = self.conn.execute(
            "SELECT sha256, size_bytes, mtime_ns FROM file_manifest WHERE file_path = ?",
            (rel,),
        ).fetchone()
        if row and row["size_bytes"] == stat.st_size and row["mtime_ns"] == stat.st_mtime_ns:
            return False, row["sha256"]
        sha = compute_file_sha256(path)
        if row and row["sha256"].split(":")[0] == sha:
            self.conn.execute(
                "UPDATE file_manifest SET mtime_ns = ? WHERE file_path = ?",
                (stat.st_mtime_ns, rel),
            )
            self.conn.commit()
            return False, row["sha256"]
        return True, sha

    def record_manifest(
        self,
        path: Path,
        sha256: str,
        file_format: str,
        parse_status: str = "OK",
        notes: str = "",
        revision_code: str = "REV-00",
        change_type: str = "NEW_FILE",
    ) -> None:
        stat = path.stat()
        now = datetime.now(timezone.utc).isoformat()
        with self.conn:
            self.conn.execute(
                """
                INSERT INTO file_manifest(
                    file_path, file_name, sha256, size_bytes, mtime_ns, file_format,
                    indexed_at, parse_status, last_revision, change_type, notes
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(file_path) DO UPDATE SET
                    file_name=excluded.file_name,
                    sha256=excluded.sha256,
                    size_bytes=excluded.size_bytes,
                    mtime_ns=excluded.mtime_ns,
                    file_format=excluded.file_format,
                    indexed_at=excluded.indexed_at,
                    parse_status=excluded.parse_status,
                    last_revision=excluded.last_revision,
                    change_type=excluded.change_type,
                    notes=excluded.notes
                """,
                (
                    str(path),
                    path.name,
                    sha256,
                    stat.st_size,
                    stat.st_mtime_ns,
                    file_format,
                    now,
                    parse_status,
                    revision_code,
                    change_type,
                    notes,
                ),
            )
            self.conn.execute(
                """
                INSERT INTO file_revisions(revision_code, file_name, file_path, sha256, size_bytes, change_type, notes)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                (revision_code, path.name, str(path), sha256, stat.st_size, change_type, notes),
            )

    def upsert_nodes(self, nodes: Iterable[GraphNode], batch_size: int = 5000) -> int:
        sql = """
            INSERT INTO nodes(
                node_id, node_type, title, body, discipline, system_code, zone_or_building,
                package_code, tracking_stage, logical_key, first_seen_rev, last_modified_rev,
                change_status, quantity, unit, unit_rate, total_amount, confidence_mode,
                status_flag, source_file, source_locator, metadata_json
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(node_id) DO UPDATE SET
                node_type=excluded.node_type,
                title=excluded.title,
                body=excluded.body,
                discipline=excluded.discipline,
                system_code=CASE WHEN excluded.system_code != '' THEN excluded.system_code ELSE nodes.system_code END,
                zone_or_building=CASE WHEN excluded.zone_or_building != '' THEN excluded.zone_or_building ELSE nodes.zone_or_building END,
                package_code=CASE WHEN excluded.package_code != '' THEN excluded.package_code ELSE nodes.package_code END,
                tracking_stage=CASE WHEN excluded.tracking_stage != 'REFERENCE_DOC' THEN excluded.tracking_stage ELSE nodes.tracking_stage END,
                logical_key=CASE WHEN excluded.logical_key != '' THEN excluded.logical_key ELSE nodes.logical_key END,
                last_modified_rev=excluded.last_modified_rev,
                change_status=excluded.change_status,
                quantity=COALESCE(excluded.quantity, nodes.quantity),
                unit=CASE WHEN excluded.unit != '' THEN excluded.unit ELSE nodes.unit END,
                unit_rate=COALESCE(excluded.unit_rate, nodes.unit_rate),
                total_amount=COALESCE(excluded.total_amount, nodes.total_amount),
                confidence_mode=excluded.confidence_mode,
                status_flag=excluded.status_flag,
                source_file=excluded.source_file,
                source_locator=excluded.source_locator,
                metadata_json=excluded.metadata_json
        """
        total = 0
        batch: list[tuple[Any, ...]] = []
        with self.conn:
            for n in nodes:
                if n.confidence_mode not in CONFIDENCE_MODES:
                    raise ValueError(f"Invalid confidence_mode: {n.confidence_mode}")
                if n.status_flag not in STATUS_FLAGS:
                    raise ValueError(f"Invalid status_flag: {n.status_flag}")
                batch.append(
                    (
                        n.node_id or "",
                        n.node_type or "DOCUMENT",
                        n.title or "",
                        n.body or "",
                        n.discipline or "General",
                        n.system_code or "",
                        n.zone_or_building or "",
                        n.package_code or "",
                        n.tracking_stage or "REFERENCE_DOC",
                        n.logical_key or "",
                        n.first_seen_rev or "REV-00",
                        n.last_modified_rev or "REV-00",
                        n.change_status or "BASELINE",
                        n.quantity,
                        n.unit or "",
                        n.unit_rate,
                        n.total_amount,
                        n.confidence_mode or "EXTRACTED_CODE",
                        n.status_flag or "OK",
                        n.source_file or "",
                        n.source_locator or "",
                        json.dumps(n.metadata, ensure_ascii=False) if n.metadata else "{}",
                    )
                )
                total += 1
                if len(batch) >= batch_size:
                    self.conn.executemany(sql, batch)
                    batch.clear()
            if batch:
                self.conn.executemany(sql, batch)
        return total

    def upsert_edges(self, edges: Iterable[GraphEdge], batch_size: int = 5000) -> int:
        sql = """
            INSERT INTO edges(source_id, target_id, edge_type, reason, confidence_mode, source_locator)
            VALUES (?, ?, ?, ?, ?, ?)
            ON CONFLICT(source_id, target_id, edge_type) DO UPDATE SET
                reason=excluded.reason,
                confidence_mode=excluded.confidence_mode,
                source_locator=excluded.source_locator
        """
        total = 0
        batch: list[tuple[Any, ...]] = []
        with self.conn:
            for e in edges:
                batch.append((e.source_id, e.target_id, e.edge_type, e.reason, e.confidence_mode, e.source_locator))
                total += 1
                if len(batch) >= batch_size:
                    self.conn.executemany(sql, batch)
                    batch.clear()
            if batch:
                self.conn.executemany(sql, batch)
        return total

    def record_eitl_decision(
        self, skill_name: str, checkpoint_key: str, question_asked: str, engineer_answer: str
    ) -> None:
        now = datetime.now(timezone.utc).isoformat()
        with self.conn:
            self.conn.execute(
                """
                INSERT INTO eitl_decisions(skill_name, checkpoint_key, question_asked, engineer_answer, recorded_at)
                VALUES (?, ?, ?, ?, ?)
                ON CONFLICT(skill_name, checkpoint_key) DO UPDATE SET
                    question_asked=excluded.question_asked,
                    engineer_answer=excluded.engineer_answer,
                    recorded_at=excluded.recorded_at
                """,
                (skill_name, checkpoint_key, question_asked, engineer_answer, now),
            )

    def search_fts(self, query: str, limit: int = 25) -> list[dict[str, Any]]:
        """Interactive lookup: all terms first, then any term. Each hit says which mode found it (never silent)."""
        safe_tokens = [t for t in re.findall(r"[\w\u0600-\u06FF]+", query) if t]
        if not safe_tokens:
            return []
        rows = self.search_fts_exact(query, match="all", prefix=True, limit=limit)
        if rows or len(safe_tokens) == 1:
            return rows
        return [{**r, "match_mode": "ANY_TERM_FALLBACK"} for r in
                self.search_fts_exact(query, match="any", prefix=True, limit=limit)]

    def search_fts_exact(self, query: str, *, match: str, prefix: bool, limit: int | None) -> list[dict[str, Any]]:
        """Deterministic FTS5 lookup with every choice stated by the caller (used where a hit drives a finding).

        ``match`` is "all" (every term) or "any"; ``prefix`` makes each term a prefix match; ``limit`` None returns
        every hit. Hits are ordered by bm25 only for display; no hit is dropped or chosen by rank.
        """
        if match not in ("all", "any"):
            raise ValueError("match must be 'all' or 'any'")
        tokens = [t for t in re.findall(r"[\w\u0600-\u06FF]+", query) if t]
        if not tokens:
            return []
        star = "*" if prefix else ""
        expr = (" AND " if match == "all" else " OR ").join(f'"{t}"{star}' for t in tokens)
        sql_q = """
            SELECT n.*, bm25(nodes_fts) AS rank
            FROM nodes_fts f
            JOIN nodes n ON n.rowid = f.rowid
            WHERE nodes_fts MATCH ?
            ORDER BY rank, n.node_id
        """
        params: tuple[Any, ...] = (expr,)
        if limit is not None:
            sql_q += " LIMIT ?"
            params = (expr, limit)
        mode = "ALL_TERMS" if match == "all" else "ANY_TERM"
        return [{**dict(r), "match_mode": mode} for r in self.conn.execute(sql_q, params).fetchall()]

    def find_orphan_boq_items(self) -> list[dict[str, Any]]:
        """Return active BOQ items lacking direct SPECIFIES or DRAWN_ON links."""
        rows = self.conn.execute(
            """
            SELECT n.*
            FROM nodes n
            WHERE n.node_type = 'BOQ_ITEM'
              AND n.change_status != 'DELETED'
              AND NOT EXISTS (
                  SELECT 1 FROM edges e
                  WHERE (e.source_id = n.node_id OR e.target_id = n.node_id)
                    AND e.edge_type IN ('SPECIFIES', 'DRAWN_ON')
              )
            ORDER BY n.node_id
            """
        ).fetchall()
        return [dict(r) for r in rows]

    def summary_stats(self) -> dict[str, Any]:
        by_type = {
            r["node_type"]: r["cnt"]
            for r in self.conn.execute(
                "SELECT node_type, COUNT(*) AS cnt FROM nodes GROUP BY node_type"
            ).fetchall()
        }
        by_status = {
            r["status_flag"]: r["cnt"]
            for r in self.conn.execute(
                "SELECT status_flag, COUNT(*) AS cnt FROM nodes GROUP BY status_flag"
            ).fetchall()
        }
        by_stage = {
            r["tracking_stage"]: r["cnt"]
            for r in self.conn.execute(
                "SELECT tracking_stage, COUNT(*) AS cnt FROM nodes WHERE node_type='BOQ_ITEM' AND change_status!='DELETED' GROUP BY tracking_stage"
            ).fetchall()
        }
        revs = [dict(r) for r in self.conn.execute("SELECT * FROM revisions ORDER BY revision_id").fetchall()]
        edge_count = self.conn.execute("SELECT COUNT(*) AS cnt FROM edges").fetchone()["cnt"]
        files_count = self.conn.execute("SELECT COUNT(*) AS cnt FROM file_manifest").fetchone()["cnt"]
        eitl_count = self.conn.execute("SELECT COUNT(*) AS cnt FROM eitl_decisions").fetchone()["cnt"]
        diffs_count = self.conn.execute("SELECT COUNT(*) AS cnt FROM revision_diffs").fetchone()["cnt"]
        return {
            "indexed_files": files_count,
            "revisions_count": len(revs),
            "latest_revision": revs[-1]["revision_code"] if revs else "REV-00",
            "revision_diffs_count": diffs_count,
            "total_nodes": sum(by_type.values()),
            "total_edges": edge_count,
            "eitl_decisions": eitl_count,
            "nodes_by_type": by_type,
            "nodes_by_status": by_status,
            "boq_tracking_stages": by_stage,
        }


def _resolve_dxf_insunits(doc: Any) -> tuple[int, str, Decimal | None]:
    """Read DXF header $INSUNITS -> (code, name, linear scale to metres or None).

    Unitless (0) and unknown codes return None: a drawing unit is never assumed to be a metre.
    """
    raw_val = doc.header.get("$INSUNITS", 0)
    try:
        code = int(raw_val)
    except (TypeError, ValueError):
        return 0, f"Unreadable ({raw_val!r})", None
    if code not in _DXF_INSUNITS_MAP:
        return code, f"Unknown ({code})", None
    name, scale = _DXF_INSUNITS_MAP[code]
    return code, name, (None if code == 0 else scale)


def _lwpolyline_exact_metrics(pts_xyb: list[tuple[float, float, float]], closed: bool) -> tuple[float, float]:
    """Compute exact (length_or_perimeter, area) for a DXF LWPOLYLINE honoring bulge arcs.

    For each segment P1 -> P2 with bulge b = tan(theta / 4):
      - theta = 4 * atan(|b|)
      - R = chord * (1 + b^2) / (4 * |b|)
      - arc_length = R * theta
      - signed circular segment area = sign(b) * 0.5 * R^2 * (theta - sin(theta))
    Combines Green's theorem shoelace area with exact signed circular segment areas.
    """
    n = len(pts_xyb)
    if n < 2:
        return 0.0, 0.0
    seg_count = n if closed else n - 1
    total_len = 0.0
    signed_area = 0.0
    for i in range(seg_count):
        x1, y1, b = pts_xyb[i]
        x2, y2, _ = pts_xyb[(i + 1) % n]
        chord = math.hypot(x2 - x1, y2 - y1)
        if closed:
            signed_area += 0.5 * (x1 * y2 - x2 * y1)
        if chord == 0.0:
            continue
        if abs(b) < 1e-12:
            total_len += chord
        else:
            ab = abs(b)
            theta = 4.0 * math.atan(ab)
            radius = chord * (1.0 + b * b) / (4.0 * ab)
            total_len += radius * theta
            if closed:
                seg_area = 0.5 * radius * radius * (theta - math.sin(theta))
                signed_area += seg_area if b > 0.0 else -seg_area
    return total_len, abs(signed_area) if closed else 0.0


def probe_dxf_structure(dxf_path: Path) -> dict[str, Any]:
    from qs_qto_engine import _read_dxf  # recover mode for damaged files (lazy: qs_qto_engine imports this module)

    doc, recovered, audit_errors = _read_dxf(dxf_path)
    insunits_code, insunits_name, unit_scale = _resolve_dxf_insunits(doc)
    msp = doc.modelspace()
    layers: set[str] = set()
    blocks: dict[str, int] = {}
    sample_texts: list[str] = []  # first 25 distinct texts: X-ray preview only (sample_texts_note)
    seen_texts: set[str] = set()
    closed_poly_count = 0

    def _probe_entity(
        entity: Any,
        parent_layer: str = "",
        visited_blocks: frozenset[str] = frozenset(),
        depth: int = 0,
    ) -> None:
        nonlocal closed_poly_count
        raw_lyr = getattr(entity.dxf, "layer", "0") or "0"
        lyr = parent_layer if (raw_lyr == "0" and parent_layer) else raw_lyr
        layers.add(lyr)
        dt = entity.dxftype()
        if dt == "INSERT":
            bname = entity.dxf.name
            blocks[bname] = blocks.get(bname, 0) + 1
            if bname not in visited_blocks and depth < 16:
                try:
                    for ve in entity.virtual_entities():
                        _probe_entity(ve, parent_layer=lyr, visited_blocks=visited_blocks | {bname}, depth=depth + 1)
                except Exception:
                    pass
        elif dt in ("TEXT", "MTEXT") and len(sample_texts) < 25:
            txt = (entity.plain_text() if dt == "MTEXT" else entity.dxf.text or "").strip()
            if txt and (depth == 0 or txt not in seen_texts):
                seen_texts.add(txt)
                sample_texts.append(txt[:120])
        elif dt == "LWPOLYLINE" and entity.closed:
            closed_poly_count += 1

    for entity in msp:
        _probe_entity(entity)
    return {
        "dxf_file": dxf_path.name,
        "insunits_code": insunits_code,
        "insunits_name": insunits_name,
        "unit_scale_to_meters": float(unit_scale) if unit_scale is not None else None,
        "recovered_from_structure_errors": recovered,
        "audit_errors": audit_errors,
        "layers": sorted(layers),
        "block_counts": dict(blocks),
        "closed_polylines_count": closed_poly_count,
        "sample_texts": sample_texts,
        "sample_texts_note": "first 25 distinct texts, each cut at 120 characters (preview only; ingest indexes every text)",
    }


def parse_dxf_drawing(
    dxf_path: Path, discipline: str = "General", drawing_code: str = ""
) -> tuple[list[GraphNode], list[GraphEdge]]:
    """Index one DXF as a DRAWING node. Quantities come from ``qs_qto_engine.measure_dxf_layers`` (single source
    of truth: recover mode, $INSUNITS with no metre assumption for unitless / unknown units, unrounded Decimal
    strings, every entity accounted for). ``discipline`` is a display label only.
    """
    from qs_qto_engine import _read_dxf, measure_dxf_layers  # lazy: qs_qto_engine imports this module

    m = measure_dxf_layers(dxf_path)
    doc, _, _ = _read_dxf(dxf_path)
    code_id = drawing_code or dxf_path.stem
    texts: list[str] = []
    seen_nested: set[str] = set()
    block_attribs: list[dict[str, str]] = []

    def _visit(entity: Any, parent_layer: str = "", visited: frozenset[str] = frozenset(), depth: int = 0) -> None:
        raw_lyr = getattr(entity.dxf, "layer", "0") or "0"
        lyr = parent_layer if (raw_lyr == "0" and parent_layer) else raw_lyr
        dt = entity.dxftype()
        if dt == "INSERT":
            bname = entity.dxf.name
            attrs = {a.dxf.tag: a.dxf.text for a in getattr(entity, "attribs", [])}
            if attrs:
                block_attribs.append({"block": bname, "layer": lyr, **attrs})
            if bname not in visited and depth < 16:
                try:
                    for ve in entity.virtual_entities():
                        _visit(ve, lyr, visited | {bname}, depth + 1)
                except Exception:  # unexplodable inserts are counted by measure_dxf_layers (unexploded_inserts)
                    pass
        elif dt in ("TEXT", "MTEXT"):
            txt = (entity.plain_text() if dt == "MTEXT" else entity.dxf.text) or ""
            clean = txt.strip()
            if clean and (depth == 0 or clean not in seen_nested):
                seen_nested.add(clean)
                texts.append(clean)

    for entity in doc.modelspace():
        _visit(entity)

    meta = {k: v for k, v in m.items() if k != "dxf_file"}
    meta.update({"drawing_code": code_id, "block_attributes": block_attribs})
    nodes = [
        GraphNode(
            node_id=f"DRW:{code_id}",
            node_type="DRAWING",
            title=f"CAD Drawing {dxf_path.name} ({code_id})",
            body=" | ".join(texts),
            discipline=discipline,
            tracking_stage="VERIFIED",
            confidence_mode="EXTRACTED_CODE",
            source_file=dxf_path.name,
            source_locator=f"Modelspace ({len(m['layers'])} layers)",
            metadata=meta,
        )
    ]
    return nodes, []


def _iter_step21_entities(
    fh: Iterable[str], max_lines: int | None = None
) -> Iterator[tuple[str, str, str]]:
    """Stream ISO 10303-21 (STEP / IFC) entity statements with O(1) memory.

    Accumulates multi-line entities until an unquoted, uncommented `;`, respecting
    STEP single-quoted strings (`'...'` with `''` escapes) and `/* ... */` block comments.
    """
    buf: list[str] = []
    in_string = False
    in_comment = False
    for line_idx, line in enumerate(fh):
        if max_lines is not None and line_idx >= max_lines:
            break
        pos = 0
        for m in _STEP21_TOKEN_RE.finditer(line):
            tok = m.group(0)
            if in_comment:
                if tok == "*/":
                    in_comment = False
                    pos = m.end()
            elif in_string:
                if tok == "'":
                    # Toggling on every quote also handles '' escapes seamlessly because
                    # the second quote immediately flips in_string back to True.
                    in_string = False
            else:
                if tok == "'":
                    in_string = True
                elif tok == "/*":
                    if m.start() > pos:
                        buf.append(line[pos : m.start()])
                    buf.append(" ")
                    in_comment = True
                elif tok == ";":
                    if m.start() > pos:
                        buf.append(line[pos : m.start()])
                    stmt = "".join(buf).strip()
                    buf.clear()
                    pos = m.end()
                    if stmt.startswith("#"):
                        sm = _ISO_STEP21_STMT_RE.match(stmt)
                        if sm:
                            yield sm.group(1), sm.group(2).upper(), sm.group(3)
        if not in_comment:
            rem = line[pos:]
            if buf or in_string or rem.strip():
                buf.append(rem)


def _split_step_args(args_raw: str) -> list[str]:
    """Split top-level comma-separated STEP arguments respecting single-quoted strings and parens."""
    parts: list[str] = []
    cur: list[str] = []
    in_string = False
    depth = 0
    for ch in args_raw:
        if in_string:
            cur.append(ch)
            if ch == "'":
                in_string = False
        else:
            if ch == "'":
                in_string = True
                cur.append(ch)
            elif ch == "(":
                depth += 1
                cur.append(ch)
            elif ch == ")":
                if depth > 0:
                    depth -= 1
                cur.append(ch)
            elif ch == "," and depth == 0:
                parts.append("".join(cur).strip())
                cur.clear()
            else:
                cur.append(ch)
    if cur or parts:
        parts.append("".join(cur).strip())
    return parts


def _decode_step21_string(text: str) -> str:
    """Decode ISO 10303-21 STEP string escapes (\\X2\\...\\X0\\, \\X4\\...\\X0\\, \\X\\xx, \\S\\c, \\\\)."""
    if "\\" not in text:
        return text

    def _repl(m: re.Match[str]) -> str:
        raw = m.group(0)
        if raw == r"\\":
            return "\\"
        if m.group(1) is not None:
            hx = m.group(1)
            if len(hx) % 4 == 0:
                try:
                    return bytes.fromhex(hx).decode("utf-16-be", errors="replace")
                except ValueError:
                    return raw
            return raw
        if m.group(2) is not None:
            hx = m.group(2)
            if len(hx) % 8 == 0:
                try:
                    return bytes.fromhex(hx).decode("utf-32-be", errors="replace")
                except ValueError:
                    return raw
            return raw
        if m.group(3) is not None:
            try:
                return bytes.fromhex(m.group(3)).decode("latin-1")
            except ValueError:
                return raw
        if m.group(4) is not None:
            ch = m.group(4)
            return chr(ord(ch) + 128) if ord(ch) < 128 else ch
        return raw

    return _STEP21_ESC_RE.sub(_repl, text)


def _unquote_step_str(token: str) -> str:
    s = token.strip()
    if len(s) >= 2 and s[0] == "'" and s[-1] == "'":
        return _decode_step21_string(s[1:-1].replace("''", "'"))
    return _decode_step21_string(s)


def probe_ifc_structure(ifc_path: Path, max_lines: int = 50000) -> dict[str, Any]:
    class_counts: dict[str, int] = {}
    sample_entities: list[str] = []
    with ifc_path.open("r", encoding="utf-8", errors="replace") as fh:
        for step_id, cls_name, args_raw in _iter_step21_entities(fh, max_lines=max_lines):
            class_counts[cls_name] = class_counts.get(cls_name, 0) + 1
            if len(sample_entities) < 15 and not cls_name.startswith(("IFCCARTESIAN", "IFCDIRECTION", "IFCAXIS")):
                compact_args = _decode_step21_string(" ".join(args_raw.split()))[:80]
                sample_entities.append(f"#{step_id}={cls_name}({compact_args})")
    top_classes = dict(sorted(class_counts.items(), key=lambda x: x[1], reverse=True)[:35])
    return {"ifc_file": ifc_path.name, "entity_class_counts": top_classes, "sample_entities": sample_entities}


def stream_parse_ifc(
    ifc_path: Path,
    discipline: str = "General",
    include_ifc_classes: set[str] | None = None,
) -> Iterator[GraphNode]:
    ifc_geometry_primitives = {
        "IFCCARTESIANPOINT", "IFCDIRECTION", "IFCAXIS2PLACEMENT3D", "IFCAXIS2PLACEMENT2D",
        "IFCLOCALPLACEMENT", "IFCPOLYLINE", "IFCPOLYGONALLOOP", "IFCFACE", "IFCFACEOUTERBOUND",
        "IFCCLOSEDSHELL", "IFCFACETEDBREP", "IFCSHAPEREPRESENTATION", "IFCPRODUCTDEFINITIONSHAPE",
        "IFCEXTRUDEDAREASOLID", "IFCRECTANGLEPROFILEDEF", "IFCCIRCLEPROFILEDEF", "IFCSTYLEDITEM",
        "IFCSURFACESTYLE", "IFCCOLOURRGB", "IFCUNITASSIGNMENT", "IFCSIUNIT", "IFCOWNERHISTORY",
        "IFCPERSON", "IFCORGANIZATION", "IFCPERSONANDORGANIZATION", "IFCAPPLICATION",
        "IFCDIMENSIONALEXPONENTS", "IFCGEOMETRICREPRESENTATIONCONTEXT", "IFCRELCONTAINEDINSPATIALSTRUCTURE",
        "IFCRELDEFINESBYPROPERTIES", "IFCRELASSOCIATESMATERIAL", "IFCPROPERTYSET", "IFCPROPERTYSINGLEVALUE",
        "IFCELEMENTQUANTITY", "IFCQUANTITYAREA", "IFCQUANTITYVOLUME", "IFCQUANTITYLENGTH", "IFCQUANTITYWEIGHT", "IFCQUANTITYCOUNT",
        "IFCPROJECT", "IFCSITE", "IFCBUILDING", "IFCBUILDINGSTOREY", "IFCMATERIAL", "IFCMATERIALLAYER", "IFCMATERIALLAYERSET",
    }
    products: list[tuple[str, str, str, str]] = []   # (step_id, cls_name, guid, label)

    with ifc_path.open("r", encoding="utf-8", errors="replace") as fh:
        for step_id, cls_name, args_raw in _iter_step21_entities(fh):
            if (include_ifc_classes and cls_name in include_ifc_classes) or (
                not include_ifc_classes and cls_name not in ifc_geometry_primitives
                and not cls_name.startswith("IFCQUANTITY")
            ):
                quoted = [_decode_step21_string(q.replace("''", "'")) for q in re.findall(r"'((?:''|[^'])*)'", args_raw)]
                guid = quoted[0] if quoted else step_id
                label = " - ".join(q for q in quoted[1:4] if q) or cls_name
                products.append((step_id, cls_name, guid, label))

    # Quantities: one source of truth (qs_qto_engine.extract_ifc_qto): SI via the file's IfcUnitAssignment,
    # type-level sets, set-qualified keys (no last-wins between two sets), unstated unit types never read as scale 1.
    from qs_qto_engine import extract_ifc_qto  # lazy: qs_qto_engine imports this module

    q = extract_ifc_qto(ifc_path)
    per_elem: dict[str, dict[str, dict[str, str]]] = q["per_element"]
    unit_missing: dict[str, dict[str, str]] = q["per_element_unit_missing"]

    for step_id, cls_name, guid, label in products:
        quantities = per_elem.get(step_id, {})
        q_desc = ", ".join(f"{k}={v['value']} {v['unit']}" for k, v in quantities.items())
        body_txt = f"IFC entity #{step_id} (GUID {guid})" + (f" | Quantities: {q_desc}" if q_desc else "")
        only = next(iter(quantities.values())) if len(quantities) == 1 else None  # no pick among several
        yield GraphNode(
            node_id=f"BIM:{ifc_path.stem}:{step_id}",
            node_type="BIM_ELEMENT",
            title=f"{cls_name} - {label}",
            body=body_txt,
            discipline=discipline,
            tracking_stage="VERIFIED",
            quantity=only["value"] if only else None,
            unit=only["unit"] if only else "",
            confidence_mode="EXTRACTED_CODE",
            source_file=ifc_path.name,
            source_locator=f"STEP #{step_id}",
            metadata={
                "ifc_class": cls_name,
                "guid": guid,
                "quantities": quantities,  # keyed "QSET.QNAME", SI values (exact strings)
                "quantity_units_normalized_to_si": True,
                "quantities_without_stated_unit": unit_missing.get(step_id, {}),
                **({} if only or not quantities else
                   {"primary_quantity": None,
                    "primary_quantity_note": "Several quantities; none is chosen as primary. Map the one the BOQ "
                                             "item measures (QSET.QNAME) in the take-off config."}),
            },
        )
