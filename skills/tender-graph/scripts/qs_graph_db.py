#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "ezdxf>=1.3.0",
#     "shapely>=2.0.0",
#     "python-docx>=1.1.0",
# ]
# ///
r"""CharterQS Versioned Project Knowledge Graph, Lifecycle Tracker, CAD/BIM QTO & Addendum Diff Core.

100% Zero-Hardcode Architecture + Git-Style Tender Versioning:
- Multi-layer connected entities (`DOCUMENT -> BOQ_SECTION -> PREAMBLE / BOQ_ITEM <-> SYSTEM_SCOPE <-> SPEC / PAGE / DRAWING / BIM / PACKAGE / QUOTE / RFI`).
- Lifecycle `tracking_stage` (`UNASSIGNED` -> `PACKAGED_RFQ` / `SELF_PERFORM_PENDING` -> `QUOTED` -> `PRICED_DRY_COST`).
- O(N) Bucketed 4-Pass Revision & Addendum Diff Engine (`REV-00` -> `REV-01`...) immune to row-insertion ID collisions.
- Full ISO 10303-21 IFC BIM parser honoring `IFCUNITASSIGNMENT` (`MILLI`, `CENTI`, `FOOT`, `INCH`), `IFCRELDEFINESBYTYPE`, and `\S\'` escapes.
- Multi-geometry CAD DXF QTO engine with 100%-stdlib ASCII DXF group-code & polygon fallback when `ezdxf`/`shapely` are absent.
"""

from __future__ import annotations

import hashlib
import json
import math
import re
import sqlite3
import unicodedata
from collections import Counter, deque
from dataclasses import dataclass, field
from datetime import datetime, timezone
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Iterable, Iterator

CONFIDENCE_MODES = frozenset(
    {"EXTRACTED_CODE", "VISION_OCR", "ENGINEER_CONFIRMED", "PLUG_ESTIMATE", "SEMANTIC_MATCH"}
)
STATUS_FLAGS = frozenset(
    {"OK", "RFI_CONFLICT", "ORPHAN", "OUTLIER", "MISSING_DOC", "SUPERSEDED", "STALE_PACKAGE"}
)

CHUNK_SIZE = 65536  # 64 KB streaming hash chunks - < 1 MB RAM on 50 GB BIM files
_ISO_STEP21_STMT_RE = re.compile(r"^#(\d+)\s*=\s*([A-Za-z0-9_]+)\s*\((.*)\)\s*$", re.DOTALL)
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
    18: ("Astronomical Units", Decimal("149597870700")),
    19: ("Light Years", Decimal("9460730472580800")),
    20: ("Parsecs", Decimal("30856775814913673")),
    21: ("US Survey Feet", Decimal("0.3048006096012192")),
    22: ("US Survey Inches", Decimal("0.0254000508001016")),
    23: ("US Survey Yards", Decimal("0.9144018288036576")),
    24: ("US Survey Miles", Decimal("1609.347218694437")),
}

_IFC_SI_PREFIX_FACTORS: dict[str, Decimal] = {
    "EXA": Decimal("1e18"),
    "PETA": Decimal("1e15"),
    "TERA": Decimal("1e12"),
    "GIGA": Decimal("1e9"),
    "MEGA": Decimal("1e6"),
    "KILO": Decimal("1e3"),
    "HECTO": Decimal("1e2"),
    "DECA": Decimal("1e1"),
    "DECI": Decimal("1e-1"),
    "CENTI": Decimal("1e-2"),
    "MILLI": Decimal("1e-3"),
    "MICRO": Decimal("1e-6"),
    "NANO": Decimal("1e-9"),
    "PICO": Decimal("1e-12"),
}


def compute_file_sha256(path: Path) -> str:
    """Compute SHA-256 in 64 KB streaming chunks for constant memory usage."""
    digest = hashlib.sha256()
    with path.open("rb") as fh:
        while chunk := fh.read(CHUNK_SIZE):
            digest.update(chunk)
    return digest.hexdigest()


def _safe_dec(val: str | Decimal | int | float | None) -> Decimal | None:
    if val is None or val == "":
        return None
    try:
        d = Decimal(str(val))
        return d if d.is_finite() else None
    except InvalidOperation:
        return None


def _tokenize_fts_unicode61(query: str) -> list[str]:
    """Extract tokens matching SQLite FTS5 `unicode61` (Unicode Letters, Numbers, Combining Marks; excluding `_` and all punctuation)."""
    tokens: list[str] = []
    cur: list[str] = []
    for ch in query:
        cat0 = unicodedata.category(ch)[0]
        if ch != "_" and cat0 in ("L", "N", "M"):
            cur.append(ch)
        else:
            if cur:
                tok = "".join(cur)
                if any(unicodedata.category(c)[0] in ("L", "N") for c in tok):
                    tokens.append(tok)
                cur.clear()
    if cur:
        tok = "".join(cur)
        if any(unicodedata.category(c)[0] in ("L", "N") for c in tok):
            tokens.append(tok)
    return tokens


@dataclass
class GraphNode:
    node_id: str
    node_type: str  # DOCUMENT | DOCUMENT_PAGE | SYSTEM_SCOPE | BOQ_SECTION | CONTRACT_CLAUSE | SPEC_SECTION | DRAWING | BIM_ELEMENT | BOQ_ITEM | VENDOR | PACKAGE | RFI | QUOTE | SCHEDULE_ACTIVITY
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
    edge_type: str  # CONTAINS_SECTION | CONTAINS_ITEM | GOVERNED_BY_PREAMBLE | BELONGS_TO_SYSTEM | SPECIFIES | DRAWN_ON | APPROVED_VENDOR | BELONGS_TO_PACKAGE | CONFLICTS_WITH | QUOTED_BY | INHERITS_CONTEXT | SUPERSEDES | PRECEDES_ACTIVITY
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
        try:
            res = self.conn.execute("PRAGMA journal_mode=WAL;").fetchone()
            if not res or str(res[0]).upper() != "WAL":
                self.conn.execute("PRAGMA journal_mode=DELETE;")
        except sqlite3.OperationalError:
            self.conn.execute("PRAGMA journal_mode=DELETE;")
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
        rows = self.conn.execute("SELECT revision_code FROM revisions ORDER BY revision_id").fetchall()
        if not rows:
            return "REV-00"
        if not create_new:
            return str(rows[-1]["revision_code"])
        max_num = len(rows) - 1
        existing = {str(r["revision_code"]) for r in rows}
        for code in existing:
            m = re.match(r"^REV-(\d+)$", code, re.IGNORECASE)
            if m:
                max_num = max(max_num, int(m.group(1)))
        next_num = max_num + 1
        while f"REV-{next_num:02d}" in existing:
            next_num += 1
        return f"REV-{next_num:02d}"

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
        """Compare incoming BOQ items against prior active BOQ items using O(N) 4-pass renumbering-resilient alignment.

        Guarantees zero `node_id` collision when an Addendum inserts a new row above existing rows
        (shifting old rows down while old rows reclaim their original `old["node_id"]`).
        """
        stats = {"added": 0, "modified": 0, "deleted": 0, "stale_packages": 0}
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

        all_existing_ids: set[str] = {
            str(r["node_id"])
            for r in self.conn.execute("SELECT node_id FROM nodes").fetchall()
        }

        def _norm_ws(val: Any) -> str:
            return " ".join(str(val or "").lower().split())

        def _norm_unit(val: Any) -> str:
            return "".join(str(val or "").lower().split())

        old_sigs: list[dict[str, Any]] = []
        old_zone_desc_counts: Counter[tuple[str, str]] = Counter()
        for idx, r in enumerate(old_rows):
            meta = json.loads(r["metadata_json"] or "{}")
            zone = (r["zone_or_building"] or "").strip()
            sec = _norm_ws(meta.get("parent_heading") or zone)
            code = str(meta.get("item_code") or "").strip()
            raw_d = str(meta.get("raw_description") or r["title"]).strip()
            nd = _norm_ws(raw_d)
            old_zone_desc_counts[(zone, nd)] += 1
            old_sigs.append(
                {
                    "idx": idx,
                    "row": r,
                    "zone": zone,
                    "sec": sec,
                    "code": code,
                    "raw_desc": raw_d,
                    "norm_desc": nd,
                    "qty": _safe_dec(r["quantity"]),
                }
            )

        new_sigs: list[dict[str, Any]] = []
        new_zone_desc_counts: Counter[tuple[str, str]] = Counter()
        for idx, n in enumerate(new_boq_nodes):
            meta = n.metadata or {}
            zone = (n.zone_or_building or "").strip()
            sec = _norm_ws(meta.get("parent_heading") or zone)
            code = str(meta.get("item_code") or "").strip()
            raw_d = str(meta.get("raw_description") or n.title).strip()
            nd = _norm_ws(raw_d)
            new_zone_desc_counts[(zone, nd)] += 1
            new_sigs.append(
                {
                    "idx": idx,
                    "node": n,
                    "zone": zone,
                    "sec": sec,
                    "code": code,
                    "raw_desc": raw_d,
                    "norm_desc": nd,
                    "qty": _safe_dec(n.quantity),
                }
            )

        matched_old: set[int] = set()
        pair_for_new: dict[int, int] = {}

        def _pop_unmatched(bucket: deque[int] | None) -> int | None:
            while bucket:
                cand_idx = bucket[0]
                if cand_idx in matched_old:
                    bucket.popleft()
                    continue
                bucket.popleft()
                return cand_idx
            return None

        # Pass 1 (O(N)): Exact (zone, sec, code, norm_desc, qty)
        b_p1: dict[tuple[Any, ...], deque[int]] = {}
        for osig in old_sigs:
            b_p1.setdefault((osig["zone"], osig["sec"], osig["code"], osig["norm_desc"], osig["qty"]), deque()).append(osig["idx"])
        for ns in new_sigs:
            oi = _pop_unmatched(b_p1.get((ns["zone"], ns["sec"], ns["code"], ns["norm_desc"], ns["qty"])))
            if oi is not None:
                matched_old.add(oi)
                pair_for_new[ns["idx"]] = oi

        # Pass 2 (O(N)): Same (zone, sec, code, norm_desc) then (zone, code, norm_desc) - qty/unit/rate changed
        b_p2a: dict[tuple[str, str, str, str], deque[int]] = {}
        b_p2b: dict[tuple[str, str, str], deque[int]] = {}
        for osig in old_sigs:
            if osig["idx"] not in matched_old:
                b_p2a.setdefault((osig["zone"], osig["sec"], osig["code"], osig["norm_desc"]), deque()).append(osig["idx"])
                b_p2b.setdefault((osig["zone"], osig["code"], osig["norm_desc"]), deque()).append(osig["idx"])
        for ns in new_sigs:
            if ns["idx"] in pair_for_new:
                continue
            oi = _pop_unmatched(b_p2a.get((ns["zone"], ns["sec"], ns["code"], ns["norm_desc"])))
            if oi is None:
                oi = _pop_unmatched(b_p2b.get((ns["zone"], ns["code"], ns["norm_desc"])))
            if oi is not None:
                matched_old.add(oi)
                pair_for_new[ns["idx"]] = oi

        # Pass 3 (O(N)): Renumbered item recovery - same (zone, sec, norm_desc), or unique-in-zone (zone, norm_desc)
        b_p3a: dict[tuple[str, str, str], deque[int]] = {}
        b_p3b: dict[tuple[str, str], deque[int]] = {}
        for osig in old_sigs:
            if osig["idx"] not in matched_old and len(osig["norm_desc"]) >= 4:
                b_p3a.setdefault((osig["zone"], osig["sec"], osig["norm_desc"]), deque()).append(osig["idx"])
                if old_zone_desc_counts[(osig["zone"], osig["norm_desc"])] == 1:
                    b_p3b.setdefault((osig["zone"], osig["norm_desc"]), deque()).append(osig["idx"])
        for ns in new_sigs:
            if ns["idx"] in pair_for_new or len(ns["norm_desc"]) < 4:
                continue
            oi = _pop_unmatched(b_p3a.get((ns["zone"], ns["sec"], ns["norm_desc"])))
            if oi is None and new_zone_desc_counts[(ns["zone"], ns["norm_desc"])] == 1:
                oi = _pop_unmatched(b_p3b.get((ns["zone"], ns["norm_desc"])))
            if oi is not None:
                matched_old.add(oi)
                pair_for_new[ns["idx"]] = oi

        # Pass 4 (O(N)): Specification/description edit on same (zone, sec, code) then (zone, code)
        b_p4a: dict[tuple[str, str, str], deque[int]] = {}
        b_p4b: dict[tuple[str, str], deque[int]] = {}
        for osig in old_sigs:
            if osig["idx"] not in matched_old and osig["code"]:
                b_p4a.setdefault((osig["zone"], osig["sec"], osig["code"]), deque()).append(osig["idx"])
                b_p4b.setdefault((osig["zone"], osig["code"]), deque()).append(osig["idx"])
        for ns in new_sigs:
            if ns["idx"] in pair_for_new or not ns["code"]:
                continue
            oi = _pop_unmatched(b_p4a.get((ns["zone"], ns["sec"], ns["code"])))
            if oi is None:
                oi = _pop_unmatched(b_p4b.get((ns["zone"], ns["code"])))
            if oi is not None:
                matched_old.add(oi)
                pair_for_new[ns["idx"]] = oi

        # Reserve all claimed old node_ids + existing DB node_ids BEFORE assigning IDs to newly ADDED rows!
        reserved_ids: set[str] = set(all_existing_ids)
        for old_idx in pair_for_new.values():
            reserved_ids.add(str(old_sigs[old_idx]["row"]["node_id"]))

        stale_pkgs_triggered: set[str] = set()

        for ns in new_sigs:
            n = ns["node"]
            old_idx = pair_for_new.get(ns["idx"])
            if old_idx is None:
                if n.node_id in reserved_ids:
                     clean_rev = re.sub(r"[^A-Za-z0-9]+", "", revision_code).upper() or "NEW"
                     cand_id = f"{n.node_id}-{clean_rev}"
                     seq = 2
                     while cand_id in reserved_ids:
                         cand_id = f"{n.node_id}-{clean_rev}-{seq}"
                         seq += 1
                     n.node_id = cand_id
                reserved_ids.add(n.node_id)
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
            if n.tracking_stage in ("PROVISIONAL_SUM", "RATE_ONLY"):
                pass
            elif old["tracking_stage"] not in ("UNASSIGNED", "REFERENCE_DOC", "RATE_ONLY", "PROVISIONAL_SUM"):
                n.tracking_stage = old["tracking_stage"]

            renum_note = (
                f" [Renumbered {osig['code']} -> {ns['code']}]"
                if (osig["code"] and ns["code"] and osig["code"] != ns["code"])
                else ""
            )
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
                    pkg_alert = f"STALE_PACKAGE: Item belongs to {n.package_code} - update subcontractor RFQ/quote!"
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
                    old_value=osig["raw_desc"][:500],
                    new_value=ns["raw_desc"][:500],
                    delta_summary=d_msg,
                    impact_alert=pkg_alert,
                    source_locator=n.source_locator,
                )

            old_r, new_r = _safe_dec(old["unit_rate"]), _safe_dec(n.unit_rate)
            unit_changed = _norm_unit(old["unit"]) != _norm_unit(n.unit)
            desc_changed = ns["norm_desc"] != osig["norm_desc"]
            qty_changed = old_q != new_q
            if (unit_changed or desc_changed) and n.tracking_stage in ("QUOTED", "PRICED_DRY_COST", "SUBMITTED_SELLING_RATE"):
                n.tracking_stage = "STALE_QUOTE_NEEDS_RECHECK"
                if new_r is None:
                    n.metadata = dict(n.metadata or {})
                    n.metadata["_clear_stale_amount"] = True
            elif qty_changed and new_r is None and n.total_amount is None and old_r is not None:
                if new_q is not None:
                    n.unit_rate = str(old["unit_rate"])
                    old_tot_dec = _safe_dec(old["total_amount"])
                    if old_tot_dec is not None:
                        dp_tot = max(0, -int(old_tot_dec.as_tuple().exponent))
                    else:
                        r_exp = max(0, -int(old_r.as_tuple().exponent))
                        dp_tot = r_exp if r_exp in (0, 2, 3, 4) else 2
                    q_step = Decimal("1") if dp_tot == 0 else Decimal(f"0.{'0' * (dp_tot - 1)}1")
                    n.total_amount = str((new_q * old_r).quantize(q_step, rounding=ROUND_HALF_UP))
                else:
                    n.metadata = dict(n.metadata or {})
                    n.metadata["_clear_stale_amount"] = True
            if new_r is not None and old_r != new_r:
                if old_r is not None:
                    r_msg = f"Rate {old_r} -> {new_r}{renum_note}"
                    changes_found.append(r_msg)
                    pkg_alert = f"STALE_PACKAGE: {n.package_code} rate modified!" if n.package_code else ""
                    if n.package_code:
                        stale_pkgs_triggered.add(n.package_code)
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
                        impact_alert=pkg_alert,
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

        for osig in old_sigs:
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
        rel = str(path.resolve())
        row = self.conn.execute(
            "SELECT sha256, size_bytes, mtime_ns FROM file_manifest WHERE file_path = ?",
            (rel,),
        ).fetchone()
        if row is None:
            row = self.conn.execute(
                "SELECT sha256, size_bytes, mtime_ns FROM file_manifest WHERE file_path = ?",
                (str(path),),
            ).fetchone()
        if row and row["size_bytes"] == stat.st_size and row["mtime_ns"] == stat.st_mtime_ns:
            return False, row["sha256"]
        sha = compute_file_sha256(path)
        if row and row["sha256"].split(":")[0] == sha:
            self.conn.execute(
                "UPDATE file_manifest SET mtime_ns = ?, file_path = ? WHERE file_path IN (?, ?)",
                (stat.st_mtime_ns, rel, rel, str(path)),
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
        norm_path = str(path.resolve())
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
                    norm_path,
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
                (revision_code, path.name, norm_path, sha256, stat.st_size, change_type, notes),
            )

    def upsert_nodes(self, nodes: Iterable[GraphNode], batch_size: int = 5000) -> int:
        # Note: For BOQ_ITEM updates (e.g. an Addendum changing a MEASURED_ITEM into RATE_ONLY with quantity=NULL),
        # `quantity` accepts `excluded.quantity` directly rather than COALESCE retaining stale pre-Addendum quantities,
        # while `unit_rate` and `total_amount` preserve prior pricing when a re-ingest doesn't carry pricing.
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
                quantity=CASE WHEN excluded.node_type = 'BOQ_ITEM' THEN excluded.quantity ELSE COALESCE(excluded.quantity, nodes.quantity) END,
                unit=CASE WHEN excluded.node_type = 'BOQ_ITEM' THEN excluded.unit WHEN excluded.unit != '' THEN excluded.unit ELSE nodes.unit END,
                unit_rate=COALESCE(excluded.unit_rate, nodes.unit_rate),
                total_amount=CASE
                    WHEN json_extract(excluded.metadata_json, '$._clear_stale_amount') = 1 THEN excluded.total_amount
                    ELSE COALESCE(excluded.total_amount, nodes.total_amount)
                END,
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

    def search_fts(
        self,
        query: str,
        limit: int = 25,
        discipline: str = "",
        node_type: str = "",
    ) -> list[dict[str, Any]]:
        safe_tokens = _tokenize_fts_unicode61(query)
        if not safe_tokens:
            return []
        where_extra = ""
        extra_params: list[Any] = []
        if discipline:
            where_extra += " AND LOWER(n.discipline) = LOWER(?)"
            extra_params.append(discipline)
        if node_type:
            where_extra += " AND UPPER(n.node_type) = UPPER(?)"
            extra_params.append(node_type)
        sql_q = f"""
            SELECT n.*, bm25(nodes_fts) AS rank
            FROM nodes_fts f
            JOIN nodes n ON n.rowid = f.rowid
            WHERE nodes_fts MATCH ?{where_extra}
            ORDER BY rank
            LIMIT ?
        """
        try:
            if len(safe_tokens) > 1:
                and_expr = " AND ".join(f'"{t.replace(chr(34), "")}"*' for t in safe_tokens)
                rows = self.conn.execute(sql_q, (and_expr, *extra_params, limit)).fetchall()
                if rows:
                    return [dict(r) for r in rows]
            or_expr = " OR ".join(f'"{t.replace(chr(34), "")}"*' for t in safe_tokens)
            rows = self.conn.execute(sql_q, (or_expr, *extra_params, limit)).fetchall()
            return [dict(r) for r in rows]
        except sqlite3.OperationalError:
            return []

    def find_orphan_boq_items(self, limit: int | None = None) -> list[dict[str, Any]]:
        """Return active BOQ items lacking direct OR parent-section SPECIFIES / DRAWN_ON links."""
        lim_clause = f" LIMIT {int(limit)}" if (limit is not None and int(limit) > 0) else ""
        rows = self.conn.execute(
            f"""
            SELECT n.*
            FROM nodes n
            WHERE n.node_type = 'BOQ_ITEM'
              AND n.change_status != 'DELETED'
              AND NOT EXISTS (
                  SELECT 1 FROM edges e
                  WHERE (e.source_id = n.node_id OR e.target_id = n.node_id)
                    AND e.edge_type IN ('SPECIFIES', 'DRAWN_ON')
              )
              AND NOT EXISTS (
                  SELECT 1 FROM edges ep
                  JOIN edges es ON es.source_id = ep.source_id
                  WHERE ep.target_id = n.node_id
                    AND ep.edge_type = 'CONTAINS_ITEM'
                    AND es.edge_type IN ('SPECIFIES', 'DRAWN_ON')
              )
            ORDER BY n.node_id{lim_clause}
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


# =============================================================================
# CAD DXF QTO ENGINE (ezdxf + shapely with 100%-Stdlib ASCII DXF Fallback)
# =============================================================================


def _resolve_dxf_insunits_code(raw_val: Any) -> tuple[int, str, Decimal, bool]:
    """Return `(code, name, linear_scale_to_meters, known_metric_normalized)`."""
    try:
        code = int(raw_val)
    except (TypeError, ValueError):
        code = 0
    if code in _DXF_INSUNITS_MAP:
        name, scale = _DXF_INSUNITS_MAP[code]
        return code, name, scale, (code != 0)
    return code, f"Unknown ({code})", Decimal("1"), False


def _lwpolyline_exact_metrics(pts_xyb: list[tuple[float, float, float]], closed: bool) -> tuple[float, float]:
    """Compute exact (length_or_perimeter, area) for a DXF LWPOLYLINE honoring bulge arcs."""
    n = len(pts_xyb)
    if n < 2:
        return 0.0, 0.0
    # Drop duplicate closing vertex if draftsman snapped last vertex to first vertex AND marked closed
    eff_pts = list(pts_xyb)
    if len(eff_pts) >= 3 and math.hypot(eff_pts[-1][0] - eff_pts[0][0], eff_pts[-1][1] - eff_pts[0][1]) <= 1e-6 and abs(eff_pts[-1][2]) < 1e-12:
        closed = True
        eff_pts.pop()
    n = len(eff_pts)
    if n < 2:
        return 0.0, 0.0
    seg_count = n if closed else n - 1
    total_len = 0.0
    signed_area = 0.0
    for i in range(seg_count):
        x1, y1, b = eff_pts[i]
        x2, y2, _ = eff_pts[(i + 1) % n]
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


def _is_valid_simple_polygon_2d(pts: list[tuple[float, float]]) -> bool:
    """Validate simple non-self-intersecting 2D polygon using shapely when available, else pure-stdlib segment check."""
    if len(pts) < 3:
        return False
    try:
        from shapely.geometry import Polygon

        poly = Polygon(pts)
        return bool(poly.is_valid and poly.area > 0)
    except ImportError:
        pass
    # Pure-Python shoelace + non-adjacent segment intersection check
    area2 = sum(pts[i][0] * pts[(i + 1) % len(pts)][1] - pts[(i + 1) % len(pts)][0] * pts[i][1] for i in range(len(pts)))
    if abs(area2) <= 1e-12:
        return False

    def _ccw(a: tuple[float, float], b: tuple[float, float], c: tuple[float, float]) -> float:
        return (b[0] - a[0]) * (c[1] - a[1]) - (b[1] - a[1]) * (c[0] - a[0])

    def _proper_intersect(p1: tuple[float, float], p2: tuple[float, float], p3: tuple[float, float], p4: tuple[float, float]) -> bool:
        d1, d2 = _ccw(p3, p4, p1), _ccw(p3, p4, p2)
        d3, d4 = _ccw(p1, p2, p3), _ccw(p1, p2, p4)
        return ((d1 > 1e-12 and d2 < -1e-12) or (d1 < -1e-12 and d2 > 1e-12)) and (
            (d3 > 1e-12 and d4 < -1e-12) or (d3 < -1e-12 and d4 > 1e-12)
        )

    m = len(pts)
    if m <= 250:
        for i in range(m):
            a1, a2 = pts[i], pts[(i + 1) % m]
            for j in range(i + 2, m):
                if i == 0 and j == m - 1:
                    continue
                if _proper_intersect(a1, a2, pts[j], pts[(j + 1) % m]):
                    return False
    return True


def _parse_ascii_dxf_stdlib(dxf_path: Path) -> dict[str, Any]:
    """100%-stdlib ASCII DXF group-code streamer for air-gapped sandboxes without `ezdxf`."""
    raw_lines = dxf_path.read_text(encoding="utf-8", errors="replace").splitlines()
    pairs: list[tuple[int, str]] = []
    for idx in range(0, len(raw_lines) - 1, 2):
        try:
            code = int(raw_lines[idx].strip())
        except ValueError:
            continue
        pairs.append((code, raw_lines[idx + 1].strip()))

    insunits_raw = 0
    layers: set[str] = set()
    block_counts: dict[str, int] = {}
    texts: list[str] = []
    closed_areas: list[dict[str, Any]] = []
    layer_qto: dict[str, dict[str, Decimal | int]] = {}

    def _ensure_lyr(lyr: str) -> dict[str, Decimal | int]:
        if lyr not in layer_qto:
            layer_qto[lyr] = {
                "entity_count": 0,
                "block_count": 0,
                "open_linear_length": Decimal("0"),
                "closed_area": Decimal("0"),
                "closed_perimeter": Decimal("0"),
                "raw_open_linear_length": Decimal("0"),
                "raw_closed_area": Decimal("0"),
                "raw_closed_perimeter": Decimal("0"),
            }
        return layer_qto[lyr]

    section = ""
    i = 0
    n = len(pairs)
    while i < n:
        c, v = pairs[i]
        if c == 0 and v == "SECTION" and i + 1 < n and pairs[i + 1][0] == 2:
            section = pairs[i + 1][1].upper()
            i += 2
            continue
        if c == 0 and v == "ENDSEC":
            section = ""
            i += 1
            continue
        if section == "HEADER" and c == 9 and v == "$INSUNITS" and i + 1 < n:
            try:
                insunits_raw = int(pairs[i + 1][1])
            except ValueError:
                insunits_raw = 0
            i += 2
            continue
        i += 1

    ins_code, ins_name, unit_scale, is_norm = _resolve_dxf_insunits_code(insunits_raw)
    area_scale = unit_scale * unit_scale

    # Second pass over ENTITIES section
    section = ""
    i = 0
    while i < n:
        c, v = pairs[i]
        if c == 0 and v == "SECTION" and i + 1 < n and pairs[i + 1][0] == 2:
            section = pairs[i + 1][1].upper()
            i += 2
            continue
        if c == 0 and v == "ENDSEC":
            section = ""
            i += 1
            continue
        if section == "ENTITIES" and c == 0:
            etype = v.upper()
            j = i + 1
            ent_pairs: list[tuple[int, str]] = []
            while j < n and pairs[j][0] != 0:
                ent_pairs.append(pairs[j])
                j += 1
            lyr = next((ev for ec, ev in ent_pairs if ec == 8), "0") or "0"
            space_flag = next((ev for ec, ev in ent_pairs if ec == 67), "0")
            is_paperspace = space_flag == "1"
            if not is_paperspace:
                layers.add(lyr)
                lq = _ensure_lyr(lyr)
                lq["entity_count"] = int(lq["entity_count"]) + 1
            if etype in ("TEXT", "MTEXT"):
                t_parts = [ev for ec, ev in ent_pairs if ec in (1, 3)]
                txt = re.sub(r"\\[A-Za-z][^;]*;|[{}]", "", "".join(t_parts)).strip()
                if txt:
                    texts.append(txt)
            elif not is_paperspace:
                if etype == "INSERT":
                    bname = next((ev for ec, ev in ent_pairs if ec == 2), "")
                    rc = int(float(next((ev for ec, ev in ent_pairs if ec == 70), "1") or 1))
                    cc = int(float(next((ev for ec, ev in ent_pairs if ec == 71), "1") or 1))
                    cnt = max(1, rc) * max(1, cc)
                    if bname:
                        block_counts[bname] = block_counts.get(bname, 0) + cnt
                        lq["block_count"] = int(lq["block_count"]) + cnt
                elif etype == "LINE":
                    x1 = float(next((ev for ec, ev in ent_pairs if ec == 10), "0"))
                    y1 = float(next((ev for ec, ev in ent_pairs if ec == 20), "0"))
                    z1 = float(next((ev for ec, ev in ent_pairs if ec == 30), "0"))
                    x2 = float(next((ev for ec, ev in ent_pairs if ec == 11), "0"))
                    y2 = float(next((ev for ec, ev in ent_pairs if ec == 21), "0"))
                    z2 = float(next((ev for ec, ev in ent_pairs if ec == 31), "0"))
                    raw_d = Decimal(str(math.dist((x1, y1, z1), (x2, y2, z2))))
                    lq["raw_open_linear_length"] = Decimal(lq["raw_open_linear_length"]) + raw_d
                    lq["open_linear_length"] = Decimal(lq["open_linear_length"]) + raw_d * unit_scale
                elif etype == "CIRCLE":
                    rad = float(next((ev for ec, ev in ent_pairs if ec == 40), "0"))
                    raw_a = Decimal(str(math.pi * rad * rad))
                    raw_p = Decimal(str(2.0 * math.pi * rad))
                    sa, sp = raw_a * area_scale, raw_p * unit_scale
                    closed_areas.append({"layer": lyr, "area": str(sa.quantize(Decimal("0.0001"))), "perimeter": str(sp.quantize(Decimal("0.0001"))), "raw_area": str(raw_a.quantize(Decimal("0.0001"))), "raw_perimeter": str(raw_p.quantize(Decimal("0.0001"))), "shape": "CIRCLE"})
                    lq["raw_closed_area"] = Decimal(lq["raw_closed_area"]) + raw_a
                    lq["raw_closed_perimeter"] = Decimal(lq["raw_closed_perimeter"]) + raw_p
                    lq["closed_area"] = Decimal(lq["closed_area"]) + sa
                    lq["closed_perimeter"] = Decimal(lq["closed_perimeter"]) + sp
                elif etype == "ARC":
                    rad = float(next((ev for ec, ev in ent_pairs if ec == 40), "0"))
                    a1 = float(next((ev for ec, ev in ent_pairs if ec == 50), "0"))
                    a2 = float(next((ev for ec, ev in ent_pairs if ec == 51), "0"))
                    ang = (a2 - a1) % 360.0 or 360.0
                    raw_arc = Decimal(str(rad * math.radians(ang)))
                    lq["raw_open_linear_length"] = Decimal(lq["raw_open_linear_length"]) + raw_arc
                    lq["open_linear_length"] = Decimal(lq["open_linear_length"]) + raw_arc * unit_scale
                elif etype == "LWPOLYLINE":
                    flag = int(float(next((ev for ec, ev in ent_pairs if ec == 70), "0") or 0))
                    is_closed = bool(flag & 1)
                    pts_xyb: list[tuple[float, float, float]] = []
                    cur_x: float | None = None
                    cur_y: float = 0.0
                    cur_b: float = 0.0
                    for ec, ev in ent_pairs:
                        if ec == 10:
                            if cur_x is not None:
                                pts_xyb.append((cur_x, cur_y, cur_b))
                            cur_x, cur_y, cur_b = float(ev), 0.0, 0.0
                        elif ec == 20 and cur_x is not None:
                            cur_y = float(ev)
                        elif ec == 42 and cur_x is not None:
                            cur_b = float(ev)
                    if cur_x is not None:
                        pts_xyb.append((cur_x, cur_y, cur_b))
                    if len(pts_xyb) >= 3 and math.hypot(pts_xyb[-1][0] - pts_xyb[0][0], pts_xyb[-1][1] - pts_xyb[0][1]) <= 1e-6:
                        is_closed = True
                    has_bulge = any(abs(p[2]) >= 1e-12 for p in pts_xyb)
                    if is_closed and (len(pts_xyb) >= 3 or (len(pts_xyb) == 2 and has_bulge)):
                        if has_bulge or _is_valid_simple_polygon_2d([(p[0], p[1]) for p in pts_xyb if True]):
                            pf, af = _lwpolyline_exact_metrics(pts_xyb, closed=True)
                            if af > 0.0:
                                raw_a, raw_p = Decimal(str(af)), Decimal(str(pf))
                                sa, sp = raw_a * area_scale, raw_p * unit_scale
                                closed_areas.append({"layer": lyr, "area": str(sa.quantize(Decimal("0.0001"))), "perimeter": str(sp.quantize(Decimal("0.0001"))), "raw_area": str(raw_a.quantize(Decimal("0.0001"))), "raw_perimeter": str(raw_p.quantize(Decimal("0.0001"))), "shape": "LWPOLYLINE"})
                                lq["raw_closed_area"] = Decimal(lq["raw_closed_area"]) + raw_a
                                lq["raw_closed_perimeter"] = Decimal(lq["raw_closed_perimeter"]) + raw_p
                                lq["closed_area"] = Decimal(lq["closed_area"]) + sa
                                lq["closed_perimeter"] = Decimal(lq["closed_perimeter"]) + sp
                    elif len(pts_xyb) >= 2:
                        olf, _ = _lwpolyline_exact_metrics(pts_xyb, closed=False)
                        raw_l = Decimal(str(olf))
                        lq["raw_open_linear_length"] = Decimal(lq["raw_open_linear_length"]) + raw_l
                        lq["open_linear_length"] = Decimal(lq["open_linear_length"]) + raw_l * unit_scale
            i = j
            continue
        i += 1

    return {
        "insunits_code": ins_code,
        "insunits_name": ins_name,
        "unit_scale": unit_scale,
        "is_metric_normalized": is_norm,
        "layers": sorted(layers),
        "block_counts": block_counts,
        "block_attribs": [],
        "texts": texts,
        "closed_areas": closed_areas,
        "layer_qto": layer_qto,
    }


def _extract_dxf_entity_text(entity: Any, dxftype: str) -> str:
    if dxftype == "MTEXT":
        return (entity.plain_text() or "").strip()
    if dxftype == "TEXT":
        return (entity.dxf.text or "").strip()
    if dxftype in ("DIMENSION",):
        t = (getattr(entity.dxf, "text", "") or "").strip()
        return t if t and t != "<>" else ""
    if dxftype in ("MLEADER", "MULTILEADER"):
        try:
            ctx = getattr(entity, "context", None)
            if ctx and getattr(ctx, "mtext", None):
                return (ctx.mtext.default_content or "").strip()
        except Exception:
            pass
    return ""


def probe_dxf_structure(dxf_path: Path) -> dict[str, Any]:
    try:
        import ezdxf
    except ImportError:
        fb = _parse_ascii_dxf_stdlib(dxf_path)
        return {
            "dxf_file": dxf_path.name,
            "insunits_code": fb["insunits_code"],
            "insunits_name": fb["insunits_name"],
            "unit_scale_to_meters": float(fb["unit_scale"]),
            "already_normalized_to_meters": fb["is_metric_normalized"],
            "layers": fb["layers"][:80],
            "block_counts": dict(list(fb["block_counts"].items())[:40]),
            "closed_polylines_count": len(fb["closed_areas"]),
            "sample_texts": fb["texts"][:25],
            "engine": "stdlib_ascii_dxf_fallback",
        }

    doc = ezdxf.readfile(str(dxf_path))
    insunits_code, insunits_name, unit_scale, is_norm = _resolve_dxf_insunits_code(doc.header.get("$INSUNITS", 0))
    msp = doc.modelspace()
    layers: set[str] = set()
    blocks: dict[str, int] = {}
    sample_texts: list[str] = []
    seen_texts: set[str] = set()
    closed_poly_count = 0

    def _probe_entity(
        entity: Any,
        parent_layer: str = "",
        visited_blocks: frozenset[str] = frozenset(),
        depth: int = 0,
        text_only: bool = False,
    ) -> None:
        nonlocal closed_poly_count
        raw_lyr = getattr(entity.dxf, "layer", "0") or "0"
        lyr = parent_layer if (raw_lyr == "0" and parent_layer) else raw_lyr
        if not text_only:
            layers.add(lyr)
        dt = entity.dxftype()
        if dt == "INSERT":
            bname = entity.dxf.name
            rc = max(1, int(getattr(entity.dxf, "row_count", 1) or 1))
            cc = max(1, int(getattr(entity.dxf, "col_count", 1) or 1))
            if not text_only:
                blocks[bname] = blocks.get(bname, 0) + (rc * cc)
            if bname not in visited_blocks and depth < 16:
                try:
                    for ve in entity.virtual_entities():
                        _probe_entity(ve, parent_layer=lyr, visited_blocks=visited_blocks | {bname}, depth=depth + 1, text_only=text_only)
                except Exception:
                    pass
        elif dt in ("TEXT", "MTEXT", "DIMENSION", "MLEADER", "MULTILEADER") and len(sample_texts) < 30:
            txt = _extract_dxf_entity_text(entity, dt)
            if txt and txt not in seen_texts:
                seen_texts.add(txt)
                sample_texts.append(txt[:120])
        elif not text_only and dt == "LWPOLYLINE":
            pts = list(entity.get_points("xy"))
            visually_closed = len(pts) >= 3 and math.hypot(pts[-1][0] - pts[0][0], pts[-1][1] - pts[0][1]) <= 1e-6
            if entity.closed or visually_closed:
                closed_poly_count += 1
        elif not text_only and dt == "POLYLINE" and getattr(entity, "is_closed", False):
            closed_poly_count += 1

    for entity in msp:
        _probe_entity(entity)
    for layout in doc.layouts:
        if layout.name.lower() != "model":
            for entity in layout:
                _probe_entity(entity, text_only=True)

    return {
        "dxf_file": dxf_path.name,
        "insunits_code": insunits_code,
        "insunits_name": insunits_name,
        "unit_scale_to_meters": float(unit_scale),
        "already_normalized_to_meters": is_norm,
        "layers": sorted(layers)[:80],
        "block_counts": dict(list(blocks.items())[:40]),
        "closed_polylines_count": closed_poly_count,
        "sample_texts": sample_texts,
    }


def parse_dxf_drawing(
    dxf_path: Path, discipline: str = "General", drawing_code: str = ""
) -> tuple[list[GraphNode], list[GraphEdge]]:
    code_id = drawing_code or dxf_path.stem
    sheet_id = f"DRW:{code_id}"

    try:
        import ezdxf
    except ImportError:
        fb = _parse_ascii_dxf_stdlib(dxf_path)
        serialized_fb = {
            k: {
                "entity_count": v["entity_count"],
                "block_count": v["block_count"],
                "open_linear_length": str(Decimal(v["open_linear_length"]).quantize(Decimal("0.0001"))),
                "closed_area": str(Decimal(v["closed_area"]).quantize(Decimal("0.0001"))),
                "closed_perimeter": str(Decimal(v["closed_perimeter"]).quantize(Decimal("0.0001"))),
                "raw_open_linear_length": str(Decimal(v["raw_open_linear_length"]).quantize(Decimal("0.0001"))),
                "raw_closed_area": str(Decimal(v["raw_closed_area"]).quantize(Decimal("0.0001"))),
                "raw_closed_perimeter": str(Decimal(v["raw_closed_perimeter"]).quantize(Decimal("0.0001"))),
            }
            for k, v in sorted(fb["layer_qto"].items())
        }
        return [
            GraphNode(
                node_id=sheet_id,
                node_type="DRAWING",
                title=f"CAD Drawing {dxf_path.name} ({code_id})",
                body=" | ".join(fb["texts"]),
                discipline=discipline,
                tracking_stage="VERIFIED",
                confidence_mode="EXTRACTED_CODE",
                source_file=dxf_path.name,
                source_locator=f"Modelspace ({len(fb['layers'])} layers)",
                metadata={
                    "drawing_code": code_id,
                    "insunits_code": fb["insunits_code"],
                    "insunits_name": fb["insunits_name"],
                    "unit_scale_to_meters": float(fb["unit_scale"]),
                    "already_normalized_to_meters": fb["is_metric_normalized"],
                    "normalized_unit_linear": "m" if fb["is_metric_normalized"] else "drawing_units",
                    "normalized_unit_area": "m2" if fb["is_metric_normalized"] else "drawing_units2",
                    "layers": fb["layers"],
                    "block_counts": fb["block_counts"],
                    "block_attributes": [],
                    "closed_polylines": fb["closed_areas"][:300],
                    "layer_qto_summary": serialized_fb,
                },
            )
        ], []

    doc = ezdxf.readfile(str(dxf_path))
    insunits_code, insunits_name, unit_scale, is_norm = _resolve_dxf_insunits_code(doc.header.get("$INSUNITS", 0))
    area_scale = unit_scale * unit_scale
    msp = doc.modelspace()

    layers: set[str] = set()
    block_counts: dict[str, int] = {}
    block_attribs: list[dict[str, str]] = []
    texts: list[str] = []
    seen_nested_texts: set[str] = set()
    closed_areas: list[dict[str, Any]] = []
    layer_qto: dict[str, dict[str, Decimal | int]] = {}

    def _ensure_layer(lyr: str) -> dict[str, Decimal | int]:
        if lyr not in layer_qto:
            layer_qto[lyr] = {
                "entity_count": 0,
                "block_count": 0,
                "open_linear_length": Decimal("0"),
                "closed_area": Decimal("0"),
                "closed_perimeter": Decimal("0"),
                "raw_open_linear_length": Decimal("0"),
                "raw_closed_area": Decimal("0"),
                "raw_closed_perimeter": Decimal("0"),
            }
        return layer_qto[lyr]

    def _record_closed_shape(lyr: str, raw_area: Decimal, raw_perim: Decimal, shape_name: str) -> None:
        lq = _ensure_layer(lyr)
        scaled_area = raw_area * area_scale
        scaled_perim = raw_perim * unit_scale
        closed_areas.append(
            {
                "layer": lyr,
                "area": str(scaled_area.quantize(Decimal("0.0001"))),
                "perimeter": str(scaled_perim.quantize(Decimal("0.0001"))),
                "raw_area": str(raw_area.quantize(Decimal("0.0001"))),
                "raw_perimeter": str(raw_perim.quantize(Decimal("0.0001"))),
                "shape": shape_name,
            }
        )
        lq["raw_closed_area"] = Decimal(lq["raw_closed_area"]) + raw_area
        lq["raw_closed_perimeter"] = Decimal(lq["raw_closed_perimeter"]) + raw_perim
        lq["closed_area"] = Decimal(lq["closed_area"]) + scaled_area
        lq["closed_perimeter"] = Decimal(lq["closed_perimeter"]) + scaled_perim

    def _visit_entity(
        entity: Any,
        parent_layer: str = "",
        visited_blocks: frozenset[str] = frozenset(),
        depth: int = 0,
        text_only: bool = False,
    ) -> None:
        raw_lyr = getattr(entity.dxf, "layer", "0") or "0"
        lyr = parent_layer if (raw_lyr == "0" and parent_layer) else raw_lyr
        dxftype = entity.dxftype()

        if text_only:
            if dxftype == "INSERT":
                bname = entity.dxf.name
                for a in getattr(entity, "attribs", []):
                    atxt = (a.dxf.text or "").strip()
                    if atxt and atxt not in seen_nested_texts:
                        seen_nested_texts.add(atxt)
                        texts.append(atxt)
                if bname not in visited_blocks and depth < 16:
                    try:
                        for ve in entity.virtual_entities():
                            _visit_entity(ve, parent_layer=lyr, visited_blocks=visited_blocks | {bname}, depth=depth + 1, text_only=True)
                    except Exception:
                        pass
            elif dxftype in ("TEXT", "MTEXT", "DIMENSION", "MLEADER", "MULTILEADER"):
                clean_txt = _extract_dxf_entity_text(entity, dxftype)
                if clean_txt and clean_txt not in seen_nested_texts:
                    seen_nested_texts.add(clean_txt)
                    texts.append(clean_txt)
            return

        layers.add(lyr)
        lq = _ensure_layer(lyr)
        lq["entity_count"] = int(lq["entity_count"]) + 1

        if dxftype == "INSERT":
            bname = entity.dxf.name
            rc = max(1, int(getattr(entity.dxf, "row_count", 1) or 1))
            cc = max(1, int(getattr(entity.dxf, "col_count", 1) or 1))
            cnt = rc * cc
            block_counts[bname] = block_counts.get(bname, 0) + cnt
            lq["block_count"] = int(lq["block_count"]) + cnt
            attrs = {a.dxf.tag: a.dxf.text for a in getattr(entity, "attribs", [])}
            if attrs:
                block_attribs.append({"block": bname, "layer": lyr, **attrs})
            if bname not in visited_blocks and depth < 16:
                try:
                    for ve in entity.virtual_entities():
                        _visit_entity(ve, parent_layer=lyr, visited_blocks=visited_blocks | {bname}, depth=depth + 1)
                except Exception:
                    pass
        elif dxftype in ("TEXT", "MTEXT", "DIMENSION", "MLEADER", "MULTILEADER"):
            clean_txt = _extract_dxf_entity_text(entity, dxftype)
            if clean_txt:
                if depth == 0:
                    texts.append(clean_txt)
                elif clean_txt not in seen_nested_texts:
                    seen_nested_texts.add(clean_txt)
                    texts.append(clean_txt)
        elif dxftype == "LINE":
            s_pt, e_pt = entity.dxf.start, entity.dxf.end
            raw_dist = Decimal(str(math.dist((s_pt.x, s_pt.y, getattr(s_pt, "z", 0.0)), (e_pt.x, e_pt.y, getattr(e_pt, "z", 0.0)))))
            lq["raw_open_linear_length"] = Decimal(lq["raw_open_linear_length"]) + raw_dist
            lq["open_linear_length"] = Decimal(lq["open_linear_length"]) + (raw_dist * unit_scale)
        elif dxftype == "ARC":
            r = float(entity.dxf.radius)
            ang = (float(entity.dxf.end_angle) - float(entity.dxf.start_angle)) % 360.0
            if ang == 0.0:
                ang = 360.0
            raw_arc = Decimal(str(r * math.radians(ang)))
            lq["raw_open_linear_length"] = Decimal(lq["raw_open_linear_length"]) + raw_arc
            lq["open_linear_length"] = Decimal(lq["open_linear_length"]) + (raw_arc * unit_scale)
        elif dxftype == "CIRCLE":
            r = float(entity.dxf.radius)
            _record_closed_shape(lyr, Decimal(str(math.pi * r * r)), Decimal(str(2.0 * math.pi * r)), "CIRCLE")
        elif dxftype == "LWPOLYLINE":
            pts_xyb = [(float(p[0]), float(p[1]), float(p[2])) for p in entity.get_points("xyb")]
            has_bulge = any(abs(p[2]) >= 1e-12 for p in pts_xyb)
            visually_closed = len(pts_xyb) >= 3 and math.hypot(pts_xyb[-1][0] - pts_xyb[0][0], pts_xyb[-1][1] - pts_xyb[0][1]) <= 1e-6
            is_closed = bool(entity.closed or visually_closed)
            if is_closed and (len(pts_xyb) >= 3 or (len(pts_xyb) == 2 and has_bulge)):
                pts_2d = [(p[0], p[1]) for p in (pts_xyb[:-1] if visually_closed and not entity.closed else pts_xyb)]
                valid_shape = True if has_bulge else _is_valid_simple_polygon_2d(pts_2d)
                if valid_shape:
                    perim_f, area_f = _lwpolyline_exact_metrics(pts_xyb, closed=True)
                    if area_f > 0.0:
                        _record_closed_shape(lyr, Decimal(str(area_f)), Decimal(str(perim_f)), "LWPOLYLINE")
            elif len(pts_xyb) >= 2:
                open_len_f, _ = _lwpolyline_exact_metrics(pts_xyb, closed=False)
                raw_len = Decimal(str(open_len_f))
                lq["raw_open_linear_length"] = Decimal(lq["raw_open_linear_length"]) + raw_len
                lq["open_linear_length"] = Decimal(lq["open_linear_length"]) + (raw_len * unit_scale)
        elif dxftype == "POLYLINE":
            verts = [(float(v.dxf.location.x), float(v.dxf.location.y), float(getattr(v.dxf, "bulge", 0.0) or 0.0)) for v in getattr(entity, "vertices", [])]
            visually_closed = len(verts) >= 3 and math.hypot(verts[-1][0] - verts[0][0], verts[-1][1] - verts[0][1]) <= 1e-6
            is_closed = bool(getattr(entity, "is_closed", False) or visually_closed)
            if is_closed and len(verts) >= 3:
                perim_f, area_f = _lwpolyline_exact_metrics(verts, closed=True)
                if area_f > 0.0:
                    _record_closed_shape(lyr, Decimal(str(area_f)), Decimal(str(perim_f)), "POLYLINE")
            elif len(verts) >= 2:
                open_len_f, _ = _lwpolyline_exact_metrics(verts, closed=False)
                raw_len = Decimal(str(open_len_f))
                lq["raw_open_linear_length"] = Decimal(lq["raw_open_linear_length"]) + raw_len
                lq["open_linear_length"] = Decimal(lq["open_linear_length"]) + (raw_len * unit_scale)
        elif dxftype in ("SPLINE", "ELLIPSE", "HATCH"):
            try:
                from ezdxf import path as ezpath

                p_objs = [ezpath.make_path(entity)] if dxftype != "HATCH" else list(ezpath.from_hatch(entity))
                for pobj in p_objs:
                    pts = [(float(v.x), float(v.y), 0.0) for v in pobj.flattening(distance=0.05)]
                    if len(pts) < 2:
                        continue
                    closed_p = dxftype == "HATCH" or (len(pts) >= 3 and math.hypot(pts[-1][0] - pts[0][0], pts[-1][1] - pts[0][1]) <= 1e-4)
                    pf, af = _lwpolyline_exact_metrics(pts, closed=closed_p)
                    if closed_p and af > 0.0:
                        _record_closed_shape(lyr, Decimal(str(af)), Decimal(str(pf)), dxftype)
                    else:
                        raw_len = Decimal(str(pf))
                        lq["raw_open_linear_length"] = Decimal(lq["raw_open_linear_length"]) + raw_len
                        lq["open_linear_length"] = Decimal(lq["open_linear_length"]) + (raw_len * unit_scale)
            except Exception:
                pass

    for entity in msp:
        _visit_entity(entity)
    # Extract title-block / note text from PaperSpace sheets without polluting ModelSpace geometry QTO
    for layout in doc.layouts:
        if layout.name.lower() != "model":
            for entity in layout:
                _visit_entity(entity, text_only=True)

    serialized_layer_qto = {
        k: {
            "entity_count": v["entity_count"],
            "block_count": v["block_count"],
            "open_linear_length": str(Decimal(v["open_linear_length"]).quantize(Decimal("0.0001"))),
            "closed_area": str(Decimal(v["closed_area"]).quantize(Decimal("0.0001"))),
            "closed_perimeter": str(Decimal(v["closed_perimeter"]).quantize(Decimal("0.0001"))),
            "raw_open_linear_length": str(Decimal(v["raw_open_linear_length"]).quantize(Decimal("0.0001"))),
            "raw_closed_area": str(Decimal(v["raw_closed_area"]).quantize(Decimal("0.0001"))),
            "raw_closed_perimeter": str(Decimal(v["raw_closed_perimeter"]).quantize(Decimal("0.0001"))),
        }
        for k, v in sorted(layer_qto.items())
    }

    nodes = [
        GraphNode(
            node_id=sheet_id,
            node_type="DRAWING",
            title=f"CAD Drawing {dxf_path.name} ({code_id})",
            body=" | ".join(texts),
            discipline=discipline,
            tracking_stage="VERIFIED",
            confidence_mode="EXTRACTED_CODE",
            source_file=dxf_path.name,
            source_locator=f"Modelspace ({len(layers)} layers)",
            metadata={
                "drawing_code": code_id,
                "insunits_code": insunits_code,
                "insunits_name": insunits_name,
                "unit_scale_to_meters": float(unit_scale),
                "already_normalized_to_meters": is_norm,
                "normalized_unit_linear": "m" if is_norm else "drawing_units",
                "normalized_unit_area": "m2" if is_norm else "drawing_units2",
                "layers": sorted(layers),
                "block_counts": block_counts,
                "block_attributes": block_attribs[:300],
                "closed_polylines": closed_areas[:300],
                "layer_qto_summary": serialized_layer_qto,
            },
        )
    ]
    return nodes, []


# =============================================================================
# BIM IFC STEP-21 STREAMING ENGINE (Full Unit Normalization & Escape Safety)
# =============================================================================


def _iter_step21_entities(
    fh: Iterable[str], max_lines: int | None = None
) -> Iterator[tuple[str, str, str]]:
    """Stream ISO 10303-21 (STEP / IFC) entity statements with O(1) memory.

    Correctly handles `''` doubled single-quote escapes, `\\\\` escaped backslashes,
    `\\S\\'` (`§` section sign) escapes inside strings, and `/* ... */` block comments.
    """
    buf: list[str] = []
    in_string = False
    in_comment = False
    for line_idx, line in enumerate(fh):
        if max_lines is not None and line_idx >= max_lines:
            break
        i = 0
        n = len(line)
        seg_start = 0
        while i < n:
            if in_comment:
                if line[i : i + 2] == "*/":
                    in_comment = False
                    i += 2
                    seg_start = i
                else:
                    i += 1
            elif in_string:
                ch = line[i]
                if ch == "\\":
                    if line[i : i + 3] == "\\S\\" and i + 3 < n:
                        i += 4
                        continue
                    if i + 1 < n and line[i + 1] == "\\":
                        i += 2
                        continue
                    i += 1
                elif ch == "'":
                    if i + 1 < n and line[i + 1] == "'":
                        i += 2
                        continue
                    in_string = False
                    i += 1
                else:
                    i += 1
            else:
                ch = line[i]
                if ch == "'":
                    in_string = True
                    i += 1
                elif ch == "/" and line[i : i + 2] == "/*":
                    if i > seg_start:
                        buf.append(line[seg_start:i])
                    buf.append(" ")
                    in_comment = True
                    i += 2
                elif ch == ";":
                    if i > seg_start:
                        buf.append(line[seg_start:i])
                    stmt = "".join(buf).strip()
                    buf.clear()
                    i += 1
                    seg_start = i
                    if stmt.startswith("#"):
                        sm = _ISO_STEP21_STMT_RE.match(stmt)
                        if sm:
                            yield sm.group(1), sm.group(2).upper(), sm.group(3)
                else:
                    i += 1
        if not in_comment:
            rem = line[seg_start:]
            if buf or in_string or rem.strip():
                buf.append(rem)


def _split_step_args(args_raw: str) -> list[str]:
    """Split top-level comma-separated STEP arguments respecting single-quoted strings (`''`, `\\\\`, `\\S\\.`) and parens."""
    parts: list[str] = []
    cur: list[str] = []
    in_string = False
    depth = 0
    i = 0
    n = len(args_raw)
    while i < n:
        ch = args_raw[i]
        if in_string:
            if ch == "\\":
                if args_raw[i : i + 3] == "\\S\\" and i + 3 < n:
                    cur.append(args_raw[i : i + 4])
                    i += 4
                    continue
                if i + 1 < n and args_raw[i + 1] == "\\":
                    cur.append("\\\\")
                    i += 2
                    continue
                cur.append(ch)
                i += 1
            elif ch == "'":
                if i + 1 < n and args_raw[i + 1] == "'":
                    cur.append("''")
                    i += 2
                    continue
                in_string = False
                cur.append(ch)
                i += 1
            else:
                cur.append(ch)
                i += 1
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
            i += 1
    if cur or parts:
        parts.append("".join(cur).strip())
    return parts


def _decode_step21_string(text: str) -> str:
    r"""Decode ISO 10303-21 STEP string escapes (\X2\...\X0\, \X4\...\X0\, \X\xx, \S\c, \\)."""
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


_IFC_NON_PRODUCT_FRAGMENTS = (
    "IFCREL", "POINT", "DIRECTION", "PLACEMENT", "AXIS", "LOOP", "FACE", "SHELL", "BREP",
    "REPRESENTATION", "SHAPE", "SOLID", "PROFILE", "STYLE", "COLOUR", "COLOR", "UNIT",
    "OWNERHISTORY", "PERSON", "ORGANIZATION", "APPLICATION", "DIMENSION", "CONTEXT",
    "PROPERTY", "QUANTITY", "MATERIAL", "CURVE", "SURFACE", "VECTOR", "VERTEX", "EDGE",
    "CONNECTED", "TESSELLATED", "TRIANGULATED", "POLYLINE", "CARTESIAN", "GRID",
    "PRESENTATION", "LAYER", "DRAUGHTING", "ANNOTATION", "TEXT", "FONT", "FILL",
    "CLASSIFICATION", "LIBRARY", "APPROVAL", "DOCUMENT", "ADDRESS", "TELECOM",
    "POSTAL", "ACTOR", "GROUP", "ZONE", "COST", "CURRENCY", "MONETARY", "TIME",
    "CALENDAR", "WORK", "TASK", "PROCESS", "PROCEDURE", "EVENT", "RESOURCE",
    "CONSTRAINT", "OBJECTIVE", "METRIC", "TABLE", "DERIVED", "MEASURE",
)
_IFC_NON_PRODUCT_EXACT = frozenset(
    {"IFCPROJECT", "IFCSITE", "IFCBUILDING", "IFCBUILDINGSTOREY", "IFCSPACE", "IFCOPENINGELEMENT"}
)


def _is_physical_ifc_element(cls_name: str, args: list[str]) -> bool:
    """Identify physical building elements (requiring a valid arg[0] IfcGloballyUniqueId string and non-geometry class)."""
    if cls_name in _IFC_NON_PRODUCT_EXACT or cls_name.endswith("TYPE"):
        return False
    if any(frag in cls_name for frag in _IFC_NON_PRODUCT_FRAGMENTS):
        return False
    if not args or not (len(args[0]) >= 2 and args[0].startswith("'") and args[0].endswith("'")):
        return False
    return len(args) >= 7


def _extract_step_numeric(raw_tok: str) -> Decimal | None:
    s = raw_tok.strip()
    m_wrapped = re.match(r"^[A-Za-z0-9_]+\(\s*([+\-]?\d+(?:\.\d*)?(?:[eE][+\-]?\d+)?)\s*\)$", s)
    if m_wrapped:
        s = m_wrapped.group(1)
    try:
        d = Decimal(s)
        return d if d.is_finite() else None
    except InvalidOperation:
        return None


def probe_ifc_structure(ifc_path: Path, max_lines: int | None = None) -> dict[str, Any]:
    """Pass 1: Stream entire IFC file in O(1) memory so large header coordinate blocks never hide physical classes."""
    class_counts: dict[str, int] = {}
    sample_entities: list[str] = []
    project_units: list[str] = []
    with ifc_path.open("r", encoding="utf-8", errors="replace") as fh:
        for step_id, cls_name, args_raw in _iter_step21_entities(fh, max_lines=max_lines):
            class_counts[cls_name] = class_counts.get(cls_name, 0) + 1
            if cls_name in ("IFCSIUNIT", "IFCCONVERSIONBASEDUNIT") and len(project_units) < 12:
                project_units.append(f"#{step_id}={cls_name}({_decode_step21_string(' '.join(args_raw.split()))[:80]})")
            if len(sample_entities) < 15 and not any(f in cls_name for f in ("CARTESIAN", "DIRECTION", "AXIS", "POINT", "LOOP", "FACE")):
                compact_args = _decode_step21_string(" ".join(args_raw.split()))[:80]
                sample_entities.append(f"#{step_id}={cls_name}({compact_args})")
    top_classes = dict(sorted(class_counts.items(), key=lambda x: x[1], reverse=True)[:35])
    return {
        "ifc_file": ifc_path.name,
        "project_units": project_units,
        "entity_class_counts": top_classes,
        "sample_entities": sample_entities,
    }


def stream_parse_ifc(
    ifc_path: Path,
    discipline: str = "General",
    include_ifc_classes: set[str] | None = None,
) -> Iterator[GraphNode]:
    unit_by_qcls = {
        "IFCQUANTITYVOLUME": ("VOLUMEUNIT", "m3"),
        "IFCQUANTITYAREA": ("AREAUNIT", "m2"),
        "IFCQUANTITYLENGTH": ("LENGTHUNIT", "m"),
        "IFCQUANTITYWEIGHT": ("MASSUNIT", "kg"),
        "IFCQUANTITYCOUNT": ("COUNTUNIT", "pcs"),
    }

    # Unit table tracking: `IFCSIUNIT`, `IFCMEASUREWITHUNIT`, `IFCCONVERSIONBASEDUNIT`, `IFCUNITASSIGNMENT`
    unit_defs: dict[str, tuple[str, Decimal]] = {}        # step_id -> (unit_type, scale_to_si_m_m2_m3_kg)
    measure_with_unit: dict[str, tuple[Decimal, str]] = {} # step_id -> (ratio_val, base_unit_step_id)
    conv_units: dict[str, tuple[str, str, str]] = {}       # step_id -> (unit_type, name, mwu_step_id)
    assigned_unit_ids: list[str] = []

    qty_leaf: dict[str, tuple[str, str, str, str]] = {}    # step_id -> (qcls, qname, qval_raw, unit_ref_id)
    qset_refs: dict[str, list[str]] = {}                   # qset_id -> [qty_step_ids]
    rel_links: list[tuple[list[str], str]] = []            # ([prod_ids], qset_id)
    type_psets: dict[str, list[str]] = {}                  # type_step_id -> [qset_or_pset_ids]
    rel_types: list[tuple[list[str], str]] = []            # ([prod_ids], type_step_id)
    products: list[tuple[str, str, str, str]] = []         # (step_id, cls_name, guid, label)

    inc_upper = {c.upper() for c in include_ifc_classes} if include_ifc_classes else None

    with ifc_path.open("r", encoding="utf-8", errors="replace") as fh:
        for step_id, cls_name, args_raw in _iter_step21_entities(fh):
            if cls_name == "IFCSIUNIT":
                parts = _split_step_args(args_raw)
                utype = parts[1].strip(".") if len(parts) > 1 else ""
                pfx = parts[2].strip(".") if len(parts) > 2 and parts[2] != "$" else ""
                uname = parts[3].strip(".") if len(parts) > 3 else ""
                p_fac = _IFC_SI_PREFIX_FACTORS.get(pfx.upper(), Decimal("1"))
                if utype == "LENGTHUNIT":
                    scale = p_fac
                elif utype == "AREAUNIT":
                    scale = p_fac * p_fac
                elif utype == "VOLUMEUNIT":
                    scale = p_fac * p_fac * p_fac
                elif utype == "MASSUNIT":
                    # IFC base SI mass unit is GRAM (`KILO` + `GRAM` = 1 kg -> scale 1; bare `GRAM` -> 0.001 kg)
                    scale = (p_fac / Decimal("1000")) if "GRAM" in uname.upper() else p_fac
                else:
                    scale = Decimal("1")
                unit_defs[step_id] = (utype, scale)
            elif cls_name == "IFCMEASUREWITHUNIT":
                parts = _split_step_args(args_raw)
                if len(parts) >= 2:
                    v_dec = _extract_step_numeric(parts[0])
                    u_m = re.match(r"^#(\d+)$", parts[1].strip())
                    if v_dec is not None and u_m:
                        measure_with_unit[step_id] = (v_dec, u_m.group(1))
            elif cls_name == "IFCCONVERSIONBASEDUNIT":
                parts = _split_step_args(args_raw)
                if len(parts) >= 4:
                    utype = parts[1].strip(".")
                    cname = _unquote_step_str(parts[2]).upper()
                    m_mwu = re.match(r"^#(\d+)$", parts[3].strip())
                    if m_mwu:
                        conv_units[step_id] = (utype, cname, m_mwu.group(1))
            elif cls_name == "IFCUNITASSIGNMENT":
                assigned_unit_ids.extend(re.findall(r"#(\d+)", args_raw))
            elif cls_name in unit_by_qcls:
                parts = _split_step_args(args_raw)
                qname = _unquote_step_str(parts[0]) if parts else cls_name
                uref = ""
                if len(parts) > 2 and parts[2].startswith("#"):
                    uref = parts[2].lstrip("#").strip()
                qval = _unquote_step_str(parts[3]) if len(parts) > 3 else ""
                qty_leaf[step_id] = (cls_name, qname, qval, uref)
            elif cls_name == "IFCELEMENTQUANTITY":
                parts = _split_step_args(args_raw)
                if len(parts) >= 6:
                    qset_refs[step_id] = re.findall(r"#(\d+)", parts[5])
            elif cls_name == "IFCRELDEFINESBYPROPERTIES":
                parts = _split_step_args(args_raw)
                if len(parts) >= 6:
                    prod_ids = re.findall(r"#(\d+)", parts[4])
                    m_qset = re.search(r"#(\d+)", parts[5])
                    if prod_ids and m_qset:
                        rel_links.append((prod_ids, m_qset.group(1)))
            elif cls_name == "IFCRELDEFINESBYTYPE":
                parts = _split_step_args(args_raw)
                if len(parts) >= 6:
                    prod_ids = re.findall(r"#(\d+)", parts[4])
                    m_t = re.search(r"#(\d+)", parts[5])
                    if prod_ids and m_t:
                        rel_types.append((prod_ids, m_t.group(1)))
            else:
                parts = _split_step_args(args_raw)
                if cls_name.endswith("TYPE") and len(parts) >= 6 and parts[5].startswith("("):
                    ps = re.findall(r"#(\d+)", parts[5])
                    if ps:
                        type_psets[step_id] = ps
                if (inc_upper is not None and cls_name in inc_upper) or (
                    inc_upper is None and _is_physical_ifc_element(cls_name, parts)
                ):
                    guid = _unquote_step_str(parts[0]) if parts and parts[0] != "$" else step_id
                    str_fields = [
                        _unquote_step_str(p)
                        for p in parts[2:8]
                        if len(p) >= 2 and p.startswith("'") and p.endswith("'")
                    ]
                    label = " - ".join(s for s in str_fields[:3] if s) or cls_name
                    products.append((step_id, cls_name, guid, label))

    # Resolve conversion-based units (e.g., FOOT = 0.3048 * METRE or 304.8 * MILLIMETRE)
    for cuid, (utype, cname, mwu_id) in conv_units.items():
        if mwu_id in measure_with_unit:
            ratio, base_id = measure_with_unit[mwu_id]
            base_scale = unit_defs.get(base_id, (utype, Decimal("1")))[1]
            unit_defs[cuid] = (utype, ratio * base_scale)
        else:
            fallback_conv = {
                "INCH": Decimal("0.0254"),
                "FOOT": Decimal("0.3048"),
                "FEET": Decimal("0.3048"),
                "YARD": Decimal("0.9144"),
                "SQUARE FOOT": Decimal("0.09290304"),
                "SQUARE INCH": Decimal("0.00064516"),
                "CUBIC FOOT": Decimal("0.028316846592"),
                "CUBIC YARD": Decimal("0.764554857984"),
                "POUND": Decimal("0.45359237"),
            }
            unit_defs[cuid] = (utype, fallback_conv.get(cname, Decimal("1")))

    project_scale_by_utype: dict[str, Decimal] = {
        "LENGTHUNIT": Decimal("1"),
        "AREAUNIT": Decimal("1"),
        "VOLUMEUNIT": Decimal("1"),
        "MASSUNIT": Decimal("1"),
        "COUNTUNIT": Decimal("1"),
    }
    for uid in assigned_unit_ids:
        if uid in unit_defs:
            ut, sc = unit_defs[uid]
            if ut in project_scale_by_utype:
                project_scale_by_utype[ut] = sc

    # Propagate type-level `IfcElementQuantity` definitions (`IFCRELDEFINESBYTYPE`)
    all_links = list(rel_links)
    for prod_ids, tid in rel_types:
        for qsid in type_psets.get(tid, []):
            if qsid in qset_refs:
                all_links.append((prod_ids, qsid))

    prod_qmap: dict[str, dict[str, Any]] = {}
    for prod_ids, qset_id in all_links:
        if qset_id not in qset_refs:
            continue
        for qid in qset_refs[qset_id]:
            if qid not in qty_leaf:
                continue
            qcls, qname, qval_raw, uref = qty_leaf[qid]
            utype, si_unit = unit_by_qcls[qcls]
            scale = unit_defs[uref][1] if (uref and uref in unit_defs) else project_scale_by_utype.get(utype, Decimal("1"))
            raw_dec = _extract_step_numeric(qval_raw)
            if raw_dec is not None:
                scaled_dec = (raw_dec * scale).normalize()
                qval_str = format(scaled_dec, "f")
                if "." in qval_str:
                    qval_str = qval_str.rstrip("0").rstrip(".") or "0"
            else:
                qval_str = qval_raw

            for pid in prod_ids:
                entry = prod_qmap.setdefault(pid, {"quantities": {}, "primary_qty": "", "primary_unit": ""})
                entry["quantities"][qname] = {
                    "value": qval_str,
                    "raw_value": qval_raw,
                    "unit": si_unit,
                    "ifc_type": qcls,
                }
                cur_u = entry["primary_unit"]
                rank = {"m3": 5, "m2": 4, "m": 3, "kg": 2, "pcs": 1, "": 0}
                if rank.get(si_unit, 0) > rank.get(cur_u, 0):
                    entry["primary_qty"] = qval_str
                    entry["primary_unit"] = si_unit

    for step_id, cls_name, guid, label in products:
        qinfo = prod_qmap.get(step_id, {"quantities": {}, "primary_qty": "", "primary_unit": ""})
        q_desc = ", ".join(f"{k}={v['value']} {v['unit']}" for k, v in qinfo["quantities"].items())
        body_txt = f"IFC entity #{step_id} (GUID {guid})" + (f" | Quantities: {q_desc}" if q_desc else "")
        yield GraphNode(
            node_id=f"BIM:{ifc_path.stem}:{step_id}",
            node_type="BIM_ELEMENT",
            title=f"{cls_name} - {label}",
            body=body_txt,
            discipline=discipline,
            tracking_stage="VERIFIED",
            quantity=qinfo["primary_qty"] or None,
            unit=qinfo["primary_unit"],
            confidence_mode="EXTRACTED_CODE",
            source_file=ifc_path.name,
            source_locator=f"STEP #{step_id}",
            metadata={
                "ifc_class": cls_name,
                "guid": guid,
                "quantities": qinfo["quantities"],
            },
        )
