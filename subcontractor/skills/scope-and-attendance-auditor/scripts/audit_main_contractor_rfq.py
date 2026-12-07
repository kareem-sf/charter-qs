#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2", "pymupdf>=1.24.0"]
# ///
"""Audit a Main Contractor RFQ (Excel workbook or PDF subcontract order) for Subcontractor attendance & pricing risk.

Two-Pass, Zero-Hardcode:
- Pass 1 `--probe`: structural X-ray (sheets/columns/sample rows for .xlsx; detected tables, header cells
  and single-glyph inventory for .pdf). No language or template assumptions.
- Agent Brain: maps sheets/columns, attendance party columns, tick glyphs and allocation wording into an
  `RfqWorkbookContract` JSON (see qs_rfq_contract.py and SKILL.md).
- Pass 2 (this script with `--schema-json`): deterministic attendance allocation matrix, unallocated /
  conflicting / box-less attendance rows, numbering gaps, rate-only / lump-sum / prefilled pricing rows,
  each with an exact citation `[File - Page/Sheet - Item/Row]`.

Attendance contract kinds:
- `pdf_tickbox_table`: {"pages": [7, 8], "item_header": "Item", "description_header": "...",
   "party_columns": [{"header": "Channel", "party": "MAIN_CONTRACTOR"}, ...],
   "ticked_glyphs": ["☒"], "unticked_glyphs": ["☐"]}
- `xlsx_allocation_text`: {"sheet_name", "first_data_row", "last_data_row", "item_col", "description_col",
   "allocation_col", "allocation_value_map": {"By Subcontractor": "SUBCONTRACTOR", ...}}
- `xlsx_tickbox_columns`: {"sheet_name", "first_data_row", "item_col", "description_col",
   "party_columns": [{"col": 3, "party": "MAIN_CONTRACTOR"}], "ticked_values": ["X"]}
Every kind takes "our_party" as a Fact ({"value": <party label>, "source": ...}): which party label is us is
read from the document or confirmed by the Engineer, never assumed (missing -> exit 3 with one question).
Findings are reported, never silently dropped: rows read as section headings, ticks outside every party column
(AMBIGUOUS_TICK_POSITION) and UNCLASSIFIED pricing rows are listed with citations.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from collections import Counter
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_excel_engine import (  # noqa: E402
    FILL_ALERT,
    FILL_NAVY,
    FONT_HEADER,
    auto_fit_columns,
    probe_workbook_structure,
)
from qs_eitl import FactBook, NeedsEngineer, Question, emit_needs_engineer  # noqa: E402
from qs_rfq_contract import (  # noqa: E402
    AgentSchemaRequired, col_index, compare_rfq_to_source, hidden_structure, load_contract, norm_text, numbering_anomalies, read_pricing_rows,
    row_hidden, tax_basis_statements,
)
from qs_rule_facts import screen_engineer_sources  # noqa: E402

UNALLOCATED = "UNALLOCATED"
MULTIPLE = "MULTIPLE_ALLOCATED"
NO_BOXES = "NO_ALLOCATION_BOXES"
UNMAPPED = "UNMAPPED_ALLOCATION_TEXT"
AMBIGUOUS = "AMBIGUOUS_TICK_POSITION"


# ----------------------------------------------------------------------------------------------
# Pass 1: probes
# ----------------------------------------------------------------------------------------------
def probe_pdf(pdf_path: Path, max_pages: int = 60) -> dict[str, Any]:
    import pymupdf

    doc = pymupdf.open(str(pdf_path))
    pages: list[dict[str, Any]] = []
    glyphs: Counter[str] = Counter()
    for pno in range(min(doc.page_count, max_pages)):
        page = doc[pno]
        for w in page.get_text("words"):
            tok = w[4]
            if len(tok) == 1 and not tok.isalnum():
                glyphs[tok] += 1
        tabs = page.find_tables().tables
        if not tabs:
            continue
        tinfo = []
        for t in tabs:
            ext = t.extract()
            tinfo.append(
                {
                    "bbox": [round(v, 1) for v in t.bbox],
                    "rows": t.row_count,
                    "cols": t.col_count,
                    "header_rows": [[(c or "")[:40] for c in r] for r in ext[:3]],
                    "sample_rows": [[(c or "")[:60] for c in r] for r in ext[3:8]],
                }
            )
        pages.append({"page": pno + 1, "tables": tinfo})
    return {
        "file": pdf_path.name,
        "page_count": doc.page_count,
        "pages_with_tables": pages,
        "single_glyph_inventory": dict(glyphs.most_common(25)),
    }


# ----------------------------------------------------------------------------------------------
# Pass 2: attendance matrices
# ----------------------------------------------------------------------------------------------
def _center(b: tuple[float, float, float, float]) -> tuple[float, float]:
    return ((b[0] + b[2]) / 2.0, (b[1] + b[3]) / 2.0)


def _inside(pt: tuple[float, float], b: tuple[float, float, float, float], pad: float = 0.5) -> bool:
    return b[0] - pad <= pt[0] <= b[2] + pad and b[1] - pad <= pt[1] <= b[3] + pad


def _group_lines(words: list[tuple], tol: float = 2.5) -> list[list[tuple]]:
    lines: list[list[tuple]] = []
    for w in sorted(words, key=lambda w: ((w[1] + w[3]) / 2.0, w[0])):
        yc = (w[1] + w[3]) / 2.0
        if lines and abs(((lines[-1][0][1] + lines[-1][0][3]) / 2.0) - yc) <= tol:
            lines[-1].append(w)
        else:
            lines.append([w])
    return [sorted(ln, key=lambda w: w[0]) for ln in lines]


def extract_pdf_tickbox_attendance(pdf_path: Path, spec: dict[str, Any],
                                   headings: list[dict[str, Any]] | None = None) -> list[dict[str, Any]]:
    import pymupdf

    ticked = {str(g) for g in (spec.get("ticked_glyphs") or [])}
    unticked = {str(g) for g in (spec.get("unticked_glyphs") or [])}
    party_specs = spec.get("party_columns") or []
    if not ticked or not unticked or not party_specs:
        raise ValueError("pdf_tickbox_table requires ticked_glyphs, unticked_glyphs and party_columns.")
    item_hdr = norm_text(spec.get("item_header"))
    desc_hdr = norm_text(spec.get("description_header"))
    doc = pymupdf.open(str(pdf_path))
    out: list[dict[str, Any]] = []
    last_item: dict[str, Any] | None = None
    section = ""
    for pno in spec.get("pages") or []:
        page = doc[int(pno) - 1]
        words = page.get_text("words")
        for tab in page.find_tables().tables:
            ext = tab.extract()
            hdr_ranges: dict[str, list[tuple[float, float, float, float]]] = {}
            header_rows_idx: set[int] = set()
            for ri, row in enumerate(tab.rows[:3]):
                for ci, cb in enumerate(row.cells):
                    if cb is None:
                        continue
                    txt = norm_text(ext[ri][ci] if ci < len(ext[ri]) else "")
                    if not txt:
                        continue
                    for ps in party_specs:
                        if norm_text(ps.get("header")) and norm_text(ps.get("header")) in txt:
                            hdr_ranges.setdefault("P:" + str(ps.get("party")), []).append(cb)
                            header_rows_idx.add(ri)
                    if item_hdr and txt == item_hdr:
                        hdr_ranges.setdefault("ITEM", []).append(cb)
                        header_rows_idx.add(ri)
                    if desc_hdr and desc_hdr in txt:
                        hdr_ranges.setdefault("DESC", []).append(cb)
                        header_rows_idx.add(ri)
            party_keys = [k for k in hdr_ranges if k.startswith("P:")]
            if not party_keys or "ITEM" not in hdr_ranges or "DESC" not in hdr_ranges:
                continue  # not an attendance table on this page
            col_x = {k: (min(b[0] for b in v), max(b[2] for b in v)) for k, v in hdr_ranges.items()}
            header_bottom = max(b[3] for v in hdr_ranges.values() for b in v)
            first_body = True
            for row in tab.rows:
                rb = row.bbox
                if rb[1] < header_bottom - 0.5:
                    continue  # header band (incl. wrapped second header line)
                is_first_body, first_body = first_body, False
                rwords = [w for w in words if _inside(_center(w[:4]), rb)]
                item_words = [w for w in rwords if col_x["ITEM"][0] - 0.5 <= _center(w[:4])[0] <= col_x["ITEM"][1] + 0.5]
                desc_words = [w for w in rwords if col_x["DESC"][0] - 0.5 <= _center(w[:4])[0] <= col_x["DESC"][1] + 0.5]
                glyph_words = [w for w in rwords if w[4] in ticked or w[4] in unticked]
                item_label = " ".join(w[4] for w in sorted(item_words, key=lambda w: (w[1], w[0]))).strip()
                desc_lines = _group_lines(desc_words)
                desc_text = " ".join(" ".join(w[4] for w in ln) for ln in desc_lines).strip()
                # A box-less row with no text inside the description column is a section heading whose
                # text overflows the item column (e.g. a heading drawn across merged cells).
                heading_like = not glyph_words and not desc_words
                if section_break(row, tab) or heading_like or (not glyph_words and not item_label):
                    if is_first_body and last_item is not None and desc_text and not section_break(row, tab):
                        last_item["description"] += " " + desc_text  # continuation across a page break
                    elif rwords:
                        section = " ".join(w[4] for w in sorted(rwords, key=lambda w: (w[1], w[0]))).strip()
                        if headings is not None:
                            headings.append({"text": section, "page": int(pno),
                                             "reason": "full-width merged row" if section_break(row, tab)
                                             else "no tick box and no description text" if heading_like
                                             else "no tick box and no item label",
                                             "citation": f"[{pdf_path.name} - Page {pno} - '{section[:60]}']"})
                    continue
                cite = f"[{pdf_path.name} - Page {pno} - Item {item_label or '?'}]"
                if not glyph_words:
                    rec = {"item": item_label, "description": desc_text, "section": section, "allocation": NO_BOXES,
                           "ticked_parties": [], "citation": cite}
                    out.append(rec)
                    last_item = rec
                    continue
                # Split glyphs into sub-rows by vertical level (e.g. item 1 a/b/c/d)
                levels: list[list[tuple]] = _group_lines(glyph_words)
                parent_desc_lines = [ln for ln in desc_lines if (ln[0][1] + ln[0][3]) / 2.0 < (levels[0][0][1] + levels[0][0][3]) / 2.0 - 2.5]
                parent_desc = " ".join(" ".join(w[4] for w in ln) for ln in parent_desc_lines).strip()
                for lvl in levels:
                    ly = (lvl[0][1] + lvl[0][3]) / 2.0
                    parties: list[str] = []
                    unassigned = 0
                    unassigned_ticked = 0
                    for g in lvl:
                        gx = _center(g[:4])[0]
                        hit = [k for k in party_keys if col_x[k][0] - 0.5 <= gx <= col_x[k][1] + 0.5]
                        if not hit:
                            unassigned += 1
                            unassigned_ticked += int(g[4] in ticked)
                            continue
                        if g[4] in ticked:
                            parties.append(hit[0][2:])
                    # nearest description line to this glyph level (glyph and text baselines differ slightly)
                    near = sorted(desc_lines, key=lambda ln: abs((ln[0][1] + ln[0][3]) / 2.0 - ly))
                    line_h = max(1.0, (lvl[0][3] - lvl[0][1]))
                    same_line = [near[0]] if near and abs((near[0][0][1] + near[0][0][3]) / 2.0 - ly) <= line_h else []
                    sub_text = " ".join(w[4] for w in same_line[0]) if same_line else ""
                    if len(levels) > 1:
                        sub_label = sub_text.split(" ", 1)[0] if sub_text else str(levels.index(lvl) + 1)
                        label = f"{item_label}.{sub_label}" if item_label else sub_label
                        description = f"{parent_desc} :: {sub_text}".strip(" :")
                    else:
                        label, description = item_label, desc_text
                    alloc = (AMBIGUOUS if unassigned_ticked else UNALLOCATED if not parties
                             else parties[0] if len(parties) == 1 else MULTIPLE)
                    rec = {
                        "item": label,
                        "description": description,
                        "section": section,
                        "allocation": alloc,
                        "ticked_parties": parties,
                        "unassigned_glyphs": unassigned,
                        "unassigned_ticked_glyphs": unassigned_ticked,
                        "citation": f"[{pdf_path.name} - Page {pno} - Item {label or '?'}]",
                    }
                    out.append(rec)
                    last_item = rec
    return out


def section_break(row: Any, tab: Any) -> bool:
    # A full-width merged row (one cell spanning the table) is a section heading, never a continuation.
    real_cells = [c for c in row.cells if c is not None]
    return len(real_cells) == 1 and abs(real_cells[0][2] - real_cells[0][0] - (tab.bbox[2] - tab.bbox[0])) < 2.0


def extract_xlsx_attendance(xlsx_path: Path, spec: dict[str, Any]) -> list[dict[str, Any]]:
    wb = openpyxl.load_workbook(str(xlsx_path), data_only=True)
    sname = str(spec.get("sheet_name") or "")
    if sname not in wb.sheetnames:
        raise ValueError(f"Attendance sheet '{sname}' not found in {xlsx_path.name}.")
    ws = wb[sname]
    kind = spec.get("kind")
    where = f"attendance['{sname}']."
    item_c = col_index(spec.get("item_col"), "item_col", where)
    if not item_c:
        wb.close()
        raise AgentSchemaRequired(f"[AGENT_SCHEMA_REQUIRED] {where}item_col is required (a 1-based number or an Excel letter).")
    desc_c = col_index(spec.get("description_col"), "description_col", where) or item_c
    alloc_c = col_index(spec.get("allocation_col"), "allocation_col", where) if kind == "xlsx_allocation_text" else 0
    party_cols = [(col_index(pc.get("col"), "party_columns.col", where), str(pc.get("party"))) for pc in spec.get("party_columns") or []]
    first = int(spec.get("first_data_row") or 0)
    if not first:
        hdr_vals = {norm_text(v) for v in (spec.get("header_cell_values") or [])}
        rows = [r for r in range(1, ws.max_row + 1) if hdr_vals and norm_text(ws.cell(r, item_c).value) in hdr_vals]
        if len(rows) != 1:
            wb.close()
            raise AgentSchemaRequired(
                f"[AGENT_SCHEMA_REQUIRED] attendance header_cell_values match {len(rows)} rows {rows[:10]} in column "
                f"{item_c} of '{sname}': declare first_data_row (and last_data_row) explicitly.")
        first = rows[0] + 1
    last = int(spec.get("last_data_row") or ws.max_row)
    out: list[dict[str, Any]] = []
    vmap = {norm_text(k): str(v) for k, v in (spec.get("allocation_value_map") or {}).items()}
    tick_vals = {norm_text(v) for v in (spec.get("ticked_values") or [])}
    for r in range(first, min(last, ws.max_row) + 1):
        item = str(ws.cell(r, item_c).value or "").strip()
        desc = str(ws.cell(r, desc_c).value or "").strip()
        if not item and not desc:
            continue
        cite = f"[{xlsx_path.name} - Sheet {sname} - Row {r}]"
        hidden = row_hidden(ws, r)
        if kind == "xlsx_allocation_text":
            raw = str(ws.cell(r, alloc_c).value or "").strip()
            if not raw:
                alloc, parties = UNALLOCATED, []
            elif norm_text(raw) in vmap:
                alloc, parties = vmap[norm_text(raw)], [vmap[norm_text(raw)]]
            else:
                alloc, parties = UNMAPPED, []
            out.append({"item": item, "description": desc, "allocation": alloc, "allocation_text": raw,
                        "ticked_parties": parties, "citation": cite, "hidden_row": hidden})
        else:
            parties = [party for c, party in party_cols if norm_text(ws.cell(r, c).value) in tick_vals]
            alloc = UNALLOCATED if not parties else (parties[0] if len(parties) == 1 else MULTIPLE)
            out.append({"item": item, "description": desc, "allocation": alloc, "ticked_parties": parties,
                        "citation": cite, "hidden_row": hidden})
    wb.close()
    return out


def numbering_gaps(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Structural check: integer item numbers that skip values (e.g. 12 -> 25) or repeat."""
    nums: list[int] = []
    for rw in rows:
        head = str(rw["item"]).split(".", 1)[0].strip()
        if re.fullmatch(r"\d+", head):
            n = int(head)
            if not nums or nums[-1] != n:
                nums.append(n)
    gaps = []
    for a, b in zip(nums, nums[1:]):
        if b - a > 1:
            gaps.append({"after_item": a, "next_item": b, "missing_count": b - a - 1})
    dup = sorted(n for n, c in Counter(nums).items() if c > 1)
    return gaps + ([{"repeated_item_numbers": dup}] if dup else [])


# ----------------------------------------------------------------------------------------------
def build_risk_register(out_xlsx: Path, att_rows: list[dict[str, Any]], our_party: str,
                        ledger: list[dict[str, Any]]) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Attendance_Risk_Register"
    hdr = ["Item", "Section", "Description", "Allocation", "Ticked Parties", "Risk", "Citation"]
    ws.append(hdr)
    for c in range(1, len(hdr) + 1):
        ws.cell(1, c).font = FONT_HEADER
        ws.cell(1, c).fill = FILL_NAVY
    for rw in att_rows:
        alloc = rw["allocation"]
        risk = (
            "PRICE: obligation allocated to us" if alloc == our_party
            else "RFI: no party allocated" if alloc in (UNALLOCATED, NO_BOXES, UNMAPPED)
            else "RFI: tick outside every party column" if alloc == AMBIGUOUS
            else "RFI: conflicting allocation" if alloc == MULTIPLE
            else "OK: by others"
        )
        ws.append([rw["item"], rw.get("section", ""), rw["description"], alloc, ", ".join(rw["ticked_parties"]), risk,
                   rw["citation"]])
        if not risk.startswith("OK"):
            for c in range(1, len(hdr) + 1):
                ws.cell(ws.max_row, c).fill = FILL_ALERT
        ws.cell(ws.max_row, 3).alignment = Alignment(wrap_text=True)
    auto_fit_columns(ws)
    pv = wb.create_sheet("Provenance")
    pv.append(["Field", "Value", "Source"])
    for e in ledger:
        src = e["source"]
        pv.append([e["field"], e["value"], f"{src.get('file')} - {src.get('locator')}" if src.get("type") == "document"
                   else f"Engineer: Q '{src.get('question')}' A '{src.get('answer')}' at {src.get('confirmed_at')}"])
    wb.save(str(out_xlsx))


def _party_labels(spec: dict[str, Any]) -> list[str]:
    labels = [str(pc.get("party")) for pc in spec.get("party_columns") or []]
    labels += [str(v) for v in (spec.get("allocation_value_map") or {}).values()]
    return sorted({x for x in labels if x and x != "None"})


def audit(rfq: Path, schema_json: Path | None, out_xlsx: Path | None, source_boq: Path | None = None) -> dict[str, Any]:
    is_pdf = rfq.suffix.lower() == ".pdf"
    contract: dict[str, Any]
    if is_pdf:
        if schema_json is None:
            raise AgentSchemaRequired("[AGENT_SCHEMA_REQUIRED] PDF inquiries need --schema-json (run --probe first).")
        contract, source = json.loads(schema_json.read_text(encoding="utf-8-sig")), "agent_schema"
    else:
        wb_probe = openpyxl.load_workbook(str(rfq), data_only=False)
        contract, source = load_contract(schema_json, wb_probe)
        wb_probe.close()

    result: dict[str, Any] = {"status": "ok", "rfq_file": rfq.name, "contract_source": source}
    if not is_pdf:
        wb_h = openpyxl.load_workbook(str(rfq), data_only=False)
        result["hidden_structure"] = hidden_structure(wb_h)
        wb_h.close()

    pricing_rows: list[Any] = []
    if not is_pdf and contract.get("pricing"):
        wb_f = openpyxl.load_workbook(str(rfq), data_only=False)
        wb_v = openpyxl.load_workbook(str(rfq), data_only=True)
        pricing_rows, diag = read_pricing_rows(wb_f, wb_v, contract)
        wb_f.close()
        wb_v.close()
        kinds = Counter(r.row_kind for r in pricing_rows)
        result["pricing"] = {
            "line_items_count": len(pricing_rows),
            "row_kind_counts": dict(sorted(kinds.items())),
            "rate_only_items": [{"line_key": r.line_key, "description": r.description[:120], "qty_raw": r.qty_raw,
                                 "citation": r.citation(rfq.name)} for r in pricing_rows if r.row_kind == "RATE_ONLY"],
            "lump_sum_items": [r.line_key for r in pricing_rows if r.row_kind == "LUMP_SUM"],
            "prefilled_by_main_contractor": [
                {"line_key": r.line_key, "row_kind": r.row_kind, "prefilled_rate": r.prefilled_rate,
                 "prefilled_amount": r.prefilled_amount, "citation": r.citation(rfq.name)}
                for r in pricing_rows if "PREFILLED_BY_MAIN_CONTRACTOR" in r.flags
            ],
            "rate_cells_with_formulas": [f"{r.sheet}!{c}" for r in pricing_rows for c in r.rate_cells_with_formulas],
            # Item numbering of the priced rows, sheet by sheet in document order (a skipped number may be a dropped line).
            "numbering_anomalies": [a for sh in dict.fromkeys(r.sheet for r in pricing_rows)
                                    for a in numbering_anomalies([(r.item_code, r.citation(rfq.name)) for r in pricing_rows if r.sheet == sh])],
            "unclassified_items": [{"line_key": r.line_key, "description": r.description[:120], "qty_raw": r.qty_raw,
                                    "flags": r.flags, "citation": r.citation(rfq.name)}
                                   for r in pricing_rows if r.row_kind == "UNCLASSIFIED"],
            **diag,
        }

    # RFQ against the client BOQ it was copied from (when both are supplied): dropped lines, changed quantities,
    # units, descriptions and fixed amounts, and the tax basis each document states (cells declared by the agent).
    if source_boq is not None and not is_pdf:
        boq_spec = contract.get("source_boq")
        if not boq_spec:
            raise AgentSchemaRequired("[AGENT_SCHEMA_REQUIRED] --source-boq needs contract.source_boq (the BOQ's own sheets / columns, "
                                      "same shape as contract.pricing; run --probe on the BOQ).")
        wbb_f = openpyxl.load_workbook(str(source_boq), data_only=False)
        wbb_v = openpyxl.load_workbook(str(source_boq), data_only=True)
        boq_rows, _ = read_pricing_rows(wbb_f, wbb_v, {"pricing": boq_spec})
        cmp_ = compare_rfq_to_source(pricing_rows, boq_rows, rfq.name, source_boq.name)
        wr_v = openpyxl.load_workbook(str(rfq), data_only=True)
        cmp_["tax_basis"] = tax_basis_statements({"rfq": wr_v, "source_boq": wbb_v}, contract.get("tax_basis_statements") or [])
        wr_v.close()
        wbb_f.close()
        wbb_v.close()
        result["rfq_vs_source_boq"] = cmp_

    att_rows: list[dict[str, Any]] = []
    headings: list[dict[str, Any]] = []
    att_spec = contract.get("attendance")
    refusals = screen_engineer_sources(contract)
    if refusals:
        result["engineer_source_refusals"] = refusals
    fb = FactBook({"our_party": (att_spec or {}).get("our_party")})
    our_party = ""
    if att_spec:
        labels = _party_labels(att_spec)
        if labels:  # with no party map every row is UNMAPPED and no row can be ours: nothing to ask
            our_party = str(fb.get("our_party", Question(
                "attendance.our_party", "Which allocation label is us decides which attendance rows we must price.",
                f"Which party in this attendance schedule is us? Options: {', '.join(labels)}",
                f"أي طرف في جدول الخدمات هو نحن؟ الخيارات: {', '.join(labels)}"), kind="enum", choices=labels) or "")
            fb.require_complete()
        kind = att_spec.get("kind")
        if kind == "pdf_tickbox_table":
            if not is_pdf:
                raise ValueError("pdf_tickbox_table attendance requires a .pdf --rfq input.")
            att_rows = extract_pdf_tickbox_attendance(rfq, att_spec, headings)
        elif kind in ("xlsx_allocation_text", "xlsx_tickbox_columns"):
            att_rows = extract_xlsx_attendance(rfq, att_spec)
        else:
            raise ValueError(f"Unknown attendance kind '{kind}'.")
        alloc_counts = Counter(r["allocation"] for r in att_rows)
        result["attendance"] = {
            "our_party": our_party or None,
            "rows_count": len(att_rows),
            "allocation_counts": dict(sorted(alloc_counts.items())),
            "allocated_to_our_party": [r for r in att_rows if r["allocation"] == our_party],
            "unallocated": [r for r in att_rows if r["allocation"] == UNALLOCATED],
            "no_allocation_boxes": [r for r in att_rows if r["allocation"] == NO_BOXES],
            "conflicting_multiple_allocation": [r for r in att_rows if r["allocation"] == MULTIPLE],
            "unmapped_allocation_text": [r for r in att_rows if r["allocation"] == UNMAPPED],
            "ambiguous_tick_position": [r for r in att_rows if r["allocation"] == AMBIGUOUS],
            "rows_read_as_section_headings": headings,
            "numbering_anomalies": numbering_gaps(att_rows),
            "hidden_rows": [r for r in att_rows if r.get("hidden_row")],
        }

    # Backward-compatible summary keys
    result["line_items_count"] = len(pricing_rows)
    result["zero_or_rate_only_items"] = [r.line_key for r in pricing_rows if r.row_kind == "RATE_ONLY"]
    result["subcontractor_cost_obligations_in_attendance"] = [
        f"{r['item']}: {r.get('allocation_text') or r['allocation']}" for r in att_rows if r["allocation"] == our_party
    ]

    # One EITL question, highest commercial exposure first
    att = result.get("attendance") or {}
    open_att = (len(att.get("unallocated", [])) + len(att.get("no_allocation_boxes", []))
                + len(att.get("unmapped_allocation_text", [])) + len(att.get("ambiguous_tick_position", [])))
    hidden_priced = (result.get("pricing") or {}).get("hidden_pricing_rows") or []
    hidden_att = att.get("hidden_rows") or []
    src_cmp = result.get("rfq_vs_source_boq") or {}
    serious = [d for d in src_cmp.get("differences", []) if d["type"] in ("LINE_DROPPED_FROM_RFQ", "QUANTITY_CHANGED", "FIXED_AMOUNT_CHANGED", "UNIT_CHANGED")]
    if hidden_priced or hidden_att:
        first = (hidden_priced or hidden_att)[0]
        where = f"{first.get('sheet', '')} row {first.get('row', '')}".strip() if hidden_priced else first.get("citation", "")
        q = (f"{len(hidden_priced)} pricing row(s) and {len(hidden_att)} attendance row(s) are HIDDEN in the Main Contractor's RFQ "
             f"(first: {where}). A) Ask the Main Contractor whether hidden rows are part of the scope  B) Price them as visible rows  "
             "C) Exclude them in our qualifications")
    elif serious or (src_cmp.get("tax_basis") or {}).get("conflict"):
        c = src_cmp.get("counts") or {}
        q = (f"The RFQ differs from the client BOQ it was copied from: {c.get('LINE_DROPPED_FROM_RFQ', 0)} line(s) dropped, "
             f"{c.get('QUANTITY_CHANGED', 0)} quantity change(s), {c.get('FIXED_AMOUNT_CHANGED', 0)} fixed amount change(s), "
             f"{c.get('UNIT_CHANGED', 0)} unit change(s)" + ("; the two documents state different tax (VAT) bases for the rates"
                                                           if (src_cmp.get("tax_basis") or {}).get("conflict") else "")
             + (f" (first: {serious[0]['type']} item {serious[0]['item']})" if serious else "")
             + ". A) Raise one RFI to the Main Contractor listing every difference before pricing  B) Price the RFQ as issued and qualify "
               "the differences  C) Price the client BOQ figures and qualify")
    elif att.get("conflicting_multiple_allocation"):
        q = (f"{len(att['conflicting_multiple_allocation'])} attendance item(s) are ticked for more than one party. "
             "A) Raise RFI to the Main Contractor  B) Price them ourselves  C) Exclude them in our offer qualifications")
    elif open_att:
        q = (f"{open_att} of {att.get('rows_count', 0)} attendance items have no party allocated. "
             "A) Raise one consolidated RFI before pricing  B) Price as ours where we need them  C) Exclude them in our qualifications")
    elif (result.get("pricing") or {}).get("numbering_anomalies") and any(
            a["type"] in ("NUMBERING_GAP", "REPEATED_ITEM_NUMBER") for a in result["pricing"]["numbering_anomalies"]):
        a = next(a for a in result["pricing"]["numbering_anomalies"] if a["type"] in ("NUMBERING_GAP", "REPEATED_ITEM_NUMBER"))
        q = (f"The priced rows skip or repeat item numbers (first: {a['type']} {a.get('after_item', a.get('item'))} -> "
             f"{a.get('next_item', '')} {a.get('citation', a.get('again', ''))}). A) Ask the Main Contractor whether lines were removed  "
             "B) Price as issued and qualify  C) Ignore (numbering is not continuous by design)")
    elif result.get("pricing", {}).get("unclassified_items"):
        u = result["pricing"]["unclassified_items"]
        q = (f"{len(u)} pricing row(s) cannot be classified from the RFQ (first: {u[0]['line_key']} {u[0]['citation']}). "
             "A) Lump sum  B) Rate only  C) Ask the Main Contractor")
    else:
        q = ""
    result["eitl_next_question"] = q

    result["provenance"] = fb.ledger()
    if out_xlsx and att_rows:
        build_risk_register(out_xlsx, att_rows, our_party, fb.ledger())
        result["risk_register_xlsx"] = str(out_xlsx)
    return result


def main() -> None:
    parser = argparse.ArgumentParser(description="Audit a Main Contractor RFQ (.xlsx/.pdf) for Subcontractor attendance & pricing risk.")
    parser.add_argument("--rfq", required=True)
    parser.add_argument("--schema-json", help="Agent-synthesized RfqWorkbookContract JSON")
    parser.add_argument("--probe", action="store_true", help="Pass 1: emit structural X-ray and exit")
    parser.add_argument("--out-xlsx", help="Optional attendance risk register workbook")
    parser.add_argument("--source-boq", help="The client BOQ the RFQ was copied from (.xlsx); needs contract.source_boq")
    args = parser.parse_args()
    rfq = Path(args.rfq)
    if args.probe:
        if rfq.suffix.lower() == ".pdf":
            res = probe_pdf(rfq)
        else:
            res = probe_workbook_structure(rfq)
            wb_h = openpyxl.load_workbook(str(rfq), data_only=False)
            res["hidden_structure"] = hidden_structure(wb_h)  # hidden rows / sheets / columns, flagged in every pass
            wb_h.close()
        print(json.dumps(res, ensure_ascii=False, indent=2, default=str))
        return
    try:
        res = audit(rfq, Path(args.schema_json) if args.schema_json else None, Path(args.out_xlsx) if args.out_xlsx else None,
                    Path(args.source_boq) if args.source_boq else None)
    except AgentSchemaRequired as exc:
        print(str(exc), file=sys.stderr)
        sys.exit(4)
    except NeedsEngineer as err:
        emit_needs_engineer(err)
    print(json.dumps(res, ensure_ascii=False, indent=2, default=str))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
