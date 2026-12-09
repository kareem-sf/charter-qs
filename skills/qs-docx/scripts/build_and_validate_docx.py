#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "python-docx>=1.1.0",
# ]
# ///
"""Build & Validate Construction Word Documents (Tender Briefs, Cover Letters & Tracked-Change Redlines)."""

from __future__ import annotations

import argparse
import itertools
import json
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Iterator

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

_HEX6_RE = re.compile(r"^[0-9A-Fa-f]{6}$")
_DEFAULT_REV_COUNTER = itertools.count(1)


def _parse_rgb_hex(raw_hex: Any, default_hex: str = "1B365D") -> RGBColor:
    cleaned = str(raw_hex if raw_hex is not None else default_hex).strip().lstrip("#")
    if not _HEX6_RE.fullmatch(cleaned):
        raise ValueError(f"[INVALID_HEX_COLOR] Expected 6-digit hex color, got {raw_hex!r}")
    return RGBColor(int(cleaned[0:2], 16), int(cleaned[2:4], 16), int(cleaned[4:6], 16))


def _is_rtl_text(text: str, direction: str = "auto") -> bool:
    mode = (direction or "auto").strip().lower()
    if mode == "rtl":
        return True
    if mode == "ltr":
        return False
    if mode != "auto":
        raise ValueError(f"[INVALID_DIRECTION] Expected 'rtl', 'ltr', or 'auto', got {direction!r}")
    alpha_chars = [ch for ch in text if ch.isalpha()]
    if not alpha_chars:
        return False
    arabic_count = sum(
        1
        for ch in alpha_chars
        if ("\u0600" <= ch <= "\u06FF")
        or ("\u0750" <= ch <= "\u077F")
        or ("\u08A0" <= ch <= "\u08FF")
        or ("\uFB50" <= ch <= "\uFDFF")
        or ("\uFE70" <= ch <= "\uFEFF")
    )
    return (arabic_count / len(alpha_chars)) >= 0.30


def _apply_paragraph_bidi(p: Any) -> None:
    p_pr = p._p.get_or_add_pPr()
    if p_pr.find(qn("w:bidi")) is None:
        p_pr.append(OxmlElement("w:bidi"))


def _apply_table_bidi(tbl: Any) -> None:
    tbl_pr = tbl._tbl.tblPr
    if tbl_pr is None:
        tbl_pr = OxmlElement("w:tblPr")
        tbl._tbl.insert(0, tbl_pr)
    if tbl_pr.find(qn("w:bidiVisual")) is None:
        tbl_pr.append(OxmlElement("w:bidiVisual"))


def append_tracked_change_paragraph(
    doc: Any,
    prefix_text: str,
    deleted_text: str,
    inserted_text: str,
    author: str = "CharterQS Commercial Team",
    date_iso: str | None = None,
    id_counter: Iterator[int] | None = None,
    direction: str = "auto",
) -> None:
    """Insert genuine OOXML <w:del> and <w:ins> tracked changes with unique monotonically increasing w:id."""
    counter = id_counter if id_counter is not None else _DEFAULT_REV_COUNTER
    p = doc.add_paragraph()
    combined_txt = f"{prefix_text or ''} {deleted_text or ''} {inserted_text or ''}"
    is_rtl = _is_rtl_text(combined_txt, direction)
    if is_rtl:
        _apply_paragraph_bidi(p)

    if prefix_text:
        run_pre = p.add_run(f"{prefix_text} ")
        if is_rtl:
            r_pr = run_pre._r.get_or_add_rPr()
            if r_pr.find(qn("w:rtl")) is None:
                r_pr.append(OxmlElement("w:rtl"))

    ts = str(date_iso).strip() if date_iso else datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    if deleted_text:
        w_del = OxmlElement("w:del")
        w_del.set(qn("w:id"), str(next(counter)))
        w_del.set(qn("w:author"), author)
        w_del.set(qn("w:date"), ts)
        r_del = OxmlElement("w:r")
        if is_rtl:
            r_pr = OxmlElement("w:rPr")
            r_pr.append(OxmlElement("w:rtl"))
            r_del.append(r_pr)
        dt = OxmlElement("w:delText")
        dt.set(qn("xml:space"), "preserve")
        dt.text = f"{deleted_text} " if inserted_text else str(deleted_text)
        r_del.append(dt)
        w_del.append(r_del)
        p._p.append(w_del)

    if inserted_text:
        w_ins = OxmlElement("w:ins")
        w_ins.set(qn("w:id"), str(next(counter)))
        w_ins.set(qn("w:author"), author)
        w_ins.set(qn("w:date"), ts)
        r_ins = OxmlElement("w:r")
        if is_rtl:
            r_pr = OxmlElement("w:rPr")
            r_pr.append(OxmlElement("w:rtl"))
            r_ins.append(r_pr)
        t = OxmlElement("w:t")
        t.set(qn("xml:space"), "preserve")
        t.text = str(inserted_text)
        r_ins.append(t)
        w_ins.append(r_ins)
        p._p.append(w_ins)


def validate_docx_ooxml(docx_path: Path) -> dict[str, Any]:
    """Verify .docx ZIP integrity, required OOXML parts, XML well-formedness, and w:id uniqueness."""
    if not docx_path.exists():
        return {"status": "invalid", "detail": f"File not found: {docx_path}", "issues": [f"File not found: {docx_path}"]}
    if not zipfile.is_zipfile(docx_path):
        return {"status": "invalid", "file": str(docx_path), "tracked_insertions": 0, "tracked_deletions": 0, "issues": ["Not a valid ZIP/OOXML archive"]}

    issues: list[str] = []
    tracked_ins = 0
    tracked_del = 0
    seen_rev_ids: set[str] = set()
    duplicate_rev_ids: list[str] = []

    with zipfile.ZipFile(docx_path, "r") as zf:
        names = set(zf.namelist())
        for req in ("[Content_Types].xml", "word/document.xml", "_rels/.rels"):
            if req not in names:
                issues.append(f"Missing required OOXML part: {req}")
        for name in sorted(names):
            if name.endswith(".xml") or name.endswith(".rels"):
                try:
                    root = ET.fromstring(zf.read(name))
                    if name == "word/document.xml":
                        for el in root.iter():
                            is_ins = el.tag.endswith("}ins") or el.tag == "w:ins"
                            is_del = el.tag.endswith("}del") or el.tag == "w:del"
                            if not (is_ins or is_del):
                                continue
                            if is_ins:
                                tracked_ins += 1
                            else:
                                tracked_del += 1
                            wid_vals = [v for k, v in el.attrib.items() if k.endswith("}id") or k in ("id", "w:id")]
                            wid = wid_vals[0].strip() if wid_vals else ""
                            if not wid:
                                issues.append(f"Tracked change <{'w:ins' if is_ins else 'w:del'}> missing required w:id attribute")
                            elif wid in seen_rev_ids:
                                duplicate_rev_ids.append(wid)
                            else:
                                seen_rev_ids.add(wid)
                except ET.ParseError as exc:
                    issues.append(f"Malformed XML in {name}: {exc}")

    if duplicate_rev_ids:
        issues.append(f"Duplicate tracked-change w:id values in word/document.xml: {sorted(set(duplicate_rev_ids))}")

    return {
        "status": "ok" if not issues else "invalid",
        "file": str(docx_path),
        "tracked_insertions": tracked_ins,
        "tracked_deletions": tracked_del,
        "issues": issues,
    }


def _normalize_table_rows(raw_table: Any) -> list[list[str]]:
    raw_rows: list[Any] = []
    if isinstance(raw_table, dict):
        hdrs = raw_table.get("headers")
        if isinstance(hdrs, list) and hdrs:
            raw_rows.append(hdrs)
        body_rows = raw_table.get("rows")
        if isinstance(body_rows, list):
            raw_rows.extend(body_rows)
    elif isinstance(raw_table, list):
        raw_rows = raw_table
    if not raw_rows:
        return []
    coerced: list[list[str]] = []
    for r in raw_rows:
        if isinstance(r, (list, tuple)):
            coerced.append(["" if v is None else str(v) for v in r])
        else:
            coerced.append(["" if r is None else str(r)])
    num_cols = max((len(r) for r in coerced), default=0)
    if num_cols == 0:
        return []
    return [r + [""] * (num_cols - len(r)) for r in coerced]


def _emit_redline_entry(
    doc: Any,
    red: dict[str, Any],
    default_author: str,
    default_date: Any,
    rev_counter: Iterator[int],
    direction: str,
) -> None:
    append_tracked_change_paragraph(
        doc,
        prefix_text=str(red.get("clause_ref") or ""),
        deleted_text=str(red.get("original_text") or ""),
        inserted_text=str(red.get("proposed_text") or ""),
        author=str(red.get("author") or default_author),
        date_iso=red.get("date") or default_date,
        id_counter=rev_counter,
        direction=direction,
    )
    rat_raw = red.get("rationale")
    rat_txt = "" if rat_raw is None else str(rat_raw).strip()
    if rat_txt:
        ctx_txt = f"{red.get('clause_ref') or ''} {red.get('original_text') or ''} {red.get('proposed_text') or ''} {rat_txt}"
        rat_rtl = _is_rtl_text(rat_txt, direction) or (direction == "auto" and _is_rtl_text(ctx_txt, "auto") and _is_rtl_text(rat_txt, "auto"))
        low_rat = rat_txt.lower()
        if low_rat.startswith("rationale:") or rat_txt.startswith(("المبرر:", "المبرر التعاقدي:")):
            full_rat = rat_txt
        else:
            full_rat = f"المبرر: {rat_txt}" if rat_rtl else f"Rationale: {rat_txt}"
        p_rat = doc.add_paragraph()
        if rat_rtl:
            _apply_paragraph_bidi(p_rat)
        run_rat = p_rat.add_run(full_rat)
        run_rat.italic = True
        run_rat.font.size = Pt(9.5)
        run_rat.font.color.rgb = RGBColor(0x52, 0x52, 0x5B)
        if rat_rtl:
            r_pr = run_rat._r.get_or_add_rPr()
            if r_pr.find(qn("w:rtl")) is None:
                r_pr.append(OxmlElement("w:rtl"))


def build_from_json(spec_json: Path, out_docx: Path) -> dict[str, Any]:
    spec = json.loads(spec_json.read_text(encoding="utf-8-sig"))
    brand_rgb = _parse_rgb_hex(spec.get("primary_hex", "1B365D"))
    direction = str(spec.get("direction", "auto")).strip().lower()
    default_author = str(spec.get("author") or "CharterQS Commercial Team")
    default_date = spec.get("date")
    rev_counter = itertools.count(1)

    doc = docx.Document()
    title_txt = str(spec.get("title") or "Tender Commercial Document")
    title = doc.add_heading(title_txt, level=0)
    if title.runs:
        title.runs[0].font.color.rgb = brand_rgb
    if _is_rtl_text(title_txt, direction):
        _apply_paragraph_bidi(title)

    if spec.get("subtitle"):
        sub_txt = str(spec["subtitle"])
        sub = doc.add_paragraph(sub_txt)
        if sub.runs:
            sub.runs[0].font.size = Pt(11)
        if _is_rtl_text(sub_txt, direction):
            _apply_paragraph_bidi(sub)

    any_section_redlines = False
    has_bullet_style = False
    try:
        _ = doc.styles["List Bullet"]
        has_bullet_style = True
    except KeyError:
        has_bullet_style = False

    for sec in spec.get("sections") or []:
        sec_dir = str(sec.get("direction") or direction).strip().lower()
        if sec.get("heading") is not None and str(sec.get("heading")).strip() != "":
            h_txt = str(sec["heading"])
            h_para = doc.add_heading(h_txt, level=1)
            if h_para.runs:
                h_para.runs[0].font.color.rgb = brand_rgb
            if _is_rtl_text(h_txt, sec_dir):
                _apply_paragraph_bidi(h_para)

        for para in sec.get("paragraphs") or []:
            p_txt = "" if para is None else str(para)
            p_el = doc.add_paragraph(p_txt)
            if _is_rtl_text(p_txt, sec_dir):
                _apply_paragraph_bidi(p_el)

        for bul in sec.get("bullets") or []:
            b_txt = "" if bul is None else str(bul)
            b_el = doc.add_paragraph(b_txt, style="List Bullet" if has_bullet_style else None)
            if _is_rtl_text(b_txt, sec_dir):
                _apply_paragraph_bidi(b_el)
                for r_b in b_el.runs:
                    r_pr = r_b._r.get_or_add_rPr()
                    if r_pr.find(qn("w:rtl")) is None:
                        r_pr.append(OxmlElement("w:rtl"))

        if "table" in sec and sec["table"] is not None:
            norm_rows = _normalize_table_rows(sec["table"])
            if norm_rows:
                num_cols = len(norm_rows[0])
                tbl = doc.add_table(rows=len(norm_rows), cols=num_cols)
                tbl.style = "Table Grid"
                tbl_all_txt = " ".join(cell_txt for row_vals in norm_rows for cell_txt in row_vals)
                tbl_rtl = _is_rtl_text(tbl_all_txt, sec_dir)
                if tbl_rtl:
                    _apply_table_bidi(tbl)
                for r_i, r_vals in enumerate(norm_rows):
                    for c_i, cell_str in enumerate(r_vals):
                        cell = tbl.cell(r_i, c_i)
                        cell.text = cell_str
                        if tbl_rtl or _is_rtl_text(cell_str, sec_dir):
                            for cp in cell.paragraphs:
                                _apply_paragraph_bidi(cp)

        sec_redlines = sec.get("redlines") or []
        if sec_redlines:
            any_section_redlines = True
        for red in sec_redlines:
            if isinstance(red, dict):
                _emit_redline_entry(doc, red, default_author, default_date, rev_counter, sec_dir)

    top_redlines = [r for r in (spec.get("redlines") or []) if isinstance(r, dict)]
    if top_redlines:
        red_sample = " ".join(
            f"{r.get('clause_ref', '')} {r.get('original_text', '')} {r.get('proposed_text', '')} {r.get('rationale', '')}"
            for r in top_redlines
        )
        top_rtl = _is_rtl_text(f"{title_txt} {red_sample}", direction)
        explicit_rh = spec.get("redlines_heading")
        if explicit_rh is not None and str(explicit_rh).strip() != "":
            rh_txt = str(explicit_rh).strip()
            emit_rh = True
        elif not any_section_redlines:
            rh_txt = "التعديلات التعاقدية المقترحة" if top_rtl else "Contractual Redlines"
            emit_rh = True
        else:
            rh_txt = ""
            emit_rh = False

        if emit_rh:
            rh_para = doc.add_heading(rh_txt, level=1)
            if rh_para.runs:
                rh_para.runs[0].font.color.rgb = brand_rgb
            if top_rtl or _is_rtl_text(rh_txt, direction):
                _apply_paragraph_bidi(rh_para)

        for red in top_redlines:
            _emit_redline_entry(doc, red, default_author, default_date, rev_counter, direction)

    out_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_docx))
    return validate_docx_ooxml(out_docx)


def main() -> None:
    parser = argparse.ArgumentParser(description="Build or validate construction .docx deliverables.")
    sub = parser.add_subparsers(dest="cmd", required=True)
    b_p = sub.add_parser("build")
    b_p.add_argument("--spec-json", required=True)
    b_p.add_argument("--out", required=True)
    v_p = sub.add_parser("validate")
    v_p.add_argument("--docx", required=True)

    args = parser.parse_args()
    try:
        if args.cmd == "build":
            sp = Path(args.spec_json)
            if not sp.exists():
                print(f"[FAIL] Spec JSON not found: {sp}", file=sys.stderr)
                sys.exit(2)
            res = build_from_json(sp, Path(args.out))
        else:
            dp = Path(args.docx)
            if not dp.exists():
                print(f"[FAIL] DOCX file not found: {dp}", file=sys.stderr)
                sys.exit(2)
            res = validate_docx_ooxml(dp)
    except (ValueError, json.JSONDecodeError) as exc:
        print(f"[FAIL] {exc}", file=sys.stderr)
        sys.exit(3)

    print(json.dumps(res, ensure_ascii=False, indent=2))
    if res["status"] != "ok":
        sys.exit(3)


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
