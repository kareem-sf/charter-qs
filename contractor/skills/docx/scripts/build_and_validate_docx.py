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
import json
import sys
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor


HOUSE_PRIMARY = RGBColor(0x0E, 0x1B, 0x2C)  # brand/OUTPUTS.md primary_hex 0E1B2C (presentation only)


def append_tracked_change_paragraph(
    doc: Any, prefix_text: str, deleted_text: str, inserted_text: str, author: str, change_id: int
) -> None:
    """Insert genuine OOXML <w:del> and <w:ins> tracked changes for contract qualification review.

    `change_id` must be unique in the document: the deletion takes `change_id`, the insertion `change_id + 1`.
    """
    p = doc.add_paragraph()
    if prefix_text:
        p.add_run(prefix_text + " ")
    ts = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    if deleted_text:
        w_del = OxmlElement("w:del")
        w_del.set(qn("w:id"), str(change_id))
        w_del.set(qn("w:author"), author)
        w_del.set(qn("w:date"), ts)
        r_del = OxmlElement("w:r")
        dt = OxmlElement("w:delText")
        dt.set(qn("xml:space"), "preserve")
        dt.text = deleted_text + " "
        r_del.append(dt)
        w_del.append(r_del)
        p._p.append(w_del)

    if inserted_text:
        w_ins = OxmlElement("w:ins")
        w_ins.set(qn("w:id"), str(change_id + 1))
        w_ins.set(qn("w:author"), author)
        w_ins.set(qn("w:date"), ts)
        r_ins = OxmlElement("w:r")
        t = OxmlElement("w:t")
        t.set(qn("xml:space"), "preserve")
        t.text = inserted_text
        r_ins.append(t)
        w_ins.append(r_ins)
        p._p.append(w_ins)


def validate_docx_ooxml(docx_path: Path) -> dict[str, Any]:
    """Verify .docx ZIP integrity, required OOXML parts, and XML well-formedness."""
    if not docx_path.exists():
        return {"status": "error", "detail": f"File not found: {docx_path}"}
    issues: list[str] = []
    tracked_ins = 0
    tracked_del = 0
    change_ids: list[str] = []
    with zipfile.ZipFile(docx_path, "r") as zf:
        names = set(zf.namelist())
        for req in ("[Content_Types].xml", "word/document.xml", "_rels/.rels"):
            if req not in names:
                issues.append(f"Missing required OOXML part: {req}")
        for name in names:
            if name.endswith(".xml") or name.endswith(".rels"):
                try:
                    root = ET.fromstring(zf.read(name))
                    if name == "word/document.xml":
                        for el in root.iter():
                            if el.tag.endswith("}ins"):
                                tracked_ins += 1
                            elif el.tag.endswith("}del"):
                                tracked_del += 1
                            else:
                                continue
                            change_ids.append(el.get(qn("w:id"), ""))
                except ET.ParseError as exc:
                    issues.append(f"Malformed XML in {name}: {exc}")
    dup = sorted({i for i in change_ids if change_ids.count(i) > 1})
    if dup:
        issues.append(f"Duplicate tracked-change w:id values {dup}: Word repairs or rejects the revisions")
    return {
        "status": "ok" if not issues else "invalid_ooxml",
        "file": str(docx_path),
        "tracked_insertions": tracked_ins,
        "tracked_deletions": tracked_del,
        "issues": issues,
    }


def build_from_json(spec_json: Path, out_docx: Path) -> dict[str, Any]:
    spec = json.loads(spec_json.read_text(encoding="utf-8-sig"))
    has_redlines = any(sec.get("redlines") for sec in spec.get("sections") or [])
    missing = [k for k in ("title",) + (("author",) if has_redlines else ()) if not str(spec.get(k) or "").strip()]
    if missing:
        # The document title and the tracked-change author (the company proposing the change) are never invented.
        return {"status": "needs_engineer", "missing": missing,
                "detail": "Ask the Engineer for: " + ", ".join(missing)}
    doc = docx.Document()
    title = doc.add_heading(spec["title"], level=0)
    if title.runs:
        title.runs[0].font.color.rgb = HOUSE_PRIMARY
    change_id = 100

    if spec.get("subtitle"):
        sub = doc.add_paragraph(spec["subtitle"])
        sub.runs[0].font.size = Pt(11)

    for sec in spec.get("sections") or []:
        doc.add_heading(sec["heading"], level=1)
        for para in sec.get("paragraphs") or []:
            doc.add_paragraph(para)
        if sec.get("table"):
            rows = sec["table"]
            if not rows or not rows[0] or any(len(r) != len(rows[0]) for r in rows):
                return {"status": "invalid_spec", "detail": f"Table in section {sec['heading']!r} must be rectangular"}
            tbl = doc.add_table(rows=len(rows), cols=len(rows[0]))
            tbl.style = "Table Grid"
            for r_i, r_vals in enumerate(rows):
                for c_i, val in enumerate(r_vals):
                    tbl.cell(r_i, c_i).text = str(val)
        for red in sec.get("redlines") or []:
            append_tracked_change_paragraph(
                doc,
                prefix_text=red.get("clause_ref", ""),
                deleted_text=red.get("original_text", ""),
                inserted_text=red.get("proposed_text", ""),
                author=spec["author"],
                change_id=change_id,
            )
            change_id += 2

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

    b_p.add_argument("--language", choices=["en", "ar"], help="Engineer's language for the NEEDS_ENGINEER envelope")
    args = parser.parse_args()
    if args.cmd == "build":
        res = build_from_json(Path(args.spec_json), Path(args.out))
    else:
        res = validate_docx_ooxml(Path(args.docx))
    if res["status"] == "needs_engineer":
        sys.path.insert(0, str(Path(__file__).resolve().parent))
        from qs_eitl import NeedsEngineer, Question, emit_needs_engineer

        asks = {
            "title": ("The document title is printed on the deliverable; it is never invented.",
                      "What is the title of this document as the company issues it?",
                      "ما عنوان هذه الوثيقة كما تصدرها الشركة؟"),
            "author": ("Tracked changes carry the name of the party proposing them; it is never invented.",
                       "Under which company name are these tracked changes proposed?",
                       "باسم أي شركة تُقترح هذه التعديلات المتتبعة؟"),
        }
        emit_needs_engineer(NeedsEngineer([
            {"field": k, "reason": f"'{k}' is not in the spec",
             "question": Question(k, *asks[k], [], "PRESENTATION").as_dict()} for k in res["missing"]]),
            language=getattr(args, "language", None))
    print(json.dumps(res, ensure_ascii=False, indent=2))
    if res["status"] != "ok":
        # A broken spec or a file that is not valid OOXML: an input error, not a decision.
        sys.exit(2)


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
