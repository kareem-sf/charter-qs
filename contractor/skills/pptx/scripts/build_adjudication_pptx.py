#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "python-pptx>=1.0.0",
# ]
# ///
"""Build & Overflow-Audit Executive Tender Adjudication Presentations (.pptx)."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt


# Layout settings (not commercial facts): a slide with more bullets or characters than this is flagged for splitting.
DENSE_MAX_BULLETS = 8
DENSE_MAX_CHARS = 950


def build_deck(spec_json: Path, out_pptx: Path) -> dict[str, Any]:
    spec = json.loads(spec_json.read_text(encoding="utf-8-sig"))
    if not str(spec.get("project_title") or "").strip():
        # The deck title names the project as written in the tender; it is never invented.
        return {"status": "needs_engineer", "missing": ["project_title"],
                "detail": "Ask the Engineer for the project title as written in the tender"}
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    navy = RGBColor(0x0E, 0x1B, 0x2C)  # brand/OUTPUTS.md primary_hex 0E1B2C
    overflow_warnings: list[str] = []

    # Title Slide
    s0 = prs.slides.add_slide(prs.slide_layouts[6])
    tb = s0.shapes.add_textbox(Inches(0.8), Inches(2.2), Inches(11.7), Inches(2.5))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = spec["project_title"]
    p.font.size = Pt(34)
    p.font.bold = True
    p.font.color.rgb = navy
    if spec.get("subtitle"):
        p2 = tf.add_paragraph()
        p2.text = spec["subtitle"]
        p2.font.size = Pt(18)

    for idx, slide_cfg in enumerate(spec.get("slides") or [], start=2):
        sl = prs.slides.add_slide(prs.slide_layouts[6])
        hdr = sl.shapes.add_textbox(Inches(0.6), Inches(0.4), Inches(12.1), Inches(0.8))
        hp = hdr.text_frame.paragraphs[0]
        hp.text = slide_cfg["title"]
        hp.font.size = Pt(24)
        hp.font.bold = True
        hp.font.color.rgb = navy

        bullets = slide_cfg.get("bullets") or []
        if len(bullets) > DENSE_MAX_BULLETS or sum(len(b) for b in bullets) > DENSE_MAX_CHARS:
            overflow_warnings.append(f"Slide {idx} ('{slide_cfg['title']}') exceeds dense-text threshold; consider splitting.")

        body_box = sl.shapes.add_textbox(Inches(0.7), Inches(1.4), Inches(11.8), Inches(5.5))
        btf = body_box.text_frame
        btf.word_wrap = True
        for b_i, btxt in enumerate(bullets):
            bp = btf.paragraphs[0] if b_i == 0 else btf.add_paragraph()
            bp.text = f"• {btxt}"
            bp.font.size = Pt(16)
            bp.space_after = Pt(10)

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))
    return {
        "status": "ok",
        "pptx_path": str(out_pptx),
        "slides_count": len(prs.slides),
        "overflow_warnings": overflow_warnings,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Build Executive Tender Adjudication PowerPoint deck.")
    parser.add_argument("--spec-json", required=True)
    parser.add_argument("--out", required=True)
    parser.add_argument("--language", choices=["en", "ar"], help="Engineer's language for the NEEDS_ENGINEER envelope")
    args = parser.parse_args()
    res = build_deck(Path(args.spec_json), Path(args.out))
    if res["status"] == "needs_engineer":
        sys.path.insert(0, str(Path(__file__).resolve().parent))
        from qs_eitl import NeedsEngineer, Question, emit_needs_engineer

        q = Question("project_title", "The deck names the project as written in the tender; it is never invented.",
                     "What is the project title as written in the tender documents?",
                     "ما اسم المشروع كما هو مكتوب في وثائق العطاء؟", [], "PRESENTATION")
        emit_needs_engineer(NeedsEngineer([{"field": "project_title", "reason": "'project_title' is not in the spec",
                                            "question": q.as_dict()}]), language=args.language)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    if res["status"] != "ok":
        sys.exit(2)


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
