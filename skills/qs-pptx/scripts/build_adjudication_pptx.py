#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "python-pptx>=1.0.0",
# ]
# ///
"""Build & Auto-Paginate Executive Tender Adjudication Presentations (.pptx)."""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

_HEX6_RE = re.compile(r"^[0-9A-Fa-f]{6}$")
_MAX_BULLETS_PER_SLIDE = 8
_MAX_BULLET_CHARS_PER_SLIDE = 950


def _parse_hex_color(raw_hex: Any, default_hex: str) -> tuple[str, RGBColor]:
    cleaned = str(raw_hex if raw_hex is not None else default_hex).strip().lstrip("#")
    if not _HEX6_RE.fullmatch(cleaned):
        raise ValueError(f"[INVALID_HEX_COLOR] Expected 6-digit hex color, got {raw_hex!r}")
    return cleaned.upper(), RGBColor(int(cleaned[0:2], 16), int(cleaned[2:4], 16), int(cleaned[4:6], 16))


def _contrast_text_rgb(hex6: str) -> RGBColor:
    rgb = [int(hex6[i : i + 2], 16) / 255.0 for i in (0, 2, 4)]
    lin = [c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4 for c in rgb]
    lum = 0.2126 * lin[0] + 0.7152 * lin[1] + 0.0722 * lin[2]
    return RGBColor(0x00, 0x00, 0x00) if lum > 0.179 else RGBColor(0xFF, 0xFF, 0xFF)


def _is_arabic_rtl(text: str, force_rtl: bool = False) -> bool:
    if force_rtl:
        return True
    alpha_chars = [ch for ch in text if ch.isalpha()]
    if not alpha_chars:
        return False
    arabic_cnt = sum(
        1
        for ch in alpha_chars
        if ("\u0600" <= ch <= "\u06FF")
        or ("\u0750" <= ch <= "\u077F")
        or ("\u08A0" <= ch <= "\u08FF")
        or ("\uFB50" <= ch <= "\uFDFF")
        or ("\uFE70" <= ch <= "\uFEFF")
    )
    return (arabic_cnt / len(alpha_chars)) >= 0.30


def _set_paragraph_rtl(p: Any) -> None:
    p.alignment = PP_ALIGN.RIGHT
    get_ppr = getattr(p._p, "get_or_add_pPr", None)
    if callable(get_ppr):
        p_pr = get_ppr()
    else:
        ns_a = "{http://schemas.openxmlformats.org/drawingml/2006/main}pPr"
        p_pr = p._p.find(ns_a)
        if p_pr is None:
            p_pr = OxmlElement("a:pPr")
            p._p.insert(0, p_pr)
    p_pr.set("rtl", "1")


def _paginate_bullets(
    bullets: list[str],
    max_items: int = _MAX_BULLETS_PER_SLIDE,
    max_chars: int = _MAX_BULLET_CHARS_PER_SLIDE,
) -> list[list[str]]:
    if not bullets:
        return []
    pages: list[list[str]] = []
    cur_page: list[str] = []
    cur_chars = 0
    for raw_b in bullets:
        b = "" if raw_b is None else str(raw_b)
        b_len = len(b)
        if cur_page and (len(cur_page) >= max_items or (cur_chars + b_len) > max_chars):
            pages.append(cur_page)
            cur_page = [b]
            cur_chars = b_len
        else:
            cur_page.append(b)
            cur_chars += b_len
    if cur_page:
        pages.append(cur_page)
    return pages


def _normalize_slide_table(raw_tbl: Any) -> list[list[str]]:
    rows_raw: list[Any] = []
    if isinstance(raw_tbl, dict):
        hdrs = raw_tbl.get("headers")
        if isinstance(hdrs, list) and hdrs:
            rows_raw.append(hdrs)
        body = raw_tbl.get("rows")
        if isinstance(body, list):
            rows_raw.extend(body)
    elif isinstance(raw_tbl, list):
        rows_raw = raw_tbl
    if not rows_raw:
        return []
    coerced: list[list[str]] = []
    for r in rows_raw:
        if isinstance(r, (list, tuple)):
            coerced.append(["" if v is None else str(v) for v in r])
        else:
            coerced.append(["" if r is None else str(r)])
    num_cols = max((len(r) for r in coerced), default=0)
    if num_cols == 0:
        return []
    return [r + [""] * (num_cols - len(r)) for r in coerced]


def build_deck(spec_json: Path, out_pptx: Path) -> dict[str, Any]:
    spec = json.loads(spec_json.read_text(encoding="utf-8-sig"))
    primary_hex, primary_rgb = _parse_hex_color(spec.get("primary_hex"), "1B365D")
    _, accent_rgb = _parse_hex_color(spec.get("accent_hex"), "B45309")
    hdr_fg_rgb = _contrast_text_rgb(primary_hex)
    deck_rtl = bool(spec.get("rtl", False))

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    overflow_warnings: list[str] = []
    continuation_slides_added = 0

    # Title Slide
    s0 = prs.slides.add_slide(prs.slide_layouts[6])
    tb = s0.shapes.add_textbox(Inches(0.8), Inches(2.2), Inches(11.7), Inches(2.8))
    tf = tb.text_frame
    tf.word_wrap = True
    proj_title = str(spec.get("project_title") if spec.get("project_title") is not None else "Tender Adjudication Review")
    subtitle_txt = str(spec.get("subtitle") if spec.get("subtitle") is not None else "Main Contractor Commercial & Dry Cost Summary")

    p = tf.paragraphs[0]
    p.text = proj_title
    p.font.size = Pt(34)
    p.font.bold = True
    p.font.color.rgb = primary_rgb
    if _is_arabic_rtl(proj_title, deck_rtl):
        _set_paragraph_rtl(p)

    if subtitle_txt:
        p2 = tf.add_paragraph()
        p2.text = subtitle_txt
        p2.font.size = Pt(18)
        p2.font.color.rgb = accent_rgb
        if _is_arabic_rtl(subtitle_txt, deck_rtl):
            _set_paragraph_rtl(p2)

    for slide_cfg in spec.get("slides") or []:
        if not isinstance(slide_cfg, dict):
            continue
        base_title = str(slide_cfg.get("title") or "")
        slide_rtl = bool(slide_cfg.get("rtl", deck_rtl))
        raw_bullets = ["" if b is None else str(b) for b in (slide_cfg.get("bullets") or [])]
        metrics_list = [m for m in (slide_cfg.get("metrics") or []) if isinstance(m, dict)]
        norm_table = _normalize_slide_table(slide_cfg.get("table"))

        for single_b in raw_bullets:
            if len(single_b) > _MAX_BULLET_CHARS_PER_SLIDE:
                overflow_warnings.append(
                    f"Slide '{base_title}' contains a single bullet > {_MAX_BULLET_CHARS_PER_SLIDE} chars ({len(single_b)} chars)."
                )

        # Reduce per-slide bullet cap when metrics or a table share the first slide
        has_extras = bool(metrics_list or norm_table)
        eff_max_items = 4 if norm_table else (6 if metrics_list else _MAX_BULLETS_PER_SLIDE)
        eff_max_chars = 480 if norm_table else (720 if metrics_list else _MAX_BULLET_CHARS_PER_SLIDE)
        bullet_pages = _paginate_bullets(raw_bullets, max_items=eff_max_items, max_chars=eff_max_chars)
        if not bullet_pages:
            bullet_pages = [[]]
        elif len(bullet_pages) > 1 and has_extras:
            # Re-chunk continuation pages (after page 0) at full 8-item / 950-char capacity
            rem_bullets = [b for pg in bullet_pages[1:] for b in pg]
            bullet_pages = [bullet_pages[0], *_paginate_bullets(rem_bullets)]

        if len(bullet_pages) > 1:
            continuation_slides_added += len(bullet_pages) - 1

        for page_idx, b_chunk in enumerate(bullet_pages):
            sl = prs.slides.add_slide(prs.slide_layouts[6])
            cur_title = base_title if page_idx == 0 else (f"{base_title} (Cont.)" if base_title else "(Cont.)")

            hdr = sl.shapes.add_textbox(Inches(0.6), Inches(0.35), Inches(12.1), Inches(0.85))
            hdr.text_frame.word_wrap = True
            hp = hdr.text_frame.paragraphs[0]
            hp.text = cur_title
            hp.font.size = Pt(24)
            hp.font.bold = True
            hp.font.color.rgb = primary_rgb
            if _is_arabic_rtl(cur_title, slide_rtl):
                _set_paragraph_rtl(hp)

            cur_top = 1.35

            # Render KPI metrics strip on the primary slide of this section
            if page_idx == 0 and metrics_list:
                m_slice = metrics_list[:5]
                n_m = len(m_slice)
                gap = 0.2
                total_w = 11.9
                card_w = (total_w - gap * (n_m - 1)) / n_m
                for m_i, m_item in enumerate(m_slice):
                    m_lbl = str(m_item.get("label") or "")
                    m_val = str(m_item.get("value") if m_item.get("value") is not None else "")
                    left_pos = 0.7 + (m_i * (card_w + gap))
                    if slide_rtl:
                        left_pos = 0.7 + ((n_m - 1 - m_i) * (card_w + gap))
                    mbox = sl.shapes.add_textbox(Inches(left_pos), Inches(cur_top), Inches(card_w), Inches(1.1))
                    mtf = mbox.text_frame
                    mtf.word_wrap = True
                    mp_lbl = mtf.paragraphs[0]
                    mp_lbl.text = m_lbl
                    mp_lbl.font.size = Pt(11)
                    mp_lbl.font.bold = True
                    mp_lbl.font.color.rgb = accent_rgb
                    if _is_arabic_rtl(m_lbl, slide_rtl):
                        _set_paragraph_rtl(mp_lbl)
                    mp_val = mtf.add_paragraph()
                    mp_val.text = m_val
                    mp_val.font.size = Pt(20)
                    mp_val.font.bold = True
                    mp_val.font.color.rgb = primary_rgb
                    if _is_arabic_rtl(m_val, slide_rtl):
                        _set_paragraph_rtl(mp_val)
                cur_top += 1.25

            show_table_here = (page_idx == 0) and bool(norm_table)
            if b_chunk:
                avail_h = (2.1 if show_table_here else (7.1 - cur_top))
                body_box = sl.shapes.add_textbox(Inches(0.7), Inches(cur_top), Inches(11.9), Inches(max(1.2, avail_h)))
                btf = body_box.text_frame
                btf.word_wrap = True
                for b_i, btxt in enumerate(b_chunk):
                    bp = btf.paragraphs[0] if b_i == 0 else btf.add_paragraph()
                    bp.text = f"• {btxt}"
                    bp.font.size = Pt(16)
                    bp.space_after = Pt(10)
                    if _is_arabic_rtl(btxt, slide_rtl):
                        _set_paragraph_rtl(bp)
                cur_top += avail_h + 0.15

            if show_table_here:
                num_rows = len(norm_table)
                num_cols = len(norm_table[0])
                tbl_h = max(1.2, min(7.1 - cur_top, 0.42 * num_rows))
                tbl_shape = sl.shapes.add_table(
                    num_rows, num_cols, Inches(0.7), Inches(cur_top), Inches(11.9), Inches(tbl_h)
                )
                tbl = tbl_shape.table
                tbl_rtl = _is_arabic_rtl(" ".join(c for r in norm_table for c in r), slide_rtl)
                for r_i, row_vals in enumerate(norm_table):
                    eff_vals = list(reversed(row_vals)) if tbl_rtl else row_vals
                    for c_i, val_str in enumerate(eff_vals):
                        cell = tbl.cell(r_i, c_i)
                        cell.text = val_str
                        ctf = cell.text_frame
                        ctf.word_wrap = True
                        cp = ctf.paragraphs[0]
                        cp.font.size = Pt(12)
                        if r_i == 0:
                            cell.fill.solid()
                            cell.fill.fore_color.rgb = primary_rgb
                            cp.font.bold = True
                            cp.font.color.rgb = hdr_fg_rgb
                        if tbl_rtl or _is_arabic_rtl(val_str, slide_rtl):
                            _set_paragraph_rtl(cp)

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))
    return {
        "status": "ok",
        "pptx_path": str(out_pptx),
        "slides_count": len(prs.slides),
        "auto_paginated_continuations": continuation_slides_added,
        "overflow_warnings": overflow_warnings,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Build Executive Tender Adjudication PowerPoint deck.")
    parser.add_argument("--spec-json", required=True)
    parser.add_argument("--out", required=True)
    args = parser.parse_args()
    sp = Path(args.spec_json)
    if not sp.exists():
        print(f"[FAIL] Spec JSON not found: {sp}", file=sys.stderr)
        sys.exit(2)
    try:
        res = build_deck(sp, Path(args.out))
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
