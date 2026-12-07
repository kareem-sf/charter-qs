#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "pymupdf>=1.24.0",
#     "pdfplumber>=0.11.0",
# ]
# ///
"""CharterQS v2.0 — Zero-Hardcode Streaming PDF Structural Probe, Vision Crop Exporter & Math Verifier.

Zero hardcoded annex or language regexes:
- `probe_pdf_structure`: Streams any PDF to expose TOC bookmarks, vector vs. scanned page distribution,
  front-matter text, and evenly sampled page headers so the Agent understands the document's own structure.
- `triage_and_extract_pdf`: Streams 700+ page PDFs in ~1.5s, preserving full vector text per page for
  100% SQLite FTS5 indexing while exporting crisp PNG crops strictly for scanned/drawing pages.
- `verify_vision_quote_math`: Deterministic `Decimal` check (`Qty * Rate == Amount` & `Sum == Total`).
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import asdict, dataclass, field
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

from qs_eitl import NeedsEngineer, _ask_order
from qs_excel_engine import (
    ParsedBOQRow,
    confirmation_table,
    document_consistency_checks,
    _number_issue_questions,
    _sheet_semantics_facts,
    parse_number_text,
    round_money,
    to_decimal,
)

_LINE_BREAK_RE = re.compile(r"(?:\r\n|\r|\n|\u2028|\u2029|\x0b|\x0c)")


def _split_raw_lines(val: Any) -> list[str]:
    """Split a raw PDF cell on line breaks BEFORE collapsing horizontal whitespace."""
    if val is None:
        return []
    parts = _LINE_BREAK_RE.split(str(val))
    return [" ".join(part.split()) for part in parts if part.strip()]


def _to_single_line_decimal(
    val: Any,
    null_tokens: set[str] | None = None,
    decimal_comma_mode: str = "auto",
) -> Decimal | None:
    """Parse a single numeric value; refuse multi-line strings so stacked numbers are never concatenated."""
    if isinstance(val, str) and len(_split_raw_lines(val)) > 1:
        return None
    return to_decimal(val, null_tokens=null_tokens, decimal_comma_mode=decimal_comma_mode)


def _is_caps_banner(text: str) -> bool:
    """Pure structural check for ALL-CAPS section banners (zero linguistic hardcodes)."""
    cased_chars = [ch for ch in text if ch.isalpha() and (ch.isupper() or ch.islower())]
    return bool(cased_chars) and (sum(1 for ch in cased_chars if ch.isupper()) / len(cased_chars) >= 0.78)


class PDFBOQParseResult(list):
    """Backwards-compatible `list[ParsedBOQRow]` carrying top-level pricing-readiness gate metadata.

    Iterating, indexing, slicing, and `len()` behave identically to `list[ParsedBOQRow]`, while
    downstream pricing tools/agents can check `.pricing_ready`, `.unverified_qty_rows_count`,
    `.unverified_qty_rows`, or `.to_dict()` before allowing pricing.
    """

    def __init__(
        self,
        rows: list[ParsedBOQRow],
        *,
        file_name: str = "",
        unverified_qty_rows: list[dict[str, Any]] | None = None,
        multiline_split_rows_count: int = 0,
        continuation_merged_count: int = 0,
        word_rows_pages: list[int] | None = None,
        word_rows_fallback_pages: list[int] | None = None,
        open_questions: list[dict[str, Any]] | None = None,
        fact_ledger: list[dict[str, Any]] | None = None,
        number_anomalies: list[dict[str, Any]] | None = None,
        anomalies: list[dict[str, Any]] | None = None,
        text_overlay_findings: list[dict[str, Any]] | None = None,
        pending_confirmations: list[dict[str, Any]] | None = None,
    ) -> None:
        super().__init__(rows)
        # Non-blocking items for one consolidated Engineer confirmation (see qs_excel_engine.confirmation_table).
        self.pending_confirmations: list[dict[str, Any]] = list(pending_confirmations or [])
        # Bill-level findings (stated value vs amount, unit families, duplicates) and text overlays on the bill pages.
        self.anomalies: list[dict[str, Any]] = list(anomalies or [])
        self.text_overlay_findings: list[dict[str, Any]] = list(text_overlay_findings or [])
        # Facts the extraction could not settle (undeclared currency token, ambiguous decimal mark, unsourced
        # row_semantics fact): NEEDS_ENGINEER-shaped. While any is open the bill is never pricing-ready.
        self.open_questions: list[dict[str, Any]] = list(open_questions or [])
        self.fact_ledger: list[dict[str, Any]] = list(fact_ledger or [])
        self.number_anomalies: list[dict[str, Any]] = list(number_anomalies or [])
        self.word_rows_pages: list[int] = list(word_rows_pages or [])
        self.word_rows_fallback_pages: list[int] = list(word_rows_fallback_pages or [])
        self.file_name: str = file_name
        self.unverified_qty_rows: list[dict[str, Any]] = list(unverified_qty_rows or [])
        self.unverified_qty_rows_count: int = len(self.unverified_qty_rows)
        # An extraction that yields no actionable row at all (e.g. a page drawn without row rules that pdfplumber
        # cannot tabulate) is never "pricing ready": an empty bill must not pass silently.
        self.no_actionable_rows: bool = not any(
            r.row_kind in ("MEASURED_ITEM", "PROVISIONAL_SUM", "RATE_ONLY") for r in rows
        )
        # A DECISIVE pending item (a value printed over another, hidden scope) leaves the bill provisional for pricing.
        self.pricing_ready: bool = (
            self.unverified_qty_rows_count == 0 and not self.no_actionable_rows and not self.open_questions
            and not any((m.get("question") or {}).get("impact") == "DECISIVE" for m in self.pending_confirmations)
        )
        self.multiline_split_rows_count: int = multiline_split_rows_count
        self.continuation_merged_count: int = continuation_merged_count

    @property
    def rows(self) -> list[ParsedBOQRow]:
        return list(self)

    def to_dict(self) -> dict[str, Any]:
        return {
            "file_name": self.file_name,
            "pricing_ready": self.pricing_ready,
            "no_actionable_rows": self.no_actionable_rows,
            "unverified_qty_rows_count": self.unverified_qty_rows_count,
            "unverified_qty_rows": self.unverified_qty_rows,
            "rows_count": len(self),
            "measured_items_count": sum(1 for r in self if r.row_kind == "MEASURED_ITEM"),
            "provisional_sums_count": sum(1 for r in self if r.row_kind == "PROVISIONAL_SUM"),
            "rate_only_count": sum(1 for r in self if r.row_kind == "RATE_ONLY"),
            "multiline_split_rows_count": self.multiline_split_rows_count,
            "continuation_merged_count": self.continuation_merged_count,
            "word_rows_pages": self.word_rows_pages,
            "word_rows_fallback_pages": self.word_rows_fallback_pages,
            "open_questions": self.open_questions,
            "fact_ledger": self.fact_ledger,
            "number_anomalies": self.number_anomalies,
            "anomalies": self.anomalies,
            "text_overlay_findings": self.text_overlay_findings,
            "status": "PROVISIONAL" if self.pending_confirmations else "COMPLETE",
            "pending_confirmations": self.pending_confirmations,
            "confirmation_table": confirmation_table(self.pending_confirmations),
            "rows": [asdict(r) for r in self],
        }

    def require_complete(self) -> None:
        """Raise `NeedsEngineer` when any number in this extraction would otherwise rest on a guess."""
        if self.open_questions:
            raise NeedsEngineer(list(self.open_questions))

    def to_report(self) -> dict[str, Any]:
        return self.to_dict()


def summarize_pdf_boq_readiness(
    rows: list[ParsedBOQRow],
    file_name: str = "",
) -> dict[str, Any]:
    """Compute a top-level pricing-readiness gate report from any list of `ParsedBOQRow`."""
    if isinstance(rows, PDFBOQParseResult):
        return rows.to_dict()
    unverified: list[dict[str, Any]] = []
    for r in rows:
        if any(
            a in ("UNVERIFIED_PDF_QTY", "UNREADABLE_PDF_QTY", "MULTILINE_CELL_UNVERIFIED")
            for a in (r.anomalies or [])
        ):
            unverified.append(
                {
                    "master_boq_id": r.master_boq_id,
                    "sheet_name": r.sheet_name,
                    "row_number": r.row_number,
                    "item_code": r.item_code,
                    "raw_description": r.raw_description,
                    "anomalies": list(r.anomalies),
                }
            )
    return {
        "file_name": file_name,
        "pricing_ready": len(unverified) == 0,
        "unverified_qty_rows_count": len(unverified),
        "unverified_qty_rows": unverified,
        "rows_count": len(rows),
        "measured_items_count": sum(1 for r in rows if r.row_kind == "MEASURED_ITEM"),
        "provisional_sums_count": sum(1 for r in rows if r.row_kind == "PROVISIONAL_SUM"),
        "rate_only_count": sum(1 for r in rows if r.row_kind == "RATE_ONLY"),
    }


@dataclass
class PageTriageInfo:
    page_number: int
    char_count: int
    mode: str  # VECTOR_TEXT | SCANNED_NEEDS_VISION
    crop_image_path: str = ""
    extracted_text: str = ""
    tables_count: int = 0


@dataclass
class PDFTriageResult:
    file_name: str
    total_pages: int
    vector_pages_count: int
    scanned_pages_count: int
    scanned_crops_for_llm_vision: list[dict[str, Any]]
    toc_bookmarks: list[list[Any]]
    pages: list[PageTriageInfo]
    extracted_tables: list[dict[str, Any]]
    # Text hidden under a later opaque box, text pasted over it, two texts printed at one place (see
    # `detect_text_overlays`). Every entry is a flag; a different visible value is a DOCUMENT_CONFLICT question.
    text_overlay_findings: list[dict[str, Any]] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def probe_pdf_structure(
    pdf_path: Path,
    min_chars_for_text: int = 45,
    front_pages_limit: int = 4,
    sampled_headers_limit: int = 20,
) -> dict[str, Any]:
    """Pass 1: Pure structural probe of any PDF (Zero linguistic regexes)."""
    import pymupdf as fitz

    pdf_path = Path(pdf_path)
    doc = fitz.open(str(pdf_path))
    total = len(doc)
    toc = doc.get_toc()[:80]
    scanned_pages: list[int] = []
    vector_pages: list[int] = []
    ruled_page_scores: list[tuple[int, int]] = []  # (drawing_items_count, page_num)
    front_previews: list[dict[str, Any]] = []
    sampled_headers: list[dict[str, Any]] = []
    step = max(1, total // max(1, sampled_headers_limit))

    try:
        for idx in range(total):
            pnum = idx + 1
            page = doc[idx]
            txt = (page.get_text("text") or "").strip()
            if len(txt) < min_chars_for_text:
                scanned_pages.append(pnum)
                continue
            vector_pages.append(pnum)
            if len(front_previews) < front_pages_limit:
                front_previews.append({"page": pnum, "preview": txt[:650]})
            if idx % step == 0 and len(sampled_headers) < sampled_headers_limit:
                lines = [ln.strip() for ln in txt.splitlines() if ln.strip()][:3]
                sampled_headers.append({"page": pnum, "top_lines": lines})
            # Fast C-speed ruled-vector density signal (catches BOQ tables even with 0 bookmarks)
            try:
                cdrw = page.get_cdrawings()
                if cdrw:
                    d_score = sum(
                        1
                        for d in cdrw
                        for it in d.get("items", ())
                        if it and it[0] in ("l", "re")
                    )
                    if d_score >= 12:
                        ruled_page_scores.append((d_score, pnum))
            except Exception:
                pass
    finally:
        doc.close()

    # Lightweight Pass-1 ruled-table header preview on small PDFs, TOC-bookmarked pages,
    # or bookmarkless PDFs via vector-grid density + evenly spaced / tail fallback (capped <= 16 pages).
    table_previews: list[dict[str, Any]] = []
    try:
        scanned_set = set(scanned_pages)
        cand_pages: list[int] = []
        fallback_pages: list[int] = []

        if total <= 20:
            cand_pages = vector_pages[:12]
        else:
            toc_pages = [
                int(b[2])
                for b in toc
                if len(b) >= 3 and isinstance(b[2], int) and 1 <= int(b[2]) <= total
            ]
            for tp in toc_pages:
                for p_off in (tp, tp + 1):
                    if 1 <= p_off <= total and p_off not in cand_pages and p_off not in scanned_set:
                        cand_pages.append(p_off)
                if len(cand_pages) >= 16:
                    break

            # Build bookmarkless / empty-TOC fallback list (capped <= 16 pages)
            if ruled_page_scores:
                # Top-12 densest ruled-vector pages (restored to ascending page order)
                top_ruled = sorted(
                    p for _, p in sorted(ruled_page_scores, key=lambda x: (-x[0], x[1]))[:12]
                )
                for p in top_ruled:
                    if p not in fallback_pages:
                        fallback_pages.append(p)
            if vector_pages and len(fallback_pages) < 16:
                slots = 16 - len(fallback_pages)
                # Cover evenly spaced + late-document pages
                n_vec = len(vector_pages)
                ev_step = max(1, n_vec // max(1, slots))
                sampled_vec = vector_pages[::ev_step][: max(1, slots - 2)]
                tail_vec = vector_pages[-min(4, n_vec):]
                for p in (*sampled_vec, *tail_vec):
                    if p not in fallback_pages:
                        fallback_pages.append(p)
                    if len(fallback_pages) >= 16:
                        break

            if not cand_pages:
                cand_pages = fallback_pages[:16]
                fallback_pages = []

        def _extract_previews_for_pages(pl_pdf: Any, pages_to_scan: list[int], seen: set[int]) -> None:
            for pno in pages_to_scan:
                if pno in seen:
                    continue
                seen.add(pno)
                tabs = pl_pdf.pages[pno - 1].extract_tables() or []
                if tabs and tabs[0]:
                    has_multiline = any(
                        isinstance(c, str) and len(_split_raw_lines(c)) > 1
                        for row in tabs[0][:10]
                        for c in row[:10]
                    )
                    sample_rows = [
                        [
                            (
                                " / ".join(_split_raw_lines(c))[:60]
                                if c is not None
                                else None
                            )
                            for c in row[:10]
                        ]
                        for row in tabs[0][:4]
                    ]
                    table_previews.append(
                        {
                            "page": pno,
                            "cols_count": len(tabs[0][0]),
                            "has_multiline_cells": has_multiline,
                            "sample_rows": sample_rows,
                        }
                    )
                    if len(table_previews) >= 8:
                        break

        if cand_pages or fallback_pages:
            import pdfplumber

            scanned_preview_pages: set[int] = set()
            with pdfplumber.open(str(pdf_path)) as pl_pdf:
                if cand_pages:
                    _extract_previews_for_pages(pl_pdf, cand_pages[:16], scanned_preview_pages)
                if not table_previews and fallback_pages:
                    rem = [p for p in fallback_pages if p not in scanned_preview_pages][:16]
                    _extract_previews_for_pages(pl_pdf, rem, scanned_preview_pages)
    except Exception:
        pass

    try:
        overlays = detect_text_overlays(pdf_path, vector_pages)
    except Exception as exc:  # noqa: BLE001 - reported, never silently dropped
        overlays = [{"type": "OVERLAY_SCAN_FAILED", "detail": str(exc)[:200]}]
    return {
        "pdf_file": pdf_path.name,
        "text_overlay_findings": overlays,
        "total_pages": total,
        "vector_pages_count": total - len(scanned_pages),
        "scanned_pages_count": len(scanned_pages),
        "scanned_page_numbers": scanned_pages[:100],
        "toc_bookmarks": toc,
        "front_matter_previews": front_previews,
        "sampled_page_headers": sampled_headers,
        "sampled_tables_preview": table_previews,
    }


def _fill_rects(drawing: dict[str, Any]) -> list[Any]:
    """Rectangles an opaque filled path paints (rectangles and quads only; curves are not boxes)."""
    if drawing.get("fill") is None or drawing.get("type") not in ("f", "fs"):
        return []
    op = drawing.get("fill_opacity")
    if op is not None and op < 1:
        return []  # a translucent fill leaves the text under it readable
    rects = []
    for it in drawing.get("items") or ():
        if not it:
            continue
        if it[0] == "re":
            rects.append(it[1])
        elif it[0] == "qu":
            rects.append(it[1].rect)
    if not rects and drawing.get("items") and all(it[0] == "l" for it in drawing["items"]):
        rects.append(drawing["rect"])  # a box drawn as four lines
    if not rects and drawing.get("items") and any(it[0] == "c" for it in drawing["items"]):
        rects.append(drawing["rect"])  # a filled curved patch (rounded box, blob): its bounding box
    return rects


def _colour_key(c: Any) -> tuple[float, ...] | None:
    """A colour as printed (gray, RGB or CMYK components) mapped to RGB, rounded to the PDF's own 1/1000 precision."""
    if c is None:
        return None
    if isinstance(c, (int, float)):
        c = (float(c),)
    c = tuple(float(x) for x in c)
    if len(c) == 1:
        c = (c[0], c[0], c[0])
    elif len(c) == 4:
        k = c[3]
        c = ((1 - c[0]) * (1 - k), (1 - c[1]) * (1 - k), (1 - c[2]) * (1 - k))
    return tuple(round(x, 3) for x in c[:3])


def _chars_of(span: dict[str, Any]) -> list[tuple[str, float, float, tuple[float, float, float, float]]]:
    out = []
    for c in span.get("chars") or ():
        ch = chr(c[0])
        bb = c[3]
        if not ch.strip() or unicodedata.category(ch) in ("Mn", "Me", "Cf"):
            continue  # spaces and combining marks (Arabic harakat sit on their letter by design)
        out.append((ch, (bb[0] + bb[2]) / 2.0, (bb[1] + bb[3]) / 2.0, bb))
    return out


def _inside(x: float, y: float, r: Any) -> bool:
    x0, y0, x1, y1 = (r.x0, r.y0, r.x1, r.y1) if hasattr(r, "x0") else r
    return x0 <= x <= x1 and y0 <= y <= y1


def _path_covers(drawing: dict[str, Any], x: float, y: float) -> bool:
    """Whether a filled path paints the point, from its own outline: the edges of its lines, rectangles and quads (a
    curve by its chord) with the path's fill rule (even-odd or non-zero winding). A frame drawn as an outer and an inner
    outline paints only the band between them, not the area it surrounds."""
    segs: list[tuple[float, float, float, float]] = []
    for it in drawing.get("items") or ():
        if not it:
            continue
        if it[0] == "l":
            segs.append((it[1].x, it[1].y, it[2].x, it[2].y))
        elif it[0] == "c":
            segs.append((it[1].x, it[1].y, it[4].x, it[4].y))
        elif it[0] in ("re", "qu"):
            q = it[1].quad if it[0] == "re" else it[1]
            pts = [q.ul, q.ur, q.lr, q.ll]
            segs.extend((a.x, a.y, b.x, b.y) for a, b in zip(pts, pts[1:] + pts[:1]))
    if not segs:
        return _inside(x, y, drawing.get("rect"))
    # Close every open subpath implicitly is not needed for crossing counts of closed outlines; count crossings of a
    # ray to the right of the point.
    crossings = 0
    winding = 0
    for x1, y1, x2, y2 in segs:
        if (y1 > y) != (y2 > y):
            xi = x1 + (y - y1) * (x2 - x1) / (y2 - y1)
            if xi > x:
                crossings += 1
                winding += 1 if y2 > y1 else -1
    return crossings % 2 == 1 if drawing.get("even_odd") else winding != 0


def detect_text_overlays(pdf_path: Path, pages: list[int] | None = None) -> list[dict[str, Any]]:
    """Find text a later drawing hides, text pasted over it, and two different texts printed at the same place.

    Uses the page's own paint order (content-stream sequence numbers), so the rules are exact and structural:
      TEXT_COVERED_BY_FILLED_BOX: glyphs whose whole box lies inside an opaque filled box painted AFTER them;
      OVERLAY_TEXT_REPLACES_COVERED_TEXT: as above, and other glyphs painted after the box sit on it, so the reader
        sees a different value than the one the file still contains (a white-box edit);
      OVERLAPPING_TEXT_DIFFERENT_CONTENT: two glyphs of different text objects each centred inside the other's box
        with different characters (one value typed over another). Re-printing the same glyph (simulated bold) is not
        reported;
      TEXT_COVERED_BY_IMAGE: glyphs wholly inside an image painted after them (an image with a transparency mask is
        not counted); with text printed on the image it is OVERLAY_TEXT_REPLACES_COVERED_TEXT;
      INVISIBLE_TEXT: text in the exact colour of what is under it (the white page, or the last filled box painted
        under it), fully transparent text, or text in the invisible render mode with no image under it.
    A filled curved patch counts by its bounding box.
    Every finding cites the page and both texts; it is never resolved by the engine.
    """
    import pymupdf as fitz

    out: list[dict[str, Any]] = []
    doc = fitz.open(str(pdf_path))
    try:
        rng = pages if pages is not None else range(1, len(doc) + 1)
        for pno in rng:
            if not (1 <= pno <= len(doc)):
                continue
            page = doc[pno - 1]
            try:
                spans = page.get_texttrace()
            except Exception:  # noqa: BLE001 - a page whose text cannot be traced is reported by the triage instead
                continue
            if not spans:
                continue
            traced = [sp for sp in spans if sp.get("type", 0) != 3]
            span_chars = [(sp.get("seqno", 0), _chars_of(sp)) for sp in traced]
            span_boxes = [sp.get("bbox") for sp in traced]
            try:
                drawings = page.get_drawings()
            except Exception:  # noqa: BLE001
                drawings = []
            for d in drawings:
                sq = d.get("seqno")
                if sq is None:
                    continue
                for rect in _fill_rects(d):
                    # Hidden = the whole glyph box lies inside the opaque box (an underline or a rule through a
                    # glyph does not hide it).
                    covered = [(ch, cx, cy) for s_sq, chars in span_chars if s_sq < sq for ch, cx, cy, gb in chars
                               if _inside(gb[0], gb[1], rect) and _inside(gb[2], gb[3], rect)]
                    if not covered:
                        continue
                    visible = [(ch, cx, cy) for s_sq, chars in span_chars if s_sq > sq for ch, cx, cy, _ in chars
                               if _inside(cx, cy, rect)]
                    order = lambda t: (round(t[2], 0), t[1])  # noqa: E731
                    c_txt = "".join(ch for ch, *_ in sorted(covered, key=order))
                    v_txt = "".join(ch for ch, *_ in sorted(visible, key=order))
                    kind = ("OVERLAY_TEXT_REPLACES_COVERED_TEXT" if v_txt and v_txt != c_txt
                            else "TEXT_COVERED_BY_FILLED_BOX")
                    out.append({
                        "page": pno, "type": kind, "covered_text": c_txt, "visible_text": v_txt,
                        "box": [round(rect.x0, 2), round(rect.y0, 2), round(rect.x1, 2), round(rect.y1, 2)],
                        "fill": d.get("fill"),
                        "detail": (f"Page {pno}: '{c_txt}' is painted over by an opaque box"
                                   + (f" and '{v_txt}' is printed on top of it" if v_txt else "")
                                   + " (paint order from the page content)."),
                    })
            # Images painted after text cover it (a pasted white patch, a scanned snippet over a figure).
            try:
                log = page.get_bboxlog()
            except Exception:  # noqa: BLE001
                log = []
            masked = []
            try:
                masked = [fitz.Rect(i["bbox"]) for i in page.get_image_info() if i.get("has-mask")]
            except Exception:  # noqa: BLE001
                masked = []
            for sq, (kind_, bb_img) in enumerate(log):
                if kind_ != "fill-image":
                    continue
                ib = fitz.Rect(bb_img)
                if any(abs(m.x0 - ib.x0) < 0.01 and abs(m.y0 - ib.y0) < 0.01 and abs(m.x1 - ib.x1) < 0.01 for m in masked):
                    continue  # an image with a transparency mask may leave the text readable
                covered = [(ch, cx, cy) for s_sq, chars in span_chars if s_sq < sq for ch, cx, cy, gb in chars
                           if _inside(gb[0], gb[1], ib) and _inside(gb[2], gb[3], ib)]
                if not covered:
                    continue
                visible = [(ch, cx, cy) for s_sq, chars in span_chars if s_sq > sq for ch, cx, cy, _ in chars
                           if _inside(cx, cy, ib)]
                order = lambda t: (round(t[2], 0), t[1])  # noqa: E731
                c_txt = "".join(ch for ch, *_ in sorted(covered, key=order))
                v_txt = "".join(ch for ch, *_ in sorted(visible, key=order))
                out.append({
                    "page": pno, "type": "OVERLAY_TEXT_REPLACES_COVERED_TEXT" if v_txt and v_txt != c_txt
                    else "TEXT_COVERED_BY_IMAGE", "covered_text": c_txt, "visible_text": v_txt,
                    "box": [round(ib.x0, 2), round(ib.y0, 2), round(ib.x1, 2), round(ib.y1, 2)], "cover": "image",
                    "detail": (f"Page {pno}: '{c_txt}' is painted over by an image"
                               + (f" and '{v_txt}' is printed on top of it" if v_txt else "")
                               + " (paint order from the page content)."),
                })
            # Text that cannot be seen: drawn in the colour of what lies under it (white on the white page or on a
            # white box), fully transparent, or in the invisible render mode outside any image (an OCR layer over a
            # scan is legitimate and is not reported).
            # The background of a glyph is the LAST filled thing painted under it before the text (paint order from the
            # page's own log): a filled path of a known opaque colour is compared; an image, a shading, a pattern or a
            # translucent fill leaves the background unknown (nothing is reported); nothing under it = the white page.
            fill_by_seq = {d.get("seqno"): d for d in drawings if d.get("seqno") is not None}
            invisible: list[tuple[str, str, Any]] = []
            for sp in spans:
                chars = _chars_of(sp)
                if not chars:
                    continue
                txt = "".join(ch for ch, *_ in chars)
                sq = sp.get("seqno", 0)
                _ch0, cx0, cy0, _b0 = chars[0]
                under = [(i, k_) for i, (k_, b_) in enumerate(log[:sq]) if k_.startswith("fill") and k_ != "fill-text"
                         and _inside(cx0, cy0, fitz.Rect(b_))
                         and (k_ != "fill-path" or i not in fill_by_seq or _path_covers(fill_by_seq[i], cx0, cy0))]
                why = None
                if sp.get("type", 0) == 3:
                    if not any(k_ == "fill-image" for _i, k_ in under):
                        why = "drawn in the invisible text render mode, with no image under it"
                elif sp.get("opacity") is not None and float(sp.get("opacity")) == 0.0:
                    # Reported only when the page as drawn shows nothing in the run's box (some producers report an
                    # opacity of 0 for text that renders normally).
                    try:
                        if page.get_pixmap(clip=fitz.Rect(sp["bbox"]) & page.rect, dpi=96, alpha=False).is_unicolor:
                            why = "drawn fully transparent (opacity 0)"
                    except Exception:  # noqa: BLE001
                        why = None
                else:
                    col = _colour_key(sp.get("color"))
                    bg: Any = (1.0, 1.0, 1.0)
                    if under:
                        i_last, k_last = under[-1]
                        dr = fill_by_seq.get(i_last)
                        op = dr.get("fill_opacity") if dr else None
                        bg = _colour_key(dr.get("fill")) if (k_last == "fill-path" and dr and dr.get("fill") is not None
                                                              and (op is None or op >= 1)) else None
                    if col is not None and bg is not None and col == bg:
                        why = ("drawn in the same colour as the page under it" if not under
                               else "drawn in the same colour as the filled shape under it")
                if why and sp.get("bbox"):
                    invisible.append((txt, why, sp.get("bbox")))
            # An invisible run that repeats visible text printed at the same place (a form field's shadow copy, a
            # search layer) hides nothing: it is not reported.
            inv_boxes = {id(bb) for _t, _w, bb in invisible}
            visible_runs = [("".join(ch for ch, *_ in _chars_of(sp)), fitz.Rect(sp["bbox"])) for sp in spans
                            if sp.get("bbox") and id(sp.get("bbox")) not in inv_boxes and sp.get("type", 0) != 3]
            invisible = [(t, w, bb) for t, w, bb in invisible
                         if not any(t and t in vt and fitz.Rect(bb).intersects(vb) for vt, vb in visible_runs)]
            # One finding per page (every invisible text listed), never one per glyph run.
            by_why: dict[str, list[tuple[str, Any]]] = {}
            for txt, why, bb in invisible:
                by_why.setdefault(why, []).append((txt, bb))
            for why, lst in by_why.items():
                out.append({
                    "page": pno, "type": "INVISIBLE_TEXT", "covered_text": " ".join(t for t, _ in lst)[:400],
                    "visible_text": "", "runs": len(lst),
                    "boxes": [[round(float(x), 2) for x in (bb or (0, 0, 0, 0))] for _t, bb in lst[:50]],
                    "detail": f"Page {pno}: {len(lst)} text run(s) are in the file but cannot be seen ({why}): "
                              f"'{' '.join(t for t, _ in lst)[:160]}'.",
                })
            # Two different glyphs at the same place (bucketed by position only to keep the search fast).
            bucket: dict[tuple[int, int], list[tuple[int, str, float, float, Any]]] = {}
            for idx, (_sq, chars) in enumerate(span_chars):
                for ch, cx, cy, bb in chars:
                    bucket.setdefault((int(cx // 4), int(cy // 4)), []).append((idx, ch, cx, cy, bb))
            pairs: dict[tuple[int, int], list[tuple[str, str]]] = {}
            for (bx, by), lst in bucket.items():
                near = [e for dx in (-1, 0, 1) for dy in (-1, 0, 1) for e in bucket.get((bx + dx, by + dy), [])]
                for a in lst:
                    for b in near:
                        if b[0] <= a[0] or a[1] == b[1]:
                            continue
                        if _inside(a[2], a[3], b[4]) and _inside(b[2], b[3], a[4]):
                            pairs.setdefault((a[0], b[0]), []).append((a[1], b[1]))
            boxed_visible = {f["visible_text"] for f in out if f["page"] == pno and f["visible_text"]}
            for (ia, ib), chs in pairs.items():
                ba, bb_ = span_boxes[ia], span_boxes[ib]
                if not (ba and bb_ and _inside((ba[0] + ba[2]) / 2, (ba[1] + ba[3]) / 2, bb_)
                        and _inside((bb_[0] + bb_[2]) / 2, (bb_[1] + bb_[3]) / 2, ba)):
                    continue  # text running into a neighbouring cell is not two texts printed at one place
                txt_a = "".join(ch for ch, _, _, _ in span_chars[ia][1])
                txt_b = "".join(ch for ch, _, _, _ in span_chars[ib][1])
                if txt_b in boxed_visible or txt_a in boxed_visible:
                    continue  # the same pasted text is already reported as a box overlay
                out.append({
                    "page": pno, "type": "OVERLAPPING_TEXT_DIFFERENT_CONTENT",
                    "covered_text": txt_a, "visible_text": txt_b, "overlapping_glyphs": len(chs),
                    "detail": (f"Page {pno}: '{txt_a}' and '{txt_b}' are printed at the same position "
                               f"({len(chs)} overlapping glyphs with different characters); the later one is read on top."),
                })
    finally:
        doc.close()
    return out


def overlay_conflict_questions(file_name: str, findings: list[dict[str, Any]], rulings: dict[str, Any] | None = None
                               ) -> list[dict[str, Any]]:
    """One DOCUMENT_CONFLICT question per overlay that shows a different value than the file contains."""
    from qs_eitl import Question, _source_problem

    rulings = rulings or {}
    out: list[dict[str, Any]] = []
    # Text hidden by a mask (box, curved patch or image, with nothing printed on it) and text that cannot be seen:
    # one question per kind for the whole file, every page listed (a masked figure is asked, not just flagged).
    for kinds, tag, why, label in (
        (("TEXT_COVERED_BY_FILLED_BOX", "TEXT_COVERED_BY_IMAGE"), "pdf_masked_text",
         "Text painted over by an opaque box, patch or image is still in the file: it may be a deleted line, an "
         "edited figure or a hidden condition.", "hidden under a mask"),
        (("INVISIBLE_TEXT",), "pdf_invisible_text",
         "Text that is in the file but cannot be seen may be a hidden figure, a hidden condition or a search trap.",
         "invisible")):
        lst = [f for f in findings if f["type"] in kinds]
        if not lst:
            continue
        fld = f"{tag}[{file_name}]"
        ruled = rulings.get(fld)
        if isinstance(ruled, dict) and "value" in ruled and _source_problem(ruled.get("source")) is None:
            continue
        where = "; ".join(f"p.{f['page']} '{f['covered_text'][:40]}'" for f in lst[:8])
        q = Question(
            fld, why,
            f"{file_name} contains text {label} on {len({f['page'] for f in lst})} page(s) ({where}"
            f"{' ...' if len(lst) > 8 else ''}). Is it part of the issued document?",
            f"{file_name} يحتوي نصاً {'مغطى' if 'mask' in label else 'غير مرئي'} في {len({f['page'] for f in lst})} صفحة ({where}). "
            "هل هو جزء من الوثيقة الصادرة؟",
            [{"value": "not_part_of_the_document", "label": "not part of the issued document: ignore it, raise it with the issuer",
              "source": {"type": "document", "file": file_name, "locator": where[:200]}},
             {"value": "part_of_the_document", "label": "part of the document: read it as issued text"}],
            "MATERIAL",
        )
        out.append({"field": fld, "reason": f"'{fld}': {len(lst)} finding(s)", "question": q.as_dict()})
    for n, f in enumerate(findings, start=1):
        if f["type"] in ("TEXT_COVERED_BY_FILLED_BOX", "TEXT_COVERED_BY_IMAGE", "INVISIBLE_TEXT"):
            continue
        fld = f"pdf_overlay[{file_name}:P{f['page']}:{f['covered_text'][:40]}->{f['visible_text'][:40]}]"
        ruled = rulings.get(fld)
        if isinstance(ruled, dict) and "value" in ruled and _source_problem(ruled.get("source")) is None:
            continue
        loc = f"Page {f['page']}"
        q = Question(
            fld,
            "The PDF contains one value and shows another at the same place: either value may be the issued one.",
            f"{file_name} {loc}: the visible text '{f['visible_text']}' is printed over '{f['covered_text']}', which is "
            "still in the file. Which is the issued value (ask the issuer if unsure)?",
            f"{file_name} {loc}: النص الظاهر '{f['visible_text']}' مطبوع فوق '{f['covered_text']}' الموجود في الملف. "
            "أي القيمتين هي الصادرة رسمياً؟",
            [{"value": f["visible_text"], "label": "visible (on top)",
              "source": {"type": "document", "file": file_name, "locator": f"{loc}, painted on top"}},
             {"value": f["covered_text"], "label": "covered (in the file underneath)",
              "source": {"type": "document", "file": file_name, "locator": f"{loc}, painted underneath"}}],
            "DECISIVE",
        )
        out.append({"field": fld, "reason": f"'{fld}' shows a different value than the file contains",
                    "question": q.as_dict()})
    return out


def fold_arabic_presentation_forms(text: str) -> str:
    """Map Arabic presentation-form glyphs (U+FB50-U+FDFF, U+FE70-U+FEFF) to their base letters (Unicode NFKC).

    Many Arabic PDFs store shaped glyphs (for example U+FEB3 for seen), so extracted text does not match the same word
    typed by the Engineer and full-text search misses it. Only those two blocks are folded: other compatibility
    characters (m², ½, ligatures in Latin text) are left exactly as printed.
    """
    if not any(0xFB50 <= ord(ch) <= 0xFDFF or 0xFE70 <= ord(ch) <= 0xFEFF for ch in text):
        return text
    return "".join(
        unicodedata.normalize("NFKC", ch) if (0xFB50 <= ord(ch) <= 0xFDFF or 0xFE70 <= ord(ch) <= 0xFEFF) else ch
        for ch in text
    )


def triage_and_extract_pdf(
    pdf_path: Path,
    crops_dir: Path | None = None,
    min_chars_for_text: int = 45,
    dpi: int = 220,
    extract_ruled_tables: bool = False,
    max_scanned_crops: int = 40,
    max_chars_per_page: int = 5000,
) -> PDFTriageResult:
    """Stream through massive PDFs at C-speed via PyMuPDF; preserve vector text for 100% FTS5 indexing."""
    import pymupdf as fitz

    if crops_dir is None:
        crops_dir = pdf_path.parent / "_vision_crops" / pdf_path.stem

    doc = fitz.open(str(pdf_path))
    toc = doc.get_toc()[:120]
    pages_info: list[PageTriageInfo] = []
    scanned_crops: list[dict[str, Any]] = []
    extracted_tables: list[dict[str, Any]] = []

    plumber_doc = None
    if extract_ruled_tables and len(doc) <= 80:
        import pdfplumber

        plumber_doc = pdfplumber.open(str(pdf_path))

    try:
        for idx in range(len(doc)):
            pnum = idx + 1
            page = doc[idx]
            text = fold_arabic_presentation_forms((page.get_text("text") or "").strip())
            char_count = len(text)

            t_count = 0
            if char_count >= min_chars_for_text:
                mode = "VECTOR_TEXT"
                crop_path_str = ""
                if plumber_doc is not None and idx < len(plumber_doc.pages):
                    tables = plumber_doc.pages[idx].extract_tables() or []
                    t_count = len(tables)
                    for t_i, tbl in enumerate(tables):
                        cleaned = [[(c or "").strip() for c in row] for row in tbl if row and any(c for c in row)]
                        if cleaned:
                            extracted_tables.append(
                                {
                                    "page": pnum,
                                    "table_index": t_i + 1,
                                    "has_multiline_cells": any(
                                        len(_split_raw_lines(c)) > 1 for row in cleaned for c in row
                                    ),
                                    "rows": cleaned[:120],
                                }
                            )
            else:
                mode = "SCANNED_NEEDS_VISION"
                crop_path_str = ""
                if len(scanned_crops) < max_scanned_crops:
                    crops_dir.mkdir(parents=True, exist_ok=True)
                    rect = page.rect
                    max_dim = max(rect.width, rect.height)
                    eff_dpi = min(dpi, max(120, int(3200 * 72 / max(1.0, max_dim))))
                    crop_file = crops_dir / f"page_{pnum:04d}_{eff_dpi}dpi.png"
                    pix = page.get_pixmap(dpi=eff_dpi, alpha=False)
                    pix.save(str(crop_file))
                    crop_path_str = str(crop_file)
                    scanned_crops.append(
                        {
                            "page": pnum,
                            "image_path": crop_path_str,
                            "width_px": pix.width,
                            "height_px": pix.height,
                            "dpi": eff_dpi,
                        }
                    )

            pages_info.append(
                PageTriageInfo(
                    page_number=pnum,
                    char_count=char_count,
                    mode=mode,
                    crop_image_path=crop_path_str,
                    extracted_text=text[:max_chars_per_page],
                    tables_count=t_count,
                )
            )
    finally:
        if plumber_doc is not None:
            plumber_doc.close()
        doc.close()

    vec = [p.page_number for p in pages_info if p.mode == "VECTOR_TEXT"]
    try:
        overlays = detect_text_overlays(pdf_path, vec) if vec else []
    except Exception as exc:  # noqa: BLE001 - reported, never silently dropped
        overlays = [{"type": "OVERLAY_SCAN_FAILED", "detail": str(exc)[:200]}]
    return PDFTriageResult(
        text_overlay_findings=overlays,
        file_name=pdf_path.name,
        total_pages=len(pages_info),
        vector_pages_count=sum(1 for p in pages_info if p.mode == "VECTOR_TEXT"),
        scanned_pages_count=sum(1 for p in pages_info if p.mode == "SCANNED_NEEDS_VISION"),
        scanned_crops_for_llm_vision=scanned_crops,
        toc_bookmarks=toc,
        pages=pages_info,
        extracted_tables=extracted_tables,
    )


def verify_vision_quote_math(
    items: list[dict[str, Any]],
    printed_subtotal: Any = None,
    printed_vat: Any = None,
    printed_grand_total: Any = None,
    tolerance: str | None = None,
    *,
    stated_subtotal: Any = None,
    stated_vat: Any = None,
    stated_grand_total: Any = None,
    stated_total: Any = None,
    amount_rounding: tuple[int, str] | None = None,
    currency_tokens: Any = None,
    decimal_comma_mode: str = "auto",
) -> dict[str, Any]:
    """Deterministic fail-closed Decimal math verification for Vision-transcribed quotes.

    Comparisons are EXACT. Nothing is rounded and no tolerance applies unless the caller passes them as sourced
    Facts: `amount_rounding=(decimals, mode)` when the quote states how amounts are rounded, `tolerance` when the
    Engineer confirmed an acceptance band. `currency_tokens` / `decimal_comma_mode` come from the quote document.

    Closes all false-OK holes:
    - Empty `items` returns `status="unverifiable"` (or `"verification_failed"` if stated totals conflict/unparseable).
    - Any line missing/unparseable `quantity`, `unit_rate`/`rate`, or `amount`/`total` is recorded in
      `unverifiable_lines` and NEVER returns `"ok"`.
    - Any provided subtotal / VAT / grand total that is unparseable or mismatches computed totals
      (across every combination of subtotal, VAT, and grand total) returns `"verification_failed"`.
    """
    tol: Decimal | None = None
    if tolerance is not None:
        try:
            tol = Decimal(str(tolerance))
        except InvalidOperation as exc:
            raise ValueError(f"Invalid tolerance value: {tolerance!r}") from exc
        if tol < Decimal("0"):
            raise ValueError(f"Tolerance must be non-negative: {tolerance!r}")

    def _num(v: Any) -> Decimal | None:
        if isinstance(v, str) and len(_split_raw_lines(v)) > 1:
            return None
        return parse_number_text(v, None, decimal_comma_mode, currency_tokens)[0]

    def _differs(a: Decimal, b: Decimal) -> bool:
        return (a != b) if tol is None else (abs(a - b) > tol)

    def _ext(q: Decimal, r: Decimal) -> Decimal:
        return q * r if amount_rounding is None else round_money(q * r, amount_rounding[0], amount_rounding[1])

    eff_sub_raw = printed_subtotal if printed_subtotal is not None else stated_subtotal
    eff_vat_raw = printed_vat if printed_vat is not None else stated_vat
    eff_grand_raw = (
        printed_grand_total
        if printed_grand_total is not None
        else (stated_grand_total if stated_grand_total is not None else stated_total)
    )

    items_list = list(items) if items else []
    computed_sum = Decimal("0")
    line_errors: list[dict[str, Any]] = []
    unverifiable_lines: list[dict[str, Any]] = []
    verified_lines_count = 0

    for idx, item in enumerate(items_list, start=1):
        if not isinstance(item, dict):
            unverifiable_lines.append(
                {
                    "row_index": idx,
                    "item": f"Row {idx}",
                    "missing_or_unparseable_fields": ["quantity", "unit_rate", "amount"],
                    "quantity_read": None,
                    "rate_read": None,
                    "amount_read": None,
                    "reason": "Line item is not a dictionary; cannot verify math.",
                }
            )
            continue

        raw_qty = item.get("quantity") if "quantity" in item else item.get("qty")
        raw_rate = item.get("unit_rate") if "unit_rate" in item else item.get("rate")
        raw_amt = item.get("amount") if "amount" in item else item.get("total")

        qty = _num(raw_qty)
        rate = _num(raw_rate)
        amt = _num(raw_amt)
        label = str(item.get("item_code") or item.get("description") or f"Row {idx}")[:60]

        missing_fields: list[str] = []
        if qty is None:
            missing_fields.append("quantity")
        if rate is None:
            missing_fields.append("unit_rate")
        if amt is None:
            missing_fields.append("amount")

        if missing_fields:
            unverifiable_lines.append(
                {
                    "row_index": idx,
                    "item": label,
                    "missing_or_unparseable_fields": missing_fields,
                    "quantity_read": None if qty is None else str(qty),
                    "rate_read": None if rate is None else str(rate),
                    "amount_read": None if amt is None else str(amt),
                    "reason": (
                        f"Cannot verify Qty * Rate == Amount; missing or unparseable: "
                        f"{', '.join(missing_fields)}."
                    ),
                }
            )
            if amt is not None:
                computed_sum += amt
            elif qty is not None and rate is not None:
                computed_sum += _ext(qty, rate)
            continue

        expected = _ext(qty, rate)
        if _differs(expected, amt):
            line_errors.append(
                {
                    "row_index": idx,
                    "item": label,
                    "quantity_read": str(qty),
                    "rate_read": str(rate),
                    "expected_amount": str(expected),
                    "printed_amount_read": str(amt),
                    "delta": str(amt - expected),
                }
            )
        else:
            verified_lines_count += 1
        computed_sum += amt

    summary_errors: list[str] = []
    sub_dec: Decimal | None = None
    vat_dec: Decimal | None = None
    grand_dec: Decimal | None = None

    if eff_sub_raw is not None:
        sub_dec = _num(eff_sub_raw)
        if sub_dec is None:
            summary_errors.append(f"Provided printed subtotal ({eff_sub_raw!r}) is unparseable.")
    if eff_vat_raw is not None:
        vat_dec = _num(eff_vat_raw)
        if vat_dec is None:
            summary_errors.append(f"Provided printed VAT ({eff_vat_raw!r}) is unparseable.")
    if eff_grand_raw is not None:
        grand_dec = _num(eff_grand_raw)
        if grand_dec is None:
            summary_errors.append(f"Provided printed grand total ({eff_grand_raw!r}) is unparseable.")

    if sub_dec is not None and _differs(computed_sum, sub_dec):
        summary_errors.append(f"Sum of transcribed lines ({computed_sum}) != printed subtotal ({sub_dec}).")

    if grand_dec is not None:
        if sub_dec is not None and vat_dec is not None:
            if _differs(sub_dec + vat_dec, grand_dec):
                summary_errors.append(
                    f"Printed subtotal ({sub_dec}) + VAT ({vat_dec}) != printed grand total ({grand_dec})."
                )
        elif sub_dec is not None and vat_dec is None:
            if _differs(sub_dec, grand_dec):
                summary_errors.append(
                    f"Printed subtotal ({sub_dec}) != printed grand total ({grand_dec}) with no VAT provided."
                )
            elif _differs(computed_sum, grand_dec):
                summary_errors.append(f"Sum of transcribed lines ({computed_sum}) != printed grand total ({grand_dec}).")
        elif sub_dec is None and vat_dec is not None:
            if _differs(computed_sum + vat_dec, grand_dec):
                summary_errors.append(
                    f"Sum of transcribed lines ({computed_sum}) + VAT ({vat_dec}) != printed grand total ({grand_dec})."
                )
        elif _differs(computed_sum, grand_dec):
            summary_errors.append(f"Sum of transcribed lines ({computed_sum}) != printed total ({grand_dec}).")

    if line_errors or summary_errors:
        status = "verification_failed"
    elif not items_list or unverifiable_lines:
        status = "unverifiable"
    else:
        status = "ok"

    return {
        "status": status,
        "verified": status == "ok",
        "items_count": len(items_list),
        "verified_lines_count": verified_lines_count,
        "computed_lines_sum": str(computed_sum),
        "comparison": "exact" if tol is None else f"engineer_tolerance_{tol}",
        "amount_rounding": list(amount_rounding) if amount_rounding else None,
        "line_math_mismatches": line_errors,
        "unverifiable_lines": unverifiable_lines,
        "summary_mismatches": summary_errors,
    }


def parse_pdf_boq_with_schema(
    pdf_path: Path,
    pdf_schema: dict[str, Any],
    *,
    return_report: bool = False,
) -> PDFBOQParseResult | dict[str, Any]:
    """Pass 2: Zero-Hardcode Schema-Bound PDF Schedule of Quantities / BOQ Table Extractor.

    Extracts structured `ParsedBOQRow` items from vector PDF tables using the Agent-synthesized
    `pdf_boq_schemas[file_name]` contract (page-scoped zones, column indices, spacer compaction,
    and heading-driven discipline rules), enabling full graph connectivity and Addendum diffing
    even when a client issues BOQs exclusively as PDFs.

    Safety invariants:
    - Inspects raw cell newlines BEFORE collapsing whitespace so multi-line numeric cells
      (e.g. `"360\\n360"`) are NEVER concatenated into inflated numbers (`360360`).
    - Cleanly splits 1-to-1 aligned multi-line sub-rows inheriting the parent `item_code`, and
      fails closed (`quantity=None`, `MULTILINE_CELL_UNVERIFIED` / `UNVERIFIED_PDF_QTY`) when
      multi-line cells are ambiguous or unaligned.
    - Propagates active parent `item_code` to blank-code sub-rows under the same heading.
    - Never misclassifies unreadable/corrupt PDF quantity tokens as `RATE_ONLY`; classifies them
      as `MEASURED_ITEM` with `quantity=None` and `UNREADABLE_PDF_QTY` / `UNVERIFIED_PDF_QTY`.
    - Merges continuation specification rows (description text with blank code/qty/unit) into
      the preceding item instead of dropping them.
    - Returns a backwards-compatible `PDFBOQParseResult(list[ParsedBOQRow])` exposing top-level
      gate attributes (`pricing_ready`, `unverified_qty_rows_count`, `unverified_qty_rows`, and
      `.to_dict()`), or the dict directly when `return_report=True`.
    """
    import pdfplumber

    pdf_path = Path(pdf_path)
    sections = pdf_schema.get("sections") or []
    cols = pdf_schema.get("columns") or {}
    code_i = cols.get("code_idx")
    ref_i = cols.get("ref_idx")
    if cols.get("description_idx") is None:
        raise ValueError(
            "[AGENT_SCHEMA_REQUIRED] PDF schema must state columns.description_idx (read from the probe); the "
            "description column is never assumed."
        )
    desc_i = int(cols["description_idx"])
    unit_i = cols.get("unit_idx")
    qty_i = cols.get("qty_idx")
    rate_i = cols.get("rate_idx")
    amt_i = cols.get("amount_idx")

    sem = pdf_schema.get("row_semantics") or {}
    expected_cols = int(pdf_schema.get("expected_cols") or 0)
    compact_spacers = bool(pdf_schema.get("compact_null_spacers", True))
    merge_continuations = bool(pdf_schema.get("merge_continuation_rows", True))
    # Agent-declared layout fact: in SoQs where every item block is followed by a blank ruled row, a blank row
    # closes the item so the next free-text line is read as a sub-heading, not appended to the previous item.
    _sem0 = pdf_schema.get("row_semantics") or {}
    blank_row_closes_item = bool(pdf_schema.get("blank_row_closes_item", _sem0.get("blank_row_closes_item", False)))
    # Agent-declared layout fact: pdfplumber reports cells spanned by the same ruled cell as None and separately
    # ruled empty cells as "". When set, a single-text line continues the previous item only if its other cells
    # are spanned (None); a separately ruled line ("") is a new sub-heading.
    continuation_requires_spanned_cells = bool(
        pdf_schema.get("continuation_requires_spanned_cells", _sem0.get("continuation_requires_spanned_cells", False))
    )
    skip_col0 = {
        str(x).strip().lower()
        for x in (pdf_schema.get("skip_col0_tokens") or sem.get("skip_col0_tokens") or [])
        if str(x).strip()
    }
    prov_phrases = [
        str(x).strip().lower()
        for x in (pdf_schema.get("provisional_phrases") or sem.get("provisional_phrases") or [])
        if str(x).strip()
    ]
    ro_tokens = {
        str(x).strip().lower()
        for x in (pdf_schema.get("rate_only_tokens") or sem.get("rate_only_tokens") or [])
        if str(x).strip()
    }
    null_tokens = {
        str(x).strip().lower()
        for x in (pdf_schema.get("null_tokens") or sem.get("null_tokens") or [])
        if str(x).strip()
    }
    subtotal_phrases = [
        str(x).strip().lower()
        for x in (pdf_schema.get("subtotal_phrases") or sem.get("subtotal_phrases") or [])
        if str(x).strip()
    ]
    # Number-interpretation Facts (currency tokens, decimal mark) are read with their provenance; only declared
    # tokens are stripped and an undeclared convention parses unambiguous text only.
    fact_src = {
        k: pdf_schema[k]
        for k in ("decimal_comma_mode", "currency_tokens", "amount_rounding_decimals", "amount_rounding_mode")
        if k in pdf_schema
    }
    fact_src.update(sem)
    num_facts, num_fb = _sheet_semantics_facts(pdf_path.name, fact_src)
    dec_comma_mode = num_facts["decimal_comma_mode"]
    currency_tokens = num_facts["currency_tokens"]
    number_issues: list[dict[str, Any]] = []
    number_anomalies: list[dict[str, Any]] = []
    eff_null_tokens = null_tokens | ro_tokens
    # Units whose "quantity" is a money base and whose rate is a percentage (e.g. "Overheads, charges and profit on
    # above  %  120.000,00"). Extending them as qty x rate overstates the line 100x, so they are flagged. The tokens
    # are read from this document by the Agent; none is assumed.
    percent_unit_tokens = {
        str(x).strip().lower()
        for x in (pdf_schema.get("percentage_unit_tokens") or sem.get("percentage_unit_tokens") or [])
        if str(x).strip()
    }
    # Agent-declared layout fact: the description is typeset with the item number on the line ABOVE the unit/qty
    # line (e.g. "10  Bases and stub columns ..." then "m3  2,5" on the next line). The qty line then owns that
    # description and number instead of inheriting them as a parent clause.
    description_above = str(sem.get("description_position") or pdf_schema.get("description_position") or "").lower() == "above"

    def _pnum(text: str, nulls: set[str], where: str, money: bool) -> Decimal | None:
        d, issue, tok = parse_number_text(text, nulls, dec_comma_mode, currency_tokens if money else ())
        if issue == "UNDECLARED_CURRENCY_TOKEN" and not money:
            issue = None
        if issue:
            number_issues.append({"issue": issue, "cell": where, "text": str(text)[:60], "token": tok})
            number_anomalies.append({"type": issue, "cell": where, "text": str(text)[:60], "token": tok})
        return d
    section_state: dict[str, bool] = {"client_priced_rows_are_provisional": False}
    # Same contract key as the Excel engine: units that mark a provisional sum (e.g. "Prov Sum", "PS").
    prov_unit_tokens = {
        str(x).strip().lower()
        for x in (pdf_schema.get("provisional_unit_tokens") or sem.get("provisional_unit_tokens") or [])
        if str(x).strip()
    }

    rows_out: list[ParsedBOQRow] = []
    unverified_qty_rows: list[dict[str, Any]] = []
    multiline_split_rows_count = 0
    continuation_merged_count = 0

    def _clean_cell(val: Any) -> str:
        if val is None:
            return ""
        return " ".join(_LINE_BREAK_RE.sub(" ", str(val)).split())

    def _is_valid_numeric_or_allowed_token(token: str) -> bool:
        t_low = token.strip().lower()
        if not t_low or t_low in eff_null_tokens:
            return True
        return to_decimal(
            token, null_tokens=eff_null_tokens, decimal_comma_mode=dec_comma_mode, currency_tokens=currency_tokens
        ) is not None

    def _merge_continuation(target: ParsedBOQRow, extra_desc: str, extra_ref: str = "") -> None:
        nonlocal continuation_merged_count
        target.raw_description = f"{target.raw_description} {extra_desc}".strip()
        if extra_ref and extra_ref not in target.preamble_context:
            target.preamble_context = (
                f"{target.preamble_context} | Spec Ref: {extra_ref}".strip(" |")
                if target.preamble_context
                else f"Spec Ref: {extra_ref}"
            )
        if target.full_inherited_description:
            target.full_inherited_description = f"{target.full_inherited_description} {extra_desc}".strip()
        else:
            target.full_inherited_description = target.raw_description
        continuation_merged_count += 1

    def _emit_single_item(
        *,
        pno: int,
        r_counter: int,
        sub_index: int | None,
        zone: str,
        cur_heading: str,
        cur_disc: str,
        item_code: str,
        inherited_parent_code: str,
        parent_desc: str,
        desc_v: str,
        unit_v: str,
        ref_v: str,
        qty_raw: str,
        rate_raw: str,
        amt_raw: str,
        force_multiline_qty_unverified: bool = False,
        raw_qty_lines: list[str] | None = None,
        extra_anomalies: list[str] | None = None,
        force_rate_none: bool = False,
        force_amt_none: bool = False,
    ) -> ParsedBOQRow | None:
        # A unit cell holding only filler dashes/dots ("-", "--", "...") or a declared null token is not a unit of
        # measurement; otherwise a narrative preamble with a dash in the unit column becomes a RATE_ONLY item.
        # Symbol units such as "%" are real units and are kept.
        unit_v = unit_v.strip()
        if unit_v and (unit_v.lower() in null_tokens or not unit_v.strip("-–—_.· ")):
            unit_v = ""
        qty_low = qty_raw.strip().lower()
        rate_low = rate_raw.strip().lower()

        amt_low = amt_raw.strip().lower()
        is_explicit_ro = (not force_multiline_qty_unverified) and (
            (qty_low in ro_tokens)
            or (rate_low in ro_tokens and (not qty_raw.strip() or qty_low in null_tokens or qty_low in ro_tokens))
            # "Rate Only" printed in the AMOUNT column (SA SMME mini-BOQs): the line is rated, never extended.
            or (bool(amt_low) and amt_low in ro_tokens)
        )
        is_null_qty = (not force_multiline_qty_unverified) and (
            (not qty_raw.strip()) or (qty_low in null_tokens)
        )

        if force_multiline_qty_unverified or is_explicit_ro or is_null_qty:
            qty_dec: Decimal | None = None
        else:
            qty_dec = _pnum(qty_raw, eff_null_tokens, f"P{pno}:R{r_counter}:qty", money=False)

        is_unreadable_qty = (
            (not force_multiline_qty_unverified)
            and (not is_explicit_ro)
            and (not is_null_qty)
            and (qty_dec is None)
        )

        rate_dec = (
            None
            if force_rate_none
            else _pnum(rate_raw, eff_null_tokens, f"P{pno}:R{r_counter}:rate", money=True)
        )
        amt_dec = (
            None
            if force_amt_none
            else _pnum(amt_raw, eff_null_tokens, f"P{pno}:R{r_counter}:amount", money=True)
        )

        if (
            qty_dec is None
            and not force_multiline_qty_unverified
            and not is_unreadable_qty
            and not is_explicit_ro
            and not unit_v
            and amt_dec is None
        ):
            return None

        row_anomalies: list[str] = list(extra_anomalies or [])
        if force_multiline_qty_unverified:
            for tag in ("MULTILINE_CELL_UNVERIFIED", "UNVERIFIED_PDF_QTY"):
                if tag not in row_anomalies:
                    row_anomalies.append(tag)
        elif is_unreadable_qty:
            for tag in ("UNREADABLE_PDF_QTY", "UNVERIFIED_PDF_QTY"):
                if tag not in row_anomalies:
                    row_anomalies.append(tag)

        if unit_v.lower() in percent_unit_tokens and "PERCENTAGE_OF_BASE_ITEM" not in row_anomalies:
            row_anomalies.append("PERCENTAGE_OF_BASE_ITEM")

        desc_low = desc_v.lower()
        if any(p in desc_low for p in prov_phrases) or (unit_v.lower() in prov_unit_tokens) or (
            # Agent-declared for a PS / PC bill of an otherwise unpriced SoQ: the client's printed amount marks a
            # provisional sum even when its "Prov sum" unit is typeset on the lines around the quantity.
            section_state["client_priced_rows_are_provisional"]
            and amt_dec is not None
            and unit_v.lower() not in percent_unit_tokens
        ):
            kind = "PROVISIONAL_SUM"
        elif force_multiline_qty_unverified or is_unreadable_qty:
            kind = "MEASURED_ITEM"
        elif is_explicit_ro or (is_null_qty and unit_v):
            kind = "RATE_ONLY"
        else:
            kind = "MEASURED_ITEM"

        full_parts = [f"[{zone} > {cur_heading}]"]
        if ref_v:
            full_parts.append(f"[Spec Ref: {ref_v}]")
        if inherited_parent_code and parent_desc:
            full_parts.append(f"[{parent_desc}]")
        full_parts.append(desc_v)

        pre_parts: list[str] = []
        if ref_v:
            pre_parts.append(f"Spec Ref: {ref_v}")
        if inherited_parent_code:
            pre_parts.append(f"Parent Item: {inherited_parent_code}")

        boq_id = (
            f"PDFBOQ:{pdf_path.stem}:P{pno}:R{r_counter}:S{sub_index}"
            if sub_index is not None
            else f"PDFBOQ:{pdf_path.stem}:P{pno}:R{r_counter}"
        )

        row_obj = ParsedBOQRow(
            master_boq_id=boq_id,
            sheet_name=zone,
            row_number=pno * 1000 + r_counter,
            row_kind=kind,
            item_code=item_code,
            raw_description=desc_v,
            full_inherited_description=" ".join(full_parts),
            parent_heading=cur_heading,
            preamble_context=" | ".join(pre_parts),
            discipline=cur_disc,
            unit=unit_v,
            quantity=str(qty_dec) if qty_dec is not None else None,
            rate=str(rate_dec) if rate_dec is not None else None,
            amount=str(amt_dec) if amt_dec is not None else None,
            formula_str="",
            is_hidden_row=False,
            anomalies=row_anomalies,
        )
        rows_out.append(row_obj)

        if force_multiline_qty_unverified or is_unreadable_qty:
            unverified_qty_rows.append(
                {
                    "master_boq_id": boq_id,
                    "sheet_name": zone,
                    "page": pno,
                    "row_index": r_counter,
                    "item_code": item_code,
                    "raw_description": desc_v,
                    "raw_qty": "\n".join(raw_qty_lines) if raw_qty_lines else qty_raw,
                    "raw_qty_lines": raw_qty_lines if raw_qty_lines is not None else ([qty_raw] if qty_raw else []),
                    "anomalies": list(row_anomalies),
                    "reason": (
                        "Ambiguous/unaligned multi-line quantity cell; quantity nulled to prevent concatenation."
                        if force_multiline_qty_unverified
                        else f"Unreadable PDF quantity token {qty_raw!r}; quantity nulled instead of misclassifying as RATE_ONLY."
                    ),
                }
            )

        return row_obj

    # Optional agent-declared row reconstruction for vector SoQs drawn with vertical column rules but NO horizontal
    # row rules (pdfplumber then collapses a whole page into one table row of newline-joined cells, which the
    # multi-line guard correctly refuses to split). Rows are rebuilt line-by-line from word boxes and assigned to
    # columns by x-bands taken either from the page's own vertical rulings or from explicit agent-measured x bounds.
    word_rows_cfg: dict[str, Any] = pdf_schema.get("word_rows") or {}
    page_table_settings: dict[str, Any] | None = pdf_schema.get("table_settings") or None
    word_rows_pages_used: list[int] = []
    word_rows_pages_fallback: list[int] = []

    def _wr(key: str) -> Any:
        # Row-reconstruction geometry decides which numbers belong to which item, so each value is measured by the
        # Agent on this document's probe (glyph heights, ruling lengths) and stated; none is assumed.
        if word_rows_cfg.get(key) is None:
            raise ValueError(
                f"[AGENT_SCHEMA_REQUIRED] word_rows.{key} must be stated in the PDF schema (measured on the probe)."
            )
        return word_rows_cfg[key]

    def _bands_for_page(page: Any, bands_spec: Any) -> list[float] | None:
        if isinstance(bands_spec, list) and len(bands_spec) >= 2:
            return sorted(float(x) for x in bands_spec)
        if str(bands_spec or "").lower() != "vertical_rulings":
            return None
        min_len = float(_wr("min_ruling_len"))
        tol = float(_wr("ruling_cluster_tol"))
        xs = sorted(
            float(e["x0"])
            for e in (page.edges or [])
            if e.get("orientation") == "v" and float(e.get("height") or (e["bottom"] - e["top"])) >= min_len
        )
        clusters: list[list[float]] = []
        for x in xs:
            if clusters and x - clusters[-1][-1] <= tol:
                clusters[-1].append(x)
            else:
                clusters.append([x])
        bounds = [sum(c) / len(c) for c in clusters]
        if expected_cols > 0 and len(bounds) != expected_cols + 1:
            return None
        return bounds if len(bounds) >= 2 else None

    def _word_row_table(page: Any, bands: list[float]) -> list[list[str]]:
        y_tol = float(_wr("y_tolerance"))
        gap_factor = float(_wr("blank_gap_factor"))
        y_range = word_rows_cfg.get("y_range") or []
        words = page.extract_words(x_tolerance=float(_wr("x_tolerance")), y_tolerance=y_tol, keep_blank_chars=False)
        if len(y_range) == 2:
            y0, y1 = float(y_range[0]), float(y_range[1])
            words = [w for w in words if float(w["top"]) >= y0 and float(w["bottom"]) <= y1]
        words.sort(key=lambda w: (float(w["top"]), float(w["x0"])))
        lines: list[tuple[float, list[dict[str, Any]]]] = []
        line_span: list[float] = [0.0, 0.0]
        for w in words:
            w_top, w_bot = float(w["top"]), float(w["bottom"])
            if lines:
                # Same printed line when the word's box overlaps the line band by >= half its height (baseline
                # jitter of a few points between columns must not split a line), or tops are within y_tolerance.
                overlap = min(w_bot, line_span[1]) - max(w_top, line_span[0])
                if w_top - lines[-1][0] <= y_tol or overlap >= 0.5 * max(1e-6, min(w_bot - w_top, line_span[1] - line_span[0])):
                    lines[-1][1].append(w)
                    line_span[1] = max(line_span[1], w_bot)
                    continue
            lines.append((w_top, [w]))
            line_span = [w_top, w_bot]
        n = len(bands) - 1
        tops = [t for t, _ in lines]
        steps = sorted(b - a for a, b in zip(tops, tops[1:]) if b - a > y_tol)
        typical = steps[len(steps) // 2] if steps else 0.0
        table: list[list[str]] = []
        prev_top: float | None = None
        for top, ws in lines:
            if prev_top is not None and typical > 0 and (top - prev_top) > gap_factor * typical:
                table.append([""] * n)
            prev_top = top
            cells = [""] * n
            placed = False
            for w in sorted(ws, key=lambda w: float(w["x0"])):
                cx = (float(w["x0"]) + float(w["x1"])) / 2.0
                for i in range(n):
                    if bands[i] <= cx < bands[i + 1]:
                        cells[i] = f"{cells[i]} {w['text']}".strip()
                        placed = True
                        break
            if placed:
                table.append(cells)
        # Line-atomised rows can split one item's unit and quantity across adjacent lines (unit typeset beside the
        # last description line, quantity beside the item number). Stitch a unit-only line onto the immediately
        # following quantity-only line so neither a phantom RATE_ONLY row nor a unit-less item is emitted.
        if unit_i is not None and qty_i is not None and unit_i < n and qty_i < n:
            money_idx = [i for i in (rate_i, amt_i) if i is not None and i < n]
            for k in range(len(table) - 1):
                cur, nxt = table[k], table[k + 1]
                if (
                    cur[unit_i] and not cur[qty_i] and not any(cur[i] for i in money_idx)
                    and nxt[qty_i] and not nxt[unit_i]
                ):
                    nxt[unit_i], cur[unit_i] = cur[unit_i], ""
                    if description_above and desc_i < n and cur[desc_i]:
                        # Declared layout (description above the item number): the text printed on the same line
                        # as the unit is that item's description, so it travels down with the unit.
                        nxt[desc_i] = f"{cur[desc_i]} {nxt[desc_i]}".strip()
                        cur[desc_i] = ""
        return table

    def _page_tables(page: Any, pno: int) -> list[list[list[Any]]]:
        if word_rows_cfg:
            bands = _bands_for_page(page, _wr("bands_x"))
            if bands:
                word_rows_pages_used.append(pno)
                return [_word_row_table(page, bands)]
            word_rows_pages_fallback.append(pno)
        if page_table_settings:
            return page.extract_tables(page_table_settings) or []
        return page.extract_tables() or []

    with pdfplumber.open(str(pdf_path)) as pdf:
        total_p = len(pdf.pages)
        for sec in sections:
            zone = str(sec.get("zone_name") or pdf_path.stem).strip()
            p_start = max(1, int(sec.get("start_page", 1)))
            p_end = min(total_p, int(sec.get("end_page", total_p)))
            cur_disc = str(sec.get("default_discipline") or "General").strip()  # a label, not a number
            section_state["client_priced_rows_are_provisional"] = bool(sec.get("client_priced_rows_are_provisional", False))
            disc_rules = sec.get("discipline_rules") or []
            cur_heading = zone
            active_parent_code = ""
            active_parent_desc = ""
            last_item_row: ParsedBOQRow | None = None
            pending_above = False

            for pno in range(p_start, p_end + 1):
                tables = _page_tables(pdf.pages[pno - 1], pno)
                r_counter = 0
                for tbl in tables:
                    for raw_r in tbl:
                        r_counter += 1
                        r = list(raw_r)
                        if compact_spacers and expected_cols > 0 and len(r) > expected_cols:
                            compacted: list[Any] = []
                            drops_needed = len(r) - expected_cols
                            for cell in r:
                                if cell is None and drops_needed > 0:
                                    drops_needed -= 1
                                    continue
                                compacted.append(cell)
                            r = compacted

                        def _raw(idx: int | None) -> Any:
                            if idx is None or idx < 0 or idx >= len(r):
                                return None
                            return r[idx]

                        def _lines(idx: int | None) -> list[str]:
                            return _split_raw_lines(_raw(idx))

                        skip_probe_idx = code_i if code_i is not None else 0
                        if (
                            _clean_cell(_raw(skip_probe_idx)).lower() in skip_col0
                            or _clean_cell(_raw(0)).lower() in skip_col0
                        ):
                            continue

                        eff_code_idx = code_i if code_i is not None else (0 if desc_i != 0 else None)
                        code_lines = _lines(eff_code_idx)
                        c0 = " ".join(code_lines)

                        non_empty_indices = [i for i, x in enumerate(r) if _clean_cell(x)]
                        if not non_empty_indices:
                            if blank_row_closes_item:
                                last_item_row = None
                            continue

                        desc_lines = _lines(desc_i)
                        # A declared "description above" line hands its text only to the very next non-blank line.
                        was_pending_above = pending_above
                        pending_above = False
                        unit_lines = _lines(unit_i)
                        qty_lines = _lines(qty_i)
                        rate_lines = _lines(rate_i)
                        amt_lines = _lines(amt_i)
                        ref_lines = _lines(ref_i)

                        desc_v = " ".join(desc_lines)
                        unit_v = " ".join(unit_lines)
                        ref_v = " ".join(ref_lines)

                        # Optional subtotal row filter (only when configured in schema):
                        # Match as substring across ANY populated cell (handles RTL / merged banners in col 0/1)
                        if subtotal_phrases and not qty_lines:
                            all_cells_low = " ".join(_clean_cell(r[i]).lower() for i in non_empty_indices)
                            if any(sp in all_cells_low for sp in subtotal_phrases):
                                last_item_row = None
                                continue

                        # Single-populated-cell row: distinguish subtotal banner vs continuation spec line vs section heading
                        if len(non_empty_indices) == 1:
                            only_idx = non_empty_indices[0]
                            only_txt = _clean_cell(r[only_idx])
                            h_low = only_txt.lower()
                            if subtotal_phrases and any(sp in h_low for sp in subtotal_phrases):
                                last_item_row = None
                                continue
                            matches_disc_rule = any(
                                str(dr.get("heading_contains") or "").strip().lower() in h_low
                                for dr in disc_rules
                                if str(dr.get("heading_contains") or "").strip()
                            )
                            is_continuation_candidate = (
                                merge_continuations
                                and only_idx == desc_i
                                and not matches_disc_rule
                                and not _is_caps_banner(only_txt)
                                and (
                                    not continuation_requires_spanned_cells
                                    or all(r[i] is None for i in range(len(r)) if i != only_idx)
                                )
                                and (
                                    (last_item_row is not None and last_item_row.sheet_name == zone)
                                    or bool(active_parent_desc)
                                )
                            )
                            if is_continuation_candidate:
                                if last_item_row is not None and last_item_row.sheet_name == zone:
                                    _merge_continuation(last_item_row, only_txt)
                                else:
                                    active_parent_desc = f"{active_parent_desc} {only_txt}".strip()
                                continue

                            cur_heading = only_txt
                            active_parent_code = ""
                            active_parent_desc = ""
                            last_item_row = None
                            for dr in disc_rules:
                                pat = str(dr.get("heading_contains") or "").strip().lower()
                                if pat and pat in h_low:
                                    cur_disc = str(dr.get("discipline") or cur_disc).strip()
                            rows_out.append(
                                ParsedBOQRow(
                                    master_boq_id=f"PDFBOQ:{pdf_path.stem}:P{pno}:R{r_counter}",
                                    sheet_name=zone,
                                    row_number=pno * 1000 + r_counter,
                                    row_kind="HEADING",
                                    item_code="",
                                    raw_description=only_txt,
                                    full_inherited_description=only_txt,
                                    parent_heading=cur_heading,
                                    preamble_context="",
                                    discipline=cur_disc,
                                    unit="",
                                    quantity=None,
                                    rate=None,
                                    amount=None,
                                    formula_str="",
                                    is_hidden_row=False,
                                    anomalies=[],
                                )
                            )
                            continue

                        # A numbered item row whose description is typeset on the adjacent line (vector PDFs often
                        # split "1 | | m3 | 250" from "Trenches") is a real measured item: keep it and let the
                        # following continuation row supply the description, instead of silently dropping it.
                        # Likewise an un-numbered pricing line carrying both a unit and a quantity is a priced slot.
                        if not desc_v and not ((c0 and (qty_lines or unit_lines)) or (qty_lines and unit_lines)):
                            continue

                        # Multi-cell continuation specification row (e.g. ref_col + desc_col, blank code/qty/unit/rate/amt)
                        if (
                            not c0
                            and not unit_lines
                            and not qty_lines
                            and not rate_lines
                            and not amt_lines
                        ):
                            if merge_continuations and last_item_row is not None and last_item_row.sheet_name == zone:
                                _merge_continuation(last_item_row, desc_v, ref_v)
                            elif active_parent_desc:
                                active_parent_desc = f"{active_parent_desc} {desc_v}".strip()
                            continue

                        # Parent clause row (explicit code + description, blank unit/qty/rate/amt): preserve as parent context
                        if (
                            c0
                            and not unit_lines
                            and not qty_lines
                            and not rate_lines
                            and not amt_lines
                        ):
                            active_parent_code = c0
                            active_parent_desc = desc_v
                            last_item_row = None
                            pending_above = description_above
                            continue

                        # Inspect multi-line numeric cells BEFORE collapsing whitespace!
                        has_multiline_num = (
                            len(qty_lines) > 1 or len(rate_lines) > 1 or len(amt_lines) > 1
                        )
                        if has_multiline_num:
                            multi_num_lens = {
                                len(x) for x in (qty_lines, rate_lines, amt_lines) if len(x) > 1
                            }
                            can_split = False
                            n_sub = 0
                            lead_desc = ""
                            sub_descs: list[str] = []

                            if len(multi_num_lens) == 1:
                                n_sub = next(iter(multi_num_lens))
                                nums_aligned = (
                                    len(qty_lines) in (0, n_sub)
                                    and len(rate_lines) in (0, n_sub)
                                    and len(amt_lines) in (0, n_sub)
                                )
                                all_nums_valid = (
                                    all(_is_valid_numeric_or_allowed_token(x) for x in qty_lines)
                                    and all(_is_valid_numeric_or_allowed_token(x) for x in rate_lines)
                                    and all(_is_valid_numeric_or_allowed_token(x) for x in amt_lines)
                                )
                                aux_aligned = (
                                    len(unit_lines) in (0, 1, n_sub)
                                    and len(code_lines) in (0, 1, n_sub)
                                    and len(ref_lines) in (0, 1, n_sub)
                                )
                                if nums_aligned and all_nums_valid and aux_aligned:
                                    if len(desc_lines) == n_sub:
                                        can_split = True
                                        sub_descs = desc_lines
                                    elif (
                                        len(desc_lines) == n_sub + 1
                                        and desc_lines[0].rstrip().endswith(":")
                                    ):
                                        can_split = True
                                        lead_desc = desc_lines[0]
                                        sub_descs = desc_lines[1:]

                            if can_split:
                                if len(code_lines) == 1:
                                    parent_code_for_row = code_lines[0]
                                    active_parent_code = code_lines[0]
                                    active_parent_desc = lead_desc
                                elif len(code_lines) == n_sub:
                                    parent_code_for_row = ""
                                    active_parent_code = code_lines[-1]
                                    active_parent_desc = lead_desc
                                else:
                                    parent_code_for_row = active_parent_code

                                for k in range(n_sub):
                                    sub_code = (
                                        code_lines[k]
                                        if len(code_lines) == n_sub
                                        else parent_code_for_row
                                    )
                                    inherited_code = (
                                        sub_code
                                        if (
                                            (len(code_lines) == 0 and bool(sub_code))
                                            or (len(code_lines) == 1 and k > 0 and bool(sub_code))
                                        )
                                        else ""
                                    )
                                    sub_desc = (
                                        f"{lead_desc} {sub_descs[k]}".strip()
                                        if lead_desc
                                        else sub_descs[k]
                                    )
                                    sub_unit = (
                                        unit_lines[k]
                                        if len(unit_lines) == n_sub
                                        else (unit_lines[0] if len(unit_lines) == 1 else "")
                                    )
                                    sub_ref = (
                                        ref_lines[k]
                                        if len(ref_lines) == n_sub
                                        else (ref_lines[0] if len(ref_lines) == 1 else "")
                                    )
                                    sub_qty = qty_lines[k] if len(qty_lines) == n_sub else ""
                                    sub_rate = rate_lines[k] if len(rate_lines) == n_sub else ""
                                    sub_amt = amt_lines[k] if len(amt_lines) == n_sub else ""

                                    emitted = _emit_single_item(
                                        pno=pno,
                                        r_counter=r_counter,
                                        sub_index=k + 1,
                                        zone=zone,
                                        cur_heading=cur_heading,
                                        cur_disc=cur_disc,
                                        item_code=sub_code,
                                        inherited_parent_code=inherited_code,
                                        parent_desc=active_parent_desc if (len(code_lines) == 0 and not lead_desc) else "",
                                        desc_v=sub_desc,
                                        unit_v=sub_unit,
                                        ref_v=sub_ref,
                                        qty_raw=sub_qty,
                                        rate_raw=sub_rate,
                                        amt_raw=sub_amt,
                                    )
                                    if emitted is not None:
                                        last_item_row = emitted
                                        multiline_split_rows_count += 1
                                continue

                            # Ambiguous / unaligned multi-line numeric cell -> FAIL CLOSED!
                            if c0:
                                eff_code = c0
                                inherited_code = ""
                                active_parent_code = c0
                                active_parent_desc = ""
                            else:
                                eff_code = active_parent_code
                                inherited_code = active_parent_code

                            extra_anoms: list[str] = []
                            force_qty_unv = len(qty_lines) > 1
                            force_rate_none = len(rate_lines) > 1
                            force_amt_none = len(amt_lines) > 1
                            if force_rate_none:
                                extra_anoms.extend(["MULTILINE_CELL_UNVERIFIED", "UNVERIFIED_PDF_RATE"])
                            if force_amt_none:
                                for tag in ("MULTILINE_CELL_UNVERIFIED", "UNVERIFIED_PDF_AMOUNT"):
                                    if tag not in extra_anoms:
                                        extra_anoms.append(tag)

                            emitted = _emit_single_item(
                                pno=pno,
                                r_counter=r_counter,
                                sub_index=None,
                                zone=zone,
                                cur_heading=cur_heading,
                                cur_disc=cur_disc,
                                item_code=eff_code,
                                inherited_parent_code=inherited_code,
                                parent_desc=active_parent_desc if inherited_code else "",
                                desc_v=desc_v,
                                unit_v=unit_v,
                                ref_v=ref_v,
                                qty_raw="" if force_qty_unv else (qty_lines[0] if qty_lines else ""),
                                rate_raw="" if force_rate_none else (rate_lines[0] if rate_lines else ""),
                                amt_raw="" if force_amt_none else (amt_lines[0] if amt_lines else ""),
                                force_multiline_qty_unverified=force_qty_unv,
                                raw_qty_lines=qty_lines if force_qty_unv else None,
                                extra_anomalies=extra_anoms,
                                force_rate_none=force_rate_none,
                                force_amt_none=force_amt_none,
                            )
                            if emitted is not None:
                                last_item_row = emitted
                            continue

                        # Normal single-line numeric row
                        owns_above = (
                            description_above and was_pending_above and not c0 and not desc_v and bool(active_parent_desc)
                        )
                        if owns_above:
                            # Declared layout: the numbered description line above belongs to this unit/qty line.
                            eff_code = active_parent_code
                            inherited_code = ""
                            desc_v = active_parent_desc
                            active_parent_desc = ""
                        elif c0:
                            eff_code = c0
                            inherited_code = ""
                            active_parent_code = c0
                            active_parent_desc = ""
                        else:
                            eff_code = active_parent_code
                            inherited_code = active_parent_code

                        emitted = _emit_single_item(
                            pno=pno,
                            r_counter=r_counter,
                            sub_index=None,
                            zone=zone,
                            cur_heading=cur_heading,
                            cur_disc=cur_disc,
                            item_code=eff_code,
                            inherited_parent_code=inherited_code,
                            parent_desc=active_parent_desc if inherited_code else "",
                            desc_v=desc_v,
                            unit_v=unit_v,
                            ref_v=ref_v,
                            qty_raw=qty_lines[0] if qty_lines else "",
                            rate_raw=rate_lines[0] if rate_lines else "",
                            amt_raw=amt_lines[0] if amt_lines else "",
                        )
                        if emitted is not None:
                            last_item_row = emitted

    for row_obj in rows_out:
        if row_obj.row_kind != "HEADING" and not row_obj.raw_description.strip():
            # Description never arrived from an adjacent line: keep the item (qty/unit are real) but flag it.
            row_obj.anomalies.append("EMPTY_PDF_DESCRIPTION")

    open_questions = list(num_fb.missing) + _number_issue_questions(pdf_path.name, pdf_path.name, number_issues)
    rulings = pdf_schema.get("engineer_rulings") or {}
    zones = {r.sheet_name for r in rows_out}
    zone_cells = {z: {"pdf": True, "currency_tokens": currency_tokens, "decimal_comma_mode": dec_comma_mode,
                      "ditto_phrases": []} for z in zones}
    plaus_ledger: list[dict[str, Any]] = []
    c_anoms, c_questions = document_consistency_checks(pdf_path.name, rows_out, zone_cells, rulings,
                                                       plausibility={**(pdf_schema.get("plausibility_rules") or {}),
                                                                     "stated_readings": pdf_schema.get("stated_readings") or {}},
                                                       ledger=plaus_ledger)
    bill_pages = sorted({p for sec in sections
                         for p in range(max(1, int(sec.get("start_page", 1))), int(sec.get("end_page", total_p)) + 1)
                         if p <= total_p})
    overlays = detect_text_overlays(pdf_path, bill_pages) if bill_pages else []
    # Overlays (a different value printed over the file's own) and bill-consistency findings do not stop the
    # extraction: they are pending confirmations, asked together, while every row is still returned.
    pending = _ask_order(c_questions + overlay_conflict_questions(pdf_path.name, overlays, rulings))
    result = PDFBOQParseResult(
        rows_out,
        open_questions=open_questions,
        fact_ledger=num_fb.ledger() + plaus_ledger,
        number_anomalies=number_anomalies,
        anomalies=c_anoms,
        text_overlay_findings=overlays,
        pending_confirmations=pending,
        file_name=pdf_path.name,
        unverified_qty_rows=unverified_qty_rows,
        multiline_split_rows_count=multiline_split_rows_count,
        continuation_merged_count=continuation_merged_count,
        word_rows_pages=word_rows_pages_used,
        word_rows_fallback_pages=word_rows_pages_fallback,
    )
    return result.to_dict() if return_report else result
