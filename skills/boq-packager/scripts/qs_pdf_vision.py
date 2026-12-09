#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "pymupdf>=1.24.0,<2.0.0",
#     "pdfplumber>=0.11.0",
#     "pypdf>=4.0.0",
# ]
# ///
"""CharterQS Zero-Hardcode Streaming PDF Structural Probe, Vision Crop Exporter & Math Verifier.

Zero hardcoded annex or language regexes, with cascading multi-backend resilience:
- Backends: `pymupdf` (`fitz`) -> fallback to `pdfplumber` / `pypdf` (+ Poppler `pdftoppm` for PNG crops)
  so air-gapped sandboxes missing C-extensions never crash.
- `probe_pdf_structure`: Streams any PDF to expose TOC bookmarks, vector vs. scanned page distribution,
  front-matter text, and evenly sampled page headers/tables.
- `triage_and_extract_pdf`: Streams 700+ page PDFs, preserving full untruncated vector text per page for
  100% SQLite FTS5 indexing while exporting crisp PNG crops strictly for scanned/drawing pages.
- `verify_vision_quote_math`: Deterministic fail-closed `Decimal` check honoring ISO-4217 0/2/3-dp currencies.
"""

from __future__ import annotations

import re
import shutil
import subprocess
import sys
import unicodedata
from collections import Counter
from dataclasses import asdict, dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

from qs_core_math import (
    ParsedBOQRow,
    is_caps_banner,
    quantize_dec,
    resolve_currency_decimals,
    to_decimal,
)

_LINE_BREAK_RE = re.compile(r"(?:\r\n|\r|\n|\u2028|\u2029|\x0b|\x0c)")
_ARABIC_LETTER_RE = re.compile(r"[\u0621-\u064A]")
_ARABIC_MEDIAL_TAA_RE = re.compile(r"ة[\u0621-\u064A]")
_ARABIC_MEDIAL_ALEF_MAKSURA_RE = re.compile(r"[\u0621-\u064A]ى[\u0621-\u064A]")
_PUA_OR_REPL_RE = re.compile(r"[\uE000-\uEFFF\uF100-\uF8FF\uFFFD]")
_ARABIC_PRES_FORMS_RE = re.compile(r"[\uFB50-\uFDFF\uFE70-\uFEFF]")
_PYMUPDF_V2_WARNED = False


def _is_pymupdf_v2(fitz_mod: Any | None) -> bool:
    """Return True if PyMuPDF >= 2.0 is installed (known C++ find_tables segfault on complex RTL PDFs)."""
    if fitz_mod is None:
        return False
    ver_str = str(getattr(fitz_mod, "__version__", "") or "")
    try:
        return int(ver_str.split(".", 1)[0]) >= 2
    except (ValueError, IndexError):
        return False


def _load_fitz() -> Any | None:
    global _PYMUPDF_V2_WARNED
    fitz_mod: Any | None = None
    try:
        import pymupdf as fitz

        fitz_mod = fitz
    except ImportError:
        try:
            import fitz  # type: ignore[no-redef]

            fitz_mod = fitz
        except ImportError:
            return None
    if _is_pymupdf_v2(fitz_mod) and not _PYMUPDF_V2_WARNED:
        _PYMUPDF_V2_WARNED = True
        print(
            f"[WARN] PyMuPDF {getattr(fitz_mod, '__version__', '2.x')} detected. "
            'CharterQS pins "pymupdf>=1.24.0,<2.0.0" because PyMuPDF 2.x can segfault in find_tables(). '
            "Disabling PyMuPDF find_tables() fallback automatically.",
            file=sys.stderr,
        )
    return fitz_mod


def _normalize_arabic_text(text: str) -> str:
    """Normalize Arabic Presentation Forms (e.g., split/ligature lam-alef) without altering numbers/symbols."""
    if not text:
        return ""
    if _ARABIC_PRES_FORMS_RE.search(text):
        text = unicodedata.normalize("NFKC", text)
    return text


def _normalize_item_code(code: str) -> str:
    """Clean stray whitespace around punctuation in extracted BOQ item codes (e.g., '1 .' -> '1.')."""
    s = " ".join(code.split())
    s = re.sub(r"^(\d+(?:\.\d+)*)\s+\.$", r"\1.", s)
    s = re.sub(r"^\.\s*(\d+(?:\.\d+)*)$", r"\1.", s)
    return s


def _is_likely_visual_reversed_arabic(text: str) -> bool:
    """Detect visual-order (LTR-reversed) Arabic text emitted by extractors like pdfplumber."""
    if not text or not _ARABIC_LETTER_RE.search(text):
        return False
    s = text.strip()
    score = 0
    # Standalone reversed unit cell (e.g. '3م', '2م'); inside prose '2م' means '2 meters' so never auto-reverse prose!
    if re.fullmatch(r"[23]م", s):
        return True
    if s.startswith("-:") or s.startswith(".-"):
        score += 2
    words = re.findall(r"[\u0621-\u064A]{2,}", s)
    if words:
        # Impossible word-initial Arabic letters in logical order (taa marbuta, alef maksura, hamza-on-yaa/waw)
        init_impossible = sum(1 for w in words if w[0] in ("ة", "ى", "ئ", "ؤ"))
        # Unmistakable reversed high-frequency Arabic prepositions / BOQ tokens
        rev_tokens = {"يف", "نم", "نع", "ىلع", "ىلا", "ىلإ", "دنب", "دنبلا", "ددع", "ةدحولا", "ةيمكلا", "ةئفلا", "ةلمجلا"}
        rev_hits = sum(1 for w in words if w in rev_tokens)
        # Reversed prefixed definite articles ('بالمتر' -> 'رتملاب', 'والمتر' -> 'رتملاو', 'للمتر' -> 'رتملل')
        rev_attached_al = sum(
            1 for w in words if len(w) >= 5 and w.endswith(("لاب", "لاو", "لاك", "لاف")) and not w.startswith("ال")
        )
        end_al = sum(1 for w in words if w.endswith("لا") and len(w) >= 4 and not w.startswith("ال"))
        start_al = sum(1 for w in words if w.startswith("ال"))
        end_taa_logical = sum(1 for w in words if w.endswith("ة"))
        if init_impossible >= 1:
            score += 2
        if rev_hits >= 1:
            score += 2
        if rev_attached_al >= 1 and start_al == 0 and end_taa_logical == 0:
            score += 2
        # Never flip purely on words ending in 'لا' (valid Arabic accusative tanween like 'شاملا وعزلا وكاملا');
        # require corroboration from reversed attached-al or reversed tokens/impossible initials.
        if end_al >= 2 and start_al == 0 and end_taa_logical == 0 and (rev_attached_al >= 1 or rev_hits >= 1):
            score += 2
    return score >= 2


def _reverse_visual_rtl_line(line: str) -> str:
    """Convert a visual-order LTR-reversed Arabic line back to logical RTL reading order,
    preserving embedded LTR Latin/numeric tokens and mirroring paired brackets."""
    bracket_flip = str.maketrans("()[]{}<>", ")(][}{><")
    tokens = re.findall(r"[A-Za-z0-9]+(?:[.,:/×x\-_][A-Za-z0-9]+)*|[^\sA-Za-z0-9]+|\s+", line)
    out_parts: list[str] = []
    for tok in reversed(tokens):
        if re.fullmatch(r"[A-Za-z0-9]+(?:[.,:/×x\-_][A-Za-z0-9]+)*", tok) or tok.isspace():
            out_parts.append(tok)
        else:
            out_parts.append(tok[::-1].translate(bracket_flip))
    res = "".join(out_parts)
    # Fix reversed unit tokens like '3م' -> 'م3', '2م' -> 'م2'
    res = re.sub(r"(^|\s)([23])(م)(?=\s|$)", r"\1\3\2", res)
    return " ".join(res.split())


def _fix_visual_rtl_arabic_cell(text: str) -> str:
    """Normalize Arabic presentation forms and repair visual-order reversed Arabic cells."""
    if not text:
        return ""
    norm = _normalize_arabic_text(text)
    if not _ARABIC_LETTER_RE.search(norm):
        return norm
    lines = _LINE_BREAK_RE.split(norm)
    fixed_lines: list[str] = []
    for ln in lines:
        if _is_likely_visual_reversed_arabic(ln):
            fixed_lines.append(_reverse_visual_rtl_line(ln))
        else:
            fixed_lines.append(ln)
    return "\n".join(fixed_lines)


def _inspect_page_font_corruption(
    mu_doc: Any | None,
    mu_page: Any | None,
    page_text: str,
    font_cache: dict[int, dict[str, Any]],
) -> dict[str, Any]:
    """Detect broken PDF ToUnicode CMaps and impossible Arabic orthographic glyph substitutions."""
    bad_fonts: list[dict[str, Any]] = []
    max_space_mapped = 0

    if mu_doc is not None and mu_page is not None:
        try:
            for f_info in mu_page.get_fonts(full=True) or []:
                xref = int(f_info[0])
                if xref not in font_cache:
                    f_diag: dict[str, Any] = {"xref": xref, "name": str(f_info[3] or ""), "corrupted": False, "space_mapped_glyphs": 0, "pua_or_repl_glyphs": 0}
                    try:
                        obj_str = mu_doc.xref_object(xref)
                        m_tu = re.search(r"/ToUnicode\s+(\d+)\s+0\s+R", obj_str)
                        if m_tu:
                            tu_bytes = mu_doc.xref_stream(int(m_tu.group(1))) or b""
                            tu_txt = tu_bytes.decode("latin-1", errors="replace")
                            # Parse beginbfchar..endbfchar and beginbfrange..endbfrange separately so 3-token ranges never mis-pair
                            space_cnt = 0
                            pua_cnt = 0
                            for blk in re.findall(r"beginbfchar(.*?)endbfchar", tu_txt, flags=re.DOTALL):
                                for _, dst_hex in re.findall(r"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>", blk):
                                    du = dst_hex.upper()
                                    if du == "0020":
                                        space_cnt += 1
                                    elif len(du) == 4:
                                        cp = int(du, 16)
                                        if cp == 0xFFFD or (0xE000 <= cp <= 0xEFFF) or (0xF100 <= cp <= 0xF8FF):
                                            pua_cnt += 1
                            for blk in re.findall(r"beginbfrange(.*?)endbfrange", tu_txt, flags=re.DOTALL):
                                for _, _, dst_hex in re.findall(r"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>", blk):
                                    du = dst_hex.upper()
                                    if du == "0020":
                                        space_cnt += 1
                                    elif len(du) == 4:
                                        cp = int(du, 16)
                                        if cp == 0xFFFD or (0xE000 <= cp <= 0xEFFF) or (0xF100 <= cp <= 0xF8FF):
                                            pua_cnt += 1
                            f_diag["space_mapped_glyphs"] = space_cnt
                            f_diag["pua_or_repl_glyphs"] = pua_cnt
                            if space_cnt >= 3 or pua_cnt >= 2:
                                f_diag["corrupted"] = True
                    except Exception:
                        pass
                    font_cache[xref] = f_diag
                cached = font_cache[xref]
                if cached.get("corrupted"):
                    bad_fonts.append({"xref": cached["xref"], "name": cached["name"], "space_mapped_glyphs": cached["space_mapped_glyphs"]})
                    max_space_mapped = max(max_space_mapped, int(cached["space_mapped_glyphs"]))
        except Exception:
            pass

    medial_taa = len(_ARABIC_MEDIAL_TAA_RE.findall(page_text or ""))
    medial_alef_maksura = len(_ARABIC_MEDIAL_ALEF_MAKSURA_RE.findall(page_text or ""))
    pua_repl = len(_PUA_OR_REPL_RE.findall(page_text or ""))
    ortho_anoms = medial_taa + medial_alef_maksura
    is_vis_rev = _is_likely_visual_reversed_arabic(page_text or "")

    corrupted = bool(
        (bad_fonts and ortho_anoms >= 1)
        or (medial_alef_maksura >= 3)
        or (not is_vis_rev and medial_taa >= 4)
        or (not is_vis_rev and ortho_anoms >= 5)
        or (pua_repl >= 3)
    )
    reasons: list[str] = []
    if bad_fonts:
        reasons.append(f"broken_ToUnicode_CMap(max_space_mapped_glyphs={max_space_mapped})")
    if medial_taa > 0:
        reasons.append(f"impossible_medial_taa_marbuta={medial_taa}")
    if medial_alef_maksura > 0:
        reasons.append(f"impossible_medial_alef_maksura={medial_alef_maksura}")
    if pua_repl > 0:
        reasons.append(f"pua_or_replacement_chars={pua_repl}")

    return {
        "corrupted": corrupted,
        "bad_tounicode_fonts": bad_fonts[:5],
        "space_mapped_glyphs_max": max_space_mapped,
        "arabic_ortho_anomalies": ortho_anoms,
        "pua_or_replacement_chars": pua_repl,
        "reason": "; ".join(reasons),
    }


def _filter_nested_tables(tables: list[Any]) -> list[Any]:
    """Drop duplicate/inner sub-tables contained inside an already-kept larger table on the same page.

    Sorting by descending bbox area prevents mutual annihilation on tight double-border shells (<=3pt inset)
    and deduplicates identical-bbox tables cleanly.
    """
    if len(tables) <= 1:
        return tables

    def _area(t: Any) -> float:
        b = t.bbox
        return max(0.0, float(b[2]) - float(b[0])) * max(0.0, float(b[3]) - float(b[1]))

    ordered = sorted(
        enumerate(tables),
        key=lambda iv: (-_area(iv[1]), -len(getattr(iv[1], "cells", None) or []), iv[0]),
    )
    kept_indexed: list[tuple[int, Any]] = []
    tol = 3.0
    for orig_idx, t in ordered:
        tb = t.bbox
        contained = False
        for _, kt in kept_indexed:
            kb = kt.bbox
            if (
                float(tb[0]) >= float(kb[0]) - tol
                and float(tb[1]) >= float(kb[1]) - tol
                and float(tb[2]) <= float(kb[2]) + tol
                and float(tb[3]) <= float(kb[3]) + tol
            ):
                contained = True
                break
        if not contained:
            kept_indexed.append((orig_idx, t))
    kept_indexed.sort(key=lambda iv: iv[0])
    return [t for _, t in kept_indexed]


def _compute_logical_col_spans(pl_table: Any) -> tuple[list[tuple[float, float]], list[int]]:
    """Collapse double-border inset shells and <=12pt padding slivers into clean logical column X-spans
    without letting wide horizontally-merged subtotal banners swallow sibling columns.

    Returns `(logical_spans, raw_col_to_logical)` where `raw_col_to_logical[i]` maps raw column `i`
    to its logical column index.
    """
    cols = getattr(pl_table, "columns", None) or []
    if not cols:
        return [], []
    tol = 2.0
    # Compute each raw column's representative (x0, x1) from its modal (narrowest-on-tie) non-None cell
    # rather than c.bbox (union of all cells), so a single horizontally-merged SPAN banner in col 0
    # never inflates col 0 to full table width and causes col 0 to be dropped as a merged banner!
    raw_spans: list[tuple[int, float, float]] = []
    for i, c in enumerate(cols):
        cell_spans: list[tuple[float, float]] = []
        for cell in getattr(c, "cells", None) or []:
            if cell is not None and len(cell) >= 4:
                cx0, cx1 = float(cell[0]), float(cell[2])
                if cx1 > cx0:
                    cell_spans.append((cx0, cx1))
        if cell_spans:
            buckets: dict[tuple[float, float], list[tuple[float, float]]] = {}
            for cx0, cx1 in cell_spans:
                key = (round(cx0, 1), round(cx1, 1))
                buckets.setdefault(key, []).append((cx0, cx1))
            # Pick most frequent span; break ties in favor of narrower (non-merged) cell span
            best_key = max(buckets.keys(), key=lambda k: (len(buckets[k]), -(k[1] - k[0])))
            xs_list = buckets[best_key]
            rep_x0 = sum(a for a, _ in xs_list) / len(xs_list)
            rep_x1 = sum(b for _, b in xs_list) / len(xs_list)
            raw_spans.append((i, rep_x0, rep_x1))
        else:
            raw_spans.append((i, float(c.bbox[0]), float(c.bbox[2])))

    # 1. Identify horizontally-merged multi-column banner cells (contain >=2 non-overlapping substantial sub-columns)
    merged_banners: set[int] = set()
    for i, x0, x1 in raw_spans:
        w = x1 - x0
        if w <= 0:
            continue
        subs = [
            (sx0, sx1)
            for j, sx0, sx1 in raw_spans
            if j != i and sx0 >= x0 - tol and sx1 <= x1 + tol and 12.0 < (sx1 - sx0) < (w - 12.0)
        ]
        non_ov: list[tuple[float, float]] = []
        for sx0, sx1 in sorted(subs):
            if not non_ov or sx0 >= non_ov[-1][1] - tol:
                non_ov.append((sx0, sx1))
        if len(non_ov) >= 2:
            merged_banners.add(i)

    # 2. Build parent logical columns from substantial non-banner intervals
    non_banner = [t for t in raw_spans if t[0] not in merged_banners]
    substantial = [t for t in non_banner if (t[2] - t[1]) > 12.0]
    slivers = [t for t in non_banner if (t[2] - t[1]) <= 12.0]
    if not substantial:
        substantial = non_banner
        slivers = []

    by_width = sorted(substantial, key=lambda t: (-(t[2] - t[1]), t[1]))
    parents: list[tuple[float, float]] = []
    for _, x0, x1 in by_width:
        w = x1 - x0
        contained = False
        for px0, px1 in parents:
            if x0 >= px0 - tol and x1 <= px1 + tol:
                contained = True
                break
        if not contained:
            for idx_p, (px0, px1) in enumerate(parents):
                ov = min(x1, px1) - max(x0, px0)
                if w > 0 and ov / w > 0.5:
                    parents[idx_p] = (min(px0, x0), max(px1, x1))
                    contained = True
                    break
        if not contained:
            parents.append((x0, x1))
    parents.sort(key=lambda t: t[0])

    # 3. Expand adjacent parent span to absorb thin <=12pt border-padding slivers
    for _, sx0, sx1 in slivers:
        if any(sx0 >= px0 - tol and sx1 <= px1 + tol for px0, px1 in parents):
            continue
        touching = [
            idx_p
            for idx_p, (px0, px1) in enumerate(parents)
            if abs(sx1 - px0) <= tol or abs(sx0 - px1) <= tol
        ]
        if touching:
            best = max(touching, key=lambda idx_p: parents[idx_p][1] - parents[idx_p][0])
            px0, px1 = parents[best]
            parents[best] = (min(px0, sx0), max(px1, sx1))

    # 4. Map each raw column index to its best logical column index
    raw_to_logical: list[int] = []
    for _, x0, x1 in raw_spans:
        mid = (x0 + x1) / 2.0
        best_p = 0
        best_ov = -1e9
        for p_idx, (px0, px1) in enumerate(parents):
            ov = min(x1, px1) - max(x0, px0)
            if px0 - tol <= mid <= px1 + tol and ov > best_ov:
                best_ov = ov
                best_p = p_idx
        if best_ov == -1e9 and parents:
            best_p = min(range(len(parents)), key=lambda idx_p: abs(((parents[idx_p][0] + parents[idx_p][1]) / 2.0) - mid))
        raw_to_logical.append(best_p)

    return parents, raw_to_logical


def _filter_y_nested_rows(pl_rows: list[Any]) -> list[Any]:
    """Drop inner double-border sub-rows strictly nested vertically inside an outer row."""
    if len(pl_rows) <= 1:
        return pl_rows
    tol = 2.0
    indexed = [(i, float(r.bbox[1]), float(r.bbox[3]), r) for i, r in enumerate(pl_rows)]
    nested: set[int] = set()
    for i, y0, y1, _ in indexed:
        for j, oy0, oy1, _ in indexed:
            if i == j:
                continue
            if y0 >= oy0 - tol and y1 <= oy1 + tol and (oy1 - oy0) > (y1 - y0) + 1.0:
                nested.add(i)
                break
    return [r for i, _, _, r in indexed if i not in nested]


def _extract_table_rows_logical(
    pl_table: Any,
    col_spans: list[tuple[float, float]],
    raw_to_logical: list[int],
    mu_page: Any | None = None,
    page_words_cache: dict[int, list[Any]] | None = None,
    page_idx: int = 0,
) -> list[list[str]]:
    """Extract logical rows for `pl_table` over `col_spans`.

    When `mu_page` (PyMuPDF) is available, assigns page words strictly by `(x_center, y_center)` into
    each non-nested row and logical column (preserving 100% logical Arabic RTL reading order, exact
    multi-line breaks, and zero neighbor-column bleed). Falls back cleanly to collapsed `pdfplumber`
    extraction with Arabic visual-to-logical repair when PyMuPDF is absent.
    """
    pl_rows = getattr(pl_table, "rows", None) or []
    if not col_spans:
        raw_tbl = pl_table.extract() or []
        return [[_fix_visual_rtl_arabic_cell(str(c)) if c is not None else "" for c in row] for row in raw_tbl]

    if mu_page is not None and pl_rows:
        words: list[Any] | None = None
        if page_words_cache is not None and page_idx in page_words_cache:
            words = page_words_cache[page_idx]
        else:
            try:
                words = list(mu_page.get_text("words") or [])
            except Exception:
                words = None
            if page_words_cache is not None and words is not None:
                page_words_cache[page_idx] = words

        if words is not None:
            clean_rows = _filter_y_nested_rows(pl_rows)
            n_cols = len(col_spans)
            out_rows: list[list[str]] = []

            for r_obj in clean_rows:
                ry0, ry1 = float(r_obj.bbox[1]), float(r_obj.bbox[3])
                # Collect words whose vertical center falls inside this row
                row_words = [
                    w for w in words
                    if (ry0 - 1.0) <= ((float(w[1]) + float(w[3])) / 2.0) <= (ry1 + 1.0)
                ]

                # Detect horizontally-merged banner cells covering >=2 logical columns
                merged_cells: list[tuple[list[int], tuple[float, float, float, float]]] = []
                for cb in (getattr(r_obj, "cells", None) or []):
                    if cb is None:
                        continue
                    cx0, cy0, cx1, cy1 = float(cb[0]), float(cb[1]), float(cb[2]), float(cb[3])
                    covered = [
                        ci
                        for ci, (px0, px1) in enumerate(col_spans)
                        if (px1 - px0) > 0 and (min(cx1, px1) - max(cx0, px0)) > 0.5 * (px1 - px0)
                    ]
                    if len(covered) >= 2:
                        merged_cells.append((covered, (cx0, cy0, cx1, cy1)))

                col_buckets: list[list[Any]] = [[] for _ in range(n_cols)]
                table_x0 = col_spans[0][0]
                table_x1 = col_spans[-1][1]

                def _assign_col(wcx_val: float) -> int | None:
                    # Strictly stay inside table outer bounds [table_x0, table_x1] (drops margin ghost bullets),
                    # while assigning any word falling in a tiny interior double-border gap to its nearest column!
                    if not (table_x0 <= wcx_val <= table_x1):
                        return None
                    for ci_k, (px0_k, px1_k) in enumerate(col_spans):
                        if px0_k <= wcx_val <= px1_k:
                            return ci_k
                    return min(
                        range(n_cols),
                        key=lambda ci_k: min(abs(wcx_val - col_spans[ci_k][0]), abs(wcx_val - col_spans[ci_k][1])),
                    )

                if merged_cells:
                    for w in row_words:
                        wcx = (float(w[0]) + float(w[2])) / 2.0
                        wcy = (float(w[1]) + float(w[3])) / 2.0
                        placed = False
                        for covered, (mx0, my0, mx1, my1) in merged_cells:
                            if (mx0 - 1.0) <= wcx <= (mx1 + 1.0) and (my0 - 1.0) <= wcy <= (my1 + 1.0):
                                widest_col = max(covered, key=lambda ci: col_spans[ci][1] - col_spans[ci][0])
                                col_buckets[widest_col].append(w)
                                placed = True
                                break
                        if not placed:
                            ci_hit = _assign_col(wcx)
                            if ci_hit is not None:
                                col_buckets[ci_hit].append(w)
                else:
                    for w in row_words:
                        wcx = (float(w[0]) + float(w[2])) / 2.0
                        ci_hit = _assign_col(wcx)
                        if ci_hit is not None:
                            col_buckets[ci_hit].append(w)

                row_cells: list[str] = []
                for ci in range(n_cols):
                    bw = col_buckets[ci]
                    if not bw:
                        row_cells.append("")
                        continue
                    # Group words by PyMuPDF logical line (block_no, line_no), sorted vertically then by word_no
                    lines_map: dict[tuple[int, int], list[Any]] = {}
                    for w in bw:
                        lines_map.setdefault((int(w[5]), int(w[6])), []).append(w)
                    ordered_lines = sorted(
                        lines_map.values(),
                        key=lambda grp: (min(float(x[1]) for x in grp), int(grp[0][5]), int(grp[0][6])),
                    )
                    txt_lines = [
                        _normalize_arabic_text(" ".join(str(x[4]) for x in sorted(grp, key=lambda x: int(x[7]))))
                        for grp in ordered_lines
                    ]
                    row_cells.append("\n".join(ln for ln in txt_lines if ln.strip()))
                out_rows.append(row_cells)
            return out_rows

    # Fallback: collapse raw pdfplumber cells onto logical columns and repair visual RTL Arabic
    raw_rows = pl_table.extract() or []
    out_fb: list[list[str]] = []
    n_cols = len(col_spans)
    for raw_r in raw_rows:
        buckets: list[list[str]] = [[] for _ in range(n_cols)]
        for ci, val in enumerate(raw_r):
            if val is None or ci >= len(raw_to_logical):
                continue
            s = _fix_visual_rtl_arabic_cell(str(val)).strip()
            if not s:
                continue
            li = raw_to_logical[ci]
            if 0 <= li < n_cols and s not in buckets[li]:
                buckets[li].append(s)
        out_fb.append(["\n".join(b) if b else "" for b in buckets])
    return out_fb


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
    return is_caps_banner(text)


class PDFBOQParseResult(list):
    """Backwards-compatible `list[ParsedBOQRow]` carrying top-level pricing-readiness gate metadata."""

    def __init__(
        self,
        rows: list[ParsedBOQRow],
        *,
        file_name: str = "",
        unverified_qty_rows: list[dict[str, Any]] | None = None,
        multiline_split_rows_count: int = 0,
        continuation_merged_count: int = 0,
        font_encoding_corrupted_pages: list[int] | None = None,
        font_corruption_warning: str = "",
    ) -> None:
        super().__init__(rows)
        self.file_name: str = file_name
        self.unverified_qty_rows: list[dict[str, Any]] = list(unverified_qty_rows or [])
        self.unverified_qty_rows_count: int = len(self.unverified_qty_rows)
        self.pricing_ready: bool = self.unverified_qty_rows_count == 0
        self.multiline_split_rows_count: int = multiline_split_rows_count
        self.continuation_merged_count: int = continuation_merged_count
        self.font_encoding_corrupted_pages: list[int] = list(font_encoding_corrupted_pages or [])
        self.font_corruption_warning: str = font_corruption_warning
        self.priced_items_count: int = sum(
            1
            for r in self
            if (
                r.row_kind in ("MEASURED_ITEM", "RATE_ONLY")
                and r.quantity is not None
                and to_decimal(r.quantity) not in (None, Decimal("0"))
                and (
                    (r.rate is not None and to_decimal(r.rate) not in (None, Decimal("0")))
                    or (r.amount is not None and to_decimal(r.amount) not in (None, Decimal("0")))
                )
            )
            or (
                r.row_kind == "PROVISIONAL_SUM"
                and r.amount is not None
                and to_decimal(r.amount) not in (None, Decimal("0"))
            )
        )
        self.boq_pricing_status: str = "PRICED_BOQ" if self.priced_items_count > 0 else "UNPRICED_TENDER_BOQ"

    @property
    def rows(self) -> list[ParsedBOQRow]:
        return list(self)

    def to_dict(self) -> dict[str, Any]:
        return {
            "file_name": self.file_name,
            "pricing_ready": self.pricing_ready,
            "boq_pricing_status": self.boq_pricing_status,
            "priced_items_count": self.priced_items_count,
            "unverified_qty_rows_count": self.unverified_qty_rows_count,
            "unverified_qty_rows": self.unverified_qty_rows,
            "font_encoding_corrupted_pages": self.font_encoding_corrupted_pages,
            "font_corruption_warning": self.font_corruption_warning,
            "rows_count": len(self),
            "measured_items_count": sum(1 for r in self if r.row_kind == "MEASURED_ITEM"),
            "provisional_sums_count": sum(1 for r in self if r.row_kind == "PROVISIONAL_SUM"),
            "rate_only_count": sum(1 for r in self if r.row_kind == "RATE_ONLY"),
            "multiline_split_rows_count": self.multiline_split_rows_count,
            "continuation_merged_count": self.continuation_merged_count,
            "rows": [asdict(r) for r in self],
        }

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
    font_encoding_corrupted: bool = False
    font_corruption_note: str = ""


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
    font_encoding_corrupted_pages: list[int] | None = None

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def _iter_pdf_pages_fallback(pdf_path: Path) -> tuple[int, list[list[Any]], list[str]]:
    """Fallback PDF text & outline reader using `pypdf` or `pdfplumber` when `pymupdf` is absent."""
    try:
        import pypdf

        reader = pypdf.PdfReader(str(pdf_path))
        texts = [(p.extract_text() or "").strip() for p in reader.pages]
        toc: list[list[Any]] = []
        try:
            for item in getattr(reader, "outline", []) or []:
                if not isinstance(item, list) and hasattr(item, "title"):
                    pno = reader.get_destination_page_number(item) + 1
                    toc.append([1, str(item.title), pno])
        except Exception:
            pass
        return len(texts), toc, texts
    except ImportError:
        pass

    try:
        import pdfplumber

        with pdfplumber.open(str(pdf_path)) as pl:
            texts = [(p.extract_text() or "").strip() for p in pl.pages]
            return len(texts), [], texts
    except ImportError:
        pass

    if shutil.which("pdftotext"):
        proc = subprocess.run(
            ["pdftotext", str(pdf_path), "-"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=60,
        )
        raw_pages = (proc.stdout or "").split("\x0c")
        if raw_pages and not raw_pages[-1].strip():
            raw_pages.pop()
        texts = [p.strip() for p in raw_pages]
        return len(texts), [], texts

    raise RuntimeError(
        "[DEPENDENCY_MISSING] PDF reading requires `pymupdf`, `pypdf`, `pdfplumber`, or `pdftotext`."
    )


def probe_pdf_structure(
    pdf_path: Path,
    min_chars_for_text: int = 45,
    front_pages_limit: int = 4,
    sampled_headers_limit: int = 24,
) -> dict[str, Any]:
    """Pass 1: Pure structural probe of any PDF (Zero linguistic regexes, cascading backend support)."""
    pdf_path = Path(pdf_path)
    fitz = _load_fitz()
    scanned_pages: list[int] = []
    vector_pages: list[int] = []
    hybrid_visual_pages: list[int] = []
    font_encoding_corrupted_pages: list[int] = []
    font_corruption_samples: list[dict[str, Any]] = []
    font_cache: dict[int, dict[str, Any]] = {}
    ruled_page_scores: list[tuple[int, int]] = []
    front_previews: list[dict[str, Any]] = []
    sampled_headers: list[dict[str, Any]] = []

    if fitz is not None:
        doc = fitz.open(str(pdf_path))
        total = len(doc)
        toc = doc.get_toc()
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
                f_diag = _inspect_page_font_corruption(doc, page, txt, font_cache)
                if f_diag["corrupted"]:
                    font_encoding_corrupted_pages.append(pnum)
                    if len(font_corruption_samples) < 5:
                        font_corruption_samples.append({"page": pnum, "reason": f_diag["reason"]})
                try:
                    p_area = max(1.0, float(page.rect.width) * float(page.rect.height))
                    for img_inf in page.get_image_info() or []:
                        bb = img_inf.get("bbox")
                        if bb and len(bb) == 4:
                            i_area = abs(float(bb[2]) - float(bb[0])) * abs(float(bb[3]) - float(bb[1]))
                            if (i_area / p_area) >= 0.20:
                                hybrid_visual_pages.append(pnum)
                                break
                except Exception:
                    pass
                if len(front_previews) < front_pages_limit:
                    front_previews.append({"page": pnum, "preview": txt[:650]})
                if idx % step == 0 and len(sampled_headers) < sampled_headers_limit:
                    lines = [ln.strip() for ln in txt.splitlines() if ln.strip()][:3]
                    sampled_headers.append({"page": pnum, "top_lines": lines})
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
    else:
        total, toc, all_texts = _iter_pdf_pages_fallback(pdf_path)
        step = max(1, total // max(1, sampled_headers_limit))
        for idx, txt in enumerate(all_texts):
            pnum = idx + 1
            if len(txt) < min_chars_for_text:
                scanned_pages.append(pnum)
                continue
            vector_pages.append(pnum)
            if len(front_previews) < front_pages_limit:
                front_previews.append({"page": pnum, "preview": txt[:650]})
            if idx % step == 0 and len(sampled_headers) < sampled_headers_limit:
                lines = [ln.strip() for ln in txt.splitlines() if ln.strip()][:3]
                sampled_headers.append({"page": pnum, "top_lines": lines})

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

            if ruled_page_scores:
                top_ruled = sorted(
                    p for _, p in sorted(ruled_page_scores, key=lambda x: (-x[0], x[1]))[:12]
                )
                for p in top_ruled:
                    if p not in fallback_pages:
                        fallback_pages.append(p)
            if vector_pages and len(fallback_pages) < 16:
                slots = 16 - len(fallback_pages)
                n_vec = len(vector_pages)
                ev_step = max(1, n_vec // max(1, slots))
                sampled_vec = vector_pages[::ev_step][: max(1, slots - 2)]
                tail_vec = vector_pages[-min(4, n_vec) :]
                for p in (*sampled_vec, *tail_vec):
                    if p not in fallback_pages:
                        fallback_pages.append(p)
                    if len(fallback_pages) >= 16:
                        break

            if not cand_pages:
                cand_pages = fallback_pages[:16]
                fallback_pages = []

        def _extract_previews_for_pages(pl_pdf: Any, pages_to_scan: list[int], seen: set[int], mu_doc: Any | None) -> None:
            words_cache: dict[int, list[Any]] = {}
            for pno in pages_to_scan:
                if pno in seen:
                    continue
                seen.add(pno)
                pl_page = pl_pdf.pages[pno - 1]
                pl_tbls = _filter_nested_tables(pl_page.find_tables() or [])
                if pl_tbls:
                    t0 = pl_tbls[0]
                    raw_ncols = len(getattr(t0, "columns", None) or [])
                    col_spans, raw_to_log = _compute_logical_col_spans(t0)
                    mu_p = mu_doc[pno - 1] if mu_doc is not None else None
                    logical_rows = _extract_table_rows_logical(t0, col_spans, raw_to_log, mu_p, words_cache, pno - 1)
                    if logical_rows:
                        has_multiline = any(
                            isinstance(c, str) and len(_split_raw_lines(c)) > 1
                            for row in logical_rows[:10]
                            for c in row[:10]
                        )
                        sample_rows = [
                            [
                                (" / ".join(_split_raw_lines(c))[:60] if c is not None else None)
                                for c in row[:10]
                            ]
                            for row in logical_rows[:4]
                        ]
                        table_previews.append(
                            {
                                "page": pno,
                                "cols_count": len(logical_rows[0]),
                                "raw_cols_count": raw_ncols or len(logical_rows[0]),
                                "has_multiline_cells": has_multiline,
                                "sample_rows": sample_rows,
                            }
                        )
                        if len(table_previews) >= 8:
                            break

        if cand_pages or fallback_pages:
            import pdfplumber

            scanned_preview_pages: set[int] = set()
            mu_preview_doc = fitz.open(str(pdf_path)) if fitz is not None else None
            try:
                with pdfplumber.open(str(pdf_path)) as pl_pdf:
                    if cand_pages:
                        _extract_previews_for_pages(pl_pdf, cand_pages[:16], scanned_preview_pages, mu_preview_doc)
                    if not table_previews and fallback_pages:
                        rem = [p for p in fallback_pages if p not in scanned_preview_pages][:16]
                        _extract_previews_for_pages(pl_pdf, rem, scanned_preview_pages, mu_preview_doc)
            finally:
                if mu_preview_doc is not None:
                    mu_preview_doc.close()
    except Exception:
        pass

    font_warn = (
        f"Detected broken PDF font ToUnicode/Arabic glyph corruption on {len(font_encoding_corrupted_pages)} page(s); "
        "verify Arabic text against 300-DPI Vision/OCR crops rather than trusting corrupted character mappings silently."
        if font_encoding_corrupted_pages
        else ""
    )

    return {
        "pdf_file": pdf_path.name,
        "total_pages": total,
        "vector_pages_count": total - len(scanned_pages),
        "scanned_pages_count": len(scanned_pages),
        "scanned_page_numbers": scanned_pages,
        "hybrid_visual_pages": hybrid_visual_pages,
        "font_encoding_corrupted_count": len(font_encoding_corrupted_pages),
        "font_encoding_corrupted_pages": font_encoding_corrupted_pages,
        "font_corruption_samples": font_corruption_samples,
        "font_corruption_warning": font_warn,
        "toc_bookmarks": toc,
        "front_matter_previews": front_previews,
        "sampled_page_headers": sampled_headers,
        "sampled_tables_preview": table_previews,
    }


def _render_crop_pdftoppm(pdf_path: Path, pnum: int, dpi: int, crop_file: Path) -> bool:
    if not shutil.which("pdftoppm"):
        return False
    prefix = crop_file.with_suffix("")
    try:
        proc = subprocess.run(
            ["pdftoppm", "-png", "-r", str(dpi), "-f", str(pnum), "-l", str(pnum), "-singlefile", str(pdf_path), str(prefix)],
            capture_output=True,
            timeout=30,
        )
        return proc.returncode == 0 and crop_file.exists()
    except Exception:
        return False


def triage_and_extract_pdf(
    pdf_path: Path,
    crops_dir: Path | None = None,
    min_chars_for_text: int = 45,
    dpi: int = 300,
    extract_ruled_tables: bool = False,
    max_scanned_crops: int = 40,
    max_chars_per_page: int | None = None,
    export_corrupted_font_crops: bool = True,
    max_corrupted_font_crops: int = 12,
) -> PDFTriageResult:
    """Stream through massive PDFs; preserve FULL vector text for 100% FTS5 indexing."""
    pdf_path = Path(pdf_path)
    if crops_dir is None:
        crops_dir = pdf_path.parent / "_vision_crops" / pdf_path.stem

    fitz = _load_fitz()
    pages_info: list[PageTriageInfo] = []
    scanned_crops: list[dict[str, Any]] = []
    pure_scanned_crops_count = 0
    corrupted_font_crops_count = 0
    extracted_tables: list[dict[str, Any]] = []
    font_encoding_corrupted_pages: list[int] = []
    font_cache: dict[int, dict[str, Any]] = {}

    plumber_doc = None
    if extract_ruled_tables:
        try:
            import pdfplumber

            plumber_doc = pdfplumber.open(str(pdf_path))
        except ImportError:
            plumber_doc = None

    if fitz is not None:
        doc = fitz.open(str(pdf_path))
        toc = doc.get_toc()
        try:
            for idx in range(len(doc)):
                pnum = idx + 1
                page = doc[idx]
                text = _normalize_arabic_text((page.get_text("text") or "").strip())
                char_count = len(text)
                t_count = 0
                font_corrupt = False
                font_note = ""

                if char_count >= min_chars_for_text:
                    mode = "VECTOR_TEXT"
                    crop_path_str = ""
                    f_diag = _inspect_page_font_corruption(doc, page, text, font_cache)
                    if f_diag["corrupted"]:
                        font_corrupt = True
                        font_note = f_diag["reason"]
                        font_encoding_corrupted_pages.append(pnum)
                        if export_corrupted_font_crops and corrupted_font_crops_count < max_corrupted_font_crops:
                            crops_dir.mkdir(parents=True, exist_ok=True)
                            rect = page.rect
                            max_dim = max(rect.width, rect.height)
                            eff_dpi = min(dpi, max(120, int(3600 * 72 / max(1.0, max_dim))))
                            crop_file = crops_dir / f"page_{pnum:04d}_{eff_dpi}dpi_font_corrupt.png"
                            pix = page.get_pixmap(dpi=eff_dpi, alpha=False)
                            pix.save(str(crop_file))
                            crop_path_str = str(crop_file)
                            corrupted_font_crops_count += 1
                            scanned_crops.append(
                                {
                                    "page": pnum,
                                    "image_path": crop_path_str,
                                    "width_px": pix.width,
                                    "height_px": pix.height,
                                    "dpi": eff_dpi,
                                    "reason": f"FONT_ENCODING_CORRUPTED: {font_note}",
                                }
                            )
                    if plumber_doc is not None and idx < len(plumber_doc.pages):
                        pl_tbls = _filter_nested_tables(plumber_doc.pages[idx].find_tables() or [])
                        t_count = len(pl_tbls)
                        w_cache: dict[int, list[Any]] = {}
                        for t_i, t_obj in enumerate(pl_tbls):
                            c_spans, r_to_l = _compute_logical_col_spans(t_obj)
                            logical = _extract_table_rows_logical(t_obj, c_spans, r_to_l, page, w_cache, idx)
                            cleaned = [[(c or "").strip() for c in row] for row in logical if row and any(c for c in row)]
                            if cleaned:
                                extracted_tables.append(
                                    {
                                        "page": pnum,
                                        "table_index": t_i + 1,
                                        "has_multiline_cells": any(
                                            len(_split_raw_lines(c)) > 1 for row in cleaned for c in row
                                        ),
                                        "rows": cleaned,
                                    }
                                )
                else:
                    mode = "SCANNED_NEEDS_VISION"
                    crop_path_str = ""
                    if pure_scanned_crops_count < max_scanned_crops:
                        crops_dir.mkdir(parents=True, exist_ok=True)
                        rect = page.rect
                        max_dim = max(rect.width, rect.height)
                        eff_dpi = min(dpi, max(120, int(3600 * 72 / max(1.0, max_dim))))
                        crop_file = crops_dir / f"page_{pnum:04d}_{eff_dpi}dpi.png"
                        pix = page.get_pixmap(dpi=eff_dpi, alpha=False)
                        pix.save(str(crop_file))
                        crop_path_str = str(crop_file)
                        pure_scanned_crops_count += 1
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
                        extracted_text=text[:max_chars_per_page] if max_chars_per_page else text,
                        tables_count=t_count,
                        font_encoding_corrupted=font_corrupt,
                        font_corruption_note=font_note,
                    )
                )
        finally:
            if plumber_doc is not None:
                plumber_doc.close()
            doc.close()
    else:
        try:
            _, toc, all_texts = _iter_pdf_pages_fallback(pdf_path)
            for idx, text in enumerate(all_texts):
                pnum = idx + 1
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
                                        "rows": cleaned,
                                    }
                                )
                else:
                    mode = "SCANNED_NEEDS_VISION"
                    crop_path_str = ""
                    if len(scanned_crops) < max_scanned_crops:
                        crops_dir.mkdir(parents=True, exist_ok=True)
                        crop_file = crops_dir / f"page_{pnum:04d}_{dpi}dpi.png"
                        if _render_crop_pdftoppm(pdf_path, pnum, dpi, crop_file):
                            crop_path_str = str(crop_file)
                            scanned_crops.append(
                                {"page": pnum, "image_path": crop_path_str, "dpi": dpi}
                            )
                pages_info.append(
                    PageTriageInfo(
                        page_number=pnum,
                        char_count=char_count,
                        mode=mode,
                        crop_image_path=crop_path_str,
                        extracted_text=text[:max_chars_per_page] if max_chars_per_page else text,
                        tables_count=t_count,
                    )
                )
        finally:
            if plumber_doc is not None:
                plumber_doc.close()

    return PDFTriageResult(
        file_name=pdf_path.name,
        total_pages=len(pages_info),
        vector_pages_count=sum(1 for p in pages_info if p.mode == "VECTOR_TEXT"),
        scanned_pages_count=sum(1 for p in pages_info if p.mode == "SCANNED_NEEDS_VISION"),
        scanned_crops_for_llm_vision=scanned_crops,
        toc_bookmarks=toc,
        pages=pages_info,
        extracted_tables=extracted_tables,
        font_encoding_corrupted_pages=font_encoding_corrupted_pages,
    )


def verify_vision_quote_math(
    items: list[dict[str, Any]],
    printed_subtotal: Any = None,
    printed_vat: Any = None,
    printed_grand_total: Any = None,
    tolerance: str = "0.05",
    *,
    currency: str | None = None,
    currency_decimals: int | str | None = None,
    stated_subtotal: Any = None,
    stated_vat: Any = None,
    stated_grand_total: Any = None,
    stated_total: Any = None,
) -> dict[str, Any]:
    """Deterministic fail-closed Decimal math verification for Vision-transcribed quotes."""
    try:
        tol = Decimal(str(tolerance))
    except InvalidOperation as exc:
        raise ValueError(f"Invalid tolerance value: {tolerance!r}") from exc
    if tol < Decimal("0"):
        raise ValueError(f"Tolerance must be non-negative: {tolerance!r}")

    dp = resolve_currency_decimals(currency, currency_decimals)

    eff_sub_raw = printed_subtotal if printed_subtotal is not None else stated_subtotal
    eff_vat_raw = printed_vat if printed_vat is not None else stated_vat
    eff_grand_raw = (
        printed_grand_total
        if printed_grand_total is not None
        else (stated_grand_total if stated_grand_total is not None else stated_total)
    )

    items_list = list(items) if items else []
    computed_sum = quantize_dec(Decimal("0"), dp)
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

        qty = _to_single_line_decimal(raw_qty)
        rate = _to_single_line_decimal(raw_rate)
        amt = _to_single_line_decimal(raw_amt)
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
                computed_sum += quantize_dec(amt, dp)
            elif qty is not None and rate is not None:
                computed_sum += quantize_dec(qty * rate, dp)
            continue

        expected = quantize_dec(qty * rate, dp)
        actual = quantize_dec(amt, dp)
        if abs(expected - actual) > tol:
            line_errors.append(
                {
                    "row_index": idx,
                    "item": label,
                    "quantity_read": str(qty),
                    "rate_read": str(rate),
                    "expected_amount": str(expected),
                    "printed_amount_read": str(actual),
                    "delta": str(actual - expected),
                }
            )
        else:
            verified_lines_count += 1
        computed_sum += actual

    summary_errors: list[str] = []
    sub_dec: Decimal | None = None
    vat_dec: Decimal | None = None
    grand_dec: Decimal | None = None

    if eff_sub_raw is not None:
        sub_dec = _to_single_line_decimal(eff_sub_raw)
        if sub_dec is None:
            summary_errors.append(f"Provided printed subtotal ({eff_sub_raw!r}) is unparseable.")
    if eff_vat_raw is not None:
        vat_dec = _to_single_line_decimal(eff_vat_raw)
        if vat_dec is None:
            summary_errors.append(f"Provided printed VAT ({eff_vat_raw!r}) is unparseable.")
    if eff_grand_raw is not None:
        grand_dec = _to_single_line_decimal(eff_grand_raw)
        if grand_dec is None:
            summary_errors.append(f"Provided printed grand total ({eff_grand_raw!r}) is unparseable.")

    if sub_dec is not None:
        sub_q = quantize_dec(sub_dec, dp)
        if abs(computed_sum - sub_q) > tol:
            summary_errors.append(
                f"Sum of transcribed lines ({computed_sum}) != printed subtotal ({sub_dec})."
            )

    if grand_dec is not None:
        grand_q = quantize_dec(grand_dec, dp)
        if sub_dec is not None and vat_dec is not None:
            expected_grand = quantize_dec(sub_dec + vat_dec, dp)
            if abs(expected_grand - grand_q) > tol:
                summary_errors.append(
                    f"Printed subtotal ({sub_dec}) + VAT ({vat_dec}) != printed grand total ({grand_dec})."
                )
        elif sub_dec is not None and vat_dec is None:
            sub_q = quantize_dec(sub_dec, dp)
            if abs(sub_q - grand_q) > tol:
                summary_errors.append(
                    f"Printed subtotal ({sub_dec}) != printed grand total ({grand_dec}) with no VAT provided."
                )
            elif abs(computed_sum - grand_q) > tol:
                summary_errors.append(
                    f"Sum of transcribed lines ({computed_sum}) != printed grand total ({grand_dec})."
                )
        elif sub_dec is None and vat_dec is not None:
            expected_grand = quantize_dec(computed_sum + vat_dec, dp)
            if abs(expected_grand - grand_q) > tol:
                summary_errors.append(
                    f"Sum of transcribed lines ({computed_sum}) + VAT ({vat_dec}) != printed grand total ({grand_dec})."
                )
        else:
            if abs(computed_sum - grand_q) > tol:
                summary_errors.append(
                    f"Sum of transcribed lines ({computed_sum}) != printed total ({grand_dec})."
                )

    if line_errors or summary_errors:
        status = "verification_failed"
    elif not items_list or unverifiable_lines:
        status = "unverifiable"
    else:
        status = "ok"

    return {
        "status": status,
        "verified": status == "ok",
        "currency_decimals": dp,
        "items_count": len(items_list),
        "verified_lines_count": verified_lines_count,
        "computed_lines_sum": str(computed_sum),
        "line_math_mismatches": line_errors,
        "unverifiable_lines": unverifiable_lines,
        "summary_mismatches": summary_errors,
    }


def _detect_table_spacer_cols(tbl: list[list[Any]], expected_cols: int) -> set[int]:
    """Identify column indices that are completely empty/None across ALL rows of `tbl`.

    Prevents per-row spacer stripping from dropping a legitimate blank `code` cell on sub-items
    and left-shifting `description`, `unit`, and `quantity` into the wrong columns!
    """
    if not tbl or expected_cols <= 0:
        return set()
    max_len = max(len(r) for r in tbl)
    if max_len <= expected_cols:
        return set()
    drops_needed = max_len - expected_cols
    empty_all_rows: list[int] = []
    for c_idx in range(max_len):
        if all((c_idx >= len(r) or r[c_idx] is None or not str(r[c_idx]).strip()) for r in tbl):
            empty_all_rows.append(c_idx)
    # Prefer trailing/interior table-wide spacer columns so leading columns stay stable
    chosen = list(reversed(empty_all_rows))[:drops_needed]
    return set(chosen)


def _matches_pdf_subtotal_banner(cells_text_low: str, subtotal_phrases: list[str], has_amount: bool) -> bool:
    for sp in subtotal_phrases:
        if not sp:
            continue
        if cells_text_low.startswith(sp) or cells_text_low.endswith(sp):
            return True
        if has_amount and len(cells_text_low) <= 100 and re.search(rf"(?:^|[\s\-:/(]){re.escape(sp)}(?:$|[\s\-:/)])", cells_text_low):
            return True
    return False


def parse_pdf_boq_with_schema(
    pdf_path: Path,
    pdf_schema: dict[str, Any],
    *,
    return_report: bool = False,
) -> PDFBOQParseResult | dict[str, Any]:
    """Pass 2: Zero-Hardcode Schema-Bound PDF Schedule of Quantities / BOQ Table Extractor."""
    try:
        import pdfplumber as _pdfplumber  # type: ignore[import-not-found]
    except ImportError:
        _pdfplumber = None

    pdf_path = Path(pdf_path)
    sections = pdf_schema.get("sections") or []
    cols = pdf_schema.get("columns") or {}
    code_i = cols.get("code_idx")
    ref_i = cols.get("ref_idx")
    desc_i = int(cols.get("description_idx", 2))
    unit_i = cols.get("unit_idx")
    qty_i = cols.get("qty_idx")
    rate_i = cols.get("rate_idx")
    amt_i = cols.get("amount_idx")

    sem = pdf_schema.get("row_semantics") or {}
    expected_cols = int(pdf_schema.get("expected_cols") or 0)
    compact_spacers = bool(pdf_schema.get("compact_null_spacers", True))
    merge_continuations = bool(pdf_schema.get("merge_continuation_rows", True))
    amt_dp = resolve_currency_decimals(
        pdf_schema.get("currency") or sem.get("currency"),
        pdf_schema.get("currency_decimals") if "currency_decimals" in pdf_schema else sem.get("currency_decimals"),
    )
    ext_tol = max(Decimal("0.05"), (Decimal(10) ** (-amt_dp)) * Decimal("5")) if amt_dp > 0 else Decimal("1")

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
    dec_comma_mode = str(
        pdf_schema.get("decimal_comma_mode") or sem.get("decimal_comma_mode") or "auto"
    ).lower()
    eff_null_tokens = null_tokens | ro_tokens

    rows_out: list[ParsedBOQRow] = []
    unverified_qty_rows: list[dict[str, Any]] = []
    font_encoding_corrupted_pages: list[int] = []
    font_cache: dict[int, dict[str, Any]] = {}
    multiline_split_rows_count = 0
    continuation_merged_count = 0

    def _clean_cell(val: Any) -> str:
        if val is None:
            return ""
        return " ".join(_LINE_BREAK_RE.sub(" ", _normalize_arabic_text(str(val))).split())

    def _is_child_code(child_code: str, parent_code: str) -> bool:
        c = _normalize_item_code(child_code)
        p = _normalize_item_code(parent_code).rstrip(".")
        if not c:
            return True
        if not p:
            return False
        c_stem = c.rstrip(".")
        if c_stem == p:
            return True
        # Alphabetic or parenthesized sub-item markers under a numeric parent (e.g. '1' -> 'a', '(a)', 'أ', 'ب')
        if p[0].isdigit() and re.fullmatch(r"\(?[a-zA-Zأ-ي]\)?\.?", c_stem):
            return True
        # Trailing '.0' parent stem (e.g. '1.0' -> '1.1', '2.0' -> '2.3')
        p_base = p[:-2] if p.endswith(".0") else p
        if c_stem.startswith(p_base) and len(c_stem) > len(p_base):
            nxt = c_stem[len(p_base)]
            return nxt in (".", "-", "/", " ") or nxt.isalpha()
        return False

    def _is_valid_numeric_or_allowed_token(token: str) -> bool:
        t_low = token.strip().lower()
        if not t_low or t_low in eff_null_tokens:
            return True
        return to_decimal(token, null_tokens=eff_null_tokens, decimal_comma_mode=dec_comma_mode) is not None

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
        force_emit_missing_qty: bool = False,
    ) -> ParsedBOQRow | None:
        item_code = _normalize_item_code(item_code)
        desc_v = _normalize_arabic_text(desc_v)
        unit_v = _normalize_arabic_text(unit_v)
        qty_low = qty_raw.strip().lower()
        rate_low = rate_raw.strip().lower()

        is_explicit_ro = (not force_multiline_qty_unverified) and (
            (bool(qty_low) and qty_low in ro_tokens)
            or (bool(rate_low) and rate_low in ro_tokens and (not qty_raw.strip() or qty_low in null_tokens or qty_low in ro_tokens))
        )
        is_null_qty = (not force_multiline_qty_unverified) and (
            (not qty_raw.strip()) or (qty_low in null_tokens)
        )

        if force_multiline_qty_unverified or is_explicit_ro or is_null_qty:
            qty_dec: Decimal | None = None
        else:
            qty_dec = to_decimal(qty_raw, null_tokens=eff_null_tokens, decimal_comma_mode=dec_comma_mode)

        is_unreadable_qty = (
            (not force_multiline_qty_unverified)
            and (not is_explicit_ro)
            and (not is_null_qty)
            and (qty_dec is None)
        )

        rate_dec = (
            None
            if force_rate_none
            else to_decimal(rate_raw, null_tokens=eff_null_tokens, decimal_comma_mode=dec_comma_mode)
        )
        amt_dec = (
            None
            if force_amt_none
            else to_decimal(amt_raw, null_tokens=eff_null_tokens, decimal_comma_mode=dec_comma_mode)
        )

        if (
            not force_emit_missing_qty
            and qty_dec is None
            and not force_multiline_qty_unverified
            and not is_unreadable_qty
            and not is_explicit_ro
            and not unit_v
            and rate_dec is None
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

        desc_low = desc_v.lower()
        is_ps_row = any(p in desc_low for p in prov_phrases)

        # Flag stray rate or amount when quantity is absent on a non-PS, non-explicit-Rate-Only row
        if (
            qty_dec is None
            and not is_ps_row
            and not is_explicit_ro
            and (rate_dec is not None or amt_dec is not None)
        ):
            if "RATE_OR_AMOUNT_WITHOUT_QTY" not in row_anomalies:
                row_anomalies.append("RATE_OR_AMOUNT_WITHOUT_QTY")
            if amt_dec is not None and rate_dec is None and "SUSPECT_SHIFTED_AMOUNT_NO_QTY" not in row_anomalies:
                row_anomalies.append("SUSPECT_SHIFTED_AMOUNT_NO_QTY")

        # Priced PDF BOQ Extension Math Audit (Qty * Rate == Amount)
        if qty_dec is not None and qty_dec != Decimal("0") and rate_dec is not None and rate_dec != Decimal("0") and amt_dec is not None:
            exp_amt = quantize_dec(qty_dec * rate_dec, amt_dp)
            act_amt = quantize_dec(amt_dec, amt_dp)
            if abs(exp_amt - act_amt) > ext_tol:
                row_anomalies.append(f"MATH_MISMATCH:{exp_amt}!={act_amt}")

        if is_ps_row:
            kind = "PROVISIONAL_SUM"
        elif force_multiline_qty_unverified or is_unreadable_qty:
            kind = "MEASURED_ITEM"
        elif force_emit_missing_qty or is_explicit_ro or (is_null_qty and unit_v):
            kind = "RATE_ONLY"
        elif is_null_qty and (rate_dec is not None or amt_dec is not None):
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
        unique_row_num = (
            pno * 100000 + r_counter * 100 + (sub_index or 0)
            if sub_index is not None
            else pno * 1000 + r_counter
        )

        row_obj = ParsedBOQRow(
            master_boq_id=boq_id,
            sheet_name=zone,
            row_number=unique_row_num,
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

    def _run_sections_over_pages(
        total_p: int,
        get_page_tables: Any,
        *,
        prepare_section: Any | None = None,
    ) -> None:
        nonlocal multiline_split_rows_count
        for sec in sections:
            zone = str(sec.get("zone_name") or sec.get("zone") or pdf_path.stem).strip()
            p_start = max(1, int(sec.get("start_page", 1)))
            p_end = min(total_p, int(sec.get("end_page", total_p)))
            cur_disc = str(sec.get("default_discipline") or "General").strip()
            disc_rules = sec.get("discipline_rules") or []
            cur_heading = zone
            active_parent_code = ""
            active_parent_desc = ""
            pending_parent: dict[str, Any] | None = None
            last_item_row: ParsedBOQRow | None = None

            sec_code_i = code_i
            sec_ref_i = ref_i
            sec_desc_i = desc_i
            sec_unit_i = unit_i
            sec_qty_i = qty_i
            sec_rate_i = rate_i
            sec_amt_i = amt_i
            sec_expected_cols = expected_cols

            if prepare_section is not None:
                remapped = prepare_section(p_start, p_end)
                if isinstance(remapped, dict):
                    sec_code_i = remapped.get("code_idx", sec_code_i)
                    sec_ref_i = remapped.get("ref_idx", sec_ref_i)
                    sec_desc_i = int(remapped.get("description_idx", sec_desc_i))
                    sec_unit_i = remapped.get("unit_idx", sec_unit_i)
                    sec_qty_i = remapped.get("qty_idx", sec_qty_i)
                    sec_rate_i = remapped.get("rate_idx", sec_rate_i)
                    sec_amt_i = remapped.get("amount_idx", sec_amt_i)
                    sec_expected_cols = int(remapped.get("expected_cols", sec_expected_cols))

            def _flush_pending_parent() -> None:
                nonlocal pending_parent, last_item_row, cur_heading, cur_disc
                if pending_parent is None:
                    return
                pp = pending_parent
                pending_parent = None
                if pp.get("used"):
                    return
                p_desc = str(pp.get("desc") or "").strip()
                p_low = p_desc.lower()
                if subtotal_phrases and _matches_pdf_subtotal_banner(p_low, subtotal_phrases, has_amount=False):
                    return
                matches_disc = any(
                    str(dr.get("heading_contains") or "").strip().lower() in p_low
                    for dr in disc_rules
                    if str(dr.get("heading_contains") or "").strip()
                )
                is_coded_heading = (
                    _is_caps_banner(p_desc)
                    or matches_disc
                    or bool(re.match(r"^(?:[IVXLCDM]+|[\u0621-\u065F]{2,10})\s*[:\-–—]", p_desc))
                )
                if is_coded_heading:
                    cur_heading = p_desc
                    for dr in disc_rules:
                        pat = str(dr.get("heading_contains") or "").strip().lower()
                        if pat and pat in p_low:
                            cur_disc = str(dr.get("discipline") or cur_disc).strip()
                    rows_out.append(
                        ParsedBOQRow(
                            master_boq_id=f"PDFBOQ:{pdf_path.stem}:P{int(pp['pno'])}:R{int(pp['r_counter'])}",
                            sheet_name=zone,
                            row_number=int(pp["pno"]) * 1000 + int(pp["r_counter"]),
                            row_kind="HEADING",
                            item_code=str(pp["code"]),
                            raw_description=p_desc,
                            full_inherited_description=p_desc,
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
                    return
                emitted_pp = _emit_single_item(
                    pno=int(pp["pno"]),
                    r_counter=int(pp["r_counter"]),
                    sub_index=None,
                    zone=zone,
                    cur_heading=str(pp["heading"]),
                    cur_disc=str(pp["disc"]),
                    item_code=str(pp["code"]),
                    inherited_parent_code="",
                    parent_desc="",
                    desc_v=p_desc,
                    unit_v="",
                    ref_v=str(pp.get("ref") or ""),
                    qty_raw="",
                    rate_raw="",
                    amt_raw="",
                    extra_anomalies=["MISSING_UNIT_AND_QTY_IN_PDF"],
                    force_emit_missing_qty=True,
                )
                if emitted_pp is not None:
                    last_item_row = emitted_pp

            mapped_indices = {
                idx
                for idx in (sec_code_i, sec_ref_i, sec_desc_i, sec_unit_i, sec_qty_i, sec_rate_i, sec_amt_i)
                if idx is not None
            }

            for pno in range(p_start, p_end + 1):
                tables = get_page_tables(pno - 1) or []
                r_counter = 0
                for tbl in tables:
                    spacer_cols = (
                        _detect_table_spacer_cols(tbl, sec_expected_cols)
                        if (compact_spacers and sec_expected_cols > 0)
                        else set()
                    )
                    for raw_r in tbl:
                        r_counter += 1
                        r = list(raw_r)
                        if spacer_cols and len(r) > sec_expected_cols:
                            r = [cell for c_idx, cell in enumerate(r) if c_idx not in spacer_cols]

                        def _raw(idx: int | None) -> Any:
                            if idx is None or idx < 0 or idx >= len(r):
                                return None
                            return r[idx]

                        def _lines(idx: int | None) -> list[str]:
                            return _split_raw_lines(_raw(idx))

                        skip_probe_idx = sec_code_i if sec_code_i is not None else 0
                        if (
                            _clean_cell(_raw(skip_probe_idx)).lower() in skip_col0
                            or _clean_cell(_raw(0)).lower() in skip_col0
                            or (sec_desc_i is not None and _clean_cell(_raw(sec_desc_i)).lower() in skip_col0)
                        ):
                            continue

                        eff_code_idx = sec_code_i if sec_code_i is not None else (0 if sec_desc_i != 0 else None)
                        code_lines = _lines(eff_code_idx)
                        c0 = _normalize_item_code(" ".join(code_lines))

                        non_empty_indices = [i for i, x in enumerate(r) if _clean_cell(x)]
                        if not non_empty_indices:
                            continue

                        desc_lines = _lines(sec_desc_i)
                        unit_lines = _lines(sec_unit_i)
                        qty_lines = _lines(sec_qty_i)
                        rate_lines = _lines(sec_rate_i)
                        amt_lines = _lines(sec_amt_i)
                        ref_lines = _lines(sec_ref_i)

                        desc_v = " ".join(desc_lines)
                        unit_v = " ".join(unit_lines)
                        ref_v = " ".join(ref_lines)

                        # Safe subtotal banner filter (also handles auto-numbered Grand Total rows with blank unit/qty/rate)
                        if subtotal_phrases and not qty_lines and not rate_lines and not unit_lines:
                            all_cells_low = " ".join(_clean_cell(r[i]).lower() for i in non_empty_indices)
                            if _matches_pdf_subtotal_banner(all_cells_low, subtotal_phrases, has_amount=bool(amt_lines)):
                                _flush_pending_parent()
                                last_item_row = None
                                continue

                        if len(non_empty_indices) == 1:
                            only_idx = non_empty_indices[0]
                            only_txt = _clean_cell(r[only_idx])
                            h_low = only_txt.lower()
                            if subtotal_phrases and _matches_pdf_subtotal_banner(h_low, subtotal_phrases, has_amount=False):
                                _flush_pending_parent()
                                last_item_row = None
                                continue
                            matches_disc_rule = any(
                                str(dr.get("heading_contains") or "").strip().lower() in h_low
                                for dr in disc_rules
                                if str(dr.get("heading_contains") or "").strip()
                            )
                            # Unicameral section-heading structural cues (e.g. "أولاً:", "ثانياً -", "1.0 - ...")
                            looks_like_section_title = bool(
                                re.match(r"^(?:[IVXLCDM]+|\d+(?:\.\d+)?|[\u0621-\u065F]{2,10})\s*[:\-–—]", only_txt)
                            )
                            is_continuation_candidate = (
                                merge_continuations
                                and only_idx == sec_desc_i
                                and not matches_disc_rule
                                and not _is_caps_banner(only_txt)
                                and not looks_like_section_title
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
                                    if pending_parent is not None:
                                        pending_parent["desc"] = active_parent_desc
                                continue

                            _flush_pending_parent()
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

                        # Bug 1 Fix: NEVER silently drop a row with code/unit/qty/rate/amt when description sits
                        # in an adjacent merged/unmapped cell or is genuinely blank!
                        recovered_desc_anoms: list[str] = []
                        if not desc_v:
                            cand_neighbor_indices = [
                                ci
                                for ci in (sec_desc_i - 1, sec_desc_i + 1, *range(len(r)))
                                if 0 <= ci < len(r) and ci not in mapped_indices
                            ]
                            seen_nb: set[int] = set()
                            for n_idx in cand_neighbor_indices:
                                if n_idx in seen_nb:
                                    continue
                                seen_nb.add(n_idx)
                                nb_lines = _lines(n_idx)
                                nb_txt = " ".join(nb_lines).strip()
                                if nb_txt and to_decimal(nb_txt, null_tokens=eff_null_tokens, decimal_comma_mode=dec_comma_mode) is None:
                                    desc_lines = nb_lines
                                    desc_v = nb_txt
                                    break
                        if not desc_v:
                            has_item_signal = bool(c0 or unit_lines or qty_lines or rate_lines or amt_lines)
                            if not has_item_signal:
                                continue
                            can_inherit_parent_desc = bool(active_parent_desc) and (not c0 or _is_child_code(c0, active_parent_code))
                            desc_v = active_parent_desc if can_inherit_parent_desc else f"[MISSING_DESCRIPTION_IN_PDF_ROW item={c0 or r_counter}]"
                            desc_lines = [desc_v]
                            recovered_desc_anoms.append("MISSING_PDF_DESCRIPTION")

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
                                if pending_parent is not None:
                                    pending_parent["desc"] = active_parent_desc
                            continue

                        if (
                            c0
                            and not unit_lines
                            and not qty_lines
                            and not rate_lines
                            and not amt_lines
                        ):
                            _flush_pending_parent()
                            active_parent_code = c0
                            active_parent_desc = desc_v
                            pending_parent = {
                                "code": c0,
                                "desc": desc_v,
                                "ref": ref_v,
                                "pno": pno,
                                "r_counter": r_counter,
                                "heading": cur_heading,
                                "disc": cur_disc,
                                "used": False,
                            }
                            last_item_row = None
                            continue

                        # If a pending parent exists and this row starts an independent item code (not a child),
                        # flush the pending parent so items with omitted unit/qty (e.g. Lot 1 item 197) are NEVER lost!
                        if pending_parent is not None:
                            if _is_child_code(c0, str(pending_parent["code"])):
                                pending_parent["used"] = True
                            else:
                                _flush_pending_parent()
                                active_parent_code = ""
                                active_parent_desc = ""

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
                                    parent_code_for_row = _normalize_item_code(code_lines[0])
                                    active_parent_code = parent_code_for_row
                                    active_parent_desc = lead_desc
                                elif len(code_lines) == n_sub:
                                    parent_code_for_row = ""
                                    active_parent_code = _normalize_item_code(code_lines[-1])
                                    active_parent_desc = lead_desc
                                else:
                                    parent_code_for_row = active_parent_code

                                for k in range(n_sub):
                                    sub_code = (
                                        _normalize_item_code(code_lines[k])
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
                                        extra_anomalies=recovered_desc_anoms,
                                    )
                                    if emitted is not None:
                                        last_item_row = emitted
                                        multiline_split_rows_count += 1
                                continue

                            if c0:
                                eff_code = c0
                                inherited_code = ""
                                active_parent_code = c0
                                active_parent_desc = ""
                            else:
                                eff_code = active_parent_code
                                inherited_code = active_parent_code

                            extra_anoms: list[str] = list(recovered_desc_anoms)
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

                        if c0:
                            eff_code = c0
                            inherited_code = ""
                            active_parent_code = c0
                            active_parent_desc = ""
                        else:
                            eff_code = active_parent_code
                            inherited_code = active_parent_code

                        has_only_null_qty = bool(qty_lines) and all(q.strip().lower() in null_tokens for q in qty_lines)
                        extra_null_qty_anoms = list(recovered_desc_anoms)
                        force_emit_null_qty = False
                        if c0 and not unit_lines and has_only_null_qty and not rate_lines and not amt_lines:
                            force_emit_null_qty = True
                            if "MISSING_UNIT_AND_QTY_IN_PDF" not in extra_null_qty_anoms:
                                extra_null_qty_anoms.append("MISSING_UNIT_AND_QTY_IN_PDF")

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
                            extra_anomalies=extra_null_qty_anoms,
                            force_emit_missing_qty=force_emit_null_qty,
                        )
                        if emitted is not None:
                            last_item_row = emitted

            _flush_pending_parent()

    fitz_mod = _load_fitz()
    mu_doc = fitz_mod.open(str(pdf_path)) if fitz_mod is not None else None
    try:
        if _pdfplumber is not None:
            with _pdfplumber.open(str(pdf_path)) as pdf:
                page_words_cache: dict[int, list[Any]] = {}
                sec_state: dict[str, Any] = {"canon_grid": [], "page_tables": {}}

                def _prepare_section_plumber(p_start: int, p_end: int) -> dict[str, Any]:
                    grids: list[list[tuple[float, float]]] = []
                    page_tables: dict[int, list[tuple[Any, list[tuple[float, float]], list[int]]]] = {}
                    raw_maps_by_width: dict[int, list[int]] = {}
                    all_schema_indices = [
                        i for i in (code_i, ref_i, desc_i, unit_i, qty_i, rate_i, amt_i) if i is not None
                    ]
                    max_schema_i = max(all_schema_indices) if all_schema_indices else 0

                    for pno in range(p_start, p_end + 1):
                        idx = pno - 1
                        if mu_doc is not None and idx < len(mu_doc):
                            mu_p = mu_doc[idx]
                            p_txt = (mu_p.get_text("text") or "").strip()
                            f_diag = _inspect_page_font_corruption(mu_doc, mu_p, p_txt, font_cache)
                            if f_diag["corrupted"] and pno not in font_encoding_corrupted_pages:
                                font_encoding_corrupted_pages.append(pno)
                        top_tbls = _filter_nested_tables(pdf.pages[idx].find_tables() or [])
                        entries: list[tuple[Any, list[tuple[float, float]], list[int]]] = []
                        for t in top_tbls:
                            sp, r2l = _compute_logical_col_spans(t)
                            entries.append((t, sp, r2l))
                            if sp:
                                grids.append(sp)
                                raw_w = len(r2l)
                                if raw_w not in raw_maps_by_width:
                                    raw_maps_by_width[raw_w] = r2l
                        page_tables[idx] = entries

                    canon_grid: list[tuple[float, float]] = []
                    if grids:
                        modal_n = Counter(len(g) for g in grids).most_common(1)[0][0]
                        modal_grids = [g for g in grids if len(g) == modal_n]
                        canon_grid = [
                            (
                                sorted(g[ci][0] for g in modal_grids)[len(modal_grids) // 2],
                                sorted(g[ci][1] for g in modal_grids)[len(modal_grids) // 2],
                            )
                            for ci in range(modal_n)
                        ]

                    sec_state["canon_grid"] = canon_grid
                    sec_state["page_tables"] = page_tables

                    # Backward-compatible legacy schema projection:
                    # If caller passed raw double-border indices (e.g. code=7, desc=5 on expected_cols=8,
                    # OR an unpriced schema with expected_cols=8 while collapsed columns=6), project cleanly!
                    remapped: dict[str, Any] = {}
                    needs_projection = bool(
                        canon_grid
                        and (
                            max_schema_i >= len(canon_grid)
                            or (expected_cols > len(canon_grid) and expected_cols in raw_maps_by_width)
                        )
                    )
                    if needs_projection:
                        ref_r2l = raw_maps_by_width.get(expected_cols)
                        if ref_r2l is None:
                            for rw, r2l in sorted(raw_maps_by_width.items()):
                                if rw > max_schema_i and (max(r2l) + 1) == len(canon_grid):
                                    ref_r2l = r2l
                                    break
                        if ref_r2l is not None and max_schema_i < len(ref_r2l):
                            def _proj(idx_v: int | None) -> int | None:
                                if idx_v is None:
                                    return None
                                return ref_r2l[idx_v] if 0 <= idx_v < len(ref_r2l) else idx_v

                            remapped = {
                                "code_idx": _proj(code_i),
                                "ref_idx": _proj(ref_i),
                                "description_idx": _proj(desc_i),
                                "unit_idx": _proj(unit_i),
                                "qty_idx": _proj(qty_i),
                                "rate_idx": _proj(rate_i),
                                "amount_idx": _proj(amt_i),
                                "expected_cols": len(canon_grid),
                            }
                    elif canon_grid and expected_cols > len(canon_grid):
                        remapped = {"expected_cols": len(canon_grid)}
                    return remapped

                def _get_page_tables_plumber(idx: int) -> list[list[list[str]]]:
                    entries = sec_state["page_tables"].get(idx)
                    if entries is None:
                        top_tbls = _filter_nested_tables(pdf.pages[idx].find_tables() or [])
                        entries = [(t, *_compute_logical_col_spans(t)) for t in top_tbls]
                    canon_grid = sec_state["canon_grid"]
                    mu_p = mu_doc[idx] if (mu_doc is not None and idx < len(mu_doc)) else None
                    extracted: list[list[list[str]]] = []
                    for t_obj, sp, r2l in entries:
                        eff_sp = sp
                        eff_r2l = r2l
                        if (
                            canon_grid
                            and abs(float(t_obj.bbox[0]) - canon_grid[0][0]) <= 15.0
                            and abs(float(t_obj.bbox[2]) - canon_grid[-1][1]) <= 15.0
                        ):
                            eff_sp = canon_grid
                            # Remap raw columns to canon_grid so PyMuPDF-absent fallback never IndexErrors
                            raw_cols = getattr(t_obj, "columns", None) or []
                            if raw_cols:
                                eff_r2l = [
                                    min(
                                        range(len(canon_grid)),
                                        key=lambda ci_k: abs(
                                            ((canon_grid[ci_k][0] + canon_grid[ci_k][1]) / 2.0)
                                            - ((float(rc.bbox[0]) + float(rc.bbox[2])) / 2.0)
                                        ),
                                    )
                                    for rc in raw_cols
                                ]
                        rows_tbl = _extract_table_rows_logical(t_obj, eff_sp, eff_r2l, mu_p, page_words_cache, idx)
                        if rows_tbl:
                            extracted.append(rows_tbl)
                    return extracted

                _run_sections_over_pages(
                    len(pdf.pages),
                    _get_page_tables_plumber,
                    prepare_section=_prepare_section_plumber,
                )
        else:
            if mu_doc is None:
                raise RuntimeError(
                    "[DEPENDENCY_MISSING] PDF BOQ table extraction requires `pdfplumber` or `pymupdf`."
                )
            if _is_pymupdf_v2(fitz_mod):
                raise RuntimeError(
                    "[INCOMPATIBLE_PYMUPDF_2X] Refusing to invoke PyMuPDF 2.x `find_tables()` because it can segfault "
                    'on complex RTL PDFs. Install `pdfplumber` and pinned `pymupdf>=1.24.0,<2.0.0`.'
                )
            import contextlib
            import io

            def _fitz_tables(idx: int) -> list[list[list[Any]]]:
                mu_p = mu_doc[idx]
                p_txt = (mu_p.get_text("text") or "").strip()
                f_diag = _inspect_page_font_corruption(mu_doc, mu_p, p_txt, font_cache)
                if f_diag["corrupted"] and (idx + 1) not in font_encoding_corrupted_pages:
                    font_encoding_corrupted_pages.append(idx + 1)
                ft = getattr(mu_p, "find_tables", None)
                if ft is None:
                    return []
                with contextlib.redirect_stdout(io.StringIO()):
                    found = ft()
                out_t: list[list[list[Any]]] = []
                for t in getattr(found, "tables", []):
                    raw_t = t.extract() or []
                    out_t.append(
                        [
                            [_fix_visual_rtl_arabic_cell(str(c)) if c is not None else "" for c in row]
                            for row in raw_t
                        ]
                    )
                return out_t

            _run_sections_over_pages(len(mu_doc), _fitz_tables)
    finally:
        if mu_doc is not None:
            mu_doc.close()

    font_warn = (
        f"Broken PDF font ToUnicode/Arabic glyph encoding detected on {len(font_encoding_corrupted_pages)} BOQ page(s) "
        f"(e.g. pages {font_encoding_corrupted_pages[:8]}). Verify extracted Arabic descriptions against 300-DPI Vision crops."
        if font_encoding_corrupted_pages
        else ""
    )

    result = PDFBOQParseResult(
        rows_out,
        file_name=pdf_path.name,
        unverified_qty_rows=unverified_qty_rows,
        multiline_split_rows_count=multiline_split_rows_count,
        continuation_merged_count=continuation_merged_count,
        font_encoding_corrupted_pages=sorted(font_encoding_corrupted_pages),
        font_corruption_warning=font_warn,
    )
    return result.to_dict() if return_report else result
