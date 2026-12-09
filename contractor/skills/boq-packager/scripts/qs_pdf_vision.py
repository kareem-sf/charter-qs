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

import io
import re
import shutil
import struct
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
_ARABIC_MARKS_RE = re.compile(r"[\u064B-\u065F\u0670\u0640]")
_ARABIC_DIGITS_TRANSLATION = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹٫٬", "01234567890123456789.,")
_PURE_NUM_FRAG_RE = re.compile(r"^[+-]?[0-9.,]+$")
_PURE_NUM_CONT_RE = re.compile(r"^[0-9.,]+$")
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
    """Normalize Arabic Presentation Forms (e.g., atomic lam-alef) and strip justification tatweel without altering numbers/symbols."""
    if not text:
        return ""
    if _ARABIC_PRES_FORMS_RE.search(text):
        text = unicodedata.normalize("NFKC", text)
    if "\u0640" in text:
        text = text.replace("\u0640", "")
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


def _parse_pdf_tounicode_cmap(tu_bytes: bytes) -> dict[int, str]:
    """Parse PDF /ToUnicode CMap stream (beginbfchar + beginbfrange scalar and array forms) into {cid: text}."""
    tu_txt = (tu_bytes or b"").decode("latin-1", errors="replace")
    cmap: dict[int, str] = {}

    def _decode_u16_hex(h: str) -> str:
        h_clean = h.strip()
        if len(h_clean) % 2 == 1:
            h_clean = "0" + h_clean
        try:
            return bytes.fromhex(h_clean).decode("utf-16-be", errors="replace")
        except Exception:
            return ""

    for blk in re.findall(r"beginbfchar(.*?)endbfchar", tu_txt, flags=re.DOTALL):
        for s_hex, d_hex in re.findall(r"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>", blk):
            val = _decode_u16_hex(d_hex)
            if val:
                cmap[int(s_hex, 16)] = val

    for blk in re.findall(r"beginbfrange(.*?)endbfrange", tu_txt, flags=re.DOTALL):
        # Array form: <srcLo> <srcHi> [<dst1> <dst2> ...]
        for s_hex, e_hex, arr_txt in re.findall(
            r"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*\[([^\]]+)\]", blk, flags=re.DOTALL
        ):
            s_cid = int(s_hex, 16)
            e_cid = int(e_hex, 16)
            dsts = re.findall(r"<([0-9A-Fa-f]+)>", arr_txt)
            for off, d_hex in enumerate(dsts):
                if s_cid + off > e_cid:
                    break
                val = _decode_u16_hex(d_hex)
                if val:
                    cmap[s_cid + off] = val
        # Scalar form: <srcLo> <srcHi> <dstStart>
        blk_no_arr = re.sub(r"<[0-9A-Fa-f]+>\s*<[0-9A-Fa-f]+>\s*\[[^\]]+\]", " ", blk, flags=re.DOTALL)
        for s_hex, e_hex, d_hex in re.findall(
            r"<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>", blk_no_arr
        ):
            s_cid = int(s_hex, 16)
            e_cid = int(e_hex, 16)
            if e_cid - s_cid > 4096:
                continue
            if len(d_hex) <= 4:
                base_cp = int(d_hex, 16)
                for off in range(e_cid - s_cid + 1):
                    cp = base_cp + off
                    if 0 <= cp <= 0x10FFFF and not (0xD800 <= cp <= 0xDFFF):
                        cmap[s_cid + off] = chr(cp)
            else:
                base_val = _decode_u16_hex(d_hex)
                if base_val:
                    prefix, last_cp = base_val[:-1], ord(base_val[-1])
                    for off in range(e_cid - s_cid + 1):
                        cp = last_cp + off
                        if 0 <= cp <= 0x10FFFF and not (0xD800 <= cp <= 0xDFFF):
                            cmap[s_cid + off] = prefix + chr(cp)
    return cmap


def _extract_sfnt_cmap_stdlib(raw_ff2: bytes) -> dict[int, list[int]]:
    """Pure-stdlib SFNT TrueType `cmap` parser (Format 4 + Format 12) returning {gid: [codepoints]}."""
    gid_to_cps: dict[int, list[int]] = {}
    if len(raw_ff2) < 12:
        return gid_to_cps
    num_tables = struct.unpack_from(">H", raw_ff2, 4)[0]
    cmap_off = cmap_len = 0
    for i in range(min(num_tables, 64)):
        rec = 12 + i * 16
        if rec + 16 > len(raw_ff2):
            break
        if raw_ff2[rec : rec + 4] == b"cmap":
            cmap_off, cmap_len = struct.unpack_from(">II", raw_ff2, rec + 8)
            break
    if not cmap_off or cmap_off + 4 > len(raw_ff2):
        return gid_to_cps
    sub_count = struct.unpack_from(">H", raw_ff2, cmap_off + 2)[0]
    chosen_subs: list[tuple[int, int]] = []
    for i in range(min(sub_count, 32)):
        srec = cmap_off + 4 + i * 8
        if srec + 8 > len(raw_ff2):
            break
        plat, enc, rel_off = struct.unpack_from(">HHI", raw_ff2, srec)
        if (plat == 3 and enc in (1, 10)) or plat == 0:
            prio = 0 if (plat == 3 and enc == 10) else (1 if (plat == 3 and enc == 1) else 2)
            chosen_subs.append((prio, cmap_off + rel_off))
    chosen_subs.sort()
    for _, sub_off in chosen_subs:
        if sub_off + 2 > len(raw_ff2):
            continue
        fmt = struct.unpack_from(">H", raw_ff2, sub_off)[0]
        if fmt == 4 and sub_off + 14 <= len(raw_ff2):
            seg_count = struct.unpack_from(">H", raw_ff2, sub_off + 6)[0] // 2
            end_base = sub_off + 14
            start_base = end_base + seg_count * 2 + 2
            delta_base = start_base + seg_count * 2
            ro_base = delta_base + seg_count * 2
            if ro_base + seg_count * 2 > len(raw_ff2):
                continue
            for si in range(seg_count):
                end_c = struct.unpack_from(">H", raw_ff2, end_base + si * 2)[0]
                start_c = struct.unpack_from(">H", raw_ff2, start_base + si * 2)[0]
                delta = struct.unpack_from(">h", raw_ff2, delta_base + si * 2)[0]
                ro_pos = ro_base + si * 2
                ro = struct.unpack_from(">H", raw_ff2, ro_pos)[0]
                if start_c == 0xFFFF and end_c == 0xFFFF:
                    break
                for cp in range(start_c, end_c + 1):
                    if ro == 0:
                        gid = (cp + delta) & 0xFFFF
                    else:
                        g_addr = ro_pos + ro + (cp - start_c) * 2
                        if g_addr + 2 > len(raw_ff2):
                            continue
                        raw_gid = struct.unpack_from(">H", raw_ff2, g_addr)[0]
                        gid = ((raw_gid + delta) & 0xFFFF) if raw_gid else 0
                    if gid > 0:
                        gid_to_cps.setdefault(gid, []).append(cp)
            if gid_to_cps:
                break
        elif fmt == 12 and sub_off + 16 <= len(raw_ff2):
            n_groups = struct.unpack_from(">I", raw_ff2, sub_off + 12)[0]
            g_base = sub_off + 16
            for gi in range(min(n_groups, 65536)):
                goff = g_base + gi * 12
                if goff + 12 > len(raw_ff2):
                    break
                sc, ec, sg = struct.unpack_from(">III", raw_ff2, goff)
                if ec - sc > 4096:
                    continue
                for off in range(ec - sc + 1):
                    cp = sc + off
                    if cp > 0x10FFFF:
                        break
                    gid = sg + off
                    if gid > 0:
                        gid_to_cps.setdefault(gid, []).append(cp)
            if gid_to_cps:
                break
    return gid_to_cps


def _is_safe_unicode_scalar(cp: int) -> bool:
    return (
        (cp >= 0x20 or cp in (0x09, 0x0A, 0x0D))
        and cp <= 0x10FFFF
        and not (0xD800 <= cp <= 0xDFFF)
        and not (0xE000 <= cp <= 0xF8FF)
        and cp != 0xFFFD
    )


def _pick_best_unicode_for_gid(cps: list[int], gname: str = "") -> str | None:
    """Select the cleanest PDF /ToUnicode target string for a TrueType GID from its SFNT `cmap`/`post` entries."""
    clean = [c for c in cps if _is_safe_unicode_scalar(c)]
    # 1. Arabic-Indic / Extended Arabic-Indic digits & decimal separator -> ASCII so MuPDF keeps LTR numbers intact
    for c in clean:
        if 0x0660 <= c <= 0x0669:
            return chr(0x30 + (c - 0x0660))
        if 0x06F0 <= c <= 0x06F9:
            return chr(0x30 + (c - 0x06F0))
        if c == 0x066B:
            return "."
    # 2. Arabic Lam-Alef ligatures (U+FEF5..U+FEFC): keep atomic Presentation Form in /ToUnicode so MuPDF BiDi
    # never splits and reverses 'لا' into 'ال'; post-extraction NFKC expands 'ﻻ' -> 'لا' in logical order!
    for c in clean:
        if 0xFEF5 <= c <= 0xFEFC:
            return chr(c)
    # 3. Prefer standard Arabic block (U+0621..U+064A) & tatweel (U+0640) over shared Urdu/Farsi codepoints
    for c in clean:
        if 0x0621 <= c <= 0x064A or c == 0x0640:
            return chr(c)
    for c in clean:
        if 0xFE80 <= c <= 0xFEF4:
            return unicodedata.normalize("NFKC", chr(c))
    if clean:
        c = min(clean)
        # Map shared Farsi/Urdu presentation variants to standard Arabic equivalents
        if c == 0x06CC or c in (0xFBFC, 0xFBFD, 0xFBFE, 0xFBFF):
            return "\u064a"
        if c == 0x06A9 or c in (0xFB8E, 0xFB8F, 0xFB90, 0xFB91):
            return "\u0643"
        if c == 0x06BE or c in (0xFBAA, 0xFBAB, 0xFBAC, 0xFBAD):
            return "\u0647"
        nfkc = unicodedata.normalize("NFKC", chr(c))
        # Preserve atomic Presentation Form for any multi-char Arabic ligature so BiDi does not reverse it
        if len(nfkc) > 1 and any("\u0600" <= ch <= "\u06FF" for ch in nfkc):
            return chr(c)
        return nfkc
    if gname:
        m_u = re.fullmatch(r"uni([0-9A-Fa-f]{4})", gname)
        if m_u:
            cp = int(m_u.group(1), 16)
            if _is_safe_unicode_scalar(cp):
                if 0xFEF5 <= cp <= 0xFEFC:
                    return chr(cp)
                if 0x0660 <= cp <= 0x0669:
                    return chr(0x30 + (cp - 0x0660))
                if 0x06F0 <= cp <= 0x06F9:
                    return chr(0x30 + (cp - 0x06F0))
                return unicodedata.normalize("NFKC", chr(cp))
    return None


def _extract_sfnt_gid_unicode_map(raw_ff2: bytes) -> dict[int, str]:
    """Build `{gid: unicode_str}` from an embedded TrueType/OpenType `FontFile2` stream."""
    gid_map: dict[int, str] = {}
    if not raw_ff2:
        return gid_map
    try:
        from fontTools.ttLib import TTFont  # type: ignore[import-not-found]

        tt = TTFont(io.BytesIO(raw_ff2))
        try:
            gorder = tt.getGlyphOrder() or []
            cmap = tt.getBestCmap() or {}
            name_to_gid = {gn: i for i, gn in enumerate(gorder)}
            gid_to_cps: dict[int, list[int]] = {}
            for cp, gn in cmap.items():
                g = name_to_gid.get(gn)
                if g is not None:
                    gid_to_cps.setdefault(g, []).append(cp)
            for gid, gn in enumerate(gorder):
                if gid == 0:
                    continue
                s = _pick_best_unicode_for_gid(gid_to_cps.get(gid, []), gn)
                if s:
                    gid_map[gid] = s
            return gid_map
        finally:
            tt.close()
    except Exception:
        pass

    gid_to_cps = _extract_sfnt_cmap_stdlib(raw_ff2)
    for gid, cps in gid_to_cps.items():
        s = _pick_best_unicode_for_gid(cps, "")
        if s:
            gid_map[gid] = s
    return gid_map


def _repair_corrupted_pdf_fonts_in_memory(orig_doc: Any, fitz_mod: Any) -> tuple[Any, dict[str, Any]]:
    """Deterministically repair broken Type0 `/ToUnicode` CMaps in memory from embedded TrueType `FontFile2` tables.

    Never modifies the source PDF on disk. Skips healthy fonts and Symbol/Wingdings fonts cleanly.
    Returns `(working_doc, repair_report)` where `working_doc` is either a newly opened in-memory repaired
    `pymupdf.Document` or `orig_doc` unchanged if no repairable corrupted fonts were found.
    """
    report: dict[str, Any] = {
        "repaired": False,
        "method": "none",
        "repaired_fonts_count": 0,
        "repaired_fonts": [],
        "unrepaired_corrupted_fonts": [],
    }
    if orig_doc is None or fitz_mod is None or not hasattr(orig_doc, "xref_length"):
        return orig_doc, report

    paired_brackets = set("()[]{}")
    patches: list[tuple[int, bytes, dict[str, Any]]] = []
    unrepaired: list[dict[str, Any]] = []

    try:
        xref_len = int(orig_doc.xref_length())
    except Exception:
        return orig_doc, report

    _HARMLESS_EQ_TRANS = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹٫یکھ", "01234567890123456789.يكه")

    for xref in range(1, xref_len):
        try:
            obj = orig_doc.xref_object(xref)
        except Exception:
            continue
        if "/Subtype /Type0" not in obj or "/ToUnicode" not in obj:
            continue
        m_tu = re.search(r"/ToUnicode\s+(\d+)\s+0\s+R", obj)
        if not m_tu:
            continue
        tu_xr = int(m_tu.group(1))
        m_bf = re.search(r"/BaseFont\s+/(\S+)", obj)
        base_font = m_bf.group(1) if m_bf else f"xref_{xref}"

        try:
            tu_bytes = orig_doc.xref_stream(tu_xr) or b""
            orig_tu = _parse_pdf_tounicode_cmap(tu_bytes)
        except Exception:
            continue
        if not orig_tu:
            continue

        # Resolve DescendantFonts (inline `[ 15 0 R ]` or indirect `14 0 R`)
        desc_xr: int | None = None
        m_desc = re.search(r"/DescendantFonts\s*\[\s*(\d+)\s+0\s+R", obj)
        if m_desc:
            desc_xr = int(m_desc.group(1))
        else:
            m_da = re.search(r"/DescendantFonts\s+(\d+)\s+0\s+R", obj)
            if m_da:
                try:
                    da_obj = orig_doc.xref_object(int(m_da.group(1)))
                    m_di = re.search(r"(\d+)\s+0\s+R", da_obj)
                    if m_di:
                        desc_xr = int(m_di.group(1))
                except Exception:
                    desc_xr = None

        space_in_tu = sum(1 for v in orig_tu.values() if v == " ")
        if desc_xr is None:
            if space_in_tu >= 3:
                unrepaired.append({"xref": xref, "base_font": base_font, "reason": "missing_descendant_font"})
            continue

        try:
            dobj = orig_doc.xref_object(desc_xr)
        except Exception:
            continue
        if not re.search(r"/CIDToGIDMap\s*/Identity\b", dobj):
            if space_in_tu >= 3:
                unrepaired.append({"xref": xref, "base_font": base_font, "reason": "non_identity_cid_to_gid_map"})
            continue
        m_fd = re.search(r"/FontDescriptor\s+(\d+)\s+0\s+R", dobj)
        if not m_fd:
            continue
        try:
            fd_obj = orig_doc.xref_object(int(m_fd.group(1)))
        except Exception:
            continue
        m_ff = re.search(r"/FontFile2\s+(\d+)\s+0\s+R", fd_obj)
        if not m_ff:
            if space_in_tu >= 3:
                unrepaired.append({"xref": xref, "base_font": base_font, "reason": "missing_embedded_fontfile2"})
            continue
        try:
            raw_ff = orig_doc.xref_stream(int(m_ff.group(1))) or b""
            sfnt_map = _extract_sfnt_gid_unicode_map(raw_ff)
        except Exception:
            if space_in_tu >= 3:
                unrepaired.append({"xref": xref, "base_font": base_font, "reason": "unreadable_fontfile2_stream"})
            continue
        if not sfnt_map:
            if space_in_tu >= 3:
                unrepaired.append({"xref": xref, "base_font": base_font, "reason": "empty_sfnt_cmap"})
            continue

        # Measure real corruption / BiDi-splitting ligature mismatches between orig_tu and FontFile2 cmap
        # Ignore harmless Arabic-Indic <-> ASCII digit or Farsi <-> Arabic presentation equivalences so healthy
        # Arabic-Indic/Farsi PDFs never trigger unnecessary full-PDF cloning or spurious Font_Repair_Audit tabs!
        mismatches = 0
        for cid, orig_s in orig_tu.items():
            ff_s = sfnt_map.get(cid)
            if not ff_s:
                continue
            if orig_s in paired_brackets and ff_s in paired_brackets:
                continue
            orig_norm = unicodedata.normalize("NFKC", orig_s).translate(_HARMLESS_EQ_TRANS)
            ff_norm = unicodedata.normalize("NFKC", ff_s).translate(_HARMLESS_EQ_TRANS)
            if orig_norm != ff_norm:
                mismatches += 1
            elif len(orig_s) > 1 and len(ff_s) == 1 and (0xFEF5 <= ord(ff_s) <= 0xFEFC):
                # Multi-char 'لا'/'لأ' in ToUnicode gets reversed by MuPDF BiDi; atomic Presentation Form fixes it
                mismatches += 1

        if mismatches == 0:
            continue

        # Merge: keep valid orig_tu entries (and RTL paired brackets), overwrite corrupted/missing/ligature GIDs
        merged = dict(orig_tu)
        for gid, ff_s in sfnt_map.items():
            if gid > 0xFFFF:
                continue
            if gid in orig_tu and orig_tu[gid] in paired_brackets and ff_s in paired_brackets:
                continue
            merged[gid] = ff_s

        entries: list[str] = []
        for gid, s in sorted(merged.items()):
            if not (0 < gid <= 0xFFFF) or not s:
                continue
            try:
                u16_hex = s.encode("utf-16-be").hex().upper()
            except UnicodeEncodeError:
                continue
            entries.append(f"<{gid:04X}> <{u16_hex}>")
        if not entries:
            continue
        blocks = [
            f"{len(entries[i:i+100])} beginbfchar\n" + "\n".join(entries[i : i + 100]) + "\nendbfchar"
            for i in range(0, len(entries), 100)
        ]
        new_cmap = (
            "/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n"
            "/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n"
            "/CMapName /Adobe-Identity-UCS def\n/CMapType 2 def\n"
            "1 begincodespacerange\n<0000> <FFFF>\nendcodespacerange\n"
            + "\n".join(blocks)
            + "\nendcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n"
        ).encode("ascii")
        patches.append(
            (
                tu_xr,
                new_cmap,
                {
                    "xref": xref,
                    "base_font": base_font,
                    "mapped_gids": len(merged),
                    "fixed_mismatches": mismatches,
                },
            )
        )

    report["unrepaired_corrupted_fonts"] = unrepaired
    if not patches:
        return orig_doc, report

    try:
        # Clone into a scratch in-memory document so orig_doc stays untouched for raw text capture
        clone_doc = fitz_mod.open(stream=orig_doc.tobytes(), filetype="pdf")
        try:
            for tu_xr, new_cmap, _ in patches:
                clone_doc.update_stream(tu_xr, new_cmap)
            repaired_bytes = clone_doc.tobytes()
        finally:
            clone_doc.close()
        repaired_doc = fitz_mod.open(stream=repaired_bytes, filetype="pdf")
    except Exception:
        return orig_doc, report

    report["repaired"] = True
    report["method"] = "embedded_fontfile2_tounicode_cmap"
    report["repaired_fonts_count"] = len(patches)
    report["repaired_fonts"] = [info for _, _, info in patches]
    return repaired_doc, report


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


def _extract_page_words_and_geo(
    mu_page: Any,
    page_words_cache: dict[int, Any] | None = None,
    page_idx: int = 0,
) -> tuple[list[Any], dict[tuple[int, int], float], list[tuple[float, float, float, float]]] | None:
    """Extract PyMuPDF page words with exact bbox-matched font sizes (immune to image/whitespace block-index drift)
    plus normal-width explicit space-char bboxes from `rawdict`."""
    if page_words_cache is not None and page_idx in page_words_cache:
        cached = page_words_cache[page_idx]
        if isinstance(cached, dict) and "words" in cached:
            return cached["words"], cached["line_font_sizes"], cached["space_boxes"]
        if isinstance(cached, list):
            return cached, {}, []
    try:
        raw_words = list(mu_page.get_text("words") or [])
    except Exception:
        return None
    line_font_entries: list[tuple[float, float, float, float, float]] = []
    space_boxes: list[tuple[float, float, float, float]] = []
    try:
        rd = mu_page.get_text("rawdict") or {}
        for blk in rd.get("blocks") or []:
            if blk.get("type", 0) != 0:
                continue
            for ln in blk.get("lines") or []:
                spans = ln.get("spans") or []
                sizes: list[float] = []
                for sp in spans:
                    sz = float(sp.get("size") or 0.0)
                    if sz > 0.0:
                        sizes.append(sz)
                    for ch in sp.get("chars") or []:
                        if ch.get("c") in (" ", "\u00a0"):
                            cb = ch.get("bbox")
                            if cb and len(cb) == 4:
                                sx0, sy0, sx1, sy1 = float(cb[0]), float(cb[1]), float(cb[2]), float(cb[3])
                                sw = sx1 - sx0
                                ref_sz = sz if sz > 0.0 else max(4.0, sy1 - sy0)
                                # Ignore degenerate zero-width or oversized (>0.75*font_size) phantom space overlays
                                if (0.05 * ref_sz) <= sw <= (0.75 * ref_sz):
                                    space_boxes.append((sx0, sy0, sx1, sy1))
                lb = ln.get("bbox")
                if sizes and lb and len(lb) == 4:
                    sizes.sort()
                    line_font_entries.append(
                        (float(lb[0]), float(lb[1]), float(lb[2]), float(lb[3]), sizes[len(sizes) // 2])
                    )
    except Exception:
        pass

    # Match each word to its exact rawdict line by geometric overlap (never rawdict enumerate index!)
    line_font_sizes: dict[tuple[int, int], float] = {}
    words_with_fs: list[Any] = []
    if line_font_entries:
        # Pre-index line_font_entries by 20pt Y-buckets for O(1) lookup on dense pages
        y_buckets: dict[int, list[tuple[float, float, float, float, float]]] = {}
        for ent in line_font_entries:
            b0 = int(ent[1] // 20.0)
            b1 = int(ent[3] // 20.0)
            for bk in range(b0, b1 + 1):
                y_buckets.setdefault(bk, []).append(ent)
        for w in raw_words:
            wx0, wy0, wx1, wy1 = float(w[0]), float(w[1]), float(w[2]), float(w[3])
            wcx, wcy = (wx0 + wx1) / 2.0, (wy0 + wy1) / 2.0
            best_fs = 0.0
            best_ov = 0.0
            for lx0, ly0, lx1, ly1, lfs in y_buckets.get(int(wcy // 20.0), ()):
                if (lx0 - 2.0) <= wcx <= (lx1 + 2.0) and (ly0 - 2.0) <= wcy <= (ly1 + 2.0):
                    ov = max(0.0, min(wx1, lx1) - max(wx0, lx0)) * max(0.0, min(wy1, ly1) - max(wy0, ly0))
                    if ov >= best_ov:
                        best_ov = ov
                        best_fs = lfs
            eff_fs = best_fs if best_fs > 0.0 else max(4.0, wy1 - wy0)
            key_bl = (int(w[5]), int(w[6]))
            if key_bl not in line_font_sizes:
                line_font_sizes[key_bl] = eff_fs
            words_with_fs.append((wx0, wy0, wx1, wy1, w[4], w[5], w[6], w[7], eff_fs))
    else:
        words_with_fs = raw_words

    if page_words_cache is not None:
        page_words_cache[page_idx] = {
            "words": words_with_fs,
            "line_font_sizes": line_font_sizes,
            "space_boxes": space_boxes,
        }
    return words_with_fs, line_font_sizes, space_boxes


def _word_font_size(w: Any, line_font_sizes: dict[tuple[int, int], float]) -> float:
    if len(w) >= 9:
        try:
            wfs = float(w[8])
            if wfs > 0.0:
                return wfs
        except (TypeError, ValueError):
            pass
    fs = line_font_sizes.get((int(w[5]), int(w[6])))
    if fs and fs > 0.0:
        return fs
    return max(4.0, float(w[3]) - float(w[1]))


def _has_explicit_space_between(
    left_edge: float,
    right_edge: float,
    band_y0: float,
    band_y1: float,
    row_space_boxes: list[tuple[float, float, float, float]],
    ref_fs: float,
) -> bool:
    """Return True if an explicit PDF space glyph sits between `left_edge` and `right_edge` on this visual line."""
    if not row_space_boxes:
        return False
    lo_x = min(left_edge, right_edge) - 0.10 * ref_fs
    hi_x = max(left_edge, right_edge) + 0.10 * ref_fs
    band_h = max(1.0, band_y1 - band_y0)
    for sx0, sy0, sx1, sy1 in row_space_boxes:
        ov_y = min(band_y1, sy1) - max(band_y0, sy0)
        if ov_y < 0.35 * min(band_h, max(1.0, sy1 - sy0)):
            continue
        scx = (sx0 + sx1) / 2.0
        if lo_x <= scx <= hi_x:
            return True
    return False


def _ends_with_arabic_letter(text: str) -> bool:
    stripped = _ARABIC_MARKS_RE.sub("", text or "")
    return bool(stripped and _ARABIC_LETTER_RE.fullmatch(stripped[-1]))


def _starts_with_arabic_letter(text: str) -> bool:
    stripped = _ARABIC_MARKS_RE.sub("", text or "")
    return bool(stripped and _ARABIC_LETTER_RE.fullmatch(stripped[0]))


def _group_words_into_visual_bands(
    bw: list[Any],
    line_font_sizes: dict[tuple[int, int], float],
) -> list[dict[str, Any]]:
    """Group cell words first by PyMuPDF `(block_no, line_no)`, then merge sub-lines sharing the same visual Y-baseline."""
    lines_map: dict[tuple[int, int], list[Any]] = {}
    for w in bw:
        lines_map.setdefault((int(w[5]), int(w[6])), []).append(w)

    sublines: list[dict[str, Any]] = []
    for (blk, ln), grp in lines_map.items():
        ordered = sorted(grp, key=lambda x: int(x[7]))
        y0 = min(float(x[1]) for x in ordered)
        y1 = max(float(x[3]) for x in ordered)
        fs = line_font_sizes.get((blk, ln)) or max(4.0, y1 - y0)
        sublines.append(
            {
                "blk": blk,
                "ln": ln,
                "words": ordered,
                "y0": y0,
                "y1": y1,
                "cy": (y0 + y1) / 2.0,
                "h": max(1.0, y1 - y0),
                "fs": fs,
            }
        )
    sublines.sort(key=lambda s: (s["cy"], s["blk"], s["ln"]))

    bands: list[dict[str, Any]] = []
    for sub in sublines:
        placed = False
        for b in bands:
            # Anchor overlap check to the band's seed sub-line so transitive drift across stacked rows is impossible
            ov_y = min(b["ref_y1"], sub["y1"]) - max(b["ref_y0"], sub["y0"])
            min_h = min(b["ref_h"], sub["h"])
            if ov_y >= 0.50 * min_h:
                b["sublines"].append(sub)
                b["y0"] = min(b["y0"], sub["y0"])
                b["y1"] = max(b["y1"], sub["y1"])
                placed = True
                break
        if not placed:
            bands.append(
                {
                    "ref_y0": sub["y0"],
                    "ref_y1": sub["y1"],
                    "ref_h": sub["h"],
                    "y0": sub["y0"],
                    "y1": sub["y1"],
                    "sublines": [sub],
                }
            )

    for b in bands:
        b["sublines"].sort(key=lambda s: (s["blk"], s["ln"]))
    bands.sort(key=lambda b: (b["ref_y0"], b["sublines"][0]["blk"], b["sublines"][0]["ln"]))
    return bands


_SPACE_THOUSANDS_RE = re.compile(r"^[+-]?\d{1,3}(?: \d{3})+(?:[.,]\d+)?$")
_VALID_MIXED_US_RE = re.compile(r"^[+-]?\d{1,3}(?:,\d{3})+\.\d+$")
_VALID_MIXED_EU_RE = re.compile(r"^[+-]?\d{1,3}(?:\.\d{3})+,\d+$")


def _reconstruct_numeric_visual_band(
    band: dict[str, Any],
    line_font_sizes: dict[tuple[int, int], float],
    row_space_boxes: list[tuple[float, float, float, float]],
    *,
    eff_null_tokens: set[str] | None = None,
    dec_comma_mode: str = "auto",
) -> tuple[list[str], dict[str, Any] | None]:
    """Reconstruct a same-baseline numeric cell from its PDF page geometry without guessing.

    Returns `(lines_for_band, provenance_meta)`:
    - Unambiguous contiguous numeric fragments on the same baseline (e.g. RTL-split `['08','12']` -> `1208`,
      `['75','.','75']` -> `75.75`) are joined in visual Left-to-Right `x0` order and recorded with raw fragments.
    - Legitimate single-value spaced numeric cells (currency prefix/suffix like `"SAR 1,250.00"` / `"12,500 د.ك."`,
      accounting parens `"( 25,000.00 )"`, spaced sign `"- 125"`, or standard 3-digit space-thousands `"165 315,00"`
      at normal single-space width `<= 0.55 * font_size`) stay intact as a single line without false rejection.
    - Contiguous fragments containing non-numeric/corrupted chars (e.g. `['8','ذ']`, `['1','E','5']`, `['50','KIT']`,
      `['12','.','34',',','56']`) return `status='AMBIGUOUS_FRAGMENTS'` (`reconstructed=None`) so downstream
      strictly forces `quantity=None` + `UNREADABLE_PDF_QTY` / `UNVERIFIED_PDF_QTY`.
    - Ambiguous spaced-apart numbers on the same line (e.g. `"12   34"`) stay split across separate lines with
      `status='AMBIGUOUS_SPACED_FRAGMENTS'` so downstream blocks `can_split` and flags `MULTILINE_CELL_UNVERIFIED`.
    """
    stream_words = [w for sub in band["sublines"] for w in sub["words"]]
    raw_frags = [_normalize_arabic_text(str(w[4])) for w in stream_words if _normalize_arabic_text(str(w[4]))]
    if len(raw_frags) <= 1:
        return ([" ".join(raw_frags)] if raw_frags else []), None

    ltr_words = sorted(stream_words, key=lambda w: (float(w[0]), float(w[2])))
    ltr_raw_texts = [_normalize_arabic_text(str(w[4])) for w in ltr_words if _normalize_arabic_text(str(w[4]))]
    ltr_norm_texts = [t.translate(_ARABIC_DIGITS_TRANSLATION) for t in ltr_raw_texts]

    all_touching = True
    max_gap_ratio = -1e9
    for lw, rw in zip(ltr_words, ltr_words[1:]):
        ref_fs = max(4.0, min(_word_font_size(lw, line_font_sizes), _word_font_size(rw, line_font_sizes)))
        x_gap = float(rw[0]) - float(lw[2])
        max_gap_ratio = max(max_gap_ratio, x_gap / ref_fs)
        if not ((-0.18 * ref_fs) <= x_gap <= (0.18 * ref_fs)):
            all_touching = False
        elif _has_explicit_space_between(float(lw[2]), float(rw[0]), band["y0"], band["y1"], row_space_boxes, ref_fs):
            all_touching = False

    if not all_touching:
        # Distinguish legitimate single priced/formatted numbers ("SAR 1,250.00", "( 25,000 )", "165 315,00")
        # from genuinely ambiguous side-by-side numbers ("12   34")!
        digit_tok_count = sum(1 for t in ltr_norm_texts if any(ch.isdigit() for ch in t))
        ltr_spaced = " ".join(ltr_raw_texts)
        ltr_spaced_norm = " ".join(ltr_norm_texts)
        if digit_tok_count == 1 and max_gap_ratio <= 1.25:
            # Currency prefix/suffix, accounting parens, or sign + ONE single numeric token
            if to_decimal(ltr_spaced, null_tokens=eff_null_tokens, decimal_comma_mode=dec_comma_mode) is not None:
                return [ltr_spaced], None
        elif (
            digit_tok_count >= 2
            and max_gap_ratio <= 0.55
            and _SPACE_THOUSANDS_RE.fullmatch(ltr_spaced_norm)
            and to_decimal(ltr_spaced, null_tokens=eff_null_tokens, decimal_comma_mode=dec_comma_mode) is not None
        ):
            # Standard ISO/French space-thousands ("165 315,00", "1 250 000") with normal single-space gap
            return [ltr_spaced], None

        # Preserve separate sub-lines so spaced-apart side-by-side numbers are NEVER concatenated or split silently
        sub_txts = [
            " ".join(_normalize_arabic_text(str(w[4])) for w in sub["words"] if _normalize_arabic_text(str(w[4])))
            for sub in band["sublines"]
        ]
        sub_txts = [t for t in sub_txts if t]
        if len(sub_txts) == 1 and len(raw_frags) > 1:
            sub_txts = raw_frags
        return sub_txts, {
            "raw_fragments": raw_frags,
            "reconstructed": None,
            "status": "AMBIGUOUS_SPACED_FRAGMENTS",
        }

    all_numeric_frags = bool(ltr_norm_texts) and all(
        bool(_PURE_NUM_FRAG_RE.fullmatch(t) if i == 0 else _PURE_NUM_CONT_RE.fullmatch(t))
        for i, t in enumerate(ltr_norm_texts)
    )
    if all_numeric_frags:
        joined = "".join(ltr_norm_texts)
        has_digits = any(ch.isdigit() for ch in joined)
        mixed_punct_bad = (
            ("." in joined and "," in joined)
            and not (_VALID_MIXED_US_RE.fullmatch(joined) or _VALID_MIXED_EU_RE.fullmatch(joined))
        )
        bad_punct = (
            joined.endswith((".", ","))
            or joined.count(".") > 1
            or bool(re.search(r"[.,]{2,}", joined))
            or mixed_punct_bad
        )
        if (
            has_digits
            and not bad_punct
            and to_decimal(joined, null_tokens=eff_null_tokens, decimal_comma_mode=dec_comma_mode) is not None
        ):
            return [joined], {
                "raw_fragments": raw_frags,
                "reconstructed": joined,
                "status": "RECONSTRUCTED_FROM_GEOMETRY",
            }

    # Touching glyphs on the same baseline containing non-numeric/corrupted chars (e.g. 'ذ8', '1E5', '50KIT'): never guess!
    ambig_tok = "".join(ltr_raw_texts)
    return [ambig_tok], {
        "raw_fragments": raw_frags,
        "reconstructed": None,
        "status": "AMBIGUOUS_FRAGMENTS",
    }


_LTR_TOKEN_RE = re.compile(r"[A-Za-z0-9\u0660-\u0669\u06F0-\u06F9]")
_LATIN_LETTER_RE = re.compile(r"[A-Za-z]")
_NEUTRAL_BRIDGE_RE = re.compile(r"^(?:[\-/×x*+.,:&()\[\]@=<>%±°~;\"']|<=|>=|!=|:=)+$")
_OPEN_BRACKET_TOKS = {"(", "["}
_CLOSE_BRACKET_TOKS = {")", "]"}
_HEADER_MULTI_ALPHA_WORD_RE = re.compile(r"[A-Za-z\u0621-\u064A]{2,}")


def _join_visual_band_text(
    band: dict[str, Any],
    line_font_sizes: dict[tuple[int, int], float],
    row_space_boxes: list[tuple[float, float, float, float]],
    *,
    apply_arabic_gap_join: bool = True,
) -> tuple[str, bool]:
    """Join tokens on one visual horizontal line using pure PDF page geometry:

    1. When Arabic is present and `apply_arabic_gap_join=True`, first merge physically contiguous
       Arabic word fragments strictly by visual X-gap relative to font size (`<= 0.14 * font_size`,
       respecting explicit space glyphs) — repairing both intra-line and cross-`line_no` splits
       even when the PDF stream emitted fragments out of visual order.
    2. Order resulting atomic words by dominant visual direction:
       - Pure-LTR or LTR-dominant lines (e.g. English sentence with a single Arabic parenthetical):
         Left-to-Right (`+x0`), keeping any contiguous multi-word Arabic run in RTL (`-x1`) order.
       - RTL-dominant Arabic / mixed lines: Right-to-Left (`-x1`), reversing embedded contiguous LTR
         (Latin/numeric/engineering-operator) runs and balanced enclosing brackets back to Left-to-Right.
    """
    ordered = [w for sub in band["sublines"] for w in sub["words"]]
    if not ordered:
        return "", False

    if not apply_arabic_gap_join:
        return " ".join(_normalize_arabic_text(str(w[4])) for w in ordered if _normalize_arabic_text(str(w[4]))), False

    raw_items: list[dict[str, Any]] = []
    for w in ordered:
        txt = _normalize_arabic_text(str(w[4]))
        if not txt:
            continue
        raw_items.append(
            {
                "txt": txt,
                "x0": float(w[0]),
                "y0": float(w[1]),
                "x1": float(w[2]),
                "y1": float(w[3]),
                "fs": _word_font_size(w, line_font_sizes),
                "has_ar": bool(_ARABIC_LETTER_RE.search(txt)),
            }
        )
    if not raw_items:
        return "", False

    line_has_arabic = any(it["has_ar"] for it in raw_items)
    if not line_has_arabic:
        ltr_items = sorted(raw_items, key=lambda it: (it["x0"], it["x1"]))
        return " ".join(it["txt"] for it in ltr_items), False

    # Step 1: Sort strictly visually Right-to-Left (-x1, -x0) and merge contiguous Arabic glyph fragments
    rtl_items = sorted(raw_items, key=lambda it: (-it["x1"], -it["x0"]))
    merged: list[dict[str, Any]] = [dict(rtl_items[0])]
    gap_joined = False

    for cur in rtl_items[1:]:
        prev = merged[-1]
        ref_fs = max(4.0, min(prev["fs"], cur["fs"]))
        rtl_gap = prev["x0"] - cur["x1"]  # cur immediately to the left of prev on the page
        if (
            prev["has_ar"]
            and cur["has_ar"]
            and _ends_with_arabic_letter(prev["txt"])
            and _starts_with_arabic_letter(cur["txt"])
            and (-0.15 * ref_fs <= rtl_gap <= 0.14 * ref_fs)
            and not _has_explicit_space_between(cur["x1"], prev["x0"], band["y0"], band["y1"], row_space_boxes, ref_fs)
        ):
            prev["txt"] += cur["txt"]
            prev["x0"] = min(prev["x0"], cur["x0"])
            prev["x1"] = max(prev["x1"], cur["x1"])
            prev["fs"] = cur["fs"]
            gap_joined = True
        else:
            merged.append(dict(cur))

    # Determine dominant base direction: if the line is an English/LTR line containing only an isolated
    # Arabic word/parenthetical (leftmost token is Latin, Latin chars > Arabic chars, and <= 1 Arabic word),
    # emit in LTR (+x0) order instead of reversing the English sentence!
    ar_words = [it for it in merged if it["has_ar"]]
    ar_chars = sum(len(_ARABIC_LETTER_RE.findall(it["txt"])) for it in ar_words)
    lat_chars = sum(len(_LATIN_LETTER_RE.findall(it["txt"])) for it in merged)
    leftmost_tok = merged[-1]
    rightmost_tok = merged[0]
    is_ltr_dominant = (
        lat_chars > ar_chars
        and (not rightmost_tok["has_ar"])
        and bool(_LATIN_LETTER_RE.search(leftmost_tok["txt"]))
        and len(ar_words) <= 1
    )
    if is_ltr_dominant:
        ltr_ordered = list(reversed(merged))
        return " ".join(it["txt"] for it in ltr_ordered), gap_joined

    # Step 2 (RTL-dominant line): Reorder embedded contiguous LTR (Latin/numeric/operator) runs
    # back to Left-to-Right reading order, bridging consecutive punctuation/operators and balanced outer brackets.
    def _is_ltr_tok(it: dict[str, Any]) -> bool:
        return (not it["has_ar"]) and bool(_LTR_TOKEN_RE.search(it["txt"]))

    def _is_bridge_tok(it: dict[str, Any]) -> bool:
        return (not it["has_ar"]) and bool(_NEUTRAL_BRIDGE_RE.fullmatch(it["txt"]))

    out_tokens: list[str] = []
    i = 0
    n = len(merged)
    while i < n:
        # Check if a standalone closing bracket ')' / ']' immediately precedes (to the right of) an LTR run
        start_i = i
        has_leading_close = False
        if merged[i]["txt"] in _CLOSE_BRACKET_TOKS and (i + 1) < n and _is_ltr_tok(merged[i + 1]):
            has_leading_close = True
            run_anchor = i + 1
        elif _is_ltr_tok(merged[i]):
            run_anchor = i
        else:
            out_tokens.append(merged[i]["txt"])
            i += 1
            continue

        j = run_anchor + 1
        while j < n:
            if _is_ltr_tok(merged[j]):
                j += 1
            elif _is_bridge_tok(merged[j]):
                # Look ahead across consecutive bridge tokens (e.g. ', (' in 'IP65 , ( UL / FM )')
                k = j + 1
                while k < n and _is_bridge_tok(merged[k]):
                    k += 1
                if k < n and _is_ltr_tok(merged[k]):
                    j = k + 1
                else:
                    break
            else:
                break

        # Absorb matching trailing opening bracket '(' / '[' (at the left edge of the LTR run in RTL order),
        # or keep leading ')' / ']' when a matching '(' / '[' already sits inside the LTR slice (e.g. 'IP65 , ( UL / FM )')
        end_j = j
        if has_leading_close:
            inner_opens = sum(1 for t in merged[run_anchor:end_j] if t["txt"] in _OPEN_BRACKET_TOKS)
            inner_closes = sum(1 for t in merged[run_anchor:end_j] if t["txt"] in _CLOSE_BRACKET_TOKS)
            if inner_opens > inner_closes:
                pass  # Leading ')' closes an unmatched '(' already inside the LTR slice
            elif end_j < n and merged[end_j]["txt"] in _OPEN_BRACKET_TOKS:
                end_j += 1
            else:
                # Unmatched ')' on the right belongs outside the LTR run
                out_tokens.append(merged[start_i]["txt"])
                start_i = run_anchor

        # Reverse the contiguous LTR slice so it reads Left-to-Right
        for k in range(end_j - 1, start_i - 1, -1):
            out_tokens.append(merged[k]["txt"])
        i = end_j

    return " ".join(out_tokens), gap_joined


def _extract_page_text_with_arabic_gap_join(mu_page: Any) -> tuple[str, bool]:
    """Extract full-page text preserving PyMuPDF block/column boundaries while applying font-size-relative
    Arabic glyph-gap joining inside each block. Returns `(text, any_gap_joined)`."""
    geo = _extract_page_words_and_geo(mu_page)
    if geo is None:
        return _normalize_arabic_text((mu_page.get_text("text") or "").strip()), False
    words, line_font_sizes, space_boxes = geo
    if not words:
        return "", False

    # Group strictly by PyMuPDF block_no FIRST so multi-column specs & side-by-side bilingual contracts
    # are NEVER interleaved across columns!
    blocks_map: dict[int, list[Any]] = {}
    for w in words:
        blocks_map.setdefault(int(w[5]), []).append(w)

    ordered_blocks = sorted(blocks_map.items(), key=lambda kv: (min(float(x[1]) for x in kv[1]), kv[0]))
    out_lines: list[str] = []
    any_gap_joined = False
    for _, b_words in ordered_blocks:
        bx0 = min(float(x[0]) for x in b_words) - 2.0
        bx1 = max(float(x[2]) for x in b_words) + 2.0
        bands = _group_words_into_visual_bands(b_words, line_font_sizes)
        for band in bands:
            by0, by1 = band["y0"] - 1.5, band["y1"] + 1.5
            band_spaces = [
                sb for sb in space_boxes
                if by0 <= ((sb[1] + sb[3]) / 2.0) <= by1 and bx0 <= ((sb[0] + sb[2]) / 2.0) <= bx1
            ]
            txt, joined = _join_visual_band_text(band, line_font_sizes, band_spaces, apply_arabic_gap_join=True)
            if joined:
                any_gap_joined = True
            if txt.strip():
                out_lines.append(txt.strip())
    return "\n".join(out_lines), any_gap_joined


def _extract_table_rows_logical(
    pl_table: Any,
    col_spans: list[tuple[float, float]],
    raw_to_logical: list[int],
    mu_page: Any | None = None,
    page_words_cache: dict[int, Any] | None = None,
    page_idx: int = 0,
    *,
    numeric_col_indices: set[int] | None = None,
    expected_cols_for_spacers: int = 0,
    eff_null_tokens: set[str] | None = None,
    dec_comma_mode: str = "auto",
    apply_arabic_gap_join: bool = True,
    cell_meta_out: dict[tuple[int, int], dict[str, Any]] | None = None,
) -> list[list[str]]:
    """Extract logical rows for `pl_table` over `col_spans`.

    When `mu_page` (PyMuPDF) is available, assigns page words strictly by `(x_center, y_center)` into
    each non-nested row and logical column, merges same-baseline PDF text runs via visual Y-banding,
    reconstructs unambiguous same-baseline numeric fragments in visual LTR order (recording raw
    fragments for provenance), and repairs Arabic intra-word glyph gaps relative to font size.
    Falls back cleanly to collapsed `pdfplumber` extraction with Arabic visual-to-logical repair
    when PyMuPDF is absent.
    """
    pl_rows = getattr(pl_table, "rows", None) or []
    if not col_spans:
        raw_tbl = pl_table.extract() or []
        return [[_fix_visual_rtl_arabic_cell(str(c)) if c is not None else "" for c in row] for row in raw_tbl]

    if mu_page is not None and pl_rows:
        geo = _extract_page_words_and_geo(mu_page, page_words_cache, page_idx)
        if geo is not None:
            words, line_font_sizes, space_boxes = geo
            clean_rows = _filter_y_nested_rows(pl_rows)
            n_cols = len(col_spans)
            raw_num_cols = numeric_col_indices or set()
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

            # Pass 1: Bin words into per-row column buckets so empty table-wide spacer columns can be projected
            # onto `raw_num_cols` BEFORE numeric reconstruction (prevents spacer-column index drift!)
            binned_rows: list[tuple[list[list[Any]], list[tuple[float, float, float, float]]]] = []
            col_non_empty = [False] * n_cols
            for r_obj in clean_rows:
                ry0, ry1 = float(r_obj.bbox[1]), float(r_obj.bbox[3])
                row_words = [
                    w for w in words
                    if (ry0 - 1.0) <= ((float(w[1]) + float(w[3])) / 2.0) <= (ry1 + 1.0)
                ]
                row_space_boxes = [
                    sb for sb in space_boxes
                    if (ry0 - 1.5) <= ((sb[1] + sb[3]) / 2.0) <= (ry1 + 1.5)
                ]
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

                for ci_k in range(n_cols):
                    if col_buckets[ci_k]:
                        col_non_empty[ci_k] = True
                binned_rows.append((col_buckets, row_space_boxes))

            # Map post-compaction numeric column indices onto pre-compaction column positions when spacers exist
            num_cols: set[int] = set(raw_num_cols)
            if raw_num_cols and expected_cols_for_spacers > 0 and n_cols > expected_cols_for_spacers:
                drops_needed = n_cols - expected_cols_for_spacers
                empty_cols = [ci_k for ci_k in range(n_cols) if not col_non_empty[ci_k]]
                pre_spacers = set(list(reversed(empty_cols))[:drops_needed])
                kept_pre = [ci_k for ci_k in range(n_cols) if ci_k not in pre_spacers]
                num_cols = {kept_pre[idx_post] for idx_post in raw_num_cols if 0 <= idx_post < len(kept_pre)}

            out_rows: list[list[str]] = []
            for r_idx, (col_buckets, row_space_boxes) in enumerate(binned_rows):
                row_cells: list[str] = []
                for ci in range(n_cols):
                    bw = col_buckets[ci]
                    if not bw:
                        row_cells.append("")
                        continue
                    cx0_col, cx1_col = col_spans[ci]
                    col_spaces = [
                        sb for sb in row_space_boxes
                        if (cx0_col - 2.0) <= ((sb[0] + sb[2]) / 2.0) <= (cx1_col + 2.0)
                    ]
                    bands = _group_words_into_visual_bands(bw, line_font_sizes)
                    if not apply_arabic_gap_join:
                        # Raw unrepaired extraction: preserve visual line count (for multiline split alignment)
                        # while keeping unjoined raw Arabic tokens intact for `unrepaired_raw_description` provenance!
                        raw_txt_lines = [
                            _join_visual_band_text(band, line_font_sizes, col_spaces, apply_arabic_gap_join=False)[0]
                            for band in bands
                        ]
                        row_cells.append("\n".join(ln for ln in raw_txt_lines if ln.strip()))
                        continue

                    txt_lines: list[str] = []
                    cell_had_gap_join = False
                    num_meta: dict[str, Any] | None = None

                    for band in bands:
                        band_word_count = sum(len(sub["words"]) for sub in band["sublines"])
                        if ci in num_cols and band_word_count >= 2:
                            band_all_txt = " ".join(str(w[4]) for sub in band["sublines"] for w in sub["words"])
                            has_any_digit = any(ch.isdigit() for ch in band_all_txt.translate(_ARABIC_DIGITS_TRANSLATION))
                            # Never route multi-word column headers like "Unit Rate (15% VAT)" or "السعر (15% ضريبة)"
                            # into numeric fragment reconstruction!
                            multi_alpha_words = _HEADER_MULTI_ALPHA_WORD_RE.findall(_normalize_arabic_text(band_all_txt))
                            if has_any_digit and len(multi_alpha_words) < 2:
                                num_lines, meta = _reconstruct_numeric_visual_band(
                                    band,
                                    line_font_sizes,
                                    col_spaces,
                                    eff_null_tokens=eff_null_tokens,
                                    dec_comma_mode=dec_comma_mode,
                                )
                                txt_lines.extend(num_lines)
                                if meta is not None and len(bands) == 1:
                                    num_meta = meta
                                continue
                        joined_ln, was_gap_joined = _join_visual_band_text(
                            band,
                            line_font_sizes,
                            col_spaces,
                            apply_arabic_gap_join=True,
                        )
                        if was_gap_joined:
                            cell_had_gap_join = True
                        if joined_ln.strip():
                            txt_lines.append(joined_ln)

                    if cell_meta_out is not None and (num_meta is not None or cell_had_gap_join):
                        meta_rec: dict[str, Any] = dict(num_meta or {})
                        if cell_had_gap_join:
                            meta_rec["arabic_gap_joined"] = True
                        cell_meta_out[(r_idx, ci)] = meta_rec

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
    """Concise PDF section-banner check (rejects long technical spec continuations > 115 chars / > 16 words)."""
    t = " ".join((text or "").split())
    if len(t) > 115 or len(t.split()) > 16:
        return False
    return is_caps_banner(t)


class PDFBOQParseResult(list):
    """Backwards-compatible `list[ParsedBOQRow]` carrying top-level pricing-readiness gate metadata."""

    def __init__(
        self,
        rows: list[ParsedBOQRow],
        *,
        file_name: str = "",
        unverified_qty_rows: list[dict[str, Any]] | None = None,
        reconstructed_qty_rows: list[dict[str, Any]] | None = None,
        multiline_split_rows_count: int = 0,
        continuation_merged_count: int = 0,
        font_encoding_corrupted_pages: list[int] | None = None,
        font_corruption_warning: str = "",
        font_repair_summary: dict[str, Any] | None = None,
    ) -> None:
        super().__init__(rows)
        self.file_name: str = file_name
        self.unverified_qty_rows: list[dict[str, Any]] = list(unverified_qty_rows or [])
        self.unverified_qty_rows_count: int = len(self.unverified_qty_rows)
        self.reconstructed_qty_rows: list[dict[str, Any]] = list(reconstructed_qty_rows or [])
        self.reconstructed_qty_rows_count: int = len(self.reconstructed_qty_rows)
        self.pricing_ready: bool = self.unverified_qty_rows_count == 0
        self.multiline_split_rows_count: int = multiline_split_rows_count
        self.continuation_merged_count: int = continuation_merged_count
        self.font_encoding_corrupted_pages: list[int] = list(font_encoding_corrupted_pages or [])
        self.font_corruption_warning: str = font_corruption_warning
        self.font_repair_summary: dict[str, Any] = dict(font_repair_summary or {})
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
            "reconstructed_qty_rows_count": self.reconstructed_qty_rows_count,
            "reconstructed_qty_rows": self.reconstructed_qty_rows,
            "font_encoding_corrupted_pages": self.font_encoding_corrupted_pages,
            "font_corruption_warning": self.font_corruption_warning,
            "font_repair_summary": self.font_repair_summary,
            "rows_count": len(self),
            "header_rows_count": sum(1 for r in self if r.row_kind == "HEADER"),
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
                    "raw_qty_fragments": list(getattr(r, "raw_qty_fragments", None) or []),
                    "anomalies": list(r.anomalies),
                }
            )
    reconstructed = [
        {
            "master_boq_id": r.master_boq_id,
            "sheet_name": r.sheet_name,
            "row_number": r.row_number,
            "item_code": r.item_code,
            "reconstructed_qty": r.quantity,
            "raw_qty_fragments": list(r.raw_qty_fragments),
        }
        for r in rows
        if getattr(r, "raw_qty_fragments", None)
        and r.quantity is not None
        and not any(
            a in ("UNVERIFIED_PDF_QTY", "UNREADABLE_PDF_QTY", "MULTILINE_CELL_UNVERIFIED")
            for a in (r.anomalies or [])
        )
    ]
    return {
        "file_name": file_name,
        "pricing_ready": len(unverified) == 0,
        "unverified_qty_rows_count": len(unverified),
        "unverified_qty_rows": unverified,
        "reconstructed_qty_rows_count": len(reconstructed),
        "reconstructed_qty_rows": reconstructed,
        "rows_count": len(rows),
        "header_rows_count": sum(1 for r in rows if r.row_kind == "HEADER"),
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
    font_repaired: bool = False
    font_repair_method: str = ""
    unrepaired_raw_text: str = ""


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
    font_repair_summary: dict[str, Any] | None = None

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
        try:
            total = len(doc)
            toc = doc.get_toc()
            step = max(1, total // max(1, sampled_headers_limit))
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
            mu_preview_orig = fitz.open(str(pdf_path)) if fitz is not None else None
            mu_preview_doc = mu_preview_orig
            try:
                if mu_preview_orig is not None and font_encoding_corrupted_pages:
                    mu_preview_doc, _ = _repair_corrupted_pdf_fonts_in_memory(mu_preview_orig, fitz)
                with pdfplumber.open(str(pdf_path)) as pl_pdf:
                    if cand_pages:
                        _extract_previews_for_pages(pl_pdf, cand_pages[:16], scanned_preview_pages, mu_preview_doc)
                    if not table_previews and fallback_pages:
                        rem = [p for p in fallback_pages if p not in scanned_preview_pages][:16]
                        _extract_previews_for_pages(pl_pdf, rem, scanned_preview_pages, mu_preview_doc)
            finally:
                if mu_preview_doc is not None and mu_preview_doc is not mu_preview_orig:
                    mu_preview_doc.close()
                if mu_preview_orig is not None:
                    mu_preview_orig.close()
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
    auto_repair_fonts: bool = True,
) -> PDFTriageResult:
    """Stream through massive PDFs; preserve FULL vector text for 100% FTS5 indexing,
    auto-repairing broken Type0 ToUnicode CMaps from embedded TrueType FontFile2 tables when available."""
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
    post_repair_corrupted_pages: list[int] = []
    repaired_pages_count = 0
    font_cache: dict[int, dict[str, Any]] = {}
    post_font_cache: dict[int, dict[str, Any]] = {}
    font_repair_summary: dict[str, Any] = {
        "repaired": False,
        "method": "none",
        "repaired_fonts_count": 0,
        "repaired_fonts": [],
        "unrepaired_corrupted_fonts": [],
        "corrupted_pages_before_repair": 0,
        "corrupted_pages_after_repair": 0,
        "repaired_pages_count": 0,
    }

    plumber_doc = None
    if extract_ruled_tables:
        try:
            import pdfplumber

            plumber_doc = pdfplumber.open(str(pdf_path))
        except ImportError:
            plumber_doc = None

    if fitz is not None:
        orig_doc = None
        repaired_doc = None
        try:
            orig_doc = fitz.open(str(pdf_path))
            repaired_doc = orig_doc
            toc = orig_doc.get_toc()
            if auto_repair_fonts:
                repaired_doc, rep_meta = _repair_corrupted_pdf_fonts_in_memory(orig_doc, fitz)
                font_repair_summary.update(rep_meta)
            has_rep_doc = repaired_doc is not orig_doc
            rep_method = str(font_repair_summary.get("method") or "")

            for idx in range(len(orig_doc)):
                pnum = idx + 1
                orig_page = orig_doc[idx]
                rep_page = repaired_doc[idx] if has_rep_doc else orig_page
                raw_text = _normalize_arabic_text((orig_page.get_text("text") or "").strip())
                rep_text_base = _normalize_arabic_text((rep_page.get_text("text") or "").strip()) if has_rep_doc else raw_text
                page_gap_joined = False
                if auto_repair_fonts and _ARABIC_LETTER_RE.search(rep_text_base):
                    joined_txt, page_gap_joined = _extract_page_text_with_arabic_gap_join(rep_page)
                    rep_text = joined_txt if (page_gap_joined and joined_txt) else rep_text_base
                else:
                    rep_text = rep_text_base
                text = rep_text or raw_text
                char_count = len(text)
                t_count = 0
                font_corrupt = False
                font_note = ""
                page_repaired = False
                page_rep_method = ""
                unrepaired_store = ""

                if char_count >= min_chars_for_text:
                    mode = "VECTOR_TEXT"
                    crop_path_str = ""
                    f_diag = _inspect_page_font_corruption(orig_doc, orig_page, raw_text, font_cache)
                    if rep_text != raw_text and (has_rep_doc or page_gap_joined):
                        page_repaired = True
                        has_base_m = bool(rep_method and rep_method != "none")
                        if has_base_m and page_gap_joined:
                            page_rep_method = f"{rep_method}+arabic_glyph_gap_join"
                        elif has_base_m:
                            page_rep_method = rep_method
                        elif page_gap_joined:
                            page_rep_method = "arabic_glyph_gap_join"
                        unrepaired_store = raw_text[:max_chars_per_page] if max_chars_per_page else raw_text
                        repaired_pages_count += 1
                    if f_diag["corrupted"]:
                        font_encoding_corrupted_pages.append(pnum)
                        post_diag = (
                            _inspect_page_font_corruption(repaired_doc, rep_page, rep_text, post_font_cache)
                            if has_rep_doc
                            else f_diag
                        )
                        if post_diag["corrupted"]:
                            font_corrupt = True
                            font_note = post_diag["reason"] or f_diag["reason"]
                            post_repair_corrupted_pages.append(pnum)
                            if export_corrupted_font_crops and corrupted_font_crops_count < max_corrupted_font_crops:
                                crops_dir.mkdir(parents=True, exist_ok=True)
                                rect = orig_page.rect
                                max_dim = max(rect.width, rect.height)
                                eff_dpi = min(dpi, max(120, int(3600 * 72 / max(1.0, max_dim))))
                                crop_file = crops_dir / f"page_{pnum:04d}_{eff_dpi}dpi_font_corrupt.png"
                                pix = orig_page.get_pixmap(dpi=eff_dpi, alpha=False)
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
                        else:
                            font_note = f"Auto-repaired ({rep_method}); original: {f_diag['reason']}"
                    if plumber_doc is not None and idx < len(plumber_doc.pages):
                        pl_tbls = _filter_nested_tables(plumber_doc.pages[idx].find_tables() or [])
                        t_count = len(pl_tbls)
                        w_cache: dict[int, list[Any]] = {}
                        for t_i, t_obj in enumerate(pl_tbls):
                            c_spans, r_to_l = _compute_logical_col_spans(t_obj)
                            logical = _extract_table_rows_logical(t_obj, c_spans, r_to_l, rep_page, w_cache, idx)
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
                        rect = orig_page.rect
                        max_dim = max(rect.width, rect.height)
                        eff_dpi = min(dpi, max(120, int(3600 * 72 / max(1.0, max_dim))))
                        crop_file = crops_dir / f"page_{pnum:04d}_{eff_dpi}dpi.png"
                        pix = orig_page.get_pixmap(dpi=eff_dpi, alpha=False)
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
                        font_repaired=page_repaired,
                        font_repair_method=page_rep_method,
                        unrepaired_raw_text=unrepaired_store,
                    )
                )
        finally:
            if plumber_doc is not None:
                plumber_doc.close()
            if repaired_doc is not None and repaired_doc is not orig_doc:
                repaired_doc.close()
            if orig_doc is not None:
                orig_doc.close()
        font_repair_summary["corrupted_pages_before_repair"] = len(font_encoding_corrupted_pages)
        font_repair_summary["corrupted_pages_after_repair"] = len(post_repair_corrupted_pages)
        font_repair_summary["repaired_pages_count"] = repaired_pages_count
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
        font_repair_summary=font_repair_summary,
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


_LEADING_AUTO_CODE_RE = re.compile(r"^\s*\d+(?:\.\d+)*\s*[.\-–—:)]\s*")
_UNIVERSAL_SUMMARY_PREFIXES: tuple[str, ...] = (
    "grand total",
    "sub-total",
    "subtotal",
    "total carried forward",
    "total brought forward",
    "total carried to summary",
    "total amount",
    "summary total",
    "lot total",
    "bill total",
    "section total",
    "page total",
    "المجموع",
    "الإجمالي",
    "الإجمالى",
    "الاجمالي",
    "الاجمالى",
    "إجمالي",
    "إجمالى",
    "اجمالي",
    "اجمالى",
    "مجموع",
    "جملة",
)


def _matches_pdf_subtotal_banner(cells_text_low: str, subtotal_phrases: list[str], has_amount: bool) -> bool:
    s = " ".join((cells_text_low or "").split()).strip()
    if not s:
        return False
    s_no_code = _LEADING_AUTO_CODE_RE.sub("", s).strip()
    for sp in subtotal_phrases:
        if not sp:
            continue
        if s.startswith(sp) or s.endswith(sp) or s_no_code.startswith(sp) or s_no_code.endswith(sp):
            return True
        if has_amount and len(s) <= 100 and re.search(rf"(?:^|[\s\-:/(]){re.escape(sp)}(?:$|[\s\-:/)])", s):
            return True
    return False


def _is_pdf_total_summary_row(cells_text_low: str, subtotal_phrases: list[str], has_amount: bool) -> bool:
    """Detect Lot/Bill/Grand Total summary rows (with or without explicit schema subtotal_phrases)
    so unquantified summary lines never leak into the preceding BOQ item's description."""
    if subtotal_phrases and _matches_pdf_subtotal_banner(cells_text_low, subtotal_phrases, has_amount=has_amount):
        return True
    s = " ".join((cells_text_low or "").split()).strip()
    if not s or len(s) > 120:
        return False
    s_no_code = _LEADING_AUTO_CODE_RE.sub("", s).strip()
    for pfx in _UNIVERSAL_SUMMARY_PREFIXES:
        if s_no_code == pfx or s_no_code.startswith(pfx + " ") or s_no_code.startswith(pfx + ":") or s_no_code.startswith(pfx + "-"):
            return True
    return False


def _is_pdf_column_header_row(
    *,
    code_txt: str,
    desc_txt: str,
    unit_txt: str,
    qty_txt: str,
    rate_txt: str,
    amt_txt: str,
    row_sig: tuple[str, ...],
    seen_header_sigs: set[tuple[str, ...]],
    has_price_cols: bool,
    has_emitted_item: bool,
    eff_null_tokens: set[str],
    dec_comma_mode: str,
) -> bool:
    """Language-agnostic structural detector for BOQ table column-header rows (including repeated page headers)."""
    if row_sig and row_sig in seen_header_sigs:
        return True

    def _is_header_label(s: str, max_len: int = 65, *, allow_symbolic: bool = False, allow_col_num_or_pct: bool = True) -> bool:
        t = " ".join((s or "").split()).strip()
        if not t or len(t) > max_len:
            return False
        if t.lower() in eff_null_tokens:
            return False
        if to_decimal(t, null_tokens=eff_null_tokens, decimal_comma_mode=dec_comma_mode) is not None:
            return False
        if allow_symbolic and t in ("#", "№", "No", "No.", "NO", "NO."):
            return True
        alpha_cnt = sum(1 for ch in t if ch.isalpha())
        digit_cnt = sum(1 for ch in t if ch.isdigit())
        if alpha_cnt == 0:
            return False
        if digit_cnt > 0:
            if not allow_col_num_or_pct:
                return False
            # Allow parenthesized column indices like "(1) Item", "(4) Qty", "Total (4x5)" or tax notes like "Rate (15% VAT)"
            # while rejecting OCR-garbled numbers ("3O0?"), numeric item codes ("1.", "D-02"), or dimension/spec strings
            stripped_notes = re.sub(r"\(\s*\d+(?:\s*[x×*]\s*\d+)?\s*\)|\b\d+(?:\.\d+)?\s*%", "", t).strip()
            if not stripped_notes or any(ch.isdigit() for ch in stripped_notes):
                return False
            if sum(1 for ch in stripped_notes if ch.isalpha()) < 2:
                return False
        return True

    qty_low = " ".join((qty_txt or "").split()).strip().lower()
    rate_low = " ".join((rate_txt or "").split()).strip().lower()
    amt_low = " ".join((amt_txt or "").split()).strip().lower()
    desc_low = " ".join((desc_txt or "").split()).strip().lower()

    # Column-label distinctness guard: real table headers assign distinct column titles to Qty, Rate, Amount,
    # and Description, whereas data placeholder rows repeat tokens ("Included | Included | Included", "TBC | TBC | TBC").
    if qty_low and (qty_low == rate_low or qty_low == amt_low or qty_low == desc_low):
        return False
    if rate_low and amt_low and rate_low == amt_low:
        return False

    qty_is_hdr = _is_header_label(qty_txt, 55)
    rate_is_hdr = _is_header_label(rate_txt, 65)
    amt_is_hdr = _is_header_label(amt_txt, 65)
    unit_is_hdr = _is_header_label(unit_txt, 45)
    desc_is_hdr = _is_header_label(desc_txt, 95)
    code_ok = (not code_txt.strip()) or _is_header_label(code_txt, 45, allow_symbolic=True)

    # Branch 1 (Strong multi-column header): qty + (rate or amount) + description are distinct non-numeric column labels
    if (
        qty_is_hdr
        and (rate_is_hdr or amt_is_hdr)
        and desc_is_hdr
        and code_ok
        and ((not unit_txt.strip()) or unit_is_hdr)
    ):
        return True

    # Branch 2 (Unpriced 4-column table with NO rate/amount columns mapped in schema):
    # Only before the first emitted BOQ item and before any header signature is cached, so Page 2..N
    # corrupted-OCR or unconfigured rate-only data rows can NEVER be misclassified as HEADER!
    if (
        not has_price_cols
        and not seen_header_sigs
        and not has_emitted_item
        and qty_is_hdr
        and unit_is_hdr
        and desc_is_hdr
        and code_ok
        and not rate_txt.strip()
        and not amt_txt.strip()
    ):
        return True

    return False


def parse_pdf_boq_with_schema(
    pdf_path: Path,
    pdf_schema: dict[str, Any],
    *,
    return_report: bool = False,
    auto_repair_fonts: bool = True,
    ocr_repair_overrides: dict[str, Any] | None = None,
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
    reconstructed_qty_rows: list[dict[str, Any]] = []
    font_encoding_corrupted_pages: list[int] = []
    post_repair_corrupted_pages: list[int] = []
    font_cache: dict[int, dict[str, Any]] = {}
    post_font_cache: dict[int, dict[str, Any]] = {}
    font_repair_report: dict[str, Any] = {
        "repaired": False,
        "method": "none",
        "repaired_fonts_count": 0,
        "repaired_fonts": [],
        "unrepaired_corrupted_fonts": [],
        "corrupted_pages_before_repair": 0,
        "corrupted_pages_after_repair": 0,
        "repaired_items_count": 0,
    }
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

    def _resolve_repair_method(desc_gap_joined: bool) -> str:
        base_m = str(font_repair_report.get("method") or "")
        has_base = bool(base_m and base_m != "none")
        if has_base and desc_gap_joined:
            return f"{base_m}+arabic_glyph_gap_join"
        if has_base:
            return base_m
        if desc_gap_joined:
            return "arabic_glyph_gap_join"
        return ""

    def _merge_continuation(
        target: ParsedBOQRow,
        extra_desc: str,
        extra_ref: str = "",
        extra_orig_desc: str = "",
        extra_gap_joined: bool = False,
    ) -> None:
        nonlocal continuation_merged_count
        prior_desc = target.raw_description
        target.raw_description = f"{prior_desc} {extra_desc}".strip()
        if extra_orig_desc:
            if target.unrepaired_raw_description:
                target.unrepaired_raw_description = f"{target.unrepaired_raw_description} {extra_orig_desc}".strip()
            elif extra_orig_desc != extra_desc:
                target.unrepaired_raw_description = f"{prior_desc} {extra_orig_desc}".strip()
            if target.unrepaired_raw_description:
                if not target.font_repair_method:
                    target.font_repair_method = _resolve_repair_method(extra_gap_joined)
                elif extra_gap_joined and "arabic_glyph_gap_join" not in target.font_repair_method:
                    target.font_repair_method = f"{target.font_repair_method}+arabic_glyph_gap_join"
        elif target.unrepaired_raw_description:
            target.unrepaired_raw_description = f"{target.unrepaired_raw_description} {extra_desc}".strip()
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
        force_qty_unreadable: bool = False,
        raw_qty_lines: list[str] | None = None,
        raw_qty_fragments: list[str] | None = None,
        qty_reconstructed_from_geometry: bool = False,
        extra_anomalies: list[str] | None = None,
        force_rate_none: bool = False,
        force_amt_none: bool = False,
        force_emit_missing_qty: bool = False,
        orig_desc_v: str = "",
        desc_gap_joined: bool = False,
    ) -> ParsedBOQRow | None:
        item_code = _normalize_item_code(item_code)
        desc_v = _normalize_arabic_text(desc_v)
        unit_v = _normalize_arabic_text(unit_v)
        qty_low = qty_raw.strip().lower()
        rate_low = rate_raw.strip().lower()

        is_explicit_ro = (not force_multiline_qty_unverified) and (not force_qty_unreadable) and (
            (bool(qty_low) and qty_low in ro_tokens)
            or (bool(rate_low) and rate_low in ro_tokens and (not qty_raw.strip() or qty_low in null_tokens or qty_low in ro_tokens))
        )
        is_null_qty = (not force_multiline_qty_unverified) and (not force_qty_unreadable) and (
            (not qty_raw.strip()) or (qty_low in null_tokens)
        )

        if force_multiline_qty_unverified or force_qty_unreadable or is_explicit_ro or is_null_qty:
            qty_dec: Decimal | None = None
        else:
            qty_dec = to_decimal(qty_raw, null_tokens=eff_null_tokens, decimal_comma_mode=dec_comma_mode)

        is_unreadable_qty = (not force_multiline_qty_unverified) and (
            force_qty_unreadable
            or ((not is_explicit_ro) and (not is_null_qty) and (qty_dec is None))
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

        eff_unrepaired = orig_desc_v if (orig_desc_v and orig_desc_v != desc_v) else ""
        eff_rep_method = _resolve_repair_method(desc_gap_joined) if eff_unrepaired else ""

        eff_raw_qty_frags: list[str] = (
            list(raw_qty_fragments)
            if raw_qty_fragments
            else (list(raw_qty_lines) if raw_qty_lines else [])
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
            unrepaired_raw_description=eff_unrepaired,
            font_repair_method=eff_rep_method,
            raw_qty_fragments=eff_raw_qty_frags,
        )
        rows_out.append(row_obj)

        if qty_reconstructed_from_geometry and qty_dec is not None and eff_raw_qty_frags:
            reconstructed_qty_rows.append(
                {
                    "master_boq_id": boq_id,
                    "sheet_name": zone,
                    "page": pno,
                    "row_index": r_counter,
                    "item_code": item_code,
                    "reconstructed_qty": str(qty_dec),
                    "raw_qty_fragments": list(eff_raw_qty_frags),
                    "method": "same_baseline_x_geometry",
                }
            )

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
                    "raw_qty_lines": (
                        list(eff_raw_qty_frags)
                        if eff_raw_qty_frags
                        else (list(raw_qty_lines) if raw_qty_lines is not None else ([qty_raw] if qty_raw else []))
                    ),
                    "raw_qty_fragments": list(eff_raw_qty_frags),
                    "anomalies": list(row_anomalies),
                    "reason": (
                        "Ambiguous/unaligned multi-line quantity cell; quantity nulled to prevent concatenation."
                        if force_multiline_qty_unverified
                        else (
                            f"Unreadable PDF quantity token {qty_raw!r} (raw fragments: {eff_raw_qty_frags}); "
                            "quantity nulled instead of misclassifying as RATE_ONLY."
                            if eff_raw_qty_frags
                            else f"Unreadable PDF quantity token {qty_raw!r}; quantity nulled instead of misclassifying as RATE_ONLY."
                        )
                    ),
                }
            )

        return row_obj

    def _run_sections_over_pages(
        total_p: int,
        get_page_tables: Any,
        *,
        prepare_section: Any | None = None,
        get_raw_page_tables: Any | None = None,
        get_page_cell_meta: Any | None = None,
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
            seen_header_sigs: set[tuple[str, ...]] = set()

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
                if _is_pdf_total_summary_row(p_low, subtotal_phrases, has_amount=False):
                    return
                matches_disc = any(
                    str(dr.get("heading_contains") or "").strip().lower() in p_low
                    for dr in disc_rules
                    if str(dr.get("heading_contains") or "").strip()
                )
                is_coded_heading = (
                    len(p_desc) <= 120
                    and (
                        _is_caps_banner(p_desc)
                        or matches_disc
                        or bool(re.match(r"^(?:[IVXLCDM]+|[\u0621-\u065F]{2,10})\s*[:\-–—]", p_desc))
                    )
                )
                if is_coded_heading:
                    cur_heading = p_desc
                    for dr in disc_rules:
                        pat = str(dr.get("heading_contains") or "").strip().lower()
                        if pat and pat in p_low:
                            cur_disc = str(dr.get("discipline") or cur_disc).strip()
                    pp_orig = str(pp.get("orig_desc") or "")
                    pp_gap = bool(pp.get("gap_joined"))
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
                            unrepaired_raw_description=pp_orig if (pp_orig and pp_orig != p_desc) else "",
                            font_repair_method=(
                                _resolve_repair_method(pp_gap) if (pp_orig and pp_orig != p_desc) else ""
                            ),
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
                    orig_desc_v=str(pp.get("orig_desc") or ""),
                    desc_gap_joined=bool(pp.get("gap_joined")),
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
                raw_tables = get_raw_page_tables(pno - 1) if get_raw_page_tables is not None else []
                cell_metas = get_page_cell_meta(pno - 1) if get_page_cell_meta is not None else []
                r_counter = 0
                for tbl_i, tbl in enumerate(tables):
                    raw_tbl = raw_tables[tbl_i] if (raw_tables and tbl_i < len(raw_tables)) else None
                    tbl_meta = cell_metas[tbl_i] if (cell_metas and tbl_i < len(cell_metas)) else {}
                    spacer_cols = (
                        _detect_table_spacer_cols(tbl, sec_expected_cols)
                        if (compact_spacers and sec_expected_cols > 0)
                        else set()
                    )
                    for row_i, raw_r in enumerate(tbl):
                        r_counter += 1
                        r = list(raw_r)
                        orig_r: list[Any] | None = (
                            list(raw_tbl[row_i]) if (raw_tbl is not None and row_i < len(raw_tbl)) else None
                        )
                        col_map_inv: list[int] = list(range(len(r)))
                        if spacer_cols and len(r) > sec_expected_cols:
                            col_map_inv = [c_idx for c_idx in range(len(r)) if c_idx not in spacer_cols]
                            r = [r[c_idx] for c_idx in col_map_inv]
                            if orig_r is not None and len(orig_r) > sec_expected_cols:
                                orig_r = [cell for c_idx, cell in enumerate(orig_r) if c_idx not in spacer_cols]

                        def _cell_meta(idx: int | None) -> dict[str, Any]:
                            if not tbl_meta or idx is None or idx < 0 or idx >= len(col_map_inv):
                                return {}
                            return tbl_meta.get((row_i, col_map_inv[idx])) or {}

                        def _raw(idx: int | None) -> Any:
                            if idx is None or idx < 0 or idx >= len(r):
                                return None
                            return r[idx]

                        def _orig_cell_str(idx: int | None) -> str:
                            if orig_r is None or idx is None or idx < 0 or idx >= len(orig_r):
                                return ""
                            # When ToUnicode CMap was NOT patched (healthy-font PDF), only report
                            # unrepaired_raw_description on cells where Arabic glyph-gap joining actually fired!
                            if font_repair_report.get("method") in ("", "none") and not _cell_meta(idx).get("arabic_gap_joined"):
                                return ""
                            return " ".join(_split_raw_lines(orig_r[idx]))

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
                        orig_desc_v = _orig_cell_str(sec_desc_i)
                        unit_v = " ".join(unit_lines)
                        ref_v = " ".join(ref_lines)
                        qty_join = " ".join(qty_lines)
                        rate_join = " ".join(rate_lines)
                        amt_join = " ".join(amt_lines)

                        # Language-agnostic repeated column-header row detection -> emit non-item HEADER row
                        # without disturbing cur_heading, pending_parent, or cross-page last_item_row continuations!
                        row_sig = tuple(_clean_cell(x).lower() for x in r if _clean_cell(x))
                        sec_has_price_cols = sec_rate_i is not None or sec_amt_i is not None
                        sec_has_emitted_item = last_item_row is not None or any(
                            er.sheet_name == zone and er.row_kind in ("MEASURED_ITEM", "RATE_ONLY", "PROVISIONAL_SUM")
                            for er in rows_out
                        )
                        if len(non_empty_indices) >= 3 and _is_pdf_column_header_row(
                            code_txt=c0,
                            desc_txt=desc_v,
                            unit_txt=unit_v,
                            qty_txt=qty_join,
                            rate_txt=rate_join,
                            amt_txt=amt_join,
                            row_sig=row_sig,
                            seen_header_sigs=seen_header_sigs,
                            has_price_cols=sec_has_price_cols,
                            has_emitted_item=sec_has_emitted_item,
                            eff_null_tokens=eff_null_tokens,
                            dec_comma_mode=dec_comma_mode,
                        ):
                            if row_sig:
                                seen_header_sigs.add(row_sig)
                            hdr_orig = orig_desc_v if (orig_desc_v and orig_desc_v != desc_v) else ""
                            hdr_gap = bool(_cell_meta(sec_desc_i).get("arabic_gap_joined"))
                            rows_out.append(
                                ParsedBOQRow(
                                    master_boq_id=f"PDFBOQ:{pdf_path.stem}:P{pno}:R{r_counter}",
                                    sheet_name=zone,
                                    row_number=pno * 1000 + r_counter,
                                    row_kind="HEADER",
                                    item_code=c0,
                                    raw_description=desc_v,
                                    full_inherited_description=" | ".join(_clean_cell(x) for x in r if _clean_cell(x)),
                                    parent_heading=cur_heading,
                                    preamble_context="",
                                    discipline=cur_disc,
                                    unit=unit_v,
                                    quantity=None,
                                    rate=None,
                                    amount=None,
                                    formula_str="",
                                    is_hidden_row=False,
                                    anomalies=[],
                                    unrepaired_raw_description=hdr_orig,
                                    font_repair_method=(
                                        _resolve_repair_method(hdr_gap) if hdr_orig else ""
                                    ),
                                )
                            )
                            continue

                        # Safe subtotal/summary banner filter (handles both explicit schema subtotal_phrases AND
                        # universal unquantified Lot/Grand Total rows, including priced RTL rows where Amount sits in col 0!)
                        if not qty_lines and not rate_lines and not unit_lines:
                            all_cells_low = " ".join(_clean_cell(r[i]).lower() for i in non_empty_indices)
                            if _is_pdf_total_summary_row(all_cells_low, subtotal_phrases, has_amount=bool(amt_lines)) or (
                                bool(desc_v)
                                and _is_pdf_total_summary_row(desc_v.lower(), subtotal_phrases, has_amount=bool(amt_lines))
                            ):
                                _flush_pending_parent()
                                last_item_row = None
                                continue

                        if len(non_empty_indices) == 1:
                            only_idx = non_empty_indices[0]
                            only_txt = _clean_cell(r[only_idx])
                            only_orig_txt = _orig_cell_str(only_idx)
                            h_low = only_txt.lower()
                            if _is_pdf_total_summary_row(h_low, subtotal_phrases, has_amount=False):
                                _flush_pending_parent()
                                last_item_row = None
                                continue
                            matches_disc_rule = len(only_txt) <= 120 and any(
                                str(dr.get("heading_contains") or "").strip().lower() in h_low
                                for dr in disc_rules
                                if str(dr.get("heading_contains") or "").strip()
                            )
                            # Unicameral section-heading structural cues (concise <=100 chars; reject multi-clause
                            # numbered spec bullet lists like '1 - ... 2 - ...', while keeping short numbered
                            # section titles like '2 - Masonry Works' intact when prior item has no sub-bullets!)
                            has_inline_subbullets = bool(re.search(r"\s[2-9]\s*[-–—]\s", only_txt))
                            prev_desc_tail = (last_item_row.raw_description.rstrip() if last_item_row is not None else "")
                            is_bare_numbered_bullet_after_item = bool(
                                last_item_row is not None
                                and last_item_row.sheet_name == zone
                                and re.match(r"^[1-9]\s*[-–—]\s", only_txt)
                                and (
                                    len(only_txt) > 70
                                    or bool(re.search(r"(?:^|\s)[1-9]\s*[-–—]\s", last_item_row.raw_description))
                                    or prev_desc_tail.endswith((":", ":-", "،", ","))
                                )
                            )
                            looks_like_section_title = (
                                len(only_txt) <= 100
                                and not has_inline_subbullets
                                and not is_bare_numbered_bullet_after_item
                                and bool(re.match(r"^(?:[IVXLCDM]+|\d+(?:\.\d+)?|[\u0621-\u065F]{2,10})\s*[:\-–—]", only_txt))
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
                                only_gap = bool(_cell_meta(only_idx).get("arabic_gap_joined"))
                                if last_item_row is not None and last_item_row.sheet_name == zone:
                                    _merge_continuation(
                                        last_item_row,
                                        only_txt,
                                        extra_orig_desc=only_orig_txt,
                                        extra_gap_joined=only_gap,
                                    )
                                else:
                                    prev_pp_desc = str(pending_parent.get("desc") or "") if pending_parent is not None else active_parent_desc
                                    active_parent_desc = f"{active_parent_desc} {only_txt}".strip()
                                    if pending_parent is not None:
                                        pending_parent["desc"] = active_parent_desc
                                        if only_gap:
                                            pending_parent["gap_joined"] = True
                                        if only_orig_txt:
                                            prior_po = str(pending_parent.get("orig_desc") or prev_pp_desc)
                                            pending_parent["orig_desc"] = f"{prior_po} {only_orig_txt}".strip()
                                        elif pending_parent.get("orig_desc"):
                                            pending_parent["orig_desc"] = f"{pending_parent['orig_desc']} {only_txt}".strip()
                                continue

                            _flush_pending_parent()
                            only_gap = bool(_cell_meta(only_idx).get("arabic_gap_joined"))
                            # Never allow a long narrative paragraph (>120 chars) to overwrite cur_heading
                            # and poison parent_heading / full_inherited_description of downstream items!
                            if len(only_txt) > 120:
                                rows_out.append(
                                    ParsedBOQRow(
                                        master_boq_id=f"PDFBOQ:{pdf_path.stem}:P{pno}:R{r_counter}",
                                        sheet_name=zone,
                                        row_number=pno * 1000 + r_counter,
                                        row_kind="PREAMBLE",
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
                                        unrepaired_raw_description=(
                                            only_orig_txt if (only_orig_txt and only_orig_txt != only_txt) else ""
                                        ),
                                        font_repair_method=(
                                            _resolve_repair_method(only_gap)
                                            if (only_orig_txt and only_orig_txt != only_txt)
                                            else ""
                                        ),
                                    )
                                )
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
                                    unrepaired_raw_description=(
                                        only_orig_txt if (only_orig_txt and only_orig_txt != only_txt) else ""
                                    ),
                                    font_repair_method=(
                                        _resolve_repair_method(only_gap)
                                        if (only_orig_txt and only_orig_txt != only_txt)
                                        else ""
                                    ),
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
                            if _is_pdf_total_summary_row(desc_v.lower(), subtotal_phrases, has_amount=False):
                                _flush_pending_parent()
                                last_item_row = None
                                continue
                            if merge_continuations and last_item_row is not None and last_item_row.sheet_name == zone:
                                _merge_continuation(
                                    last_item_row,
                                    desc_v,
                                    ref_v,
                                    extra_orig_desc=orig_desc_v,
                                    extra_gap_joined=bool(_cell_meta(sec_desc_i).get("arabic_gap_joined")),
                                )
                            elif active_parent_desc:
                                prev_pp_desc = str(pending_parent.get("desc") or "") if pending_parent is not None else active_parent_desc
                                active_parent_desc = f"{active_parent_desc} {desc_v}".strip()
                                if pending_parent is not None:
                                    pending_parent["desc"] = active_parent_desc
                                    if _cell_meta(sec_desc_i).get("arabic_gap_joined"):
                                        pending_parent["gap_joined"] = True
                                    if orig_desc_v:
                                        prior_po = str(pending_parent.get("orig_desc") or prev_pp_desc)
                                        pending_parent["orig_desc"] = f"{prior_po} {orig_desc_v}".strip()
                                    elif pending_parent.get("orig_desc"):
                                        pending_parent["orig_desc"] = f"{pending_parent['orig_desc']} {desc_v}".strip()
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
                                "orig_desc": orig_desc_v,
                                "gap_joined": bool(_cell_meta(sec_desc_i).get("arabic_gap_joined")),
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

                        qty_meta = _cell_meta(sec_qty_i)
                        rate_meta = _cell_meta(sec_rate_i)
                        amt_meta = _cell_meta(sec_amt_i)
                        desc_meta = _cell_meta(sec_desc_i)
                        desc_gap_flag = bool(desc_meta.get("arabic_gap_joined"))

                        has_ambig_same_baseline_num = any(
                            m.get("status") in ("AMBIGUOUS_SPACED_FRAGMENTS", "AMBIGUOUS_FRAGMENTS")
                            for m in (qty_meta, rate_meta, amt_meta)
                        )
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

                            # Never allow same-baseline ambiguous spaced/corrupted fragments (e.g. "12   34")
                            # to be silently split across wrapped description lines into phantom BOQ items!
                            if (not has_ambig_same_baseline_num) and len(multi_num_lens) == 1:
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

                                allow_orig_split = (
                                    orig_r is not None
                                    and 0 <= sec_desc_i < len(orig_r)
                                    and (font_repair_report.get("method") not in ("", "none") or desc_gap_flag)
                                )
                                orig_sub_lines = _split_raw_lines(orig_r[sec_desc_i]) if allow_orig_split else []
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

                                    orig_sub_desc = (
                                        orig_sub_lines[k]
                                        if len(orig_sub_lines) == n_sub
                                        else (
                                            f"{orig_sub_lines[0]} {orig_sub_lines[k + 1]}".strip()
                                            if len(orig_sub_lines) == n_sub + 1
                                            else ""
                                        )
                                    )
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
                                        orig_desc_v=orig_sub_desc,
                                        desc_gap_joined=desc_gap_flag,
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
                            force_qty_unr = (not force_qty_unv) and (qty_meta.get("status") == "AMBIGUOUS_FRAGMENTS")
                            force_rate_none = len(rate_lines) > 1 or rate_meta.get("status") == "AMBIGUOUS_FRAGMENTS"
                            force_amt_none = len(amt_lines) > 1 or amt_meta.get("status") == "AMBIGUOUS_FRAGMENTS"
                            if force_rate_none:
                                for tag in ("MULTILINE_CELL_UNVERIFIED" if len(rate_lines) > 1 else "UNVERIFIED_PDF_RATE", "UNVERIFIED_PDF_RATE"):
                                    if tag not in extra_anoms:
                                        extra_anoms.append(tag)
                            if force_amt_none:
                                for tag in ("MULTILINE_CELL_UNVERIFIED" if len(amt_lines) > 1 else "UNVERIFIED_PDF_AMOUNT", "UNVERIFIED_PDF_AMOUNT"):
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
                                force_qty_unreadable=force_qty_unr,
                                raw_qty_lines=qty_lines if force_qty_unv else None,
                                raw_qty_fragments=qty_meta.get("raw_fragments") or (qty_lines if force_qty_unv else None),
                                qty_reconstructed_from_geometry=qty_meta.get("status") == "RECONSTRUCTED_FROM_GEOMETRY",
                                extra_anomalies=extra_anoms,
                                force_rate_none=force_rate_none,
                                force_amt_none=force_amt_none,
                                orig_desc_v=orig_desc_v,
                                desc_gap_joined=desc_gap_flag,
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

                        force_qty_unr_single = qty_meta.get("status") == "AMBIGUOUS_FRAGMENTS"
                        force_rate_none_single = rate_meta.get("status") == "AMBIGUOUS_FRAGMENTS"
                        force_amt_none_single = amt_meta.get("status") == "AMBIGUOUS_FRAGMENTS"
                        if force_rate_none_single and "UNVERIFIED_PDF_RATE" not in extra_null_qty_anoms:
                            extra_null_qty_anoms.append("UNVERIFIED_PDF_RATE")
                        if force_amt_none_single and "UNVERIFIED_PDF_AMOUNT" not in extra_null_qty_anoms:
                            extra_null_qty_anoms.append("UNVERIFIED_PDF_AMOUNT")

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
                            rate_raw="" if force_rate_none_single else (rate_lines[0] if rate_lines else ""),
                            amt_raw="" if force_amt_none_single else (amt_lines[0] if amt_lines else ""),
                            force_qty_unreadable=force_qty_unr_single,
                            force_rate_none=force_rate_none_single,
                            force_amt_none=force_amt_none_single,
                            raw_qty_fragments=qty_meta.get("raw_fragments"),
                            qty_reconstructed_from_geometry=qty_meta.get("status") == "RECONSTRUCTED_FROM_GEOMETRY",
                            extra_anomalies=extra_null_qty_anoms,
                            force_emit_missing_qty=force_emit_null_qty,
                            orig_desc_v=orig_desc_v,
                            desc_gap_joined=desc_gap_flag,
                        )
                        if emitted is not None:
                            last_item_row = emitted

            _flush_pending_parent()

    fitz_mod = _load_fitz()
    orig_mu_doc = fitz_mod.open(str(pdf_path)) if fitz_mod is not None else None
    mu_doc = orig_mu_doc
    try:
        if orig_mu_doc is not None and auto_repair_fonts:
            mu_doc, rep_meta = _repair_corrupted_pdf_fonts_in_memory(orig_mu_doc, fitz_mod)
            font_repair_report.update(rep_meta)
        has_repaired_doc = mu_doc is not None and orig_mu_doc is not None and mu_doc is not orig_mu_doc

        if _pdfplumber is not None:
            with _pdfplumber.open(str(pdf_path)) as pdf:
                page_words_cache: dict[int, Any] = {}
                orig_words_cache: dict[int, Any] = {}
                sec_state: dict[str, Any] = {
                    "canon_grid": [],
                    "page_tables": {},
                    "raw_tables_by_page": {},
                    "cell_meta_by_page": {},
                    "numeric_cols": set(),
                }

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
                        if orig_mu_doc is not None and idx < len(orig_mu_doc):
                            orig_p = orig_mu_doc[idx]
                            p_txt = (orig_p.get_text("text") or "").strip()
                            f_diag = _inspect_page_font_corruption(orig_mu_doc, orig_p, p_txt, font_cache)
                            if f_diag["corrupted"] and pno not in font_encoding_corrupted_pages:
                                font_encoding_corrupted_pages.append(pno)
                                if has_repaired_doc and mu_doc is not None:
                                    rep_p = mu_doc[idx]
                                    rep_txt = _normalize_arabic_text((rep_p.get_text("text") or "").strip())
                                    post_d = _inspect_page_font_corruption(mu_doc, rep_p, rep_txt, post_font_cache)
                                    if post_d["corrupted"] and pno not in post_repair_corrupted_pages:
                                        post_repair_corrupted_pages.append(pno)
                                elif pno not in post_repair_corrupted_pages:
                                    post_repair_corrupted_pages.append(pno)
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
                    sec_state["raw_tables_by_page"] = {}
                    sec_state["cell_meta_by_page"] = {}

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
                    eff_qty_i = remapped.get("qty_idx", qty_i)
                    eff_rate_i = remapped.get("rate_idx", rate_i)
                    eff_amt_i = remapped.get("amount_idx", amt_i)
                    sec_state["numeric_cols"] = {
                        ci for ci in (eff_qty_i, eff_rate_i, eff_amt_i) if ci is not None
                    }
                    sec_state["eff_expected_cols"] = int(remapped.get("expected_cols", expected_cols))
                    return remapped

                def _get_page_tables_plumber(idx: int) -> list[list[list[str]]]:
                    entries = sec_state["page_tables"].get(idx)
                    if entries is None:
                        top_tbls = _filter_nested_tables(pdf.pages[idx].find_tables() or [])
                        entries = [(t, *_compute_logical_col_spans(t)) for t in top_tbls]
                    canon_grid = sec_state["canon_grid"]
                    num_cols = sec_state.get("numeric_cols") or set()
                    mu_p = mu_doc[idx] if (mu_doc is not None and idx < len(mu_doc)) else None
                    orig_p = orig_mu_doc[idx] if (has_repaired_doc and orig_mu_doc is not None and idx < len(orig_mu_doc)) else None
                    extracted: list[list[list[str]]] = []
                    extracted_raw: list[list[list[str]]] = []
                    extracted_meta: list[dict[tuple[int, int], dict[str, Any]]] = []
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
                        tbl_meta: dict[tuple[int, int], dict[str, Any]] = {}
                        rows_tbl = _extract_table_rows_logical(
                            t_obj,
                            eff_sp,
                            eff_r2l,
                            mu_p,
                            page_words_cache,
                            idx,
                            numeric_col_indices=num_cols,
                            expected_cols_for_spacers=sec_state.get("eff_expected_cols", 0) if compact_spacers else 0,
                            eff_null_tokens=eff_null_tokens,
                            dec_comma_mode=dec_comma_mode,
                            apply_arabic_gap_join=True,
                            cell_meta_out=tbl_meta,
                        )
                        if rows_tbl:
                            extracted.append(rows_tbl)
                            extracted_meta.append(tbl_meta)
                            has_gap_join = any(m.get("arabic_gap_joined") for m in tbl_meta.values())
                            raw_src_p = orig_p if orig_p is not None else (mu_p if has_gap_join else None)
                            if raw_src_p is not None:
                                raw_cache = orig_words_cache if orig_p is not None else page_words_cache
                                raw_tbl = _extract_table_rows_logical(
                                    t_obj,
                                    eff_sp,
                                    eff_r2l,
                                    raw_src_p,
                                    raw_cache,
                                    idx,
                                    apply_arabic_gap_join=False,
                                )
                                extracted_raw.append(raw_tbl)
                            else:
                                extracted_raw.append([])
                    if any(extracted_raw):
                        sec_state["raw_tables_by_page"][idx] = extracted_raw
                    if extracted_meta:
                        sec_state["cell_meta_by_page"][idx] = extracted_meta
                    return extracted

                def _get_raw_page_tables_plumber(idx: int) -> list[list[list[str]]]:
                    return sec_state["raw_tables_by_page"].get(idx) or []

                def _get_page_cell_meta_plumber(idx: int) -> list[dict[tuple[int, int], dict[str, Any]]]:
                    return sec_state["cell_meta_by_page"].get(idx) or []

                _run_sections_over_pages(
                    len(pdf.pages),
                    _get_page_tables_plumber,
                    prepare_section=_prepare_section_plumber,
                    get_raw_page_tables=_get_raw_page_tables_plumber,
                    get_page_cell_meta=_get_page_cell_meta_plumber,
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

            def _fitz_tables(idx: int) -> list[list[list[Any]]]:
                if orig_mu_doc is not None and idx < len(orig_mu_doc):
                    orig_p = orig_mu_doc[idx]
                    p_txt = (orig_p.get_text("text") or "").strip()
                    f_diag = _inspect_page_font_corruption(orig_mu_doc, orig_p, p_txt, font_cache)
                    if f_diag["corrupted"] and (idx + 1) not in font_encoding_corrupted_pages:
                        font_encoding_corrupted_pages.append(idx + 1)
                        if has_repaired_doc and mu_doc is not None:
                            rep_p = mu_doc[idx]
                            rep_txt = _normalize_arabic_text((rep_p.get_text("text") or "").strip())
                            post_d = _inspect_page_font_corruption(mu_doc, rep_p, rep_txt, post_font_cache)
                            if post_d["corrupted"] and (idx + 1) not in post_repair_corrupted_pages:
                                post_repair_corrupted_pages.append(idx + 1)
                        elif (idx + 1) not in post_repair_corrupted_pages:
                            post_repair_corrupted_pages.append(idx + 1)
                mu_p = mu_doc[idx]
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
        if mu_doc is not None and mu_doc is not orig_mu_doc:
            mu_doc.close()
        if orig_mu_doc is not None:
            orig_mu_doc.close()

    # Optional Vision/OCR override merge (for PDFs whose broken fonts lack embedded FontFile2 cmaps)
    if isinstance(ocr_repair_overrides, dict):
        item_ovs = ocr_repair_overrides.get("items") or ocr_repair_overrides
        if isinstance(item_ovs, dict):
            ocr_applied = 0
            for row in rows_out:
                ov = (
                    item_ovs.get(row.master_boq_id)
                    or (item_ovs.get(f"{row.sheet_name}::{row.item_code}") if row.item_code else None)
                    or (item_ovs.get(row.item_code) if row.item_code else None)
                )
                if not isinstance(ov, dict):
                    continue
                new_desc = str(ov.get("raw_description") or ov.get("description") or "").strip()
                new_unit = str(ov.get("unit") or "").strip()
                changed_row = False
                if new_desc and new_desc != row.raw_description:
                    if not row.unrepaired_raw_description:
                        row.unrepaired_raw_description = row.raw_description
                    old_desc = row.raw_description
                    row.raw_description = new_desc
                    if old_desc and row.full_inherited_description.endswith(old_desc):
                        row.full_inherited_description = row.full_inherited_description[: -len(old_desc)] + new_desc
                    else:
                        row.full_inherited_description = f"[{row.sheet_name} > {row.parent_heading}] {new_desc}"
                    row.font_repair_method = "ocr_override"
                    changed_row = True
                if new_unit and new_unit != row.unit:
                    row.unit = new_unit
                    if not row.font_repair_method:
                        row.font_repair_method = "ocr_override"
                    changed_row = True
                if changed_row:
                    ocr_applied += 1
            if ocr_applied:
                font_repair_report["repaired"] = True
                font_repair_report["ocr_override_items_count"] = ocr_applied
                if font_repair_report.get("method") in ("", "none"):
                    font_repair_report["method"] = "ocr_override"

    # Normalize repair provenance (clear unrepaired_raw_description if identical to final repaired text)
    repaired_items_cnt = 0
    for row in rows_out:
        if row.unrepaired_raw_description and row.unrepaired_raw_description == row.raw_description:
            row.unrepaired_raw_description = ""
            row.font_repair_method = ""
        elif row.unrepaired_raw_description:
            repaired_items_cnt += 1

    if repaired_items_cnt > 0 and not font_repair_report.get("repaired"):
        font_repair_report["repaired"] = True
        if font_repair_report.get("method") in ("", "none"):
            font_repair_report["method"] = "arabic_glyph_gap_join"

    font_repair_report["corrupted_pages_before_repair"] = len(font_encoding_corrupted_pages)
    font_repair_report["corrupted_pages_after_repair"] = len(post_repair_corrupted_pages)
    font_repair_report["repaired_items_count"] = repaired_items_cnt

    if font_encoding_corrupted_pages:
        if font_repair_report.get("repaired") and not post_repair_corrupted_pages:
            font_warn = (
                f"Detected broken PDF font ToUnicode/Arabic glyph encoding on {len(font_encoding_corrupted_pages)} BOQ page(s); "
                f"auto-repaired {repaired_items_cnt} item(s) via {font_repair_report['method']} "
                f"(unrepaired raw text preserved in `unrepaired_raw_description`)."
            )
        else:
            font_warn = (
                f"Broken PDF font ToUnicode/Arabic glyph encoding detected on {len(font_encoding_corrupted_pages)} BOQ page(s) "
                f"({len(post_repair_corrupted_pages)} still require 300-DPI Vision/OCR verification, e.g. pages "
                f"{(post_repair_corrupted_pages or font_encoding_corrupted_pages)[:8]})."
            )
    else:
        font_warn = ""

    result = PDFBOQParseResult(
        rows_out,
        file_name=pdf_path.name,
        unverified_qty_rows=unverified_qty_rows,
        reconstructed_qty_rows=reconstructed_qty_rows,
        multiline_split_rows_count=multiline_split_rows_count,
        continuation_merged_count=continuation_merged_count,
        font_encoding_corrupted_pages=sorted(font_encoding_corrupted_pages),
        font_corruption_warning=font_warn,
        font_repair_summary=font_repair_report,
    )
    return result.to_dict() if return_report else result
