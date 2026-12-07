#!/usr/bin/env python3
"""Build the CharterQS logo family as dependency-free SVG (text converted to outlines).

The mark is the *datum target*: the quartered level symbol drawn on sections and
elevations, sitting on its datum line. The line doubles as the tail of a "Q".

Wordmarks are set in IBM Plex Sans / IBM Plex Sans Arabic (SIL Open Font License 1.1)
and converted to outlines with HarfBuzz shaping, so the SVGs render identically with
no font installed. Fonts are NOT committed; point --font-dir at a folder holding:

    IBMPlexSans-600.ttf  IBMPlexSansArabic-600.ttf

Usage:
    python brand/scripts/build_logo.py --font-dir ~/.fonts/plex
"""

from __future__ import annotations

import argparse
import json
from dataclasses import dataclass
from pathlib import Path

import uharfbuzz as hb
from fontTools.pens.boundsPen import BoundsPen
from fontTools.pens.svgPathPen import SVGPathPen
from fontTools.pens.transformPen import TransformPen
from fontTools.ttLib import TTFont

BRAND_DIR = Path(__file__).resolve().parent.parent
TOKENS = json.loads((BRAND_DIR / "tokens" / "tokens.json").read_text(encoding="utf-8"))


def tok(path: str) -> str:
    node = TOKENS
    for part in path.split("."):
        node = node[part]
    return node["$value"]


@dataclass(frozen=True)
class Palette:
    ring: str  # ring, datum line, south-west quadrant
    accent: str  # north-east quadrant
    word: str  # "Charter" / Arabic wordmark
    word_accent: str  # "QS"


LIGHT = Palette(tok("color.navy.900"), tok("color.brass.500"), tok("color.navy.900"), tok("color.brass.700"))
DARK = Palette(tok("color.paper.50"), tok("color.brass.400"), tok("color.paper.50"), tok("color.brass.300"))
MONO = Palette("currentColor", "currentColor", "currentColor", "currentColor")

# ---------------------------------------------------------------- mark geometry
# All lockups are drawn on a grid where the mark's outer radius R = 18 units.
R = 18.0
RING = 3.6  # ring thickness = R / 5
GAP = 2.4  # clear space between ring and quadrants
TAIL = 9.0  # datum line beyond the circle (R / 2)


def _f(v: float) -> str:
    s = f"{v:.2f}".rstrip("0").rstrip(".")
    return "0" if s == "-0" else s


def mark_svg(cx: float, cy: float, pal: Palette, *, r: float = R, ring: float = RING, gap: float = GAP,
             tail: float = TAIL, tail_dir: int = 1) -> str:
    """Datum target: ring + NE/SW quadrants + datum line tangent to the base of the ring."""
    ri = r - ring
    q = ri - gap
    ring_d = (
        f"M{_f(cx - r)} {_f(cy)}a{_f(r)} {_f(r)} 0 1 0 {_f(2 * r)} 0a{_f(r)} {_f(r)} 0 1 0 {_f(-2 * r)} 0z"
        f"M{_f(cx - ri)} {_f(cy)}a{_f(ri)} {_f(ri)} 0 1 1 {_f(2 * ri)} 0a{_f(ri)} {_f(ri)} 0 1 1 {_f(-2 * ri)} 0z"
    )
    ne = f"M{_f(cx)} {_f(cy)}V{_f(cy - q)}A{_f(q)} {_f(q)} 0 0 1 {_f(cx + q)} {_f(cy)}z"
    sw = f"M{_f(cx)} {_f(cy)}V{_f(cy + q)}A{_f(q)} {_f(q)} 0 0 1 {_f(cx - q)} {_f(cy)}z"
    parts = [f'<path fill="{pal.ring}" fill-rule="evenodd" d="{ring_d}"/>',
             f'<path fill="{pal.accent}" d="{ne}"/>',
             f'<path fill="{pal.ring}" d="{sw}"/>']
    if tail > 0:
        x0, x1 = (cx, cx + r + tail) if tail_dir > 0 else (cx - r - tail, cx)
        parts.append(f'<path fill="{pal.ring}" d="M{_f(x0)} {_f(cy + r - ring)}H{_f(x1)}V{_f(cy + r)}H{_f(x0)}z"/>')
    return "".join(parts)


# ---------------------------------------------------------------- text to outlines
class Shaper:
    def __init__(self, font_path: Path) -> None:
        blob = hb.Blob.from_file_path(str(font_path))
        self.hb_font = hb.Font(hb.Face(blob))
        self.tt = TTFont(str(font_path))
        self.glyphset = self.tt.getGlyphSet()
        self.upm = self.tt["head"].unitsPerEm
        self.order = self.tt.getGlyphOrder()

    def runs(self, text: str, size: float, x: float, baseline: float, *, tracking: float = 0.0,
             direction: str = "ltr", colour_of=lambda cluster: "") -> tuple[list[tuple[str, str]], float]:
        """Return [(colour, path_d)] and the advance width in user units."""
        buf = hb.Buffer()
        buf.add_str(text)
        buf.guess_segment_properties()
        buf.direction = direction
        hb.shape(self.hb_font, buf, {"kern": True, "liga": True})
        scale = size / self.upm
        pen_x = 0.0
        by_colour: dict[str, SVGPathPen] = {}
        bounds = BoundsPen(self.glyphset)
        for info, pos in zip(buf.glyph_infos, buf.glyph_positions):
            colour = colour_of(info.cluster)
            svg_pen = by_colour.setdefault(colour, SVGPathPen(self.glyphset, ntos=lambda v: f"{v:.2f}".rstrip("0").rstrip(".")))
            gx = x + (pen_x + pos.x_offset) * scale
            gy = baseline - pos.y_offset * scale
            glyph = self.glyphset[self.order[info.codepoint]]
            glyph.draw(TransformPen(svg_pen, (scale, 0, 0, -scale, gx, gy)))
            glyph.draw(TransformPen(bounds, (scale, 0, 0, -scale, gx, gy)))
            pen_x += pos.x_advance + tracking * self.upm
        self.ink = bounds.bounds  # (xmin, ymin, xmax, ymax) of the last run, in user units
        width = (pen_x - tracking * self.upm) * scale
        return [(c, p.getCommands()) for c, p in by_colour.items()], width


def svg_doc(w: float, h: float, body: str, title: str, *, extra_style: str = "") -> str:
    style = f"<style>{extra_style}</style>" if extra_style else ""
    return (
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {_f(w)} {_f(h)}" width="{_f(w * 4)}" height="{_f(h * 4)}" '
        f'role="img" aria-label="{title}"><title>{title}</title>{style}{body}</svg>\n'
    )


def build(font_dir: Path, out: Path) -> list[str]:
    latin = Shaper(font_dir / "IBMPlexSans-600.ttf")
    arabic = Shaper(font_dir / "IBMPlexSansArabic-600.ttf")
    out.mkdir(parents=True, exist_ok=True)
    written: list[str] = []

    def write(name: str, content: str) -> None:
        (out / name).write_text(content, encoding="utf-8")
        written.append(name)

    pad = 6.0  # clear space inside the artboard (the full clear-space rule is R, see BRAND.md)
    # --- mark only
    side = 2 * R + TAIL + 2 * pad
    for suffix, pal in (("", LIGHT), ("-reversed", DARK), ("-mono", MONO)):
        body = mark_svg(pad + R, pad + R, pal)
        write(f"charterqs-mark{suffix}.svg", svg_doc(side, 2 * R + 2 * pad, body, "CharterQS"))

    # --- favicon: optimised for 16 px / 32 px; heavier ring, no gap, adapts to OS theme
    fav = mark_svg(14.0, 16.0, Palette("var(--r)", "var(--a)", "", ""), r=13.0, ring=3.4, gap=0.0, tail=4.0)
    fav_style = (f":root{{--r:{LIGHT.ring};--a:{LIGHT.accent}}}"
                 f"@media (prefers-color-scheme:dark){{:root{{--r:{DARK.ring};--a:{DARK.accent}}}}}")
    write("favicon.svg", '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 32 32" width="32" height="32">'
          f"<style>{fav_style}</style>{fav}</svg>\n")

    # --- English horizontal lockup: wordmark baseline sits on the datum line
    cap = 0.698
    size_en = (R * 1.42) / cap  # cap height = 1.42 R (about 70 % of the mark height)
    baseline = pad + 2 * R
    text_x = pad + 2 * R + TAIL + R * 0.30
    qs_start = len("Charter")

    def en_lockup(pal: Palette) -> tuple[str, float]:
        runs, wdt = latin.runs("CharterQS", size_en, text_x, baseline, tracking=-0.012,
                               colour_of=lambda c: pal.word_accent if c >= qs_start else pal.word)
        body = mark_svg(pad + R, pad + R, pal) + "".join(f'<path fill="{c}" d="{d}"/>' for c, d in runs)
        return body, text_x + wdt + pad

    for suffix, pal in (("", LIGHT), ("-reversed", DARK), ("-mono", MONO)):
        body, w = en_lockup(pal)
        write(f"charterqs-logo{suffix}.svg", svg_doc(w, 2 * R + 2 * pad + 2, body, "CharterQS"))

    # --- Arabic horizontal lockup (RTL): mark on the right, datum line runs toward the text
    size_ar = size_en * 1.08
    ar_text = "تشارتر كيو إس"
    arabic.runs(ar_text, size_ar, 0, 0, direction="rtl")
    ar_ink_min, ar_ink_max = arabic.ink[0], arabic.ink[2]
    ar_w = ar_ink_max - ar_ink_min
    ar_desc = size_ar * 0.42  # room for descenders (ر و) below the datum line
    ar_top = pad + 0.0

    def ar_lockup(pal: Palette) -> tuple[str, float]:
        x0 = pad - ar_ink_min
        mark_cx = pad + ar_w + R * 0.45 + TAIL + R
        runs, _ = arabic.runs(ar_text, size_ar, x0, ar_top + 2 * R, direction="rtl", colour_of=lambda c: pal.word)
        body = "".join(f'<path fill="{c}" d="{d}"/>' for c, d in runs)
        body += mark_svg(mark_cx, ar_top + R, pal, tail_dir=-1)
        return body, mark_cx + R + pad

    for suffix, pal in (("", LIGHT), ("-reversed", DARK), ("-mono", MONO)):
        body, w = ar_lockup(pal)
        write(f"charterqs-logo-ar{suffix}.svg", svg_doc(w, 2 * R + ar_desc + 2 * pad, body, "تشارتر كيو إس"))

    # --- Bilingual stacked lockup: English line over Arabic line, shared mark
    def bi_lockup(pal: Palette) -> tuple[str, float, float]:
        runs_en, w_en = latin.runs("CharterQS", size_en, text_x, baseline, tracking=-0.012,
                                   colour_of=lambda c: pal.word_accent if c >= qs_start else pal.word)
        size_ar2 = size_en * 0.62
        latin.runs("CharterQS", size_en, text_x, baseline, tracking=-0.012)
        en_ink_right = latin.ink[2]
        arabic.runs(ar_text, size_ar2, 0, 0, direction="rtl")
        ar_base = baseline + size_ar2 * 1.25
        ar_x = en_ink_right - arabic.ink[2]  # right-align Arabic ink with the English ink
        runs_ar, _ = arabic.runs(ar_text, size_ar2, ar_x, ar_base, direction="rtl", colour_of=lambda c: pal.word)
        body = mark_svg(pad + R, pad + R, pal)
        body += "".join(f'<path fill="{c}" d="{d}"/>' for c, d in runs_en + runs_ar)
        return body, text_x + w_en + pad, ar_base + size_ar2 * 0.45 + pad

    for suffix, pal in (("", LIGHT), ("-reversed", DARK)):
        body, w, h = bi_lockup(pal)
        write(f"charterqs-lockup-bilingual{suffix}.svg", svg_doc(w, h, body, "CharterQS · تشارتر كيو إس"))
    return written


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--font-dir", type=Path, required=True)
    ap.add_argument("--out", type=Path, default=BRAND_DIR / "logo")
    args = ap.parse_args()
    for name in build(args.font_dir.expanduser(), args.out):
        print(f"[OK] {args.out / name}")


if __name__ == "__main__":
    main()
