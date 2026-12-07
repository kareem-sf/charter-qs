#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""Deterministic English / Arabic number-words reader for words-versus-figures checks.

Canonical copy lives in consultant/skills/tender-evaluation-report/scripts/ and is vendored byte-for-byte by
scripts/sync_skills.py (COMPANION_CLI_VENDORS) into subcontractor/skills/subcontract-terms-risk-review/scripts/.

Bid forms, letters of tender and contract clauses state amounts and periods twice, in words and in figures
("Kenya Shillings One Million ... (1,000,000.00)", "within five (10) business days"). This module only READS the
words exactly; it never decides which of the two governs. When the two readings differ the calling engine raises a
DOCUMENT_CONFLICT question that shows both cited values, and the governing rule comes from the bidding documents
(for example "if there is a discrepancy between words and figures, the amount in words shall prevail") or from the
Engineer. A phrase that cannot be read unambiguously returns None and is asked, never guessed.
"""

from __future__ import annotations

import re
import unicodedata
from decimal import Decimal
from typing import Any

_EN_UNITS = {
    "zero": 0, "one": 1, "two": 2, "three": 3, "four": 4, "five": 5, "six": 6, "seven": 7, "eight": 8, "nine": 9,
    "ten": 10, "eleven": 11, "twelve": 12, "thirteen": 13, "fourteen": 14, "fifteen": 15, "sixteen": 16,
    "seventeen": 17, "eighteen": 18, "nineteen": 19,
}
_EN_TENS = {"twenty": 20, "thirty": 30, "forty": 40, "fourty": 40, "fifty": 50, "sixty": 60, "seventy": 70,
            "eighty": 80, "ninety": 90}
_EN_SCALES = {"thousand": 10 ** 3, "lakh": 10 ** 5, "lakhs": 10 ** 5, "lac": 10 ** 5, "million": 10 ** 6,
              "crore": 10 ** 7, "crores": 10 ** 7, "billion": 10 ** 9, "trillion": 10 ** 12}
_EN_JOIN = {"and"}

# Arabic words are compared after _ar_norm (no diacritics / tatweel, unified alef, taa marbuta -> haa, alef maqsura -> yaa).
_AR_UNITS = {
    "صفر": 0, "واحد": 1, "واحده": 1, "احد": 1, "احدي": 1, "اثنان": 2, "اثنين": 2, "اثنتان": 2, "اثنتين": 2, "اثنا": 2,
    "اثني": 2, "ثلاث": 3, "ثلاثه": 3, "اربع": 4, "اربعه": 4, "خمس": 5, "خمسه": 5, "ست": 6, "سته": 6, "سبع": 7,
    "سبعه": 7, "ثمان": 8, "ثماني": 8, "ثمانيه": 8, "تسع": 9, "تسعه": 9,
}
_AR_TEN = {"عشر", "عشره"}  # 10 alone, or the second word of 11..19 ("ثلاثة عشر" = 13)
_AR_TENS = {
    "عشرون": 20, "عشرين": 20, "ثلاثون": 30, "ثلاثين": 30, "اربعون": 40, "اربعين": 40, "خمسون": 50, "خمسين": 50,
    "ستون": 60, "ستين": 60, "سبعون": 70, "سبعين": 70, "ثمانون": 80, "ثمانين": 80, "تسعون": 90, "تسعين": 90,
}
_AR_HUNDREDS = {"مائه": 100, "مئه": 100, "مايه": 100, "مائتان": 200, "مائتين": 200, "مئتان": 200, "مئتين": 200,
                "مائتا": 200, "مئتا": 200, "مائتي": 200, "مئتي": 200}
for _w, _v in (("ثلاث", 3), ("اربع", 4), ("خمس", 5), ("ست", 6), ("سبع", 7), ("ثمان", 8), ("تسع", 9)):
    for _h in ("مائه", "مئه"):
        _AR_HUNDREDS[_w + _h] = _v * 100
_AR_SCALES = {"الف": 10 ** 3, "الاف": 10 ** 3, "مليون": 10 ** 6, "ملايين": 10 ** 6, "مليار": 10 ** 9, "مليارات": 10 ** 9,
              "بليون": 10 ** 9}
_AR_DUAL_SCALES = {"الفان": 2 * 10 ** 3, "الفين": 2 * 10 ** 3, "مليونان": 2 * 10 ** 6, "مليونين": 2 * 10 ** 6,
                   "ملياران": 2 * 10 ** 9, "مليارين": 2 * 10 ** 9,
                   # construct state before a noun ("ألفا ريال", "مليونا درهم")
                   "الفا": 2 * 10 ** 3, "الفي": 2 * 10 ** 3, "مليونا": 2 * 10 ** 6, "مليوني": 2 * 10 ** 6, "مليارا": 2 * 10 ** 9}
_HALF = {"half", "نصف"}
_AR_JOIN = {"و"}

_ARABIC_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹٫٬", "01234567890123456789.,")
_DIACRITICS = re.compile(r"[ً-ٰٟـ]")


def _ar_norm(tok: str) -> str:
    t = _DIACRITICS.sub("", tok)
    t = re.sub("[أإآٱ]", "ا", t)
    return t.replace("ة", "ه").replace("ى", "ي")


def normalize(text: str) -> str:
    """NFKC (ligatures such as 'ﬁ' become 'fi'), Arabic-Indic digits to ASCII, whitespace collapsed."""
    t = unicodedata.normalize("NFKC", text or "").translate(_ARABIC_DIGITS)
    return re.sub(r"\s+", " ", t).strip()


def _classify(tok: str) -> tuple[str, int] | None:
    """('unit'|'tens'|'hundred'|'hundreds'|'scale'|'dual_scale'|'join', value) or None for a non-number word."""
    low = tok.casefold()
    if low in _EN_UNITS:
        return "unit", _EN_UNITS[low]
    if low in _EN_TENS:
        return "tens", _EN_TENS[low]
    if low == "hundred":
        return "hundred", 100
    if low in _EN_SCALES:
        return "scale", _EN_SCALES[low]
    if low in _EN_JOIN:
        return "join", 0
    if low in ("a", "an"):
        return "article", 0
    ar = _ar_norm(tok)
    if low in _HALF or ar in _HALF or (ar.startswith("و") and ar[1:] in _HALF):
        return "half", 0
    if ar in _AR_JOIN:
        return "join", 0
    for cand in (ar, ar[1:] if ar.startswith("و") and len(ar) > 1 else None):
        if not cand:
            continue
        if cand in _AR_UNITS:
            return "unit", _AR_UNITS[cand]
        if cand in _AR_TEN:
            return "ar_ten", 10
        if cand in _AR_TENS:
            return "tens", _AR_TENS[cand]
        if cand in _AR_HUNDREDS:
            return ("hundred", 100) if _AR_HUNDREDS[cand] == 100 else ("hundreds", _AR_HUNDREDS[cand])
        if cand in _AR_SCALES:
            return "scale", _AR_SCALES[cand]
        if cand in _AR_DUAL_SCALES:
            return "dual_scale", _AR_DUAL_SCALES[cand]
    return None


def tokens(text: str) -> list[str]:
    return [t for t in re.split(r"[\s\-‐–,;:]+", normalize(text)) if t]


def _value(seq: list[tuple[str, int]]) -> int | None:
    """Exact value of one run of number words, or None when the run is not a well-formed cardinal number."""
    words = [s for s in seq if s[0] not in ("join", "article")]
    if not words:
        return None
    if words[-1][0] == "half":
        # "one million and a half" / "مليون ونصف": half of the scale it follows; anything else is not a cardinal number
        base = words[:-1]
        if not base or base[-1][0] not in ("scale", "dual_scale"):
            return None
        whole = _value(base)
        scale = base[-1][1] if base[-1][0] == "scale" else base[-1][1] // 2
        return None if whole is None else whole + scale // 2
    if any(k == "half" for k, _ in words):
        return None
    total, current = 0, 0
    last_scale = None
    prev = None
    for kind, val in words:
        if kind == "unit":
            if prev in ("unit", "ar_ten"):  # "five ten", "five five": not a cardinal number
                return None
            current += val
        elif kind == "ar_ten":
            if prev not in (None, "unit") or (prev == "unit" and current % 100 >= 10):
                return None
            current += val
        elif kind == "tens":
            if prev == "tens":
                return None
            current += val
        elif kind == "hundred":
            current = (current if current else 1) * 100 if current < 10 else current + 100
        elif kind == "hundreds":
            current += val
        elif kind in ("scale", "dual_scale"):
            if last_scale is not None and val >= last_scale:
                return None  # "five thousand two million": not a cardinal number
            if kind == "dual_scale":
                if current:
                    return None  # a dual ("الفان" = 2000) takes no multiplier
                total += val
            else:
                total += (current if current else 1) * val
            current = 0
            last_scale = val
        prev = kind
    return total + current


def words_value(text: str) -> int | None:
    """Integer value of a phrase made only of number words ('One Hundred and Twenty-Five', 'ثلاثة وعشرون')."""
    seq = []
    for tok in tokens(text):
        c = _classify(tok)
        if c is None:
            return None
        seq.append(c)
    return _value(seq)


def _fmt(d: Decimal) -> str:
    return format(d.normalize(), "f")


def amount_in_words(text: str, minor_unit_decimals: int, minor_unit_words: tuple[str, ...] | list[str] = ()) -> Decimal | None:
    """Money stated in words. Number-word runs separated by other words (currency names, 'only', 'cents') are read as
    major units then minor units ('... Dollars and Fifty Cents'); a written fraction 'and 50/100' is read exactly.
    `minor_unit_words` (as written on the form, e.g. ["cents"]) splits "... Thousand and Fifty Cents": the number words
    after the last 'and' before that word are the minor part. Anything else (three runs, a minor part not below one
    major unit) returns None so the engine asks."""
    t = normalize(text)
    # "1.5 million", "2 مليون": a numeral followed by a scale word is the numeral times the scale, exactly.
    mixed = re.fullmatch(r"\D*?(\d[\d,]*(?:\.\d+)?)\s+(\S+)(?:\s+\D*)?", t)
    if mixed:
        sc = _classify(mixed.group(2))
        if sc is not None and sc[0] == "scale" and not re.search(r"\d", t[mixed.end(2):]):
            return Decimal(mixed.group(1).replace(",", "")) * sc[1]
    frac = None
    m = re.search(r"(\d+)\s*/\s*(100|1000|10)\b", t)
    if m:
        frac = Decimal(m.group(1)) / Decimal(m.group(2))
        t = (t[: m.start()] + " " + t[m.end():]).strip()
    minor_set = {w.casefold() for w in minor_unit_words}
    runs: list[list[tuple[str, int]]] = []
    cur: list[tuple[str, int]] = []
    for tok in tokens(t):
        c = _classify(tok)
        if c is None and tok.casefold() in minor_set and cur:
            joins = [i for i, x in enumerate(cur) if x[0] == "join"]
            if joins and joins[-1] > 0:  # "... Thousand and Fifty Cents": split at the last 'and'
                runs.append(cur[: joins[-1]])
                cur = cur[joins[-1] + 1:]
        if c is None:
            if any(k != "join" for k, _ in cur):
                runs.append(cur)
            cur = []
            continue
        if c[0] == "join" and not cur:
            continue
        cur.append(c)
    if any(k != "join" for k, _ in cur):
        runs.append(cur)
    vals = [_value(r) for r in runs]
    if not vals or any(v is None for v in vals) or len(vals) > 2:
        return None
    major = Decimal(vals[0])
    if len(vals) == 2:
        # A second run is a minor-unit amount only when the form's own minor-unit word follows it; otherwise it may be
        # a per-unit figure in the description ("... at five dollars per metre"): not read, asked.
        if frac is not None:
            return None
        toks = tokens(t)
        isnum = [_classify(tok) is not None and _classify(tok)[0] not in ("join", "article") for tok in toks]
        ends = [i for i in range(len(toks)) if isnum[i] and (i + 1 == len(toks) or not isnum[i + 1])]
        after = [toks[i + 1].casefold() if i + 1 < len(toks) else "" for i in ends]
        if minor_set:
            if not any(tok.casefold() in minor_set for tok in toks[ends[-1] + 1:]):
                return None
        elif len(after) >= 2 and after[-1] == after[0]:
            # "Twelve Thousand Dollars at five dollars per metre": the second figure is in the major unit again
            # (a per-unit figure in the description), not a minor-unit amount: not read, asked.
            return None
        minor = Decimal(vals[1])
        if minor_unit_decimals <= 0 or minor >= Decimal(10) ** minor_unit_decimals:
            return None
        return major + minor.scaleb(-minor_unit_decimals)
    return major + (frac or Decimal(0))


_FIG = r"\d[\d,]*(?:\.\d+)?"
_PAIR_WORDS_FIG = re.compile(r"([^\d()\[\]]{1,160}?)\(\s*(" + _FIG + r")\s*\)")
_PAIR_FIG_WORDS = re.compile(r"(?<![\w.])(" + _FIG + r")\s*\(\s*([^\d()]{2,120}?)\s*\)")


def _trailing_number_words(chunk: str) -> str:
    """The longest run of number words that ends the chunk ('within five ' -> 'five')."""
    toks = re.split(r"(\s+)", chunk.rstrip())
    words = [w for w in toks if w.strip()]
    keep: list[str] = []
    for w in reversed(words):
        parts = [p for p in re.split(r"[\-‐–]", w) if p]
        if parts and all(_classify(p) is not None for p in parts):
            keep.insert(0, w)
        else:
            break
    while keep and _classify(keep[0]) is not None and _classify(keep[0])[0] == "join":
        keep.pop(0)
    return " ".join(keep)


def word_figure_pairs(text: str) -> list[dict[str, Any]]:
    """Every 'words (figures)' or 'figures (words)' pair in a text, with both readings and whether they agree."""
    t = normalize(text)
    out: list[dict[str, Any]] = []
    for m in _PAIR_WORDS_FIG.finditer(t):
        w = _trailing_number_words(m.group(1))
        if not w:
            continue
        wv = words_value(w)
        fv = Decimal(m.group(2).replace(",", ""))
        if wv is None:
            continue
        out.append({"words": w, "figures": m.group(2), "words_value": str(wv), "figures_value": _fmt(fv),
                    "agree": Decimal(wv) == fv, "excerpt": t[max(0, m.end() - len(w) - len(m.group(2)) - 30): m.end() + 40]})
    for m in _PAIR_FIG_WORDS.finditer(t):
        wv = words_value(m.group(2))
        if wv is None:
            continue
        fv = Decimal(m.group(1).replace(",", ""))
        out.append({"words": m.group(2), "figures": m.group(1), "words_value": str(wv), "figures_value": _fmt(fv),
                    "agree": Decimal(wv) == fv, "excerpt": t[max(0, m.start() - 30): m.end() + 40]})
    return out


def ends_with_number_words(text: str) -> bool:
    """True when a text ends with a number word, so a following '(10)' is its figure, not a new clause label."""
    w = _trailing_number_words(normalize(text))
    return bool(w) and words_value(w) is not None
