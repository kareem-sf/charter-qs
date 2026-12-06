#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "openpyxl>=3.1.2",
# ]
# ///
"""CharterQS v2.0 — 100% Zero-Hardcode Two-Pass Agentic Excel BOQ Engine.

Architecture:
- Pass 1 (`probe_workbook_structure`): Pure structural & statistical X-ray of any Excel workbook
  (sheets, hidden states, merged cell coordinates, ECMA-376 formula errors, column data-type
  distributions, and top/middle/bottom row samples) with ZERO linguistic or template hardcodes.
- Agent Brain (Host LLM): Inspects the structural X-ray in any language or layout and synthesizes
  a project-specific `WorkbookSchemaContract` JSON (resolving ambiguities with the Engineer via EITL).
- Pass 2 (`parse_boq_with_schema`): Executes the Agent's schema contract deterministically across
  tens of thousands of rows using exact `Decimal` arithmetic, hierarchy/preamble inheritance,
  headless LibreOffice formula verification, and automatic `reconciliation_diagnostics`.
"""

from __future__ import annotations

import ast
import hashlib
import math
import os
import re
import shutil
import subprocess
import tempfile
import zipfile
from collections import Counter
from dataclasses import asdict, dataclass, field
from decimal import ROUND_DOWN, ROUND_HALF_EVEN, ROUND_HALF_UP, ROUND_UP, Decimal, InvalidOperation
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter

from qs_eitl import EXIT_NEEDS_ENGINEER, FactBook, NeedsEngineer, Question, _ask_order, _source_problem

# ECMA-376 / ISO-29500 standard spreadsheet formula error literals (file-format specification, not domain language)
EXCEL_ERROR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "Err:")

FONT_HEADER = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
# House identity (brand/OUTPUTS.md): table headers on Datum Ink 900. Applied only to workbooks CharterQS generates,
# never to a client's file.
BRAND_PRIMARY_HEX = "0E1B2C"
BRAND_ACCENT_HEX = "8A5F12"
FONT_SECTION = Font(name="Calibri", size=10, bold=True, color=BRAND_PRIMARY_HEX)
FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")
FONT_FORMULA = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")

FILL_NAVY = PatternFill("solid", fgColor=BRAND_PRIMARY_HEX)
FILL_SECTION = PatternFill("solid", fgColor="E8EEF5")
FILL_INPUT = PatternFill("solid", fgColor="FFFDF0")
FILL_ALERT = PatternFill("solid", fgColor="FDE8E8")
FILL_BEST = PatternFill("solid", fgColor="E6F4EA")

THIN_BORDER_SIDE = Side(border_style="thin", color="D0D7DE")
GRID_BORDER = Border(
    left=THIN_BORDER_SIDE, right=THIN_BORDER_SIDE, top=THIN_BORDER_SIDE, bottom=THIN_BORDER_SIDE
)


_ARABIC_DIGITS_MAP = str.maketrans(
    "٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹٫٬",
    "01234567890123456789.,",
)
_INVISIBLE_BIDI_RE = re.compile(r"[​-‏‪-‮⁦-⁩﻿  ]")
_SCI_NOTATION_RE = re.compile(r"^(?:\d+(?:\.\d*)?|\.\d+)[eE][+-]?\d+$")
# A run of non-digit characters glued to a number (e.g. "R180 000,00", "KShs 1,250.00", "1,250.00 EGP"). Used ONLY
# to *report* an undeclared token as a candidate for the Engineer; it never strips anything by itself.
_UNDECLARED_PREFIX_RE = re.compile(r"^([^\d\s+\-(),.%][^\d\s+\-(),%]{0,7})\s*(.+)$")
_UNDECLARED_SUFFIX_RE = re.compile(r"^(.+?[\d)])\s*([^\d\s+\-(),.%][^\d\s+\-(),%]{0,7})$")

# Decimal-separator conventions:
#   "true"  -> comma is the decimal mark, dot / space group thousands  ("1.250,50", "165 315,00")
#   "false" -> dot is the decimal mark, comma / space group thousands   ("1,250.50", "29,67,560.00")
#   "auto"  -> no convention declared: only strings that can be read ONE way are parsed. "1,250" or "1.250"
#              (one separator followed by exactly three digits) is ambiguous (1250 or 1.25) and is refused.
# Text read from a tender document is parsed with the bill's declared convention, or "auto" when none is declared
# (the schema engines always pass it). `to_decimal()` called without a convention parses CharterQS's own config/JSON
# values, whose decimal mark is the dot by definition of the format (JSON numbers) - that is "false".
DECIMAL_COMMA_MODES = ("auto", "true", "false")
CONFIG_DECIMAL_MODE = "false"


def _norm_currency_tokens(currency_tokens: Any) -> tuple[str, ...]:
    if not currency_tokens:
        return ()
    if isinstance(currency_tokens, str):
        currency_tokens = [currency_tokens]
    toks = {str(t).strip() for t in currency_tokens if str(t).strip()}
    # Longest first so "US$" is tried before "$" and "KShs" before "KSh".
    return tuple(sorted(toks, key=lambda t: (-len(t), t)))


def _strip_declared_currency(text: str, tokens: tuple[str, ...]) -> tuple[str, bool]:
    """Strip at most one *declared* currency token (exact, case-sensitive) as a prefix or a suffix."""
    for tok in tokens:
        if text.startswith(tok):
            rest = text[len(tok) :]
            if rest and (rest[0] in " \t+-(." or rest[0].isdigit()):
                return rest.strip(), True
        if text.endswith(tok):
            head = text[: -len(tok)]
            if head and (head[-1] in " \t)-" or head[-1].isdigit()):
                return head.strip(), True
    return text, False


def _valid_grouping(parts: list[str]) -> bool:
    """Digit groups between thousands separators: 1-3 leading digits, a 3-digit last group, 2/3-digit middles."""
    return (
        len(parts) >= 2
        and 1 <= len(parts[0]) <= 3
        and len(parts[-1]) == 3
        and all(p.isdigit() for p in parts)
        and all(len(p) in (2, 3) for p in parts[1:-1])
    )


def _resolve_separators(core: str, mode: str) -> tuple[str | None, str | None]:
    """Return (plain decimal string, issue). `core` holds only digits, ',' and '.'."""
    has_c, has_d = "," in core, "." in core
    if mode in ("true", "false"):
        dec, grp = (",", ".") if mode == "true" else (".", ",")
        bad = "CONTRADICTS_DECLARED_DECIMAL_COMMA" if mode == "true" else "CONTRADICTS_DECLARED_DECIMAL_POINT"
        if core.count(dec) > 1:
            return None, bad
        int_part, _, frac = core.partition(dec)
        if dec in core and not frac:
            return None, bad
        if grp in frac:
            return None, bad
        if grp in int_part and not _valid_grouping(int_part.split(grp)):
            return None, bad
        return int_part.replace(grp, "") + (f".{frac}" if frac else ""), None
    # auto: unambiguous strings only
    if has_c and has_d:
        dec = "," if core.rfind(",") > core.rfind(".") else "."
        grp = "." if dec == "," else ","
        if core.count(dec) > 1:
            return None, "MALFORMED_NUMBER"
        return core.replace(grp, "").replace(dec, "."), None
    sep = "," if has_c else ("." if has_d else "")
    if not sep:
        return core, None
    parts = core.split(sep)
    if len(parts) > 2:
        # A repeated separator can only be digit grouping: Western 3-digit or South-Asian 2-digit middle groups.
        if _valid_grouping(parts):
            return "".join(parts), None
        return None, "MALFORMED_NUMBER"
    int_part, frac = parts
    if not frac:
        return None, "MALFORMED_NUMBER"
    if len(frac) == 3 and 1 <= len(int_part) <= 3 and not int_part.startswith("0"):
        return None, "AMBIGUOUS_DECIMAL_SEPARATOR"
    return f"{int_part or '0'}.{frac}", None


def _parse_clean(cleaned: str, mode: str, tokens: tuple[str, ...]) -> tuple[Decimal | None, str | None]:
    neg = False
    has_sign = False
    has_currency = False

    # Leading sign immediately before a declared currency prefix, e.g. "-SAR 1,250.50"
    if tokens and cleaned[0] in "+-":
        _rest, ok = _strip_declared_currency(cleaned[1:].lstrip(), tokens)
        if ok:
            neg = cleaned[0] == "-"
            has_sign = True
            cleaned = cleaned[1:].strip()

    if tokens:
        cleaned, has_currency = _strip_declared_currency(cleaned, tokens)
    if not cleaned:
        return None, None

    # Accounting parentheses negative: "(25,000.00)", "(SAR 1,250.50)"
    if cleaned.startswith("(") and cleaned.endswith(")") and len(cleaned) > 2:
        if has_sign:
            return None, None
        neg = True
        has_sign = True
        cleaned = cleaned[1:-1].strip()
        if tokens and not has_currency:
            cleaned, has_currency = _strip_declared_currency(cleaned, tokens)
        if not cleaned:
            return None, None

    # Trailing percentage sign: "15%" -> 15 (the figure, not a money value; never combined with a currency)
    if cleaned.endswith("%"):
        if has_currency:
            return None, None
        cleaned = cleaned[:-1].strip()
        if not cleaned:
            return None, None

    if cleaned[0] in "+-":
        if has_sign:
            return None, None
        neg = cleaned[0] == "-"
        has_sign = True
        cleaned = cleaned[1:].strip()
    elif cleaned.endswith("-"):
        if has_sign:
            return None, None
        neg = True
        has_sign = True
        cleaned = cleaned[:-1].strip()
    if not cleaned:
        return None, None

    if _SCI_NOTATION_RE.fullmatch(cleaned):
        try:
            d = Decimal(("-" if neg else "") + cleaned)
        except InvalidOperation:
            return None, None
        return (d, None) if d.is_finite() else (None, None)

    # Horizontal spaces used as digit grouping: "165 315,00" -> "165315,00" (only well-formed 3-digit groups)
    if re.search(r"[ \t]", cleaned) and re.fullmatch(r"\d[\d \t.,]*\d", cleaned):
        if not re.fullmatch(r"\d{1,3}(?:[ \t]\d{3})+(?:[.,]\d+)?", cleaned):
            return None, "MALFORMED_NUMBER"
        cleaned = re.sub(r"[ \t]+", "", cleaned)

    if not re.fullmatch(r"[\d.,]+", cleaned) or not any(ch.isdigit() for ch in cleaned):
        return None, None

    core, issue = _resolve_separators(cleaned, mode)
    if core is None:
        return None, issue
    try:
        d = Decimal(("-" if neg else "") + core)
    except InvalidOperation:
        return None, "MALFORMED_NUMBER"
    return (d, None) if d.is_finite() else (None, None)


def parse_number_text(
    val: Any,
    null_tokens: set[str] | None = None,
    decimal_comma_mode: str = CONFIG_DECIMAL_MODE,
    currency_tokens: Any = None,
) -> tuple[Decimal | None, str | None, str | None]:
    """Parse one cell value into an exact Decimal. Returns (value, issue, token).

    Nothing is guessed: a currency token is stripped only when the schema contract declared it (read from the
    document and cited), and a separator convention is applied only when declared. `issue` explains a refusal
    (`AMBIGUOUS_DECIMAL_SEPARATOR`, `UNDECLARED_CURRENCY_TOKEN` with the token found, ...) so the Agent can cite
    the document or ask the Engineer; it is None for a clean parse or for plain prose.
    """
    if val is None or isinstance(val, bool):
        return None, None, None
    if isinstance(val, Decimal):
        return (val, None, None) if val.is_finite() else (None, None, None)
    if isinstance(val, (int, float)):
        try:
            d = Decimal(str(val))
        except InvalidOperation:
            return None, None, None
        return (d, None, None) if d.is_finite() else (None, None, None)
    if not isinstance(val, str):
        return None, None, None
    mode = str(decimal_comma_mode or "auto").strip().lower()
    if mode not in DECIMAL_COMMA_MODES:
        raise ValueError(f"decimal_comma_mode must be one of {DECIMAL_COMMA_MODES}, got {decimal_comma_mode!r}")
    tokens = _norm_currency_tokens(currency_tokens)
    cleaned = _INVISIBLE_BIDI_RE.sub("", val).translate(_ARABIC_DIGITS_MAP).strip()
    if not cleaned or "\n" in cleaned or "\r" in cleaned:
        return None, None, None
    if null_tokens and cleaned.lower() in null_tokens:
        return None, None, None
    value, issue = _parse_clean(cleaned, mode, tokens)
    if value is not None or issue:
        return value, issue, None
    # Refused as prose: if one glued token would make it a clean number, report that token as an undeclared
    # candidate (with the cell it came from) for the Agent to cite or the Engineer to confirm. Never stripped here.
    for rx, tok_group in ((_UNDECLARED_PREFIX_RE, 1), (_UNDECLARED_SUFFIX_RE, 2)):
        m = rx.match(cleaned)
        if m:
            tok = m.group(tok_group)
            v2, _ = _parse_clean(cleaned, mode, _norm_currency_tokens([tok]))
            if v2 is not None:
                return None, "UNDECLARED_CURRENCY_TOKEN", tok
    return None, None, None


def to_decimal(
    val: Any,
    null_tokens: set[str] | None = None,
    decimal_comma_mode: str = CONFIG_DECIMAL_MODE,
    currency_tokens: Any = None,
) -> Decimal | None:
    """Exact Decimal of a cell value, or None. See `parse_number_text`: no undeclared currency, no separator guess."""
    return parse_number_text(val, null_tokens, decimal_comma_mode, currency_tokens)[0]


def emit_needs_engineer_with(err: NeedsEngineer, *, language: str | None = None, **result: Any) -> None:
    """The NEEDS_ENGINEER envelope (same shape and order as `qs_eitl.emit_needs_engineer`) plus the engine's own
    result, for engines that finished their analysis and still need a decision (a failed verification, a document
    conflict). Prints UTF-8 JSON and exits 3."""
    import json
    import sys

    ordered = _ask_order(err.missing)
    envelope = {
        "status": "NEEDS_ENGINEER",
        "exit_code": EXIT_NEEDS_ENGINEER,
        "rule": "No default, no guess, no probability: every fact is cited from the documents or confirmed by the Engineer.",
        "instruction_to_agent": (
            "First search the tender documents for each missing fact and cite it. Only if it is not written there, "
            "ask the Engineer ask_now (one question, in their language, options only from the documents), "
            "record the answer as an engineer-sourced fact, and re-run."
        ),
        "language": language,
        "missing_count": len(err.missing),
        "ask_now": ordered[0]["question"] if ordered else None,
        "missing": ordered,
        **result,
    }
    text = json.dumps(envelope, ensure_ascii=False, indent=2, default=str)
    buffer = getattr(sys.stdout, "buffer", None)
    if buffer is None:
        print(text)
    else:
        sys.stdout.flush()
        buffer.write((text + "\n").encode("utf-8"))
        buffer.flush()
    sys.exit(EXIT_NEEDS_ENGINEER)


# ---------------------------------------------------------------------------------------------------------------------
# Stated values: an amount written in words or in figures inside a description, a bid form or a letter.
# The lexicons below are DEFINITIONS (how English / Arabic write numbers; ISO-4217 codes and currency symbols), not
# project assumptions. They only find a value a document states so it can be compared EXACTLY with another value the
# same documents state; a difference is never resolved by the engine: it becomes a DOCUMENT_CONFLICT question.
# ---------------------------------------------------------------------------------------------------------------------
_EN_SMALL = {
    "zero": 0, "one": 1, "two": 2, "three": 3, "four": 4, "five": 5, "six": 6, "seven": 7, "eight": 8, "nine": 9,
    "ten": 10, "eleven": 11, "twelve": 12, "thirteen": 13, "fourteen": 14, "fifteen": 15, "sixteen": 16,
    "seventeen": 17, "eighteen": 18, "nineteen": 19, "twenty": 20, "thirty": 30, "forty": 40, "fourty": 40,
    "fifty": 50, "sixty": 60, "seventy": 70, "eighty": 80, "ninety": 90,
}
_EN_SCALE = {"hundred": 100, "hundreds": 100, "thousand": 1000, "thousands": 1000, "lakh": 100000, "lakhs": 100000,
             "lac": 100000, "lacs": 100000, "crore": 10000000, "crores": 10000000, "million": 10**6, "millions": 10**6,
             "billion": 10**9, "billions": 10**9}
_EN_FILLER = {"and"}


def _ar_norm(tok: str) -> str:
    """Normalise one Arabic word for lexicon lookup: no diacritics/tatweel, one alef, final yaa/taa unified."""
    t = re.sub(r"[ً-ْـ]", "", tok)
    t = t.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا").replace("ى", "ي").replace("ة", "ه")
    return t


_AR_UNITS_RAW = {
    "صفر": 0, "واحد": 1, "واحده": 1, "احد": 1, "اثنان": 2, "اثنين": 2, "اثنتان": 2, "اثنتين": 2, "اثنا": 2, "اثني": 2,
    "ثلاثه": 3, "ثلاث": 3, "اربعه": 4, "اربع": 4, "خمسه": 5, "خمس": 5, "سته": 6, "ست": 6, "سبعه": 7, "سبع": 7,
    "ثمانيه": 8, "ثماني": 8, "ثمان": 8, "تسعه": 9, "تسع": 9, "عشره": 10, "عشر": 10,
    "عشرون": 20, "عشرين": 20, "ثلاثون": 30, "ثلاثين": 30, "اربعون": 40, "اربعين": 40, "خمسون": 50, "خمسين": 50,
    "ستون": 60, "ستين": 60, "سبعون": 70, "سبعين": 70, "ثمانون": 80, "ثمانين": 80, "تسعون": 90, "تسعين": 90,
    "مائه": 100, "مئه": 100, "مائتان": 200, "مائتين": 200, "مئتان": 200, "مئتين": 200,
    "ثلاثمائه": 300, "ثلاثمئه": 300, "اربعمائه": 400, "اربعمئه": 400, "خمسمائه": 500, "خمسمئه": 500,
    "ستمائه": 600, "ستمئه": 600, "سبعمائه": 700, "سبعمئه": 700, "ثمانمائه": 800, "ثمانمئه": 800,
    "تسعمائه": 900, "تسعمئه": 900,
}
_AR_SCALE_RAW = {"الف": 1000, "الفا": 1000, "آلاف": 1000, "الاف": 1000, "الفان": 2000, "الفين": 2000,
                 "مليون": 10**6, "مليونا": 10**6, "ملايين": 10**6, "مليونان": 2 * 10**6, "مليونين": 2 * 10**6,
                 "مليار": 10**9, "مليارا": 10**9, "مليارات": 10**9}
_AR_UNITS = {_ar_norm(k): v for k, v in _AR_UNITS_RAW.items()}
_AR_SCALE = {_ar_norm(k): v for k, v in _AR_SCALE_RAW.items()}
# Scales that already carry their own multiplier ("ألفان" = 2000) are not multiplied by a preceding unit.
_AR_SELF_COUNTED = {_ar_norm(k) for k in ("الفان", "الفين", "مليونان", "مليونين")}

# ISO-4217 alphabetic codes and printed currency symbols / names (definitional). Used only to recognise that a figure
# printed in a description is a money amount; a token declared in the schema contract is always recognised too.
_ISO4217 = set(
    "AED AFN ALL AMD ANG AOA ARS AUD AWG AZN BAM BBD BDT BGN BHD BIF BMD BND BOB BRL BSD BTN BWP BYN BZD CAD CDF CHF "
    "CLP CNY COP CRC CUP CVE CZK DJF DKK DOP DZD EGP ERN ETB EUR FJD FKP GBP GEL GHS GIP GMD GNF GTQ GYD HKD HNL HTG "
    "HUF IDR ILS INR IQD IRR ISK JMD JOD JPY KES KGS KHR KMF KPW KRW KWD KYD KZT LAK LBP LKR LRD LSL LYD MAD MDL MGA "
    "MKD MMK MNT MOP MRU MUR MVR MWK MXN MYR MZN NAD NGN NIO NOK NPR NZD OMR PAB PEN PGK PHP PKR PLN PYG QAR RON RSD "
    "RUB RWF SAR SBD SCR SDG SEK SGD SHP SLE SOS SRD SSP STN SYP SZL THB TJS TMT TND TOP TRY TTD TWD TZS UAH UGX USD "
    "UYU UZS VES VND VUV WST XAF XCD XOF XPF YER ZAR ZMW ZWL".split()
)
_CURRENCY_SYMBOLS = ("US$", "$", "€", "£", "¥", "₹", "₦", "₱", "₩", "₪", "₺", "₫", "₨", "﷼", "R", "Rs", "Rs.", "KSh",
                     "KShs", "Ksh", "Kshs", "N", "E£", "LE", "SR", "QR", "AED", "Dhs", "RM", "S$", "A$", "C$", "R$")
_CURRENCY_WORDS = {
    "dollar", "dollars", "rand", "rands", "pound", "pounds", "euro", "euros", "shilling", "shillings", "riyal",
    "riyals", "rial", "rials", "dirham", "dirhams", "dinar", "dinars", "rupee", "rupees", "naira", "cedi", "cedis",
    "kwacha", "pula", "birr", "franc", "francs", "lira", "liras", "pesos", "peso", "yen", "yuan", "ringgit",
}
_AR_CURRENCY_WORDS = {_ar_norm(w) for w in ("ريال", "ريالا", "ريالات", "دينار", "دينارا", "دنانير", "درهم", "درهما",
                                             "دراهم", "جنيه", "جنيها", "جنيهات", "ليره", "ليرة", "ليرات", "دولار",
                                             "دولارا", "دولارات", "يورو", "روبيه")}
_WORD_TOKEN_RE = re.compile(r"[A-Za-z]+|[؀-ۿ]+")
_FIGURE_RE = re.compile(r"(?<![\d.,])\(?\s*(\d{1,3}(?:,\d{2})+,\d{3}(?:\.\d{1,2})?|\d{1,3}(?:[ ,.\u00A0\u202F]\d{3})+(?:[.,]\d{1,2})?|\d+(?:[.,]\d{1,2})?)\s*\)?(?![\w])")


def _words_spans(text: str) -> list[dict[str, Any]]:
    """Maximal runs of English / Arabic number words that contain a scale word (hundred, thousand, ألف ...).

    A run without a scale word ("two coats", "three layers") is not reported: only an amount written out in full is.
    Returns [{value, text, start, end}] with the exact integer value of the words.
    """
    toks = [(m.group(0), m.start(), m.end()) for m in _WORD_TOKEN_RE.finditer(text)]
    spans: list[dict[str, Any]] = []
    i = 0
    while i < len(toks):
        run: list[tuple[str, int, int, str, int, str]] = []  # (raw, s, e, kind, value, lang)
        j = i
        while j < len(toks):
            raw, s, e = toks[j]
            # The gap to the previous word must be blank, a hyphen or a comma (one written-out number).
            if run and re.search(r"[^\s\-,،]", text[run[-1][2]:s]):
                break
            low = raw.lower()
            if low in _EN_SMALL:
                run.append((raw, s, e, "unit", _EN_SMALL[low], "en"))
            elif low in _EN_SCALE:
                run.append((raw, s, e, "scale", _EN_SCALE[low], "en"))
            elif low in _EN_FILLER and run and run[-1][5] == "en":
                run.append((raw, s, e, "filler", 0, "en"))
            else:
                n = _ar_norm(raw)
                base = n[1:] if n.startswith("و") and len(n) > 2 and (n[1:] in _AR_UNITS or n[1:] in _AR_SCALE) else n
                if base in _AR_UNITS:
                    run.append((raw, s, e, "unit", _AR_UNITS[base], "ar"))
                elif base in _AR_SCALE:
                    run.append((raw, s, e, "scale", _AR_SCALE[base], "ar:self" if base in _AR_SELF_COUNTED else "ar"))
                else:
                    break
            j += 1
        while run and run[-1][3] == "filler":
            run.pop()
        # A written-out amount starts with a number word ("Fifty thousand"); an English scale word on its own or right
        # after digits ("50 million", "30M") is a figure with a word scale, not an amount in words.
        if run and run[0][5] == "en" and run[0][3] == "scale":
            run = []
        if run and re.search(r"\d[\d.,]*\s*$", text[max(0, run[0][1] - 12):run[0][1]]):
            run = []
        if run and any(r[3] == "scale" for r in run):
            total = 0
            current = 0
            for raw, _s, _e, kind, val, lang in run:
                if kind == "unit":
                    current += val
                elif kind == "scale":
                    if val == 100:
                        current = (current or 1) * 100
                    elif lang == "ar:self":
                        total += current + val
                        current = 0
                    else:
                        total += (current or 1) * val
                        current = 0
            value = total + current
            spans.append({"value": Decimal(value), "text": text[run[0][1]:run[-1][2]], "start": run[0][1],
                          "end": run[-1][2]})
            i = j
        else:
            i = max(j, i + 1)
    return spans


def _money_marked(text: str, start: int, end: int, tokens: tuple[str, ...]) -> bool:
    """True when a figure is printed beside a currency code, symbol or name (or a token declared for this bill)."""
    before = text[max(0, start - 14):start].rstrip()
    after = text[end:end + 14].lstrip()
    m_b = re.search(r"([^\s\d(]+)\s*\(?$", before)
    m_a = re.match(r"\)?\s*([^\s\d)]+)", after)
    cands = []
    if m_b:
        cands.append(m_b.group(1).strip(".:"))
    if m_a:
        cands.append(m_a.group(1).strip(".,;:"))
    for c in cands:
        if not c:
            continue
        if c in tokens or c.upper() in _ISO4217 or c in _CURRENCY_SYMBOLS or c.lower() in _CURRENCY_WORDS \
                or _ar_norm(c) in _AR_CURRENCY_WORDS:
            return True
        if any(c.endswith(sym) or c.startswith(sym) for sym in ("$", "€", "£", "₹", "₦", "﷼")):
            return True
    return False


def extract_stated_values(text: str, currency_tokens: Any = None, decimal_comma_mode: str = "auto") -> list[dict[str, Any]]:
    """Every amount a text states: written-out numbers with a scale word, and figures printed beside a currency.

    Returns [{kind: WORDS|FIGURES, value: Decimal, text, start, end}]. A figure whose decimal mark is ambiguous is
    not read (it is never guessed); a figure printed in brackets right after a written-out amount is always read,
    because that pairing is how an amount is stated "in words and figures".
    """
    if not text:
        return []
    tokens = _norm_currency_tokens(currency_tokens)
    clean = _INVISIBLE_BIDI_RE.sub(" ", str(text)).translate(_ARABIC_DIGITS_MAP)
    out: list[dict[str, Any]] = []
    words = []
    for w in _words_spans(clean):
        prev = words[-1] if words else None
        if prev is not None and prev.get("minor") is not None and prev["minor"] == w["value"] \
                and 0 <= w["start"] - prev["end"] <= 80:
            continue  # "... dinars and five hundred fils": the minor units belong to the amount before them
        w["minor"] = _minor_units_after(clean, w["end"])
        words.append(w)
    for w in words:
        out.append({"kind": "WORDS", **w})
    for m in _FIGURE_RE.finditer(clean):
        raw = m.group(1)
        s, e = m.start(1), m.end(1)
        paired = any(0 <= s - w["end"] <= 40 and "(" in clean[w["end"]:s] and not re.search(r"[\d]", clean[w["end"]:s])
                     for w in words) or any(0 <= w["start"] - e <= 40 and "(" in clean[e:w["start"]] for w in words)
        if not paired and not _money_marked(clean, s, e, tokens):
            continue
        readings = _figure_readings(re.sub(r"[\u00A0\u202F]", " ", raw), decimal_comma_mode)
        if not readings:
            continue
        out.append({"kind": "FIGURES", "value": readings[0] if len(readings) == 1 else None, "readings": readings,
                    "text": raw, "start": s, "end": e, "paired_with_words": paired})
    out.sort(key=lambda d: d["start"])
    return out


def _figure_readings(raw: str, decimal_comma_mode: str) -> list[Decimal]:
    """The value(s) a printed figure can have. Under an undeclared convention "50,000" has two readings (50000 and
    50.000); both are kept so a comparison flags only a disagreement that holds under every reading."""
    val, issue, _ = parse_number_text(raw, None, decimal_comma_mode, ())
    if val is not None:
        return [val]
    if issue == "AMBIGUOUS_DECIMAL_SEPARATOR":
        out = []
        for mode in ("false", "true"):
            v, _i, _t = parse_number_text(raw, None, mode, ())
            if v is not None and v not in out:
                out.append(v)
        return out
    return []


def words_vs_figures_pairs(text: str, currency_tokens: Any = None, decimal_comma_mode: str = "auto") -> list[dict[str, Any]]:
    """Amounts stated twice in one place ("Fifty thousand (50,000)", "50,000 (خمسون ألف)"): each pair and whether
    its two readings agree. Pairing is structural: a figure in brackets beside the written-out amount."""
    vals = extract_stated_values(text, currency_tokens, decimal_comma_mode)
    words = [v for v in vals if v["kind"] == "WORDS"]
    figs = [v for v in vals if v["kind"] == "FIGURES" and v.get("paired_with_words")]
    pairs: list[dict[str, Any]] = []
    used: set[int] = set()
    for w in words:
        best = None
        for k, f in enumerate(figs):
            if k in used:
                continue
            gap = f["start"] - w["end"] if f["start"] >= w["end"] else w["start"] - f["end"]
            if gap < 0 or gap > 40:
                continue
            if best is None or gap < best[0]:
                best = (gap, k, f)
        if best is None:
            continue
        used.add(best[1])
        f = best[2]
        pairs.append({"words_text": w["text"], "words_value": w["value"], "figures_text": f["text"],
                      "figures_value": f["value"] if f["value"] is not None else f["readings"],
                      "agree": any(_amounts_agree(w["value"], r, w.get("minor")) for r in f["readings"]),
                      "words_start": w["start"], "figures_start": f["start"]})
    return pairs


_MINOR_LEAD_RE = re.compile(r"^\s*(?:[A-Za-z\u0600-\u06FF.]+\s+)?(?:and\b|&|و)\s*")


def _minor_units_after(text: str, end: int) -> Decimal | None:
    """The minor-unit count written right after a written-out amount ("... dollars and fifty cents" -> 50,
    "... dinars and five hundred fils" -> 500). It must be followed by a word (the minor unit's name)."""
    tail = text[end:end + 80]
    m = _MINOR_LEAD_RE.match(tail)
    if not m:
        return None
    rest = tail[m.end():]
    spans = _words_spans(rest)
    if spans and spans[0]["start"] == 0:
        after = rest[spans[0]["end"]:]
        return spans[0]["value"] if re.match(r"\s+[A-Za-z\u0600-\u06FF]", after) else None
    dm = re.match(r"(\d{1,3})\s+[A-Za-z\u0600-\u06FF]", rest)
    if dm:
        return Decimal(dm.group(1))
    total = 0
    pos = 0
    for tm in re.finditer(r"[A-Za-z\u0600-\u06FF]+", rest):
        if rest[pos:tm.start()].strip(" -"):
            break
        low = tm.group(0).lower()
        n = _ar_norm(tm.group(0))
        n = n[1:] if n.startswith("و") and n[1:] in _AR_UNITS else n
        if low in _EN_SMALL:
            total += _EN_SMALL[low]
        elif n in _AR_UNITS and _AR_UNITS[n] < 100:
            total += _AR_UNITS[n]
        elif low in _EN_FILLER:
            pass
        else:
            return Decimal(total) if total and pos > 0 else None
        pos = tm.end()
    return None


def _amounts_agree(words_value: Decimal, other: Decimal, minor: Decimal | None = None) -> bool:
    """Exact equality. Written-out words state whole units plus, when written, a count of minor units (cents = 1/100,
    fils / millimes = 1/1000 by definition of those denominations): 50,000.00 equals "fifty thousand" exactly."""
    if minor is None:
        return words_value == other
    whole = Decimal(int(other))
    frac = other - whole
    return whole == words_value and (frac == minor / 100 or frac == minor / 1000)


@dataclass
class ParsedBOQRow:
    master_boq_id: str
    sheet_name: str
    row_number: int
    item_code: str
    row_kind: str  # HEADING | PREAMBLE | MEASURED_ITEM | PROVISIONAL_SUM | RATE_ONLY
    raw_description: str
    full_inherited_description: str
    parent_heading: str
    preamble_context: str
    unit: str
    quantity: str | None
    rate: str | None
    amount: str | None
    formula_str: str
    is_hidden_row: bool = False
    discipline: str = "General"
    anomalies: list[str] = field(default_factory=list)


@dataclass
class WorkbookAuditReport:
    file_name: str
    visible_sheets: list[str]
    hidden_sheets: list[str]
    skipped_auxiliary_sheets: list[str]
    hidden_rows_count: int
    measured_items_count: int
    provisional_sums_count: int
    rate_only_count: int
    formula_anomalies: list[dict[str, Any]]
    shared_formula_sheets: list[str]
    reconciliation_diagnostics: list[dict[str, Any]]
    rows: list[ParsedBOQRow]
    # Facts the parse could not resolve from the schema contract (undeclared currency token, ambiguous decimal
    # separator, unsourced row_semantics fact). Each entry is NEEDS_ENGINEER-shaped; nothing was guessed instead.
    open_questions: list[dict[str, Any]] = field(default_factory=list)
    fact_ledger: list[dict[str, Any]] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

    def require_complete(self) -> None:
        """Raise `NeedsEngineer` when any number in this report would otherwise rest on a guess."""
        if self.open_questions:
            raise NeedsEngineer(list(self.open_questions))


def detect_shared_formulas_xml(xlsx_path: Path) -> list[str]:
    flagged: list[str] = []
    with zipfile.ZipFile(xlsx_path, "r") as zf:
        for name in zf.namelist():
            if name.startswith("xl/worksheets/sheet") and name.endswith(".xml"):
                raw = zf.read(name).decode("utf-8", errors="ignore")
                if 't="shared"' in raw:
                    flagged.append(name)
    return flagged


# Legacy binary spreadsheet formats (BIFF8 `.xls`) are still issued by many public e-procurement portals.
LEGACY_SPREADSHEET_EXTS = (".xls",)
OPENXML_SPREADSHEET_EXTS = (".xlsx", ".xlsm")
SPREADSHEET_EXTS = OPENXML_SPREADSHEET_EXTS + LEGACY_SPREADSHEET_EXTS


def is_legacy_spreadsheet(path: Path) -> bool:
    return Path(path).suffix.lower() in LEGACY_SPREADSHEET_EXTS


def materialize_openxml_workbook(src_path: Path, cache_root: Path | None = None, timeout_sec: int = 180) -> Path:
    """Return an OpenXML (`.xlsx`) path for `src_path`, converting legacy `.xls` via headless LibreOffice.

    The source file is never modified. Conversions are content-addressed (SHA-256 of the source bytes) in
    `cache_root` (default: `$CHARTERQS_XLS_CACHE` or the system temp folder) so repeated runs are deterministic.
    LibreOffice preserves sheet order, sheet states (hidden/veryHidden), row/column indices, merged ranges,
    formulas and cached values, so schema row/column numbers synthesized from the probe apply 1:1.
    """
    src_path = Path(src_path)
    if not is_legacy_spreadsheet(src_path):
        return src_path
    digest = hashlib.sha256(src_path.read_bytes()).hexdigest()[:20]
    base = Path(cache_root or os.environ.get("CHARTERQS_XLS_CACHE") or (Path(tempfile.gettempdir()) / "charterqs_xls_cache"))
    out_dir = base / digest
    out_path = out_dir / f"{src_path.stem}.xlsx"
    if out_path.exists() and out_path.stat().st_size > 0:
        return out_path
    soffice_bin = find_soffice()
    if not soffice_bin:
        raise RuntimeError(
            f"[LEGACY_XLS_REQUIRES_LIBREOFFICE] '{src_path.name}' is a legacy binary .xls workbook; install LibreOffice "
            "(or set CHARTERQS_SOFFICE) so it can be converted losslessly to .xlsx, or ask the Engineer for an .xlsx copy."
        )
    out_dir.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmpdir:
        tmp = Path(tmpdir)
        staged = tmp / src_path.name
        shutil.copy2(src_path, staged)
        cmd = [
            soffice_bin,
            f"-env:UserInstallation={(tmp / 'lo_profile').resolve().as_uri()}",
            "--headless",
            "--convert-to",
            "xlsx:Calc Office Open XML",
            "--outdir",
            str(tmp / "out"),
            str(staged),
        ]
        (tmp / "out").mkdir()
        try:
            proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=timeout_sec)
        except subprocess.TimeoutExpired as exc:
            raise RuntimeError(f"[LEGACY_XLS_CONVERSION_TIMEOUT] LibreOffice timed out converting '{src_path.name}'.") from exc
        produced = tmp / "out" / f"{src_path.stem}.xlsx"
        if proc.returncode != 0 or not produced.exists():
            raise RuntimeError(
                f"[LEGACY_XLS_CONVERSION_FAILED] LibreOffice could not convert '{src_path.name}': {(proc.stderr or '')[:300]}"
            )
        tmp_target = out_dir / f".{out_path.name}.{os.getpid()}.tmp"
        shutil.copy2(produced, tmp_target)
        os.replace(tmp_target, out_path)
    return out_path


def probe_workbook_structure(
    xlsx_path: Path,
    max_cols_scan: int = 30,
    top_sample_limit: int = 22,
    mid_sample_limit: int = 6,
    bottom_sample_limit: int = 8,
) -> dict[str, Any]:
    """Pass 1: Pure structural & statistical X-ray of any workbook (Zero semantic hardcodes).

    Produces a compact JSON representation (~2-5 KB per sheet) so the LLM Agent can inspect
    the exact layout, merged cells, formulas, headers, continuation rows, and totals in any language
    and synthesize a `WorkbookSchemaContract`.
    """
    source_path = Path(xlsx_path)
    xlsx_path = materialize_openxml_workbook(source_path)
    wb_f = openpyxl.load_workbook(str(xlsx_path), data_only=False)
    wb_v = openpyxl.load_workbook(str(xlsx_path), data_only=True)

    sheets_probe: list[dict[str, Any]] = []
    for sname in wb_f.sheetnames:
        ws_f = wb_f[sname]
        ws_v = wb_v[sname]
        state = ws_f.sheet_state
        max_r = max(ws_v.max_row or 0, ws_f.max_row or 0)
        max_col_full = max(ws_v.max_column or 0, ws_f.max_column or 0)
        max_c = min(max_col_full, max_cols_scan)

        merged_top = [
            str(rng)
            for rng in ws_f.merged_cells.ranges
            if rng.min_row <= 35 and rng.min_col <= max_cols_scan
        ][:40]

        hidden_rows = sum(1 for rd in ws_f.row_dimensions.values() if rd.hidden)

        formula_errors: list[dict[str, Any]] = []
        non_empty_row_indices: list[int] = []
        col_stats: dict[int, dict[str, Any]] = {
            c: {
                "col_index": c,
                "col_letter": get_column_letter(c),
                "numeric_count": 0,
                "string_count": 0,
                "formula_count": 0,
                "total_str_len": 0,
                "short_tokens": [],
                "formula_samples": [],
            }
            for c in range(1, max_c + 1)
        }

        profile_scan_limit = 3000
        scan_r_cap = min(max_r, profile_scan_limit)
        truncated_scan = max_r > scan_r_cap

        if scan_r_cap > 0 and max_c > 0:
            for r, (v_row, f_row) in enumerate(
                zip(
                    ws_v.iter_rows(min_row=1, max_row=scan_r_cap, max_col=max_c, values_only=True),
                    ws_f.iter_rows(min_row=1, max_row=scan_r_cap, max_col=max_c, values_only=True),
                ),
                start=1,
            ):
                row_has_val = False
                for c, (v, f) in enumerate(zip(v_row, f_row), start=1):
                    is_f = isinstance(f, str) and f.startswith("=")
                    if is_f:
                        row_has_val = True
                        st = col_stats[c]
                        st["formula_count"] += 1
                        if len(st["formula_samples"]) < 3 and f not in st["formula_samples"]:
                            st["formula_samples"].append(f[:60])
                    if v is None:
                        continue
                    if isinstance(v, str):
                        s = v.strip()
                        if not s:
                            continue
                        row_has_val = True
                        if any(tok in s for tok in EXCEL_ERROR_TOKENS) and len(formula_errors) < 25:
                            formula_errors.append(
                                {"cell": f"{get_column_letter(c)}{r}", "error": s, "formula": str(f or "")[:60]}
                            )
                        st = col_stats[c]
                        st["string_count"] += 1
                        st["total_str_len"] += len(s)
                        if len(s) <= 18 and len(st["short_tokens"]) < 8 and s not in st["short_tokens"]:
                            st["short_tokens"].append(s)
                    elif isinstance(v, (int, float, Decimal)) and not isinstance(v, bool):
                        row_has_val = True
                        col_stats[c]["numeric_count"] += 1
                if row_has_val:
                    non_empty_row_indices.append(r)

        if truncated_scan and max_c > 0:
            # Fast tail scan beyond profile_scan_limit so non_empty_rows_count and bottom_rows are exact
            for r, (v_row, f_row) in enumerate(
                zip(
                    ws_v.iter_rows(min_row=scan_r_cap + 1, max_row=max_r, max_col=max_c, values_only=True),
                    ws_f.iter_rows(min_row=scan_r_cap + 1, max_row=max_r, max_col=max_c, values_only=True),
                ),
                start=scan_r_cap + 1,
            ):
                for v, f in zip(v_row, f_row):
                    if isinstance(f, str) and f.startswith("="):
                        non_empty_row_indices.append(r)
                        break
                    if v is None:
                        continue
                    if isinstance(v, str):
                        if v.strip():
                            non_empty_row_indices.append(r)
                            break
                    elif not isinstance(v, bool):
                        non_empty_row_indices.append(r)
                        break

        def _serialize_row(r_idx: int) -> dict[str, Any]:
            cells: dict[str, Any] = {}
            for c in range(1, max_c + 1):
                v = ws_v.cell(r_idx, c).value
                f = ws_f.cell(r_idx, c).value
                is_f = isinstance(f, str) and f.startswith("=")
                if v is None and not is_f:
                    continue
                s_val: Any = v.strip()[:140] if isinstance(v, str) else (v if (isinstance(v, (int, float)) and not isinstance(v, bool)) or v is None else str(v)[:140])
                if s_val == "" and not is_f:
                    continue
                entry: Any = {"v": s_val, "f": f[:60]} if is_f else s_val
                cells[f"C{c}({get_column_letter(c)})"] = entry
            rd = ws_f.row_dimensions.get(r_idx)
            return {
                "row": r_idx,
                "hidden": bool(rd and rd.hidden),
                "cells": cells,
            }

        top_indices = non_empty_row_indices[:top_sample_limit]
        top_set = set(top_indices)
        bottom_indices = [
            r for r in non_empty_row_indices[-bottom_sample_limit:] if r not in top_set
        ]
        bottom_set = set(bottom_indices)
        remaining = [
            r for r in non_empty_row_indices if r not in top_set and r not in bottom_set
        ]
        if len(remaining) <= mid_sample_limit:
            mid_indices = remaining
        else:
            step = max(1, len(remaining) // mid_sample_limit)
            mid_indices = remaining[::step][:mid_sample_limit]

        active_col_profiles = []
        for c in range(1, max_c + 1):
            st = col_stats[c]
            if st["numeric_count"] + st["string_count"] + st["formula_count"] == 0:
                continue
            avg_len = round(st["total_str_len"] / st["string_count"], 1) if st["string_count"] else 0.0
            active_col_profiles.append(
                {
                    "col_index": c,
                    "col_letter": st["col_letter"],
                    "numeric_cells": st["numeric_count"],
                    "string_cells": st["string_count"],
                    "formula_cells": st["formula_count"],
                    "avg_string_len": avg_len,
                    "sample_short_tokens": st["short_tokens"],
                    "sample_formulas": st["formula_samples"],
                }
            )

        # Columns beyond the profiling window are summarised (not sampled) so wide e-tender templates whose
        # amount/total columns sit far to the right (e.g. column 50+) are never invisible to the Agent.
        beyond_window_cols: list[dict[str, Any]] = []
        if max_col_full > max_c and scan_r_cap > 0:
            far_cap = min(max_col_full, 400)
            far_stats: dict[int, dict[str, Any]] = {}
            for r, (v_row, f_row) in enumerate(
                zip(
                    ws_v.iter_rows(min_row=1, max_row=scan_r_cap, min_col=max_c + 1, max_col=far_cap, values_only=True),
                    ws_f.iter_rows(min_row=1, max_row=scan_r_cap, min_col=max_c + 1, max_col=far_cap, values_only=True),
                ),
                start=1,
            ):
                for c, (v, f) in enumerate(zip(v_row, f_row), start=max_c + 1):
                    is_f = isinstance(f, str) and f.startswith("=")
                    if v is None and not is_f:
                        continue
                    if isinstance(v, str) and not v.strip() and not is_f:
                        continue
                    st = far_stats.setdefault(
                        c,
                        {"col_index": c, "col_letter": get_column_letter(c), "non_empty_cells": 0, "formula_cells": 0,
                         "error_cells": 0, "sample_formulas": [], "first_row": r, "last_row": r},
                    )
                    st["non_empty_cells"] += 1
                    st["last_row"] = r
                    if is_f:
                        st["formula_cells"] += 1
                        if len(st["sample_formulas"]) < 2:
                            st["sample_formulas"].append(f[:60])
                    if isinstance(v, str) and any(tok in v for tok in EXCEL_ERROR_TOKENS):
                        st["error_cells"] += 1
            # Prioritise data-bearing columns (formulas / errors / >2 cells) over header-only label columns
            ranked = sorted(
                far_stats.values(),
                key=lambda s: (-(s["formula_cells"] + s["error_cells"]), -s["non_empty_cells"], s["col_index"]),
            )
            keep = [s for s in ranked if s["formula_cells"] or s["error_cells"] or s["non_empty_cells"] > 2][:40]
            beyond_window_cols = sorted(keep, key=lambda s: s["col_index"])

        sheets_probe.append(
            {
                "sheet_name": sname,
                "sheet_state": state,
                "columns_beyond_profile_window": beyond_window_cols,
                "max_row": max_r,
                "max_column": max_col_full,
                "non_empty_rows_count": len(non_empty_row_indices),
                "scanned_rows_cap": scan_r_cap,
                "truncated_scan": truncated_scan,
                "hidden_rows_count": hidden_rows,
                "merged_ranges_top": merged_top,
                "formula_errors": formula_errors,
                "column_profiles": active_col_profiles,
                "top_rows": [_serialize_row(r) for r in top_indices],
                "mid_rows": [_serialize_row(r) for r in mid_indices],
                "bottom_rows": [_serialize_row(r) for r in bottom_indices],
            }
        )

    wb_f.close()
    wb_v.close()
    result: dict[str, Any] = {
        "workbook_file": source_path.name,
        "total_sheets": len(sheets_probe),
        "shared_formula_xml_sheets": detect_shared_formulas_xml(xlsx_path),
        "sheets": sheets_probe,
    }
    if xlsx_path != source_path:
        result["converted_from_legacy_format"] = {
            "source_format": source_path.suffix.lower().lstrip(".").upper(),
            "engine": "libreoffice_headless",
            "note": (
                "Legacy binary workbook converted losslessly to OpenXML for inspection; sheet states, row and column "
                "indices are identical to the original. VBA macros/UDFs are not executed, so macro-only formula "
                "results appear as errors. A priced write-back is emitted as .xlsx: confirm via EITL whether the "
                "employer's portal accepts .xlsx or mandates its original template."
            ),
        }
    return result



_DIRECT_REF_RE = re.compile(
    r"^=(?:(?:'((?:[^']|'')+)'|([A-Za-z0-9_.\-]+))!)?\$?([A-Za-z]{1,3})\$?(\d+)$"
)
_SUM_FORMULA_RE = re.compile(r"^=\s*SUM\s*\((.*)\)\s*$", re.IGNORECASE)
_RANGE_REF_RE = re.compile(
    r"^(?:(?:'((?:[^']|'')+)'|([A-Za-z0-9_.\-]+))!)?\$?([A-Za-z]{1,3})\$?(\d+)\s*:\s*\$?([A-Za-z]{1,3})\$?(\d+)$"
)
_CELL_REF_RE = re.compile(
    r"^(?:(?:'((?:[^']|'')+)'|([A-Za-z0-9_.\-]+))!)?\$?([A-Za-z]{1,3})\$?(\d+)$"
)
_MAX_SUM_RANGE_CELLS = 10000


def _split_formula_args(inner: str) -> list[str]:
    args: list[str] = []
    cur: list[str] = []
    in_quote = False
    paren_depth = 0
    i = 0
    n = len(inner)
    while i < n:
        ch = inner[i]
        if ch == "'":
            if in_quote and i + 1 < n and inner[i + 1] == "'":
                cur.append("''")
                i += 2
                continue
            in_quote = not in_quote
            cur.append(ch)
        elif not in_quote:
            if ch == "(":
                paren_depth += 1
                cur.append(ch)
            elif ch == ")":
                paren_depth -= 1
                if paren_depth < 0:
                    return []
                cur.append(ch)
            elif ch == "," and paren_depth == 0:
                args.append("".join(cur).strip())
                cur = []
            else:
                cur.append(ch)
        else:
            cur.append(ch)
        i += 1
    if in_quote or paren_depth != 0:
        return []
    args.append("".join(cur).strip())
    return args


def _eval_const_ast(node: ast.AST) -> Decimal:
    if isinstance(node, ast.Expression):
        return _eval_const_ast(node.body)
    if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
        return Decimal(str(node.value))
    if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
        val = _eval_const_ast(node.operand)
        return val if isinstance(node.op, ast.UAdd) else -val
    if isinstance(node, ast.BinOp) and isinstance(node.op, (ast.Add, ast.Sub, ast.Mult, ast.Div)):
        left = _eval_const_ast(node.left)
        right = _eval_const_ast(node.right)
        if isinstance(node.op, ast.Add):
            return left + right
        if isinstance(node.op, ast.Sub):
            return left - right
        if isinstance(node.op, ast.Mult):
            return left * right
        if right != Decimal("0"):
            return left / right
    raise ValueError("Non-constant expression")


def _resolve_uncached_cell(
    wb_v: Any,
    wb_f: Any,
    sheet_name: str,
    r: int,
    c: int,
    depth: int = 0,
    visited: frozenset[tuple[str, int, int]] = frozenset(),
) -> Any:
    ws_v = wb_v[sheet_name]
    val = ws_v.cell(r, c).value
    if val is not None or depth > 5:
        return val
    cell_key = (sheet_name, r, c)
    if cell_key in visited:
        return None
    next_visited = visited | {cell_key}
    ws_f = wb_f[sheet_name]
    f_raw = ws_f.cell(r, c).value
    if not isinstance(f_raw, str) or not f_raw.startswith("="):
        return None
    expr = f_raw.strip()
    m_ref = _DIRECT_REF_RE.match(expr)
    if m_ref:
        raw_sheet = m_ref.group(1).replace("''", "'") if m_ref.group(1) is not None else m_ref.group(2)
        t_sheet = raw_sheet or sheet_name
        col_let = m_ref.group(3)
        t_row = int(m_ref.group(4))
        if t_sheet in wb_v.sheetnames:
            t_col = column_index_from_string(col_let)
            return _resolve_uncached_cell(wb_v, wb_f, t_sheet, t_row, t_col, depth + 1, next_visited)
        return None

    m_sum = _SUM_FORMULA_RE.match(expr)
    if m_sum:
        inner = m_sum.group(1).strip()
        if not inner:
            return None
        args = _split_formula_args(inner)
        if not args or any(not a for a in args):
            return None
        total = Decimal("0")
        for arg in args:
            m_rng = _RANGE_REF_RE.match(arg)
            if m_rng:
                raw_sheet = m_rng.group(1).replace("''", "'") if m_rng.group(1) is not None else m_rng.group(2)
                t_sheet = raw_sheet or sheet_name
                if t_sheet not in wb_v.sheetnames:
                    return None
                c1 = column_index_from_string(m_rng.group(3))
                r1 = int(m_rng.group(4))
                c2 = column_index_from_string(m_rng.group(5))
                r2 = int(m_rng.group(6))
                r_lo, r_hi = (r1, r2) if r1 <= r2 else (r2, r1)
                c_lo, c_hi = (c1, c2) if c1 <= c2 else (c2, c1)
                if (r_hi - r_lo + 1) * (c_hi - c_lo + 1) > _MAX_SUM_RANGE_CELLS:
                    return None
                t_ws_f = wb_f[t_sheet]
                for rr in range(r_lo, r_hi + 1):
                    for cc in range(c_lo, c_hi + 1):
                        if (t_sheet, rr, cc) in next_visited:
                            return None
                        cv = _resolve_uncached_cell(wb_v, wb_f, t_sheet, rr, cc, depth + 1, next_visited)
                        if cv is None:
                            cf = t_ws_f.cell(rr, cc).value
                            if isinstance(cf, str) and cf.startswith("="):
                                return None
                            continue
                        if isinstance(cv, str):
                            if any(tok in cv for tok in EXCEL_ERROR_TOKENS):
                                return None
                            continue
                        if isinstance(cv, (int, float, Decimal)) and not isinstance(cv, bool):
                            d = to_decimal(cv)
                            if d is None:
                                return None
                            total += d
                continue

            m_cell = _CELL_REF_RE.match(arg)
            if m_cell:
                raw_sheet = m_cell.group(1).replace("''", "'") if m_cell.group(1) is not None else m_cell.group(2)
                t_sheet = raw_sheet or sheet_name
                if t_sheet not in wb_v.sheetnames:
                    return None
                t_col = column_index_from_string(m_cell.group(3))
                t_row = int(m_cell.group(4))
                if (t_sheet, t_row, t_col) in next_visited:
                    return None
                cv = _resolve_uncached_cell(wb_v, wb_f, t_sheet, t_row, t_col, depth + 1, next_visited)
                if cv is None:
                    cf = wb_f[t_sheet].cell(t_row, t_col).value
                    if isinstance(cf, str) and cf.startswith("="):
                        return None
                    continue
                if isinstance(cv, str):
                    if any(tok in cv for tok in EXCEL_ERROR_TOKENS):
                        return None
                    continue
                if isinstance(cv, (int, float, Decimal)) and not isinstance(cv, bool):
                    d = to_decimal(cv)
                    if d is None:
                        return None
                    total += d
                continue

            if re.fullmatch(r"[0-9.+\-*/()\s]+", arg):
                try:
                    total += _eval_const_ast(ast.parse(arg, mode="eval"))
                    continue
                except Exception:
                    return None
            return None
        return total

    clean_math = expr[1:].strip()
    if re.fullmatch(r"[0-9.+\-*/()\s]+", clean_math):
        try:
            return _eval_const_ast(ast.parse(clean_math, mode="eval"))
        except Exception:
            return None
    return None


def _build_safe_sheet_map(sheetnames: list[str]) -> dict[str, str]:
    """Generate deterministic, collision-free `safe_sheet` prefixes for all sheets in a workbook.

    Preserves the exact legacy `[:8]` alphanumeric prefix whenever it is unique across the
    workbook, and deterministically disambiguates any colliding sheets with a short SHA-256
    suffix of the exact sheet name so two sheets can never produce identical `master_boq_id`s.
    """
    bases: list[tuple[int, str, str]] = []
    for idx, sname in enumerate(sheetnames, start=1):
        alnum = re.sub(r"[^A-Za-z0-9]+", "", sname).upper()
        base = alnum[:8] if alnum else f"S{idx}"
        bases.append((idx, sname, base))

    counts = Counter(base for _, _, base in bases)
    used: set[str] = {base for _, _, base in bases if counts[base] == 1}
    safe_map: dict[str, str] = {}

    for idx, sname, base in bases:
        if counts[base] == 1:
            safe_map[sname] = base
        else:
            digest = hashlib.sha256(sname.encode("utf-8")).hexdigest().upper()
            candidate = f"{base}_{digest[:6]}"
            if candidate in used:
                candidate = f"{base}_{digest[:10]}"
            if candidate in used:
                candidate = f"{base}_{digest[:6]}_{idx}"
            used.add(candidate)
            safe_map[sname] = candidate
    return safe_map


_ROUNDING_MODES = {
    "ROUND_HALF_UP": ROUND_HALF_UP,
    "ROUND_HALF_EVEN": ROUND_HALF_EVEN,
    "ROUND_UP": ROUND_UP,
    "ROUND_DOWN": ROUND_DOWN,
}
# Spreadsheet ROUND / ROUNDUP / ROUNDDOWN semantics (ECMA-376 / OpenFormula definitions, not a choice): ROUND rounds
# half away from zero, ROUNDUP away from zero, ROUNDDOWN toward zero.
_SHEET_ROUND_FUNCS = {"ROUND": ROUND_HALF_UP, "ROUNDUP": ROUND_UP, "ROUNDDOWN": ROUND_DOWN}
_ROUND_FORMULA_RE = re.compile(r"^=\s*(ROUND|ROUNDUP|ROUNDDOWN)\s*\((.+),\s*(-?\d+)\s*\)\s*$", re.IGNORECASE)
# IEEE-754 doubles stored by spreadsheet applications carry 15 significant decimal digits (ECMA-376 / Excel
# specification limit). Cached values are compared at that precision so binary artefacts such as
# 0.30000000000000004 never raise a false arithmetic flag; this is a file-format constant, not a tolerance choice.
_SHEET_SIGNIFICANT_DIGITS = 15


def _sig(d: Decimal) -> Decimal:
    if d == 0:
        return Decimal("0")
    exp = d.adjusted() - (_SHEET_SIGNIFICANT_DIGITS - 1)
    return d.quantize(Decimal(1).scaleb(exp), rounding=ROUND_HALF_EVEN)


def _same_sheet_number(a: Decimal, b: Decimal) -> bool:
    return a == b or _sig(a) == _sig(b)


def round_money(value: Decimal, decimals: int, mode: str) -> Decimal:
    """Round by a sourced rounding Fact (decimals + Decimal rounding mode name). Never called with a default."""
    if mode not in _ROUNDING_MODES:
        raise ValueError(f"rounding mode must be one of {sorted(_ROUNDING_MODES)}, got {mode!r}")
    return value.quantize(Decimal(1).scaleb(-int(decimals)), rounding=_ROUNDING_MODES[mode])


ROUNDING_MODE_CHOICES = tuple(_ROUNDING_MODES)


def _cell_rounding(formula: str) -> tuple[int, Any] | None:
    """Decimals and mode written in the client's own amount formula (`=ROUND(E6*F6,2)`): a document fact."""
    m = _ROUND_FORMULA_RE.match(formula or "")
    if not m:
        return None
    return int(m.group(3)), _SHEET_ROUND_FUNCS[m.group(1).upper()]


def _decimals_of(d: Decimal) -> int:
    exp = d.as_tuple().exponent
    return -exp if isinstance(exp, int) and exp < 0 else 0


def _q(field_name: str, why: str, en: str, ar: str, options: list[dict[str, Any]] | None = None,
       impact: str = "MATERIAL") -> Question:
    return Question(field_name, why, en, ar, list(options or []), impact)


def _open_question(q: Question, reason: str) -> dict[str, Any]:
    return {"field": q.field, "reason": f"'{q.field}' {reason}", "question": q.as_dict()}


def _sheet_semantics_facts(sheet_name: str, sem: dict[str, Any]) -> tuple[dict[str, Any], FactBook]:
    """Read the number-interpretation Facts of one bill from `row_semantics` (each with its own provenance).

    Only keys the Agent declared are read; nothing has a default. A declared key without a source becomes an open
    question instead of a value.
    """
    fb = FactBook(sem)
    pre = f"{sheet_name}.row_semantics"
    out: dict[str, Any] = {
        "currency_tokens": (),
        "decimal_comma_mode": "auto",
        "amount_rounding": None,
        "percentage_extension_rule": None,
    }
    if sem.get("currency_tokens") is not None:
        val = fb.get(
            "currency_tokens",
            _q(
                f"{pre}.currency_tokens",
                "Only currency tokens printed in the bill and cited may be stripped from a money cell.",
                f"Which currency tokens are printed in the money cells of '{sheet_name}'?",
                f"ما رموز العملة المطبوعة في خانات المبالغ في '{sheet_name}'؟",
            ),
            kind="text",
            impact="MATERIAL",
        )
        if val is not None:
            toks = [val] if isinstance(val, str) else list(val) if isinstance(val, (list, tuple)) else None
            if toks is None:
                fb.missing.append(
                    _open_question(
                        _q(f"{pre}.currency_tokens", "must be a list of tokens", "Currency tokens?", "رموز العملة؟"),
                        f"must be a list of tokens ({val!r})",
                    )
                )
            else:
                out["currency_tokens"] = _norm_currency_tokens(toks)
    raw_mode = sem.get("decimal_comma_mode")
    if raw_mode is not None and raw_mode != "auto":
        val = fb.get(
            "decimal_comma_mode",
            _q(
                f"{pre}.decimal_comma_mode",
                "The decimal mark changes every number written as text by a factor of up to 1000.",
                f"In '{sheet_name}', is the comma the decimal mark (1.250,50) or the thousands separator (1,250.50)?",
                f"في '{sheet_name}'، هل الفاصلة علامة عشرية (1.250,50) أم فاصل آلاف (1,250.50)؟",
            ),
            kind="enum",
            choices=["true", "false"],
            impact="DECISIVE",
        )
        if val is not None:
            out["decimal_comma_mode"] = val
    if sem.get("amount_rounding_decimals") is not None or sem.get("amount_rounding_mode") is not None:
        dec = fb.get(
            "amount_rounding_decimals",
            _q(
                f"{pre}.amount_rounding_decimals",
                "Amounts are audited against qty x rate rounded as the document states.",
                f"To how many decimals does '{sheet_name}' round each amount?",
                f"إلى كم منزلة عشرية تُقرّب المبالغ في '{sheet_name}'؟",
            ),
            kind="int",
            impact="PRESENTATION",
        )
        mode = fb.get(
            "amount_rounding_mode",
            _q(
                f"{pre}.amount_rounding_mode",
                "Amounts are audited against qty x rate rounded as the document states.",
                f"Which rounding rule does '{sheet_name}' apply to amounts?",
                f"ما قاعدة التقريب المطبقة على المبالغ في '{sheet_name}'؟",
            ),
            kind="enum",
            choices=list(ROUNDING_MODE_CHOICES),
            impact="PRESENTATION",
        )
        if dec is not None and mode is not None:
            out["amount_rounding"] = (int(dec), _ROUNDING_MODES[mode])
    if sem.get("percentage_extension_rule") is not None:
        out["percentage_extension_rule"] = fb.get(
            "percentage_extension_rule",
            _q(
                f"{pre}.percentage_extension_rule",
                "A percentage line's quantity is a money base; how it is extended is written in the document.",
                f"How are percentage lines in '{sheet_name}' extended?",
                f"كيف تُحسب بنود النسبة المئوية في '{sheet_name}'؟",
                [{"value": "qty_x_rate_div_100", "label": "base x percentage / 100"}, {"value": "qty_x_rate", "label": "qty x rate"}],
            ),
            kind="enum",
            choices=["qty_x_rate", "qty_x_rate_div_100"],
            impact="DECISIVE",
        )
    return out, fb


def write_provenance_sheet(
    wb: Any,
    ledger: list[dict[str, Any]],
    *,
    title: str = "Provenance",
    open_questions: list[dict[str, Any]] | None = None,
) -> Any:
    """Append the Fact ledger as a `Provenance` sheet to a workbook CharterQS generated (never a client's file).

    One row per Fact the numbers depend on: its value and where it came from (document citation or Engineer
    confirmation). House header style per brand/OUTPUTS.md; every cell is text so values stay exactly as sourced.
    """
    ws = wb.create_sheet(title)
    headers = [
        "Fact", "Value", "Source", "File", "Locator", "Engineer question", "Engineer answer", "Confirmed at",
    ]
    ws.append(headers)
    for c in range(1, len(headers) + 1):
        cell = ws.cell(1, c)
        cell.font = FONT_HEADER
        cell.fill = FILL_NAVY
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    for entry in ledger:
        src = entry.get("source") or {}
        ws.append(
            [
                str(entry.get("field", "")),
                str(entry.get("value", "")),
                str(src.get("type", "")),
                str(src.get("file", "")),
                str(src.get("locator", "")),
                str(src.get("question", "")),
                str(src.get("answer", "")),
                str(src.get("confirmed_at", "")),
            ]
        )
    for q in open_questions or []:
        ws.append([str(q.get("field", "")), "OPEN - not used", "NEEDS_ENGINEER", "", str(q.get("reason", "")), "", "", ""])
        for c in range(1, len(headers) + 1):
            ws.cell(ws.max_row, c).fill = FILL_ALERT
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.number_format = "@"
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    widths = [34, 22, 12, 28, 34, 40, 24, 22]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    return ws


def parse_boq_with_schema(
    xlsx_path: Path,
    schema: dict[str, Any],
    include_hidden_rows: bool = True,
) -> WorkbookAuditReport:
    """Pass 2: Execute Agent-synthesized `WorkbookSchemaContract` deterministically at C/Python speed.

    Zero hardcoded column names, zero hardcoded unit lists, zero hardcoded sheet regexes.
    Every project-specific structural rule comes from `schema` synthesized by the Agent after
    inspecting `probe_workbook_structure(xlsx_path)`.
    """
    sheet_specs_list = schema.get("sheets")
    if not isinstance(sheet_specs_list, list) or not sheet_specs_list:
        raise ValueError(
            "[AGENT_SCHEMA_REQUIRED] `WorkbookSchemaContract` must contain a non-empty 'sheets' list "
            "synthesized from `probe_workbook_structure`."
        )
    spec_by_name: dict[str, dict[str, Any]] = {
        str(s["sheet_name"]): s for s in sheet_specs_list if "sheet_name" in s
    }

    source_path = Path(xlsx_path)
    xlsx_path = materialize_openxml_workbook(source_path)
    wb_f = openpyxl.load_workbook(str(xlsx_path), data_only=False)
    wb_v = openpyxl.load_workbook(str(xlsx_path), data_only=True)
    safe_sheet_map = _build_safe_sheet_map(wb_f.sheetnames)

    visible_sheets: list[str] = []
    hidden_sheets: list[str] = []
    skipped_aux: list[str] = []
    hidden_rows_total = 0
    anomalies: list[dict[str, Any]] = []
    parsed_rows: list[ParsedBOQRow] = []
    reconciliation_diagnostics: list[dict[str, Any]] = []
    open_questions: list[dict[str, Any]] = []
    fact_ledger: list[dict[str, Any]] = []
    # Per bound bill: the column of each field (so every finding cites the exact cell) and its number conventions.
    sheet_cells: dict[str, dict[str, Any]] = {}

    for sheet_idx, sheet_name in enumerate(wb_f.sheetnames, start=1):
        ws_f = wb_f[sheet_name]
        ws_v = wb_v[sheet_name]
        pre_spec = spec_by_name.get(sheet_name) or spec_by_name.get(sheet_name.strip())
        pre_role = str((pre_spec or {}).get("sheet_role", "IGNORE")).upper()
        if ws_f.sheet_state != "visible":
            hidden_sheets.append(sheet_name)
            if pre_role != "BOQ_BILL":
                continue
            # The Agent explicitly bound a hidden sheet as a measurable bill (e.g. macro-gated e-tender BoQ
            # templates that hide the bill until VBA runs). Honour the contract, but flag it for EITL.
            anomalies.append(
                {
                    "sheet": sheet_name,
                    "type": "HIDDEN_SHEET_BOUND_AS_BOQ_BILL",
                    "detail": (
                        f"Sheet '{sheet_name}' is {ws_f.sheet_state} in the client workbook but is explicitly bound as "
                        "BOQ_BILL by the schema contract; confirm via EITL that it is the live bill (not a legacy/IPC backup)."
                    ),
                }
            )
        else:
            visible_sheets.append(sheet_name)

        bound_cols = [
            int(v)
            for k, v in ((pre_spec or {}).get("columns") or {}).items()
            if k.endswith("_col") and isinstance(v, (int, float)) and int(v) > 0
        ]
        err_scan_cols = max(30, (max(bound_cols) + 1) if bound_cols else 0)

        # 1. Sheet-wide scan for ECMA-376 Excel formula evaluation errors (#VALUE!, #REF!, etc.)
        for er in range(1, ws_v.max_row + 1):
            for ec in range(1, min(ws_v.max_column, err_scan_cols) + 1):
                cv = ws_v.cell(er, ec).value
                fv = ws_f.cell(er, ec).value
                if isinstance(cv, str) and any(tok in cv for tok in EXCEL_ERROR_TOKENS):
                    anomalies.append(
                        {
                            "sheet": sheet_name,
                            "row": er,
                            "cell": f"{get_column_letter(ec)}{er}",
                            "type": "EXCEL_FORMULA_ERROR",
                            "detail": f"Cell {sheet_name}!{get_column_letter(ec)}{er} evaluates to {cv} (formula: {fv})",
                        }
                    )

        s_spec = spec_by_name.get(sheet_name) or spec_by_name.get(sheet_name.strip())
        role = str((s_spec or {}).get("sheet_role", "IGNORE")).upper()
        if s_spec is None or role != "BOQ_BILL":
            skipped_aux.append(sheet_name)
            # Optional audit of hardcoded summary lines on SUMMARY_SHEET when Agent specifies summary_amount_col
            if s_spec and role == "SUMMARY_SHEET" and s_spec.get("summary_amount_col"):
                s_col = int(s_spec["summary_amount_col"])
                s_start = int(s_spec.get("data_start_row", 1))
                s_end = int(s_spec.get("data_end_row") or ws_v.max_row)
                for sr in range(s_start, min(s_end, ws_v.max_row) + 1):
                    sv = to_decimal(ws_v.cell(sr, s_col).value)
                    sf = ws_f.cell(sr, s_col).value
                    has_f = isinstance(sf, str) and sf.startswith("=")
                    if sv is not None and sv != Decimal("0") and not has_f:
                        anomalies.append(
                            {
                                "sheet": sheet_name,
                                "row": sr,
                                "type": "HARDCODED_SUMMARY_VALUE",
                                "detail": f"Summary cell {sheet_name}!{get_column_letter(s_col)}{sr} has hardcoded value {sv} without formula.",
                            }
                        )
            continue

        cols = s_spec.get("columns") or {}
        code_c = int(cols.get("code_col") or 0)
        cat_c = int(cols.get("category_col") or 0)
        desc_c = int(cols.get("description_col") or 0)
        if desc_c <= 0:
            raise ValueError(f"Sheet '{sheet_name}' BOQ_BILL schema must specify columns.description_col >= 1.")
        extra_attr_cols: list[dict[str, Any]] = list(cols.get("extra_attribute_cols") or [])
        unit_c = int(cols.get("unit_col") or 0)
        default_unit = str(cols.get("default_unit") or "").strip()
        qty_c = int(cols.get("qty_col") or 0)
        rate_c = int(cols.get("rate_col") or 0)
        amt_c = int(cols.get("amount_col") or 0)

        sem = s_spec.get("row_semantics") or {}
        num_facts, sem_fb = _sheet_semantics_facts(sheet_name, sem)
        open_questions.extend(sem_fb.missing)
        fact_ledger.extend({**e, "field": f"{sheet_name}.row_semantics.{e['field'].split('.')[-1]}"} for e in sem_fb.ledger())
        dec_comma_mode = num_facts["decimal_comma_mode"]
        currency_tokens = num_facts["currency_tokens"]
        amount_rounding_fact = num_facts["amount_rounding"]
        pct_rule = num_facts["percentage_extension_rule"]
        pct_unit_tokens = {str(t).strip().lower() for t in (sem.get("percentage_unit_tokens") or []) if str(t).strip()}
        number_issues: list[dict[str, Any]] = []

        def _num(val: Any, col: int, nulls: set[str], _r: int, money: bool = True) -> Decimal | None:
            d, issue, tok = parse_number_text(val, nulls, dec_comma_mode, currency_tokens if money else ())
            if issue == "UNDECLARED_CURRENCY_TOKEN" and not money:
                # A quantity never carries a currency: "7000 letters" is narrative text (NON_NUMERIC_QTY_TEXT below).
                issue = None
            if issue:
                cell_ref = f"{get_column_letter(col)}{_r}"
                number_issues.append({"issue": issue, "cell": cell_ref, "text": str(val)[:60], "token": tok})
                anomalies.append(
                    {
                        "sheet": sheet_name,
                        "row": _r,
                        "cell": cell_ref,
                        "type": issue,
                        "detail": (
                            f"{sheet_name}!{cell_ref} holds {str(val)[:60]!r}: not read as a number because "
                            + (
                                f"the token {tok!r} is not a declared currency token."
                                if issue == "UNDECLARED_CURRENCY_TOKEN"
                                else "its decimal mark is ambiguous and no convention is declared."
                                if issue == "AMBIGUOUS_DECIMAL_SEPARATOR"
                                else f"it does not fit the declared convention ({issue})."
                            )
                        ),
                    }
                )
            return d
        null_tokens = {str(t).strip().lower() for t in (sem.get("null_tokens") or []) if str(t).strip()}
        rate_only_tokens = {str(t).strip().lower() for t in (sem.get("rate_only_tokens") or []) if str(t).strip()}
        # Quantity-cell tokens the document uses for a single lump-sum line (e.g. "Item", "Sum", "L.S."): the line is
        # priced by its amount, not extended as qty x rate. Declared from the document; none is assumed.
        lump_qty_tokens = {str(t).strip().lower() for t in (sem.get("lump_sum_qty_tokens") or []) if str(t).strip()}
        rate_only_phrases = [str(t).strip().lower() for t in (sem.get("rate_only_phrases") or []) if str(t).strip()]
        skip_unit_tokens = {str(t).strip().upper() for t in (sem.get("skip_unit_tokens") or []) if str(t).strip()}
        preamble_unit_tokens = {str(t).strip().upper() for t in (sem.get("preamble_unit_tokens") or []) if str(t).strip()}
        prov_unit_tokens = {str(t).strip().upper() for t in (sem.get("provisional_unit_tokens") or []) if str(t).strip()}
        prov_phrases = [str(t).strip().lower() for t in (sem.get("provisional_phrases") or []) if str(t).strip()]
        preamble_phrases = [str(t).strip().lower() for t in (sem.get("preamble_phrases") or []) if str(t).strip()]
        min_preamble_len = int(sem.get("min_unquantified_preamble_len", 180))
        ditto_phrases = [str(t).strip().lower() for t in (sem.get("ditto_phrases") or []) if str(t).strip()]
        subtotal_phrases = [str(t).strip().lower() for t in (sem.get("subtotal_phrases") or []) if str(t).strip()]
        skip_exact_rows = {int(x) for x in (sem.get("skip_exact_rows") or [])}
        unlabeled_amt_is_sub = bool(sem.get("unlabeled_amount_only_is_subtotal", True))
        col1_heading_fallback = bool(sem.get("col1_heading_fallback", True))
        cont_cfg = sem.get("merge_adjacent_tag_continuation") or {}
        cont_enabled = bool(cont_cfg.get("enabled", False))
        cont_max_tag = int(cont_cfg.get("max_tag_chars", 24))
        cont_min_spec = int(cont_cfg.get("min_spec_chars", 18))
        stub_prefixes = [str(p) for p in (sem.get("prepend_prev_clause_for_prefixes") or []) if str(p)]
        sub_heading_child_len = int(sem.get("sub_heading_max_child_desc_len") or 0)
        # `heading_unit_tokens`: list (all SUB-level) or {token: "SECTION"|"SUB"} of heading markers in the unit column
        raw_hdr_tokens = sem.get("heading_unit_tokens") or {}
        if isinstance(raw_hdr_tokens, dict):
            heading_unit_levels = {
                str(k).strip().upper(): ("SECTION" if str(v).strip().upper() == "SECTION" else "SUB")
                for k, v in raw_hdr_tokens.items()
                if str(k).strip()
            }
        else:
            heading_unit_levels = {str(k).strip().upper(): "SUB" for k in raw_hdr_tokens if str(k).strip()}

        disc_rules: list[dict[str, Any]] = list(s_spec.get("discipline_rules") or [])
        default_disc = str(s_spec.get("default_discipline") or "General")

        if not s_spec.get("data_start_row"):
            raise ValueError(
                f"[AGENT_SCHEMA_REQUIRED] Sheet '{sheet_name}' BOQ_BILL schema must state `data_start_row` (read from the "
                "probe); the first data row is never assumed."
            )
        start_r = int(s_spec["data_start_row"])
        end_r = min(ws_v.max_row, int(s_spec["data_end_row"])) if s_spec.get("data_end_row") else ws_v.max_row
        pinned_rows = [int(x) for x in (s_spec.get("pinned_note_rows") or [])]

        section_heading = sheet_name.strip()
        sub_heading = ""
        sheet_preamble = ""
        current_preamble = ""
        last_full_item_desc = ""
        last_clause_text = ""
        safe_sheet = safe_sheet_map[sheet_name]

        # Pinned sheet-level notes explicitly designated by Agent in `pinned_note_rows`
        for pr in pinned_rows:
            if 1 <= pr <= ws_v.max_row:
                parts = [
                    str(ws_v.cell(pr, pc).value).strip()
                    for pc in range(1, min(15, ws_v.max_column + 1))
                    if ws_v.cell(pr, pc).value is not None and str(ws_v.cell(pr, pc).value).strip()
                ]
                pre_txt = " ".join(parts).strip()
                if pre_txt:
                    sheet_preamble = (sheet_preamble + " | " + pre_txt[:240]).strip(" |")[:360]
                    parsed_rows.append(
                        ParsedBOQRow(
                            master_boq_id=f"BOQ-{safe_sheet}-R{pr:04d}",
                            sheet_name=sheet_name,
                            row_number=pr,
                            item_code="",
                            row_kind="PREAMBLE",
                            raw_description=pre_txt,
                            full_inherited_description=pre_txt,
                            parent_heading=section_heading,
                            preamble_context=sheet_preamble,
                            unit="",
                            quantity=None,
                            rate=None,
                            amount=None,
                            formula_str="",
                            is_hidden_row=bool(ws_f.row_dimensions[pr].hidden),
                            discipline=default_disc,
                            anomalies=[],
                        )
                    )

        sheet_cells[sheet_name] = {
            "code": code_c, "description": desc_c, "unit": unit_c, "qty": qty_c, "rate": rate_c, "amount": amt_c,
            "currency_tokens": currency_tokens, "decimal_comma_mode": dec_comma_mode,
            "ditto_phrases": [str(t).strip().lower() for t in (sem.get("ditto_phrases") or []) if str(t).strip()],
            "data_start_row": start_r, "data_end_row": end_r,
        }
        non_item_amounts: list[dict[str, Any]] = []
        sheet_measured_cnt = 0
        sheet_ro_cnt = 0
        sheet_ps_cnt = 0
        sheet_computed_sum = Decimal("0.00")
        sheet_extension_sum = Decimal("0.00")
        detected_subtotals: list[dict[str, Any]] = []

        for r in range(start_r, end_r + 1):
            if r in skip_exact_rows:
                continue

            rd_r = ws_f.row_dimensions.get(r)
            is_hidden = bool(rd_r and rd_r.hidden)
            if is_hidden:
                hidden_rows_total += 1
                if not include_hidden_rows:
                    continue

            code_val = ws_v.cell(r, code_c).value if code_c else None
            if code_val is None and code_c:
                cf_raw = str(ws_f.cell(r, code_c).value or "").strip()
                m_rowf = re.fullmatch(r"=ROW\(\)\s*-\s*(\d+)", cf_raw, re.IGNORECASE)
                if m_rowf:
                    code_val = r - int(m_rowf.group(1))
            cat_val = _resolve_uncached_cell(wb_v, wb_f, sheet_name, r, cat_c) if cat_c else None
            desc_val = _resolve_uncached_cell(wb_v, wb_f, sheet_name, r, desc_c)
            unit_val = _resolve_uncached_cell(wb_v, wb_f, sheet_name, r, unit_c) if unit_c else None
            qty_raw_f = ws_f.cell(r, qty_c).value if qty_c else None
            qty_has_formula = isinstance(qty_raw_f, str) and qty_raw_f.startswith("=")
            qty_val = _resolve_uncached_cell(wb_v, wb_f, sheet_name, r, qty_c) if qty_c else None
            rate_val = _resolve_uncached_cell(wb_v, wb_f, sheet_name, r, rate_c) if rate_c else None
            amt_val = _resolve_uncached_cell(wb_v, wb_f, sheet_name, r, amt_c) if amt_c else None
            amt_formula = ws_f.cell(r, amt_c).value if amt_c else None

            raw_code_str = re.sub(r"^(\d+)\.0+$", r"\1", str(code_val).strip()) if code_val is not None else ""
            code_str = raw_code_str
            cat_str = str(cat_val).strip() if cat_val is not None else ""
            desc_str = str(desc_val).strip() if desc_val is not None else ""
            unit_str = str(unit_val).strip() if unit_val is not None else ""
            formula_str = str(amt_formula) if isinstance(amt_formula, str) and amt_formula.startswith("=") else ""

            if col1_heading_fallback and not desc_str and code_str and qty_val is None and not qty_has_formula and not unit_str:
                desc_str = code_str
                code_str = ""

            if not desc_str and qty_val is None and not qty_has_formula and amt_val is None:
                continue

            amt_dec = _num(amt_val, amt_c, null_tokens, r) if amt_c else None

            # Pure structural handling of unlabeled bottom sum / checker / currency sub-header rows
            if not desc_str and not code_str and not unit_str:
                if unlabeled_amt_is_sub and amt_dec is not None and amt_dec != Decimal("0") and qty_val is None and not qty_has_formula:
                    detected_subtotals.append(
                        {"row": r, "label": "(Unlabeled Total)", "value": str(amt_dec), "has_formula": bool(formula_str)}
                    )
                    if not formula_str:
                        anomalies.append(
                            {
                                "sheet": sheet_name,
                                "row": r,
                                "type": "HARDCODED_SUBTOTAL",
                                "detail": f"Unlabeled total row {r} has hardcoded value {amt_val} with no formula.",
                            }
                        )
                continue

            desc_low = desc_str.lower()
            code_low = code_str.lower()
            is_subtotal_row = any(
                desc_low.startswith(sp) or code_low == sp for sp in subtotal_phrases
            )
            if is_subtotal_row:
                if amt_dec is not None and amt_dec != Decimal("0"):
                    detected_subtotals.append(
                        {"row": r, "label": (desc_str or code_str)[:50], "value": str(amt_dec), "has_formula": bool(formula_str)}
                    )
                    if not formula_str:
                        anomalies.append(
                            {
                                "sheet": sheet_name,
                                "row": r,
                                "type": "HARDCODED_SUBTOTAL",
                                "detail": f"Subtotal '{(desc_str or code_str)[:50]}' has hardcoded value {amt_val} with no formula.",
                            }
                        )
                continue

            if cat_str and cat_str != sub_heading:
                sub_heading = cat_str

            qty_raw_s = str(qty_val or "").strip().lower()
            rate_raw_s = str(rate_val or "").strip().lower()
            unit_low = unit_str.lower()

            eff_nulls = null_tokens | rate_only_tokens | lump_qty_tokens
            is_lump = bool(qty_raw_s) and qty_raw_s in lump_qty_tokens
            n_issues_before_qty = len(number_issues)
            qty_dec = _num(qty_val, qty_c, eff_nulls, r, money=False) if qty_c else None
            qty_unreadable = len(number_issues) > n_issues_before_qty
            rate_dec = _num(rate_val, rate_c, eff_nulls, r) if rate_c else None

            is_explicit_ro = (
                (qty_raw_s in rate_only_tokens)
                or (rate_raw_s in rate_only_tokens)
                or (unit_low in rate_only_tokens)
                or any(phr in desc_low for phr in rate_only_phrases)
                or (
                    (qty_dec is None or qty_dec == Decimal("0"))
                    and any(
                        len(tok) >= 4 and re.search(rf"\b{re.escape(tok)}\b", desc_low)
                        for tok in rate_only_tokens
                    )
                )
            )

            # A literal zero quantity on a row with no unit, no rate and no amount is a stray filler cell on a
            # narrative (preamble/clause) line, not a measurable item.
            if (
                qty_dec is not None
                and qty_dec == Decimal("0")
                and not qty_has_formula
                and not unit_str
                and not default_unit
                and rate_dec is None
                and amt_dec is None
                and not is_explicit_ro
            ):
                qty_dec = None
                qty_val = None

            # Free text in the quantity cell that is neither numeric nor an Agent-declared null/rate-only token
            # (e.g. a preamble's suffix list spilling across columns) is narrative, not a rate-only item. It is
            # surfaced as an anomaly so the Agent can declare the token if it really is a rate-only marker.
            qty_is_free_text = (
                isinstance(qty_val, str)
                and bool(qty_raw_s)
                and qty_dec is None
                and not qty_has_formula
                and qty_raw_s not in eff_nulls
                and not is_explicit_ro
                and not is_lump
                and not qty_unreadable
                and not any(tok in qty_val for tok in EXCEL_ERROR_TOKENS)
            )
            if qty_is_free_text:
                anomalies.append(
                    {
                        "sheet": sheet_name,
                        "row": r,
                        "cell": f"{get_column_letter(qty_c)}{r}",
                        "type": "NON_NUMERIC_QTY_TEXT",
                        "quantity_text": qty_val,
                        "unit": unit_str,  # kept so an Engineer-confirmed rate-only line still carries the client's unit
                        "detail": (
                            f"Row {r}: quantity cell holds free text {qty_val[:40]!r}; treated as narrative. Declare it in "
                            "`rate_only_tokens`/`null_tokens` if it is a pricing marker."
                        ),
                    }
                )
                qty_val = None
                unit_str = ""

            row_anomalies: list[str] = []
            if is_hidden:
                row_anomalies.append("HIDDEN_ROW")

            # Agent-configured post-row continuation spec merging (e.g. 2-row MEP tag + duty spec)
            if (
                cont_enabled
                and qty_dec is None
                and not qty_has_formula
                and not unit_str
                and not raw_code_str
                and amt_dec is None
                and not is_explicit_ro
                and parsed_rows
                and parsed_rows[-1].sheet_name == sheet_name
                and parsed_rows[-1].row_kind in ("MEASURED_ITEM", "RATE_ONLY")
                and r == parsed_rows[-1].row_number + 1
                and len(parsed_rows[-1].raw_description) <= cont_max_tag
                and len(desc_str) >= cont_min_spec
                and not desc_str.isupper()
                and not desc_str.rstrip().endswith(":")
            ):
                prev = parsed_rows[-1]
                prev.raw_description = f"{prev.raw_description} — {desc_str}"
                if prev.preamble_context:
                    prev.full_inherited_description = (
                        f"[{prev.parent_heading}] {prev.raw_description} (Preamble: {prev.preamble_context[:320]})"
                    )
                else:
                    prev.full_inherited_description = f"[{prev.parent_heading}] {prev.raw_description}"
                last_full_item_desc = prev.raw_description
                continue

            if unit_str and unit_str.upper() in skip_unit_tokens:
                continue
            if unit_str and unit_str.upper() in heading_unit_levels:
                # Agent-declared heading-level marker in the unit column (e.g. QS-software exports that tag
                # headings as H1/H2/H3 with a zero quantity): never a measured item.
                last_clause_text = desc_str
                if heading_unit_levels[unit_str.upper()] == "SECTION":
                    section_heading = desc_str
                    sub_heading = ""
                else:
                    sub_heading = desc_str
                row_kind = "HEADING"
                full_desc = desc_str
                parent_crumb = f"{section_heading} > {sub_heading}".strip(" >")
                unit_str = ""
                qty_dec = None
            elif unit_str.upper() in preamble_unit_tokens:
                row_kind = "PREAMBLE"
                current_preamble = (current_preamble + " | " + desc_str[:180]).strip(" |")[-400:]
                full_desc = desc_str
                parent_crumb = section_heading
            elif (
                qty_dec is None and not qty_has_formula and not qty_unreadable and not unit_str and not default_unit
                and not is_explicit_ro and not is_lump
            ):
                if amt_dec is not None and amt_dec != Decimal("0"):
                    # A priced amount on a line read as narrative/heading never disappears from the reconciliation.
                    non_item_amounts.append({"row": r, "cell": f"{get_column_letter(amt_c)}{r}", "value": str(amt_dec),
                                             "text": desc_str[:80]})
                    row_anomalies.append("AMOUNT_ON_NON_ITEM_ROW")
                    anomalies.append(
                        {
                            "sheet": sheet_name,
                            "row": r,
                            "cell": f"{get_column_letter(amt_c)}{r}",
                            "type": "AMOUNT_ON_NON_ITEM_ROW",
                            "detail": (
                                f"Row {r} ({desc_str[:60]!r}) has no quantity or unit, so it is read as narrative, but "
                                f"{sheet_name}!{get_column_letter(amt_c)}{r} holds {amt_dec}. Declare the quantity token "
                                "or confirm the line's role before the bill total is relied on."
                            ),
                        }
                    )
                last_clause_text = desc_str
                cased_chars = [ch for ch in desc_str if ch.isalpha() and (ch.isupper() or ch.islower())]
                is_caps_banner = bool(cased_chars) and (sum(1 for ch in cased_chars if ch.isupper()) / len(cased_chars) >= 0.78)
                if any(pp in desc_low for pp in preamble_phrases) or (not is_caps_banner and len(desc_str) >= min_preamble_len):
                    current_preamble = (current_preamble + " | " + desc_str[:220]).strip(" |")[-450:]
                    row_kind = "PREAMBLE"
                else:
                    if is_caps_banner or desc_str.isupper():
                        section_heading = desc_str
                        sub_heading = ""
                    else:
                        sub_heading = desc_str
                    row_kind = "HEADING"
                full_desc = desc_str
                parent_crumb = f"{section_heading} > {sub_heading}".strip(" >")
            else:
                if not unit_str and default_unit and (qty_dec is not None or qty_has_formula or is_explicit_ro):
                    unit_str = default_unit

                # Assemble multi-column schedule attributes specified in `extra_attribute_cols`
                if extra_attr_cols:
                    labeled_bits: list[str] = []
                    unlabeled_bits: list[str] = []
                    first_attr = ""
                    second_attr = ""
                    for a_spec in extra_attr_cols:
                        ac = int(a_spec["col"])
                        alabel = str(a_spec.get("label") or "").strip()
                        aval = str(ws_v.cell(r, ac).value or "").strip()
                        if not aval:
                            continue
                        if not first_attr:
                            first_attr = aval
                        elif not second_attr:
                            second_attr = aval
                        if alabel:
                            labeled_bits.append(f"{alabel}: {aval}")
                        else:
                            unlabeled_bits.append(aval)
                    if labeled_bits:
                        desc_str = f"{desc_str} ({', '.join(labeled_bits)})"
                    if unlabeled_bits:
                        desc_str = f"{desc_str} — {' | '.join(unlabeled_bits)}"
                    if not code_str and first_attr:
                        code_str = f"{first_attr[:8]}-{second_attr or r}"

                # Prepend preceding clause title for stub rows (e.g. JBCC 'F:...') when configured by Agent
                if stub_prefixes and last_clause_text and any(desc_str.startswith(pfx) for pfx in stub_prefixes):
                    desc_str = f"{last_clause_text} [{desc_str[:32]}...]"

                # Agent-configured scope of un-bannered clause sub-headings: a self-contained item whose own
                # description is longer than `sub_heading_max_child_desc_len` closes the clause's scope, so a
                # one-off parent clause (e.g. "42 Providing G.I. pipes:" -> "42.1 15mm dia") never bleeds onto
                # every later full-description item of the bill.
                if sub_heading_child_len > 0 and sub_heading and len(desc_str) > sub_heading_child_len:
                    sub_heading = ""
                parent_crumb = f"{section_heading} > {sub_heading}".strip(" >")
                # Lump-sum unit tokens come only from the contract (read from this bill); none are assumed.
                lump_units = {str(u).strip().upper() for u in (sem.get("lump_sum_units") or [])} | prov_unit_tokens
                parent_low = parent_crumb.lower()
                is_prov = (
                    (unit_str.upper() in prov_unit_tokens)
                    or any(phr in desc_low for phr in prov_phrases)
                    or (unit_str.upper() in lump_units and any(phr in parent_low for phr in prov_phrases))
                )
                if is_prov:
                    row_kind = "PROVISIONAL_SUM"
                    sheet_ps_cnt += 1
                    if qty_dec is None and qty_has_formula:
                        row_anomalies.append("UNCACHED_QTY_FORMULA")
                    if amt_dec is not None:
                        sheet_computed_sum += amt_dec
                    else:
                        # A provisional sum the client did not value (e.g. "contingency equal to 10% of the
                        # total") must never be silently carried at zero downstream: surface it for EITL.
                        row_anomalies.append("PROVISIONAL_SUM_WITHOUT_AMOUNT")
                        anomalies.append(
                            {
                                "sheet": sheet_name,
                                "row": r,
                                "cell": f"{get_column_letter(amt_c)}{r}" if amt_c else f"R{r}",
                                "type": "PROVISIONAL_SUM_WITHOUT_AMOUNT",
                                "detail": (
                                    f"Row {r}: provisional sum {desc_str[:80]!r} carries no client amount; the Engineer "
                                    "must confirm its value (or how it is computed) before close-out."
                                ),
                            }
                        )
                elif is_lump:
                    # Declared lump-sum quantity token: priced by its amount; never extended or given a quantity.
                    row_kind = "MEASURED_ITEM"
                    sheet_measured_cnt += 1
                    row_anomalies.append("LUMP_SUM_ITEM")
                    if amt_dec is not None:
                        sheet_computed_sum += amt_dec
                    if amt_dec is not None and rate_dec is not None and rate_dec != Decimal("0") and rate_dec != amt_dec:
                        row_anomalies.append(f"LUMP_SUM_RATE_AMOUNT_DIFFER:{rate_dec}!={amt_dec}")
                        anomalies.append(
                            {
                                "sheet": sheet_name,
                                "row": r,
                                "type": "LUMP_SUM_RATE_AMOUNT_DIFFER",
                                "detail": (
                                    f"Lump-sum line {code_str or r} ({qty_val!r}): rate {rate_dec} and amount {amt_dec} "
                                    "differ; a lump sum states one price."
                                ),
                            }
                        )
                elif is_explicit_ro:
                    row_kind = "RATE_ONLY"
                    sheet_ro_cnt += 1
                    row_anomalies.append("ZERO_OR_RATE_ONLY_QTY")
                    if amt_dec is not None:
                        # A printed amount on a rate-only line is part of the bill total the subtotal adds up.
                        sheet_computed_sum += amt_dec
                elif qty_dec is None and qty_unreadable and not qty_has_formula:
                    # A quantity printed as text that cannot be read one way (undeclared token / ambiguous decimal
                    # mark) stays a measured item with NO quantity until the Engineer or the document settles it.
                    row_kind = "MEASURED_ITEM"
                    sheet_measured_cnt += 1
                    row_anomalies.append("UNREADABLE_QTY_TEXT")
                    if amt_dec is not None:
                        sheet_computed_sum += amt_dec
                elif qty_dec is None and qty_has_formula:
                    row_kind = "MEASURED_ITEM"
                    sheet_measured_cnt += 1
                    row_anomalies.append("UNCACHED_QTY_FORMULA")
                    anomalies.append(
                        {
                            "sheet": sheet_name,
                            "row": r,
                            "cell": f"{get_column_letter(qty_c)}{r}",
                            "type": "UNCACHED_QTY_FORMULA",
                            "detail": f"Item {code_str or r}: qty cell {sheet_name}!{get_column_letter(qty_c)}{r} has uncached/unresolvable formula {qty_raw_f!r}",
                        }
                    )
                    if not code_str and cat_str:
                        code_str = f"{cat_str[:10]}-{r}"
                    if amt_dec is not None:
                        sheet_computed_sum += amt_dec
                elif qty_dec is None:
                    row_kind = "RATE_ONLY"
                    sheet_ro_cnt += 1
                    row_anomalies.append("ZERO_OR_RATE_ONLY_QTY")
                    if amt_dec is not None:
                        sheet_computed_sum += amt_dec
                else:
                    row_kind = "MEASURED_ITEM"
                    sheet_measured_cnt += 1
                    if qty_dec == Decimal("0"):
                        qty_dec = Decimal("0")
                        row_anomalies.append("ZERO_QUANTITY")
                    if not code_str and cat_str:
                        code_str = f"{cat_str[:10]}-{r}"
                    if amt_dec is not None:
                        sheet_computed_sum += amt_dec

                if ditto_phrases and last_full_item_desc and any(dp in desc_low for dp in ditto_phrases):
                    full_desc = f"[{parent_crumb}] {last_full_item_desc} -> {desc_str}"
                else:
                    full_desc = f"[{parent_crumb}] {desc_str}"
                    last_full_item_desc = desc_str

                eff_preamble = f"{sheet_preamble} | {current_preamble[-220:]}".strip(" |")
                if eff_preamble:
                    full_desc = f"{full_desc} (Preamble: {eff_preamble[:360]})"

                # Deterministic Decimal Extension Audit (Qty x Rate == Amount, including negative/omission items).
                # Exact comparison. Rounding is applied only where the document states it: the client's own
                # =ROUND(...,n) amount formula, or a cited `amount_rounding_*` Fact. No tolerance is assumed.
                is_pct_row = bool(unit_str) and unit_str.lower() in pct_unit_tokens
                if is_pct_row:
                    row_anomalies.append("PERCENTAGE_OF_BASE_ITEM")
                if qty_dec is not None and qty_dec != Decimal("0") and rate_dec is not None and rate_dec != Decimal("0"):
                    exact_qr = qty_dec * rate_dec
                    rounding = _cell_rounding(formula_str) or amount_rounding_fact

                    def _expected(base: Decimal, _rnd: Any = rounding) -> Decimal:
                        if _rnd is None:
                            return base
                        return base.quantize(Decimal(1).scaleb(-_rnd[0]), rounding=_rnd[1])

                    amt_is_error = isinstance(amt_val, str) and any(tok in amt_val for tok in EXCEL_ERROR_TOKENS)
                    if is_pct_row and pct_rule is None:
                        # How a percentage line extends is a document fact. Without it: no audit, only evidence.
                        evidence = []
                        if amt_dec is not None:
                            if _same_sheet_number(amt_dec, _expected(exact_qr)):
                                evidence.append("qty_x_rate")
                            if _same_sheet_number(amt_dec, _expected(exact_qr / Decimal("100"))):
                                evidence.append("qty_x_rate_div_100")
                        row_anomalies.append("PERCENTAGE_EXTENSION_RULE_UNDECLARED")
                        anomalies.append(
                            {
                                "sheet": sheet_name,
                                "row": r,
                                "type": "PERCENTAGE_EXTENSION_RULE_UNDECLARED",
                                "detail": (
                                    f"Item {code_str or r}: percentage line ({qty_dec} {unit_str} x {rate_dec}); the "
                                    "client amount matches: " + (", ".join(evidence) or "neither rule")
                                    + ". Declare `percentage_extension_rule` from the document before pricing."
                                ),
                                "evidence": evidence,
                            }
                        )
                    else:
                        base_qr = exact_qr / Decimal("100") if (is_pct_row and pct_rule == "qty_x_rate_div_100") else exact_qr
                        expected = _expected(base_qr)
                        if row_kind == "MEASURED_ITEM":
                            sheet_extension_sum += expected
                        actual = amt_dec if amt_dec is not None else Decimal("0")
                        if amt_c and (amt_val is not None or formula_str):
                            if amt_is_error:
                                err_tag = "AMOUNT_CELL_ERROR"
                            elif amt_dec is None and formula_str:
                                # The amount is a formula with no calculated value saved in the file (written by a
                                # tool that does not calculate). It is not zero: it is unknown until recalculated.
                                err_tag = "AMOUNT_FORMULA_NOT_CALCULATED"
                            elif _same_sheet_number(actual, expected):
                                err_tag = ""
                            elif rounding is None and amt_dec is not None and any(
                                _same_sheet_number(
                                    actual, base_qr.quantize(Decimal(1).scaleb(-_decimals_of(actual)), rounding=m)
                                )
                                for m in (ROUND_HALF_UP, ROUND_HALF_EVEN, ROUND_UP, ROUND_DOWN)
                            ):
                                # Differs from the exact extension only by rounding at the amount's own precision;
                                # whether that rounding is right is a document fact, so this is a flag, not an error.
                                err_tag = "EXTENSION_ROUNDING_UNDECLARED"
                            else:
                                err_tag = "ZEROED_EXTENSION_ERROR" if actual == Decimal("0") else "MATH_MISMATCH"
                            if err_tag:
                                row_anomalies.append(
                                    f"{err_tag}:{expected}!=" + ("?" if err_tag == "AMOUNT_FORMULA_NOT_CALCULATED" else f"{actual}"))
                                anomalies.append(
                                    {
                                        "sheet": sheet_name,
                                        "row": r,
                                        "type": err_tag,
                                        "detail": (
                                            f"Item {code_str or r}: {qty_dec} * {rate_dec} = {base_qr} "
                                            f"(expected {expected}), sheet shows "
                                            + ("no calculated value (recalculate the file)"
                                               if err_tag == "AMOUNT_FORMULA_NOT_CALCULATED" else f"{actual}")
                                        ),
                                    }
                                )
                            elif not formula_str and amt_dec is not None:
                                row_anomalies.append("HARDCODED_AMOUNT")

            # Agent-supplied dynamic discipline mapping rules (0 hardcoded keywords in Python)
            row_disc = default_disc
            if disc_rules:
                hdr_probe = f"{parent_crumb} {cat_str}".lower()
                matched_disc = False
                for rule in disc_rules:
                    tokens = [str(x).lower() for x in (rule.get("match_any") or [])]
                    if any(tok in hdr_probe for tok in tokens):
                        row_disc = str(rule["discipline"])
                        matched_disc = True
                        break
                if not matched_disc:
                    for rule in disc_rules:
                        tokens = [str(x).lower() for x in (rule.get("match_any") or [])]
                        if any(tok in desc_low for tok in tokens):
                            row_disc = str(rule["discipline"])
                            break

            eff_p_ctx = f"{sheet_preamble} | {current_preamble[-220:]}".strip(" |")[:360]
            parsed_rows.append(
                ParsedBOQRow(
                    master_boq_id=f"BOQ-{safe_sheet}-R{r:04d}",
                    sheet_name=sheet_name,
                    row_number=r,
                    item_code=code_str,
                    row_kind=row_kind,
                    raw_description=desc_str,
                    full_inherited_description=full_desc,
                    parent_heading=parent_crumb,
                    preamble_context=eff_p_ctx,
                    unit=unit_str,
                    quantity=str(qty_dec) if qty_dec is not None else None,
                    rate=str(rate_dec) if rate_dec is not None else None,
                    amount=str(amt_dec) if amt_dec is not None else None,
                    formula_str=formula_str,
                    is_hidden_row=is_hidden,
                    discipline=row_disc,
                    anomalies=row_anomalies,
                )
            )

        # Exact sums (no quantize, no tolerance): a subtotal reconciles only if it equals the sum of the items at the
        # spreadsheet's own stored precision.
        q_sum = _clean_sum(sheet_computed_sum)
        non_item_sum = sum((Decimal(x["value"]) for x in non_item_amounts), Decimal("0"))
        rec_status = "UNPRICED_TENDER_BOQ" if q_sum == Decimal("0") else "PRICED_COMPUTED"
        if detected_subtotals and q_sum != Decimal("0"):
            last_sub = Decimal(detected_subtotals[-1]["value"])
            if _same_sheet_number(q_sum, last_sub):
                rec_status = "RECONCILED_EXACT"
            elif non_item_amounts and _same_sheet_number(q_sum + non_item_sum, last_sub):
                # Not a delta: the subtotal also adds amounts printed on lines the schema reads as narrative.
                rec_status = "RECONCILED_ONLY_WITH_NON_ITEM_ROW_AMOUNTS"
            else:
                rec_status = f"DELTA_{_clean_sum(q_sum - last_sub)}"

        reconciliation_diagnostics.append(
            {
                "sheet_name": sheet_name,
                "measured_items": sheet_measured_cnt,
                "provisional_sums": sheet_ps_cnt,
                "rate_only_items": sheet_ro_cnt,
                "computed_items_sum": str(q_sum),
                "computed_qty_x_rate_sum": str(_clean_sum(sheet_extension_sum)),
                "detected_sheet_subtotals": detected_subtotals,
                "amounts_on_non_item_rows": non_item_amounts,
                "reconciliation_status": rec_status,
            }
        )
        open_questions.extend(_number_issue_questions(source_path.name, sheet_name, number_issues))

    anomalies.extend(_hidden_sheet_findings(wb_v, wb_f, parsed_rows, spec_by_name))
    anomalies.extend(_hidden_column_findings(wb_v, wb_f, sheet_cells))
    c_anoms, c_questions = document_consistency_checks(
        source_path.name, parsed_rows, sheet_cells, schema.get("engineer_rulings") or {}
    )
    anomalies.extend(c_anoms)
    open_questions.extend(c_questions)

    wb_f.close()
    wb_v.close()

    return WorkbookAuditReport(
        file_name=source_path.name,
        visible_sheets=visible_sheets,
        hidden_sheets=hidden_sheets,
        skipped_auxiliary_sheets=skipped_aux,
        hidden_rows_count=hidden_rows_total,
        measured_items_count=sum(1 for x in parsed_rows if x.row_kind == "MEASURED_ITEM"),
        provisional_sums_count=sum(1 for x in parsed_rows if x.row_kind == "PROVISIONAL_SUM"),
        rate_only_count=sum(1 for x in parsed_rows if x.row_kind == "RATE_ONLY"),
        formula_anomalies=anomalies,
        shared_formula_sheets=detect_shared_formulas_xml(xlsx_path),
        reconciliation_diagnostics=reconciliation_diagnostics,
        rows=parsed_rows,
        open_questions=open_questions,
        fact_ledger=fact_ledger,
    )


def _clean_sum(d: Decimal) -> Decimal:
    """Drop binary-float residue beyond the spreadsheet's 15 significant digits; keep exact values unchanged."""
    sd = _sig(d)
    return d if sd == d else sd.normalize()


def _number_issue_questions(file_name: str, sheet_name: str, issues: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Turn refused numeric cells into ONE question per missing fact, with the document cells as evidence."""
    out: list[dict[str, Any]] = []
    tok_cells: dict[str, list[dict[str, Any]]] = {}
    for it in issues:
        if it["issue"] == "UNDECLARED_CURRENCY_TOKEN" and it.get("token"):
            tok_cells.setdefault(it["token"], []).append(it)
    if tok_cells:
        options = [
            {
                "value": [tok],
                "source": {
                    "type": "document",
                    "file": file_name,
                    "locator": f"{sheet_name}!{cells[0]['cell']} {cells[0]['text']!r} ({len(cells)} cells)",
                },
            }
            for tok, cells in sorted(tok_cells.items(), key=lambda kv: (-len(kv[1]), kv[0]))
        ]
        q = _q(
            f"{sheet_name}.row_semantics.currency_tokens",
            "Money cells carry a token that no cited fact declares as a currency; they were not read as numbers.",
            f"In '{sheet_name}', which of these printed tokens is the currency of the amounts?",
            f"في '{sheet_name}'، أيّ من هذه الرموز المطبوعة هو عملة المبالغ؟",
            options,
            impact="MATERIAL",
        )
        out.append(_open_question(q, f"has {sum(len(v) for v in tok_cells.values())} money cells with an undeclared token"))
    amb = [it for it in issues if it["issue"] == "AMBIGUOUS_DECIMAL_SEPARATOR"]
    if amb:
        ex = ", ".join(f"{a['cell']} {a['text']!r}" for a in amb[:3])
        q = _q(
            f"{sheet_name}.row_semantics.decimal_comma_mode",
            f"Numbers written as text can be read two ways (e.g. {ex}); one reading is 1000x the other.",
            f"In '{sheet_name}', is the comma the decimal mark or the thousands separator? (e.g. {ex})",
            f"في '{sheet_name}'، هل الفاصلة علامة عشرية أم فاصل آلاف؟ (مثال: {ex})",
            [
                {"value": "true", "label": "comma = decimal mark (1.250,50)"},
                {"value": "false", "label": "comma = thousands separator (1,250.50)"},
            ],
            impact="DECISIVE",
        )
        out.append(_open_question(q, f"has {len(amb)} numeric cells with an ambiguous decimal mark"))
    other = [it for it in issues if it["issue"] not in ("UNDECLARED_CURRENCY_TOKEN", "AMBIGUOUS_DECIMAL_SEPARATOR")]
    if other:
        ex = ", ".join(f"{a['cell']} {a['text']!r} ({a['issue']})" for a in other[:3])
        q = _q(
            f"{sheet_name}.numeric_cells",
            "These numeric cells do not fit the declared number convention and were not read.",
            f"In '{sheet_name}', how should these cells be read? {ex}",
            f"في '{sheet_name}'، كيف تُقرأ هذه الخانات؟ {ex}",
        )
        out.append(_open_question(q, f"has {len(other)} numeric cells that contradict the declared convention"))
    return out


def _hidden_sheet_findings(
    wb_v: Any, wb_f: Any, parsed_rows: list[ParsedBOQRow], spec_by_name: dict[str, dict[str, Any]]
) -> list[dict[str, Any]]:
    """Flag hidden sheets that carry numbers, and hidden sheets that are a priced copy of the bound bill.

    EVERY matching row is reported (no cap), each with the rule that matched it. The rules are exact:
      R1 description: a text cell equals a bill item's description (whitespace collapsed, case folded) and the row
         holds a non-zero number;
      R2 description_start+quantity+rate: the row holds the item's own quantity AND rate (both non-zero, exact) and a
         text cell that begins the item's description (a copy whose description was cut short);
      R3 item_code+quantity: a cell equals an item code that is unique in the bill, another cell equals that item's
         quantity exactly, and the row holds at least one more non-zero number (a rate or amount);
      R4 description_start+rate: a text cell that begins the item's description and the item's exact non-zero rate
         (a copy whose quantity the bill states as text or omits).
    The finding is a flag for the Engineer (a leaked estimate or a legacy IPC tab); nothing is excluded or priced.
    """
    findings: list[dict[str, Any]] = []
    actionable = [r for r in parsed_rows if r.row_kind in ("MEASURED_ITEM", "PROVISIONAL_SUM", "RATE_ONLY")]
    bill_desc: dict[str, ParsedBOQRow] = {}
    for r in actionable:
        k = _norm_text(r.raw_description)
        if k:
            bill_desc.setdefault(k, r)
    by_qty_rate: dict[tuple[Decimal, Decimal], list[ParsedBOQRow]] = {}
    for r in parsed_rows:
        if r.row_kind != "MEASURED_ITEM":
            continue
        q, rt = to_decimal(r.quantity), to_decimal(r.rate)
        if q and rt:
            by_qty_rate.setdefault((q, rt), []).append(r)
    code_count = Counter(r.item_code.strip() for r in actionable if r.item_code.strip())
    by_code = {r.item_code.strip(): r for r in actionable if r.item_code.strip() and code_count[r.item_code.strip()] == 1}
    rules = {
        "description": "R1: text cell equals the bill item's description (whitespace/case normalised) + a non-zero number",
        "description_start+quantity+rate": "R2: the item's exact quantity and rate + a text cell beginning its description",
        "item_code+quantity": "R3: a unique bill item code + that item's exact quantity + another non-zero number",
        "description_start+rate": "R4: a text cell beginning the item's description + the item's exact non-zero rate",
    }
    by_rate: dict[Decimal, list[ParsedBOQRow]] = {}
    for r in parsed_rows:  # any bill line with a rate (a priced line whose quantity is text reads as narrative)
        rt = to_decimal(r.rate)
        if rt:
            by_rate.setdefault(rt, []).append(r)
    for sname in wb_f.sheetnames:
        ws_f = wb_f[sname]
        if ws_f.sheet_state == "visible":
            continue
        if str((spec_by_name.get(sname) or {}).get("sheet_role", "")).upper() == "BOQ_BILL":
            continue
        ws_v = wb_v[sname]
        numeric_cells = 0
        formula_cells = 0
        copy_rows: list[dict[str, Any]] = []
        for r_idx, (v_row, f_row) in enumerate(
            zip(ws_v.iter_rows(values_only=True), ws_f.iter_rows(values_only=True)), start=1
        ):
            texts = [str(v).strip() for v in v_row if isinstance(v, str) and str(v).strip()]
            nums = [
                (c_idx, v)
                for c_idx, v in enumerate(v_row, start=1)
                if isinstance(v, (int, float, Decimal)) and not isinstance(v, bool) and v != 0
            ]
            numeric_cells += len(nums)
            formula_cells += sum(1 for f in f_row if isinstance(f, str) and f.startswith("="))
            if not nums:
                continue
            item = None
            how = ""
            match = next((t for t in texts if _norm_text(t) in bill_desc), None)
            if match:
                item, how = bill_desc[_norm_text(match)], "description"
            if item is None and len(nums) >= 2 and texts:
                vals = {Decimal(str(v)) for _, v in nums}
                for q in vals:
                    for rt in vals:
                        for cand in by_qty_rate.get((q, rt), []):
                            if any(cand.raw_description.strip().startswith(t) for t in texts):
                                item, how = cand, "description_start+quantity+rate"
                                break
                        if item:
                            break
                    if item:
                        break
            if item is None and len(nums) >= 2 and by_code:
                cell_strs = [re.sub(r"^(\d+)\.0+$", r"\1", str(v).strip()) for v in v_row if v is not None]
                for cs in cell_strs:
                    cand = by_code.get(cs)
                    if cand is None or cand.quantity is None:
                        continue
                    cq = Decimal(cand.quantity)
                    qty_hits = [c for c, v in nums if Decimal(str(v)) == cq]
                    others = [c for c, v in nums if Decimal(str(v)) != cq or len(qty_hits) > 1]
                    if qty_hits and others:
                        item, how = cand, "item_code+quantity"
                        break
            if item is None and texts:
                for _c, v in nums:
                    for cand in by_rate.get(Decimal(str(v)), []):
                        if any(len(t) > 1 and not t.isdigit() and cand.raw_description.strip().startswith(t) for t in texts):
                            item, how = cand, "description_start+rate"
                            break
                    if item:
                        break
            if item is not None:
                copy_rows.append(
                    {
                        "hidden_cell_row": r_idx,
                        "bill_item": item.master_boq_id,
                        "matched_on": how,
                        "rule": rules[how],
                        "numbers": [f"{get_column_letter(c)}{r_idx}={v}" for c, v in nums],
                    }
                )
        if copy_rows:
            by_rule = Counter(c["matched_on"] for c in copy_rows)
            findings.append(
                {
                    "sheet": sname,
                    "type": "HIDDEN_SHEET_PRICED_COPY_OF_BILL",
                    "detail": (
                        f"Hidden sheet '{sname}' ({ws_f.sheet_state}) repeats {len(copy_rows)} bill item rows with non-zero "
                        "numbers (quantities and/or rates): a possible leaked estimate or legacy priced copy. Every "
                        "matching row is listed; matched by " + ", ".join(f"{rules[k]} ({n})" for k, n in by_rule.items())
                        + ". Raise it with the Engineer before any file leaves the company."
                    ),
                    "matched_rows_count": len(copy_rows),
                    "rows": copy_rows,
                }
            )
        elif numeric_cells:
            findings.append(
                {
                    "sheet": sname,
                    "type": "HIDDEN_SHEET_WITH_NUMERIC_CONTENT",
                    "detail": (
                        f"Hidden sheet '{sname}' ({ws_f.sheet_state}) holds {numeric_cells} non-zero numeric cells and "
                        f"{formula_cells} formulas. No row matched a bill item by rules R1-R3; confirm its purpose with "
                        "the Engineer."
                    ),
                }
            )
    return findings


def _hidden_column_findings(wb_v: Any, wb_f: Any, sheet_cells: dict[str, dict[str, Any]]) -> list[dict[str, Any]]:
    """Hidden columns inside a bound bill that hold numbers on the bill's data rows (a leaked estimate column, an old
    rate column). Every non-zero numeric cell is listed with its reference; header numbering rows above the declared
    first data row are not bill data and are not reported."""
    out: list[dict[str, Any]] = []
    for sname, spec in sheet_cells.items():
        ws_f = wb_f[sname]
        ws_v = wb_v[sname]
        hidden_cols: set[int] = set()
        for key, dim in ws_f.column_dimensions.items():
            if not dim.hidden:
                continue
            lo = int(dim.min or column_index_from_string(key))
            hi = int(dim.max or lo)
            hidden_cols.update(range(lo, min(hi, ws_f.max_column or hi) + 1))
        r0 = int(spec.get("data_start_row") or 1)
        r1 = int(spec.get("data_end_row") or ws_v.max_row or 0)
        cells = []
        for c in sorted(hidden_cols):
            for r in range(r0, r1 + 1):
                v = ws_v.cell(r, c).value
                if isinstance(v, (int, float, Decimal)) and not isinstance(v, bool) and v != 0:
                    cells.append(f"{get_column_letter(c)}{r}={v}")
        if cells:
            cols = sorted({re.match(r"[A-Z]+", x).group(0) for x in cells}, key=column_index_from_string)
            out.append({
                "sheet": sname, "type": "HIDDEN_COLUMN_WITH_NUMBERS", "cell": ",".join(cols),
                "detail": (f"Hidden column(s) {', '.join(cols)} of bill '{sname}' hold {len(cells)} non-zero numbers on "
                           "the bill's data rows (all listed). Rule: any non-zero numeric cell in a hidden column of a "
                           "bound bill, between its first and last data row."),
                "rows": cells,
            })
    return out


def _ruling(rulings: dict[str, Any], field_name: str) -> Any:
    """An Engineer ruling (or document citation) recorded for a question, or None. Only a sourced Fact counts."""
    raw = rulings.get(field_name) if isinstance(rulings, dict) else None
    if isinstance(raw, dict) and "value" in raw and _source_problem(raw.get("source")) is None:
        return raw
    return None


def _norm_text(t: str) -> str:
    return re.sub(r"\s+", " ", str(t or "")).strip().casefold().rstrip(" .;:,")


def _family_stem(t: str) -> str:
    """A description with every number removed: '100mm blockwork wall' and '200mm blockwork wall' share one stem."""
    s = str(t or "").casefold().translate(_ARABIC_DIGITS_MAP)
    s = re.sub(r"\d+(?:[.,/x×:\-]\d+)*", " ", s)
    s = re.sub(r"[^\w\s]|_", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def _norm_unit(u: str) -> str:
    return str(u or "").casefold().replace(" ", "").replace(".", "").replace("²", "2").replace("³", "3")


def _cell_locator(sheet_cells: dict[str, dict[str, Any]], row: "ParsedBOQRow", fld: str) -> str:
    spec = sheet_cells.get(row.sheet_name) or {}
    if spec.get("pdf"):
        return f"Page {row.row_number // 1000}, table row {row.row_number % 1000} ({fld})"
    col = int(spec.get(fld) or 0)
    return f"{row.sheet_name}!{get_column_letter(col)}{row.row_number}" if col else f"{row.sheet_name}!R{row.row_number}"


def document_consistency_checks(
    file_name: str,
    rows: list["ParsedBOQRow"],
    sheet_cells: dict[str, dict[str, Any]],
    rulings: dict[str, Any] | None = None,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Checks a QS makes on every bill before pricing; each finding is a flag, and a contradiction is a question.

    1. Stated value vs amount: a provisional sum or single-quantity line whose description states an amount in words
       or in figures (beside a currency) that differs from its amount column -> DOCUMENT_CONFLICT with both cells.
       A description that states the amount twice (words and figures) differently -> DOCUMENT_CONFLICT.
    2. Unit family: items whose descriptions are identical except for their numbers, under the same heading, measured
       in different units -> flag + question. The engine never converts a unit.
    3. Duplicates: measured items with the same description, unit and quantity, and provisional sums with the same
       description, within or across bills -> flag listing every occurrence.
    Comparisons are exact; nothing here changes a parsed value. `rulings` holds recorded answers (sourced Facts).
    """
    rulings = rulings or {}
    anomalies: list[dict[str, Any]] = []
    questions: list[dict[str, Any]] = []
    items = [r for r in rows if r.row_kind in ("MEASURED_ITEM", "PROVISIONAL_SUM", "RATE_ONLY")]

    def doc(loc: str) -> dict[str, Any]:
        return {"type": "document", "file": file_name, "locator": loc}

    # 1. Stated value vs amount column, and words vs figures inside one description.
    for r in items:
        spec = sheet_cells.get(r.sheet_name) or {}
        qty = to_decimal(r.quantity)
        single = r.row_kind == "PROVISIONAL_SUM" or qty is None or qty == Decimal("1")
        vals = extract_stated_values(r.raw_description, spec.get("currency_tokens"), spec.get("decimal_comma_mode") or "auto")
        if not vals:
            continue
        desc_loc = _cell_locator(sheet_cells, r, "description")
        pairs = words_vs_figures_pairs(r.raw_description, spec.get("currency_tokens"), spec.get("decimal_comma_mode") or "auto")
        for pr in pairs:
            if pr["agree"]:
                continue
            fld = f"stated_amount[{r.master_boq_id}]"
            ruled = _ruling(rulings, fld)
            anomalies.append({"sheet": r.sheet_name, "row": r.row_number, "type": "WORDS_VS_FIGURES_CONFLICT",
                              "detail": (f"{desc_loc} states the amount in words as {pr['words_text']!r} "
                                         f"({pr['words_value']}) and in figures as {pr['figures_text']!r}."),
                              "ruling": None if ruled is None else ruled["value"]})
            if ruled is None:
                q = Question(fld, "The same description states two different amounts.",
                             f"{desc_loc} writes the amount in words as '{pr['words_text']}' ({pr['words_value']}) but in "
                             f"figures as '{pr['figures_text']}'. Which amount does the document intend?",
                             f"{desc_loc} يذكر المبلغ كتابةً '{pr['words_text']}' ({pr['words_value']}) وبالأرقام "
                             f"'{pr['figures_text']}'. أي المبلغين هو المقصود؟",
                             [{"value": str(pr["words_value"]), "label": "in words", "source": doc(f"{desc_loc} (words: {pr['words_text']})")},
                              {"value": str(pr["figures_value"]), "label": "in figures", "source": doc(f"{desc_loc} (figures: {pr['figures_text']})")}],
                             impact="DECISIVE")
                questions.append(_open_question(q, "is stated twice with different values in the same cell"))
        if not single:
            continue
        target = to_decimal(r.amount)
        target_fld = "amount"
        if target is None and r.rate is not None:
            target, target_fld = to_decimal(r.rate), "rate"
        stated = vals
        if target is None:
            if r.row_kind == "PROVISIONAL_SUM":
                anomalies.append({"sheet": r.sheet_name, "row": r.row_number, "type": "STATED_VALUE_WITHOUT_AMOUNT",
                                  "detail": f"{desc_loc} states " + ", ".join(repr(v["text"]) for v in stated)
                                            + " but the line carries no amount; a candidate for the provisional sum value.",
                                  "candidates": [{"value": str(v["value"] if v["value"] is not None else v["readings"]),
                                                  "source": doc(f"{desc_loc} ({v['text']})")} for v in stated]})
            continue
        for v in stated:
            readings = [v["value"]] if v["kind"] == "WORDS" else v["readings"]
            if any(_amounts_agree(rd, target, v.get("minor")) if v["kind"] == "WORDS" else rd == target for rd in readings):
                continue
            fld = f"stated_amount[{r.master_boq_id}]"
            ruled = _ruling(rulings, fld)
            tgt_loc = _cell_locator(sheet_cells, r, target_fld)
            shown = v["value"] if v["value"] is not None else " or ".join(str(x) for x in v["readings"])
            anomalies.append({"sheet": r.sheet_name, "row": r.row_number, "type": "STATED_VALUE_CONFLICT",
                              "detail": (f"{desc_loc} states {v['text']!r} ({shown}) but {tgt_loc} holds {target}."),
                              "ruling": None if ruled is None else ruled["value"]})
            if ruled is None and not any(qq["field"] == fld for qq in questions):
                q = Question(fld, "The description and the amount column state different values for the same line.",
                             f"{desc_loc} states the amount as '{v['text']}' ({shown}) but {tgt_loc} holds {target}. "
                             "Which value does the document intend?",
                             f"{desc_loc} يذكر المبلغ '{v['text']}' ({shown}) بينما {tgt_loc} يحمل {target}. "
                             "أي القيمتين هي المقصودة؟",
                             [{"value": str(target), "label": f"{target_fld} column", "source": doc(tgt_loc)},
                              {"value": str(shown), "label": "stated in the description", "source": doc(f"{desc_loc} ({v['text']})")}],
                             impact="DECISIVE")
                questions.append(_open_question(q, "is stated differently in the description and the amount column"))

    # 2. Unit inconsistent with its description family.
    fam: dict[tuple[str, str], list["ParsedBOQRow"]] = {}
    for r in items:
        if r.row_kind == "PROVISIONAL_SUM" or not str(r.unit or "").strip() or "LUMP_SUM_ITEM" in r.anomalies \
                or "PERCENTAGE_OF_BASE_ITEM" in r.anomalies:
            continue
        stem = _family_stem(r.raw_description)
        if not stem:
            continue
        parent = _family_stem(str(r.parent_heading or "").split(">")[-1])
        fam.setdefault((parent, stem), []).append(r)
    for (parent, stem), grp in fam.items():
        units: dict[str, list["ParsedBOQRow"]] = {}
        for r in grp:
            units.setdefault(_norm_unit(r.unit), []).append(r)
        if len(units) < 2:
            continue
        fld = f"unit_family[{(parent + ' / ' if parent else '') + stem}]"[:160]
        ruled = _ruling(rulings, fld)
        listing = "; ".join(f"{rs[0].unit}: " + ", ".join(_cell_locator(sheet_cells, x, "unit") for x in rs) for rs in units.values())
        anomalies.append({"sheet": grp[0].sheet_name, "row": grp[0].row_number, "type": "UNIT_INCONSISTENT_WITH_FAMILY",
                          "detail": (f"Items with the same description apart from their numbers ('{grp[0].raw_description[:70]}') "
                                     f"are measured in different units: {listing}. Not converted."),
                          "rows": [x.master_boq_id for x in grp], "ruling": None if ruled is None else ruled["value"]})
        if ruled is None:
            opts = [{"value": rs[0].unit, "label": f"{len(rs)} line(s)", "source": doc(", ".join(_cell_locator(sheet_cells, x, "unit") for x in rs))}
                    for rs in units.values()]
            opts.append({"value": "each_unit_as_printed", "label": "every line is right as printed"})
            q = Question(fld, "One description family is measured in two units; pricing one of them in the wrong unit "
                              "misprices it by the unit ratio.",
                         f"These items differ only in their numbers but are measured in different units ({listing}). "
                         "Which unit does the bill intend? (The engine does not convert; a wrong unit is raised as an RFI.)",
                         f"هذه البنود لا تختلف إلا في أرقامها لكنها مقاسة بوحدات مختلفة ({listing}). ما الوحدة المقصودة في "
                         "المقايسة؟ (لا يحوّل المحرك الوحدة؛ الوحدة الخاطئة تُرفع كاستيضاح.)", opts, impact="MATERIAL")
            questions.append(_open_question(q, "has items of one description family in different units"))

    # 3. Duplicates (flags only: a repeated line may be legitimate, e.g. identical blocks).
    def _is_ditto(r: "ParsedBOQRow") -> bool:
        phr = (sheet_cells.get(r.sheet_name) or {}).get("ditto_phrases") or []
        return any(p in r.raw_description.lower() for p in phr)

    dup_m: dict[tuple[str, str, str], list["ParsedBOQRow"]] = {}
    dup_ps: dict[str, list["ParsedBOQRow"]] = {}
    for r in items:
        key_d = _norm_text(r.raw_description)
        if not key_d:
            continue
        if r.row_kind == "PROVISIONAL_SUM":
            dup_ps.setdefault(key_d, []).append(r)
        elif r.row_kind == "MEASURED_ITEM" and r.quantity is not None and not _is_ditto(r):
            dup_m.setdefault((key_d, _norm_unit(r.unit), str(to_decimal(r.quantity))), []).append(r)
    for grp, kind in [(g, "DUPLICATE_MEASURED_ITEM") for g in dup_m.values()] + [(g, "DUPLICATE_PROVISIONAL_SUM") for g in dup_ps.values()]:
        if len(grp) < 2:
            continue
        occ = [{"master_boq_id": x.master_boq_id, "locator": _cell_locator(sheet_cells, x, "description"),
                "quantity": x.quantity, "unit": x.unit, "amount": x.amount} for x in grp]
        same_amount = kind == "DUPLICATE_PROVISIONAL_SUM" and len({x.amount for x in grp}) == 1
        anomalies.append({"sheet": grp[0].sheet_name, "row": grp[0].row_number, "type": kind,
                          "detail": (f"'{grp[0].raw_description[:80]}' appears {len(grp)} times"
                                     + (" with the same amount" if same_amount else "")
                                     + ": " + ", ".join(o["locator"] for o in occ)
                                     + ". Rule: identical description" + (", unit and quantity" if kind == "DUPLICATE_MEASURED_ITEM" else "")
                                     + ". Confirm it is not counted twice."),
                          "occurrences": occ})
    return anomalies, questions


# ---------------------------------------------------------------------------------------------------------------------
# Cross-document facts: conditions of contract named by each document, agent-declared fact probes, amounts written in
# words and figures in letters / bid forms, and item-level comparison of two bills of the same tender.
# The contract-form lexicon is a list of PUBLISHED standard forms (a definition, like the ISO currency list); a match
# only produces a cited mention. Two documents naming different forms is asked, never decided.
# ---------------------------------------------------------------------------------------------------------------------
_FORM_FAMILIES: list[tuple[str, re.Pattern[str]]] = [
    ("FIDIC", re.compile(r"\bFIDIC\b|فيديك")),
    ("JBCC", re.compile(r"\bJBCC\b")),
    ("NEC", re.compile(r"\bNEC\s?[34]\b|\bNEC\s+Engineering\s+and\s+Construction", re.I)),
    ("JCT", re.compile(r"\bJCT\b")),
    ("GCC (Construction Works)", re.compile(r"General\s+Conditions\s+of\s+Contract\s+for\s+Construction\s+Works", re.I)),
    ("AIA A201", re.compile(r"\bAIA\b[^.\n]{0,30}\bA201\b")),
    ("ICE Conditions", re.compile(r"\bICE\s+Conditions\s+of\s+Contract", re.I)),
]
_FIDIC_BOOKS = [
    ("Red Book", re.compile(r"\bRed\b|Conditions\s+of\s+Contract\s+for\s+Construction\b(?!\s+Works)|الأحمر|الاحمر", re.I)),
    ("Yellow Book", re.compile(r"\bYellow\b|Plant\s+and\s+Design|Design[\s-]+Build\b(?!\s+and\s+Operate)|الأصفر|الاصفر", re.I)),
    ("Silver Book", re.compile(r"\bSilver\b|EPC\s*/?\s*Turnkey|الفضي", re.I)),
    ("Green Book", re.compile(r"\bGreen\b|Short\s+Form", re.I)),
    ("Pink Book", re.compile(r"\bPink\b|MDB\s+Harmoni[sz]ed", re.I)),
    ("Gold Book", re.compile(r"\bGold\b|Design[\s,]+Build\s+and\s+Operate", re.I)),
    ("White Book", re.compile(r"\bWhite\s+Book\b|Client\s*/\s*Consultant", re.I)),
    ("Emerald Book", re.compile(r"\bEmerald\b|Underground\s+Works", re.I)),
]
_YEAR_RE = re.compile(r"\b(19[5-9]\d|20\d\d)\b")
_EDITION_RE = re.compile(r"\b(\d+\.\d+)\s*Edition|Edition\s*(\d+(?:\.\d+)?)\b", re.I)


def find_contract_form_mentions(text: str) -> list[dict[str, Any]]:
    """Standard conditions of contract a text names, with book, year and edition when the same sentence states them."""
    out: list[dict[str, Any]] = []
    if not text:
        return out
    flat = re.sub(r"\s+", " ", str(text))
    for family, rx in _FORM_FAMILIES:
        for m in rx.finditer(flat):
            end = flat.find(". ", m.end())
            window = flat[m.start(): (end if end != -1 else len(flat))][:140]
            nxt = [om.start() for _f, orx in _FORM_FAMILIES for om in orx.finditer(window) if om.start() > 0]
            if nxt:
                window = window[:min(nxt)]  # the sentence names another form: its details are not this one's
            year_m = _YEAR_RE.search(window)
            ed_m = _EDITION_RE.search(window)
            book = None
            if family == "FIDIC":
                book = next((b for b, brx in _FIDIC_BOOKS if brx.search(window)), None)
            mention = {"family": family, "book": book, "year": year_m.group(1) if year_m else None,
                       "edition": (ed_m.group(1) or ed_m.group(2)) if ed_m else None,
                       "text": window[:160], "start": m.start()}
            mention["value"] = " ".join(x for x in (family, book, mention["year"],
                                                    f"ed. {mention['edition']}" if mention["edition"] else None) if x)
            out.append(mention)
    return out


def _forms_compatible(a: dict[str, Any], b: dict[str, Any]) -> bool:
    if a["family"] != b["family"]:
        return False
    for k in ("book", "year", "edition"):
        if a.get(k) and b.get(k) and a[k] != b[k]:
            return False
    return True


def contract_form_conflicts(mentions: list[dict[str, Any]], rulings: dict[str, Any] | None = None
                            ) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """`mentions` carry `file` and `locator`. Incompatible mentions (another form, or another book, year or edition of
    the same form) are a DOCUMENT_CONFLICT: one question listing each distinct value with its first citation."""
    if not mentions:
        return [], []
    distinct: list[dict[str, Any]] = []
    for m in mentions:
        if not any(d["value"] == m["value"] for d in distinct):
            distinct.append(m)
    clash = [(a, b) for i, a in enumerate(distinct) for b in distinct[i + 1:] if not _forms_compatible(a, b)]
    if not clash:
        return [], []
    cites = {d["value"]: [f"{x['file']} {x['locator']}" for x in mentions if x["value"] == d["value"]] for d in distinct}
    anomalies = [{"type": "CONTRACT_FORM_CONFLICT",
                  "detail": "The documents name different conditions of contract: "
                            + "; ".join(f"{v} ({', '.join(c[:4])}{' ...' if len(c) > 4 else ''})" for v, c in cites.items()),
                  "mentions": [{k: x[k] for k in ("value", "file", "locator", "text")} for x in mentions]}]
    fld = "conditions_of_contract"
    if _ruling(rulings or {}, fld) is not None:
        anomalies[0]["ruling"] = _ruling(rulings or {}, fld)["value"]
        return anomalies, []
    opts = [{"value": d["value"], "label": d["text"][:90],
             "source": {"type": "document", "file": d["file"], "locator": d["locator"]}} for d in distinct]
    q = Question(fld, "The conditions of contract decide retention, advance, payment, time-bar and risk terms.",
                 "The tender documents name different conditions of contract ("
                 + ", ".join(f"{d['value']} in {d['file']} {d['locator']}" for d in distinct)
                 + "). Which one governs this tender (an addendum or the instructions to tenderers may say)?",
                 "تذكر وثائق العطاء شروط تعاقد مختلفة ("
                 + "، ".join(f"{d['value']} في {d['file']} {d['locator']}" for d in distinct)
                 + "). أيها يحكم هذا العطاء (قد ينص على ذلك ملحق أو تعليمات المناقصين)؟", opts, "DECISIVE")
    return anomalies, [{"field": fld, "reason": f"'{fld}' is named differently by the documents", "question": q.as_dict()}]


def fact_probe_conflicts(probes: list[dict[str, Any]], texts: list[tuple[str, str, str]],
                         rulings: dict[str, Any] | None = None) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Agent-declared fact probes ({"fact", "regex", "group"}) run over every (file, locator, text): a fact the
    documents state with two different values is a DOCUMENT_CONFLICT. The regex is the Agent's, read from the
    documents; the engine only collects every cited value and compares them exactly (whitespace collapsed)."""
    anomalies: list[dict[str, Any]] = []
    questions: list[dict[str, Any]] = []
    for pr in probes or []:
        fact = str(pr.get("fact") or "").strip()
        rx_src = pr.get("regex")
        if not fact or not rx_src:
            raise ValueError("[AGENT_SCHEMA_REQUIRED] each fact_probes entry needs 'fact' and 'regex'.")
        rx = re.compile(str(rx_src), re.I)
        grp = int(pr.get("group") or 0)
        hits: list[dict[str, Any]] = []
        for f_name, loc, txt in texts:
            for m in rx.finditer(re.sub(r"\s+", " ", txt or "")):
                val = re.sub(r"\s+", " ", (m.group(grp) if grp <= (m.lastindex or 0) else m.group(0)) or "").strip()
                if val:
                    hits.append({"value": val, "file": f_name, "locator": loc, "text": m.group(0)[:120]})
        values = list(dict.fromkeys(h["value"] for h in hits))
        if len(values) < 2:
            continue
        fld = f"fact[{fact}]"
        anomalies.append({"type": "FACT_STATED_DIFFERENTLY", "fact": fact,
                          "detail": f"'{fact}' is stated as " + "; ".join(
                              f"{v} ({', '.join(h['file'] + ' ' + h['locator'] for h in hits if h['value'] == v)})" for v in values),
                          "mentions": hits})
        if _ruling(rulings or {}, fld) is not None:
            continue
        first = {v: next(h for h in hits if h["value"] == v) for v in values}
        q = Question(fld, "The documents state this fact with different values.",
                     f"The documents state '{fact}' as " + ", ".join(f"{v} ({first[v]['file']} {first[v]['locator']})" for v in values)
                     + ". Which value applies?",
                     f"تذكر الوثائق '{fact}' بقيم مختلفة: " + "، ".join(f"{v} ({first[v]['file']} {first[v]['locator']})" for v in values)
                     + ". أي قيمة تنطبق؟",
                     [{"value": v, "label": first[v]["text"][:90],
                       "source": {"type": "document", "file": first[v]["file"], "locator": first[v]["locator"]}} for v in values],
                     "DECISIVE")
        questions.append({"field": fld, "reason": f"'{fld}' is stated with different values", "question": q.as_dict()})
    return anomalies, questions


def text_words_figures_conflicts(file_name: str, locator: str, text: str, rulings: dict[str, Any] | None = None,
                                 currency_tokens: Any = None) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """An amount written in words and in figures that disagree in a letter, form of tender or bid form."""
    anomalies: list[dict[str, Any]] = []
    questions: list[dict[str, Any]] = []
    for n, pr in enumerate(words_vs_figures_pairs(text, currency_tokens), start=1):
        if pr["agree"]:
            continue
        fld = f"stated_amount_text[{file_name}:{locator}:{n}]"
        anomalies.append({"type": "WORDS_VS_FIGURES_CONFLICT", "file": file_name, "locator": locator,
                          "detail": f"{file_name} {locator}: words '{pr['words_text']}' ({pr['words_value']}) vs "
                                    f"figures '{pr['figures_text']}'."})
        if _ruling(rulings or {}, fld) is not None:
            continue
        fv = pr["figures_value"]
        fv_s = str(fv) if not isinstance(fv, list) else " or ".join(str(x) for x in fv)
        q = Question(fld, "An amount written in words and in figures must agree; which one governs is a contract "
                          "matter (often stated in the instructions to tenderers).",
                     f"{file_name} {locator} writes the amount as '{pr['words_text']}' ({pr['words_value']}) in words "
                     f"and '{pr['figures_text']}' in figures. Which governs?",
                     f"{file_name} {locator} يكتب المبلغ '{pr['words_text']}' ({pr['words_value']}) كتابةً و"
                     f"'{pr['figures_text']}' بالأرقام. أيهما يحكم؟",
                     [{"value": str(pr["words_value"]), "label": "in words",
                       "source": {"type": "document", "file": file_name, "locator": f"{locator} (words)"}},
                      {"value": fv_s, "label": "in figures",
                       "source": {"type": "document", "file": file_name, "locator": f"{locator} (figures)"}}],
                     "DECISIVE")
        questions.append({"field": fld, "reason": f"'{fld}' is written differently in words and figures",
                          "question": q.as_dict()})
    return anomalies, questions


def compare_boq_documents(
    file_a: str, rows_a: list["ParsedBOQRow"], cells_a: dict[str, dict[str, Any]],
    file_b: str, rows_b: list["ParsedBOQRow"], cells_b: dict[str, dict[str, Any]],
    *, relation: str, rulings: dict[str, Any] | None = None,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Item-level comparison of two bills of the same tender (Excel vs PDF, REV-00 vs REV-01).

    Items are paired exactly: same item code and description (whitespace/case normalised), else same description and
    unit; a key that is not unique in either bill is not paired. Paired items with a different unit, quantity, rate or
    amount are listed with both cited cells. `relation` is "supersedes" when a cited addendum says which bill replaces
    the other (the differences are revisions, flagged) or "same_tender" (the differences are DOCUMENT_CONFLICTs: one
    question asks which bill governs).
    """
    def items(rows: list["ParsedBOQRow"]) -> list["ParsedBOQRow"]:
        return [r for r in rows if r.row_kind in ("MEASURED_ITEM", "PROVISIONAL_SUM", "RATE_ONLY")]

    ia, ib = items(rows_a), items(rows_b)

    def keyed(rows: list["ParsedBOQRow"], fn: Any) -> dict[Any, "ParsedBOQRow"]:
        cnt = Counter(fn(r) for r in rows)
        return {fn(r): r for r in rows if cnt[fn(r)] == 1 and fn(r) is not None}

    k1 = lambda r: (_norm_text(r.item_code), _norm_text(r.raw_description)) if r.item_code.strip() and r.raw_description.strip() else None  # noqa: E731
    k2 = lambda r: (_norm_text(r.raw_description), _norm_unit(r.unit)) if r.raw_description.strip() else None  # noqa: E731
    pairs: list[tuple["ParsedBOQRow", "ParsedBOQRow"]] = []
    used_a: set[str] = set()
    used_b: set[str] = set()
    for fn in (k1, k2):
        ma = keyed([r for r in ia if r.master_boq_id not in used_a], fn)
        mb = keyed([r for r in ib if r.master_boq_id not in used_b], fn)
        for k, ra in ma.items():
            rb = mb.get(k)
            if rb is not None:
                pairs.append((ra, rb))
                used_a.add(ra.master_boq_id)
                used_b.add(rb.master_boq_id)
    diffs: list[dict[str, Any]] = []
    for ra, rb in pairs:
        changed = []
        if _norm_unit(ra.unit) != _norm_unit(rb.unit):
            changed.append(("unit", ra.unit, rb.unit))
        for fld in ("quantity", "rate", "amount"):
            va, vb = to_decimal(getattr(ra, fld)), to_decimal(getattr(rb, fld))
            if va is not None and vb is not None and va != vb:
                changed.append((fld, str(va), str(vb)))
            elif (va is None) != (vb is None) and fld == "quantity":
                changed.append((fld, str(va), str(vb)))
        for fld, va, vb in changed:
            cell = {"unit": "unit", "quantity": "qty", "rate": "rate", "amount": "amount"}[fld]
            diffs.append({"item_code": ra.item_code, "description": ra.raw_description[:90], "field": fld,
                          file_a: va, file_b: vb,
                          "locator_a": _cell_locator(cells_a, ra, cell), "locator_b": _cell_locator(cells_b, rb, cell)})
    kind = "BOQ_REVISION_CHANGE" if relation == "supersedes" else "BOQ_DOCUMENTS_DIFFER"
    anomalies: list[dict[str, Any]] = []
    questions: list[dict[str, Any]] = []
    unpaired_a = [r for r in ia if r.master_boq_id not in used_a]
    unpaired_b = [r for r in ib if r.master_boq_id not in used_b]
    if diffs or (pairs and (unpaired_a or unpaired_b)):
        anomalies.append({
            "type": kind, "files": [file_a, file_b], "paired_items": len(pairs),
            "differences": diffs,
            "only_in_a": [{"item_code": r.item_code, "description": r.raw_description[:80],
                           "locator": _cell_locator(cells_a, r, "description")} for r in unpaired_a],
            "only_in_b": [{"item_code": r.item_code, "description": r.raw_description[:80],
                           "locator": _cell_locator(cells_b, r, "description")} for r in unpaired_b],
            "detail": (f"{file_a} vs {file_b}: {len(pairs)} items paired exactly, {len(diffs)} differences "
                       f"({', '.join(sorted({d['field'] for d in diffs})) or 'none'}), {len(unpaired_a)} items only in "
                       f"{file_a}, {len(unpaired_b)} only in {file_b}."),
        })
    if diffs and relation != "supersedes":
        fld = f"governing_boq[{file_a}|{file_b}]"
        if _ruling(rulings or {}, fld) is None:
            ex = "; ".join(f"{d['item_code'] or d['description'][:30]} {d['field']} {d[file_a]} ({d['locator_a']}) vs "
                           f"{d[file_b]} ({d['locator_b']})" for d in diffs[:4])
            q = Question(fld, "Two bills of the same tender state different quantities / units / amounts for the same "
                              "items; pricing the wrong one misprices every differing line.",
                         f"{file_a} and {file_b} differ on {len(diffs)} paired items (e.g. {ex}). Which bill governs, "
                         "or is one superseded by an addendum?",
                         f"تختلف {file_a} و{file_b} في {len(diffs)} بنداً متطابقاً (مثال: {ex}). أي المقايستين هي "
                         "الحاكمة، أم أن إحداهما ملغاة بملحق؟",
                         [{"value": file_a, "label": f"{file_a} governs",
                           "source": {"type": "document", "file": file_a, "locator": diffs[0]["locator_a"]}},
                          {"value": file_b, "label": f"{file_b} governs",
                           "source": {"type": "document", "file": file_b, "locator": diffs[0]["locator_b"]}}],
                         "DECISIVE")
            questions.append({"field": fld, "reason": f"'{fld}': two bills of the tender disagree", "question": q.as_dict()})
    return anomalies, questions


def find_soffice() -> str | None:
    """Locate LibreOffice: $CHARTERQS_SOFFICE, then PATH, then standard per-OS install folders."""
    override = os.environ.get("CHARTERQS_SOFFICE", "").strip()
    if override and Path(override).is_file():
        return override
    on_path = shutil.which("soffice") or shutil.which("libreoffice")
    if on_path:
        return on_path
    candidates: list[Path] = []
    for env_var in ("PROGRAMFILES", "PROGRAMFILES(X86)", "LOCALAPPDATA"):
        base = os.environ.get(env_var)
        if base:
            candidates.append(Path(base) / "LibreOffice" / "program" / "soffice.exe")
            candidates.append(Path(base) / "Programs" / "LibreOffice" / "program" / "soffice.exe")
    candidates.append(Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"))
    return next((str(c) for c in candidates if c.is_file()), None)


def recalculate_and_verify_xlsx(xlsx_path: Path, timeout_sec: int = 120, visible_only: bool = False) -> dict[str, Any]:
    soffice_bin = find_soffice()
    if not soffice_bin:
        # Nothing was recalculated: never report "ok". The static syntax findings are attached for information.
        return _not_verified(xlsx_path, "libreoffice_not_installed")

    with tempfile.TemporaryDirectory() as tmpdir:
        tmp_dir_path = Path(tmpdir)
        profile_dir = tmp_dir_path / "lo_profile"
        src_copy = tmp_dir_path / xlsx_path.name
        shutil.copy2(xlsx_path, src_copy)

        if visible_only:
            wb_chk = openpyxl.load_workbook(str(src_copy), data_only=False)
            hidden_names = [s for s in wb_chk.sheetnames if wb_chk[s].sheet_state != "visible"]
            if len(hidden_names) > 10:
                vis_formulas = []
                for s in wb_chk.sheetnames:
                    if wb_chk[s].sheet_state == "visible":
                        ws_c = wb_chk[s]
                        for rr in range(1, ws_c.max_row + 1):
                            for cc in range(1, ws_c.max_column + 1):
                                fv = ws_c.cell(rr, cc).value
                                if isinstance(fv, str) and fv.startswith("="):
                                    vis_formulas.append(fv)
                joined_vf = " ".join(vis_formulas)
                if not any(hn in joined_vf for hn in hidden_names):
                    for hn in hidden_names:
                        del wb_chk[hn]
                    wb_chk.save(str(src_copy))
            wb_chk.close()

        cmd = [
            soffice_bin,
            # A per-run profile keeps parallel runs isolated; as_uri() yields a valid file:/// URL on Windows too.
            f"-env:UserInstallation={profile_dir.resolve().as_uri()}",
            "--headless",
            "--convert-to",
            "xlsx",
            "--outdir",
            str(tmp_dir_path / "out"),
            str(src_copy),
        ]
        (tmp_dir_path / "out").mkdir(exist_ok=True)
        try:
            proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=timeout_sec)
        except subprocess.TimeoutExpired:
            return _not_verified(xlsx_path, f"timeout_after_{timeout_sec}s")
        recalc_file = tmp_dir_path / "out" / xlsx_path.name
        if proc.returncode != 0 or not recalc_file.exists():
            # Report the static check's verdict, but never pretend LibreOffice recalculated the file.
            return {**_not_verified(xlsx_path, "recalc_process_failed"), "stderr": (proc.stderr or "")[:500]}

        wb_val = openpyxl.load_workbook(str(recalc_file), data_only=True)
        wb_frm = openpyxl.load_workbook(str(src_copy), data_only=False)
        errors_found: list[dict[str, Any]] = []
        formula_count = 0

        for sname in wb_val.sheetnames:
            ws_v = wb_val[sname]
            ws_f = wb_frm[sname] if sname in wb_frm.sheetnames else None
            if visible_only and ws_v.sheet_state != "visible":
                continue
            for r in range(1, ws_v.max_row + 1):
                for c in range(1, ws_v.max_column + 1):
                    fval = ws_f.cell(r, c).value if ws_f else None
                    if isinstance(fval, str) and fval.startswith("="):
                        formula_count += 1
                    cval = ws_v.cell(r, c).value
                    if isinstance(cval, str) and any(tok in cval for tok in EXCEL_ERROR_TOKENS):
                        if len(errors_found) < 100:
                            errors_found.append(
                                {
                                    "sheet": sname,
                                    "cell": f"{get_column_letter(c)}{r}",
                                    "error": cval,
                                    "formula": str(fval or ""),
                                }
                            )
        wb_val.close()
        wb_frm.close()
        return {
            "status": "errors_found" if errors_found else "ok",
            "engine": "libreoffice_headless",
            "formula_cells_checked": formula_count,
            "total_errors": len(errors_found),
            "errors": errors_found,
        }


def _not_verified(xlsx_path: Path, reason: str) -> dict[str, Any]:
    """Result when LibreOffice did not recalculate the workbook. Status is NOT_VERIFIED (or errors_found when the
    static scan already proves a broken formula) - never "ok", because no formula value was checked."""
    static = _static_formula_syntax_scan(xlsx_path)
    return {
        "status": "errors_found" if static["total_errors"] else "NOT_VERIFIED",
        "engine": "static_xml_scan",
        "libreoffice_status": reason,
        "formula_cells_checked": 0,
        "formula_cells_found": static["formula_cells_checked"],
        "total_errors": static["total_errors"],
        "errors": static["errors"],
        "static_syntax_scan": {"status": static["status"], "total_errors": static["total_errors"]},
        "note": (
            "Formulas were NOT recalculated (LibreOffice unavailable or failed). Only a static syntax scan ran; "
            "install LibreOffice or open and recalculate the workbook before relying on its totals."
        ),
    }


def _static_formula_syntax_scan(xlsx_path: Path, note: str = "") -> dict[str, Any]:
    wb = openpyxl.load_workbook(str(xlsx_path), read_only=True, data_only=False)
    errors: list[dict[str, Any]] = []
    formula_count = 0
    for sname in wb.sheetnames:
        ws = wb[sname]
        for r, row_vals in enumerate(ws.iter_rows(values_only=True), start=1):
            for c, val in enumerate(row_vals, start=1):
                if isinstance(val, str) and val.startswith("="):
                    formula_count += 1
                    if val.count("(") != val.count(")") or any(tok in val for tok in EXCEL_ERROR_TOKENS):
                        errors.append(
                            {"sheet": sname, "cell": f"{get_column_letter(c)}{r}", "formula": val}
                        )
    wb.close()
    return {
        "status": "errors_found" if errors else "ok",
        "engine": "static_xml_scan",
        "formula_cells_checked": formula_count,
        "total_errors": len(errors),
        "errors": errors[:100],
        "note": note,
    }


def auto_fit_columns(ws: Any, min_width: int = 12, max_width: int = 64) -> None:
    from openpyxl.styles import Alignment, Border, Side

    subtle_row_border = Border(bottom=Side(style="thin", color="E4E4E7"))
    col_widths: dict[int, int] = {}
    for col in ws.columns:
        c_idx = col[0].column
        col_letter = get_column_letter(c_idx)
        max_line = min_width
        has_formula_or_num = False
        for cell in col[:400]:
            v = cell.value
            if v is None:
                continue
            if isinstance(v, (int, float, Decimal)):
                has_formula_or_num = True
                disp = f"{float(v):,.2f}"
                if len(disp) > max_line:
                    max_line = len(disp)
                continue
            if isinstance(v, str) and v.startswith("="):
                has_formula_or_num = True
                max_line = max(max_line, 16)
                continue
            for ln in str(v).splitlines():
                if len(ln) > max_line:
                    max_line = len(ln)
        pad = 6 if has_formula_or_num else 4
        w = max(min_width, min(max_width, max_line + pad))
        col_widths[c_idx] = w
        ws.column_dimensions[col_letter].width = w

    # Compute dynamic row heights & uniform vertical='center' alignment so multi-line rows never stagger!
    for r_idx in range(1, ws.max_row + 1):
        if r_idx == 1:
            ws.row_dimensions[r_idx].height = 28
            for c_idx in range(1, ws.max_column + 1):
                hc = ws.cell(r_idx, c_idx)
                cur_h = hc.alignment
                hc.alignment = Alignment(
                    horizontal=(cur_h.horizontal if (cur_h and cur_h.horizontal) else "left"),
                    vertical="center",
                    wrap_text=True,
                )
            continue
        max_lines = 1
        for c_idx in range(1, ws.max_column + 1):
            cell = ws.cell(r_idx, c_idx)
            cur_al = cell.alignment
            v = cell.value
            is_num_or_f = isinstance(v, (int, float, Decimal)) or (
                isinstance(v, str) and v.startswith("=") and cell.number_format and ("0" in cell.number_format or "%" in cell.number_format)
            )
            default_h = "right" if is_num_or_f else "left"
            horiz = (cur_al.horizontal if (cur_al and cur_al.horizontal) else default_h)
            wrap = bool(cur_al and cur_al.wrap_text)
            if v is not None and not (isinstance(v, str) and v.startswith("=")):
                s = str(v)
                eff_w = max(12, col_widths.get(c_idx, 20) - 3)
                lines_here = sum(max(1, math.ceil(len(ln) / eff_w)) for ln in s.splitlines()) or 1
                if lines_here > 1 or len(s) > eff_w:
                    wrap = True
                if lines_here > max_lines:
                    max_lines = lines_here
            cell.alignment = Alignment(horizontal=horiz, vertical="center", wrap_text=wrap, indent=(1 if horiz == "left" and c_idx > 1 else 0))
            if not (cell.border and (cell.border.top.style or cell.border.bottom.style)):
                cell.border = subtle_row_border
        ws.row_dimensions[r_idx].height = max(21, round(max_lines * 15.0 + 8, 1))

    # Configure clean Landscape A4 fit-to-1-page-wide setup for PDF/Print exports
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    if ws.max_row >= 2:
        ws.print_title_rows = "1:1"


def writeback_rates_to_client_boq(
    orig_boq_path: Path,
    out_boq_path: Path,
    schema: dict[str, Any],
    rates_by_master_id: dict[str, Decimal | str | float],
    *,
    amount_rounding: tuple[int, str] | None = None,
) -> dict[str, Any]:
    """Non-destructively write final Selling Rates into a clone of the Client's native `.xlsx` BOQ.

    Rates are written exactly as given (rounding them is the caller's sourced Fact). Where the client's amount cell
    has no formula, `=qty*rate` is written, wrapped in `ROUND(..., n)` only when `amount_rounding=(n, mode)` is
    passed from a cited/confirmed Fact (mode must be ROUND_HALF_UP, which is what a spreadsheet ROUND does).

    Guarantees:
    1. Preserves 100% of Client formulas (`=ROUND(E6*F6,2)`, `=SUM(...)`), merged cells, styles, and hidden tabs.
    2. Writes strictly into `(sheet_name, row_number, rate_col)` (and `amount_col` ONLY if client sheet has no formula there).
    3. Runs a cell-by-cell Zero-Mutation Integrity Audit verifying `0` client codes, descriptions, units, or quantities changed.
    4. Runs headless LibreOffice formula verification (`0` `#REF!`/`#VALUE!`/`#NAME?` errors on visible BOQ/Summary sheets).
    """
    legacy_source_note = ""
    if is_legacy_spreadsheet(orig_boq_path):
        legacy_source_note = (
            f"Client workbook '{Path(orig_boq_path).name}' is a legacy binary .xls; priced output is written as OpenXML "
            ".xlsx (macros are not carried over). Confirm via EITL whether the employer's portal accepts .xlsx or "
            "mandates its original template."
        )
        if Path(out_boq_path).suffix.lower() in LEGACY_SPREADSHEET_EXTS:
            out_boq_path = Path(out_boq_path).with_suffix(".xlsx")
    if amount_rounding is not None and amount_rounding[1] != "ROUND_HALF_UP":
        raise ValueError(
            "[ROUNDING_NOT_EXPRESSIBLE] A spreadsheet ROUND() rounds half away from zero (ROUND_HALF_UP); "
            f"{amount_rounding[1]} cannot be written as a live client formula."
        )
    rep = parse_boq_with_schema(orig_boq_path, schema)
    rep.require_complete()
    orig_boq_path = materialize_openxml_workbook(Path(orig_boq_path))
    spec_by_name = {str(s["sheet_name"]): s for s in (schema.get("sheets") or []) if "sheet_name" in s}
    bound_bill_sheets = {
        name for name, s in spec_by_name.items() if str(s.get("sheet_role", "")).upper() == "BOQ_BILL"
    }

    # Upfront validation BEFORE touching out_boq_path: unique IDs/targets, valid rate_col, and zero-blank gate
    seen_master_ids: dict[str, tuple[str, int]] = {}
    seen_targets: set[tuple[str, int]] = set()
    missing_rates: list[str] = []
    planned_writes: list[tuple[ParsedBOQRow, int, int, int, Decimal]] = []

    for row in rep.rows:
        if row.row_kind not in ("MEASURED_ITEM", "RATE_ONLY"):
            continue
        if row.master_boq_id in seen_master_ids:
            prev_sheet, prev_row = seen_master_ids[row.master_boq_id]
            raise ValueError(
                f"[DUPLICATE_MASTER_BOQ_ID] Duplicate master_boq_id '{row.master_boq_id}' "
                f"targeting both {prev_sheet}!R{prev_row} and {row.sheet_name}!R{row.row_number}."
            )
        seen_master_ids[row.master_boq_id] = (row.sheet_name, row.row_number)
        target = (row.sheet_name, row.row_number)
        if target in seen_targets:
            raise ValueError(
                f"[DUPLICATE_WRITEBACK_TARGET] Multiple BOQ rows target the same cell {row.sheet_name}!R{row.row_number}."
            )
        seen_targets.add(target)

        s_spec = spec_by_name.get(row.sheet_name) or spec_by_name.get(row.sheet_name.strip())
        if not s_spec:
            continue
        cols = s_spec.get("columns") or {}
        rate_c = int(cols.get("rate_col") or 0)
        amt_c = int(cols.get("amount_col") or 0)
        qty_c = int(cols.get("qty_col") or 0)
        if rate_c <= 0:
            raise ValueError(f"Sheet '{row.sheet_name}' schema lacks `rate_col` required for Client BOQ write-back.")

        raw_r = rates_by_master_id.get(row.master_boq_id)
        if raw_r is None:
            if row.row_kind == "MEASURED_ITEM":
                missing_rates.append(row.master_boq_id)
            continue

        r_dec = to_decimal(raw_r)
        if r_dec is None:
            missing_rates.append(row.master_boq_id)
            continue
        planned_writes.append((row, rate_c, amt_c, qty_c, r_dec))

    if missing_rates:
        raise ValueError(
            f"[ZERO_BLANK_WRITEBACK_GATE] Refusing incomplete Client BOQ write-back; missing rates for {len(missing_rates)} measured items: {missing_rates[:10]}"
        )

    # Stage edits & integrity audit in an isolated temporary directory; commit out_boq_path only after all checks pass
    with tempfile.TemporaryDirectory() as stage_dir:
        staged_path = Path(stage_dir) / out_boq_path.name
        shutil.copy2(orig_boq_path, staged_path)

        wb_edit = openpyxl.load_workbook(str(staged_path), data_only=False)
        written_cells: set[tuple[str, int, int]] = set()
        written_count = 0
        computed_extension_total = Decimal("0.00")

        try:
            for row, rate_c, amt_c, qty_c, r_q in planned_writes:
                ws = wb_edit[row.sheet_name]
                # A float carries the rate exactly to 15 significant digits (the spreadsheet's own precision).
                ws.cell(row.row_number, rate_c).value = float(r_q)
                written_cells.add((row.sheet_name, row.row_number, rate_c))
                written_count += 1

                if row.row_kind == "MEASURED_ITEM" and row.quantity:
                    q_dec = Decimal(row.quantity)
                    existing_f = ws.cell(row.row_number, amt_c).value if amt_c > 0 else None
                    client_round = _cell_rounding(existing_f) if isinstance(existing_f, str) else None
                    if client_round is not None:
                        ext = (q_dec * r_q).quantize(Decimal(1).scaleb(-client_round[0]), rounding=client_round[1])
                    elif amount_rounding is not None:
                        ext = round_money(q_dec * r_q, amount_rounding[0], amount_rounding[1])
                    else:
                        ext = q_dec * r_q
                    computed_extension_total += ext
                    if amt_c > 0 and qty_c > 0:
                        if not (isinstance(existing_f, str) and existing_f.startswith("=")):
                            prod = f"{get_column_letter(qty_c)}{row.row_number}*{get_column_letter(rate_c)}{row.row_number}"
                            ws.cell(row.row_number, amt_c).value = (
                                f"=ROUND({prod},{int(amount_rounding[0])})" if amount_rounding is not None else f"={prod}"
                            )
                            written_cells.add((row.sheet_name, row.row_number, amt_c))

            wb_edit.save(str(staged_path))

            # Zero-Mutation Integrity Audit across ALL visible sheets (every non-written cell formula/literal must match 100%!)
            wb_orig_f = openpyxl.load_workbook(str(orig_boq_path), read_only=True, data_only=False)
            mutated_client_cells: list[str] = []
            try:
                for sname in wb_orig_f.sheetnames:
                    ws_o = wb_orig_f[sname]
                    ws_n = wb_edit[sname]
                    if ws_o.sheet_state != "visible" and sname not in bound_bill_sheets:
                        continue
                    for rr, orig_row in enumerate(ws_o.iter_rows(values_only=True), start=1):
                        for cc, vo in enumerate(orig_row, start=1):
                            if (sname, rr, cc) in written_cells:
                                continue
                            vn = ws_n.cell(rr, cc).value
                            if vo != vn:
                                mutated_client_cells.append(f"{sname}!{get_column_letter(cc)}{rr}: {vo!r} -> {vn!r}")
            finally:
                wb_orig_f.close()
        finally:
            wb_edit.close()

        if mutated_client_cells:
            raise RuntimeError(f"[CLIENT_BOQ_MUTATION_ERROR] Non-rate cells modified: {mutated_client_cells[:5]}")

        recalc = recalculate_and_verify_xlsx(staged_path, visible_only=True)

        # Atomic commit to destination path only after all gates and audits pass
        out_boq_path.parent.mkdir(parents=True, exist_ok=True)
        tmp_commit = out_boq_path.parent / f".{out_boq_path.name}.{os.getpid()}.tmp"
        try:
            shutil.copy2(staged_path, tmp_commit)
            os.replace(tmp_commit, out_boq_path)
        except Exception:
            if tmp_commit.exists():
                tmp_commit.unlink(missing_ok=True)
            raise

    return {
        "status": "ok",
        "priced_client_boq": str(out_boq_path),
        "items_written": written_count,
        "computed_measured_selling_total": str(computed_extension_total),
        "mutated_non_rate_cells_count": len(mutated_client_cells),
        "formula_verification": recalc,
        **({"eitl_format_warning": legacy_source_note} if legacy_source_note else {}),
    }
