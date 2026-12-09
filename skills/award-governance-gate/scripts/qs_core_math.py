#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""CharterQS Pure-Stdlib Core Math, Universal Decimal Parser, ISO-4217 Precision & BOQ Row Model.

100% Python standard library (`decimal`, `dataclasses`, `re`, `unicodedata`) with ZERO third-party
dependencies so every financial, governance, PDF-math, and sandbox micro-kernel tool can import exact
Decimal parsing and currency quantization even in air-gapped or minimal runtimes without `openpyxl`.
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Any

# ISO-4217 minor-unit exponents differing from standard 2 decimal places
ISO4217_ZERO_DECIMAL_CURRENCIES: frozenset[str] = frozenset(
    {
        "BIF", "CLP", "DJF", "GNF", "ISK", "JPY", "KMF", "KRW", "PYG",
        "RWF", "UGX", "UYI", "VND", "VUV", "XAF", "XOF", "XPF",
    }
)
ISO4217_THREE_DECIMAL_CURRENCIES: frozenset[str] = frozenset(
    {"BHD", "IQD", "JOD", "KWD", "LYD", "OMR", "TND"}
)
ISO4217_FOUR_DECIMAL_CURRENCIES: frozenset[str] = frozenset({"CLF", "UYW"})

# 2-to-4 letter engineering/BOQ measurement unit abbreviations that must NEVER be stripped as currency codes
_MEASUREMENT_UNIT_DENYLIST: frozenset[str] = frozenset(
    {
        "AMP", "BAG", "BAR", "BBL", "BOX", "BTU", "CAL", "CFM", "CM", "CM2", "CM3",
        "CUM", "CWT", "DAY", "DEG", "DOZ", "FT", "FT2", "FT3", "GAL", "GPM", "GW",
        "HA", "HEC", "HP", "HR", "HRS", "HZ", "IN", "INC", "KG", "KGS", "KM", "KM2",
        "KN", "KPA", "KW", "KVA", "KWH", "LB", "LBS", "LIN", "LIT", "LPM", "LOT",
        "LTR", "LUX", "M2S", "M3H", "MAX", "MI", "MIN", "ML", "MM", "MM2", "MM3",
        "MN", "MO", "MPA", "MTR", "MTS", "MW", "MWAT", "MWH", "NOS", "OHM", "OZ",
        "OZS", "PA", "PAIR", "PCS", "PKT", "PSI", "QTY", "REV", "RFT", "RM", "RMT",
        "RPM", "SEC", "SET", "SFT", "SQF", "SQM", "SQY", "SUM", "SYD", "TON", "TR",
        "TRN", "UNT", "VOL", "WAT", "WK", "WKS", "YD", "YDS", "YR", "YRS", "NAN", "INF",
    }
)

_ARABIC_DIGITS_MAP = str.maketrans(
    "٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹٫٬",
    "01234567890123456789.,",
)
_INVISIBLE_BIDI_RE = re.compile(r"[\u200b-\u200f\u202a-\u202e\u2066-\u2069\ufeff\u00a0\u202f]")
_APOSTROPHE_THOUSANDS_RE = re.compile(r"(?<=\d)['\u2019\u02bc](?=\d{3}(?:\D|$))")
_SCI_NOTATION_RE = re.compile(r"^(?:\d+(?:\.\d*)?|\.\d+)[eE][+-]?\d+$")

# Multi-character currency prefixes/abbreviations (Latin & Arabic dotted forms) + structural 3-letter ISO-4217 codes.
# Note: "RM" (Malaysian Ringgit) is prefix-only so suffix "50 RM" (Running Meter) is never stripped as currency;
# "Ft" and "kn" are omitted from localized abbreviations so "20ft" (feet) and "250kN" (kilonewtons) stay untouched (ISO "HUF"/"HRK" still work).
_ARABIC_CUR_RE = r"ر\.س\.?|ج\.م\.?|د\.إ\.?|د\.ك\.?|ر\.ق\.?|د\.ب\.?|ر\.ع\.?|د\.م\.?|د\.ت\.?|د\.ج\.?|د\.ع\.?|د\.أ\.?|د\.ل\.?|ل\.ل\.?|ل\.س\.?|ر\.ي\.?"
_LOCALIZED_PREFIX_CURRENCY_RE = (
    rf"(?:US\$|CA\$|AU\$|NZ\$|HK\$|SG\$|NT\$|R\$|C\$|A\$|S\$|CHF|RMB|RM|Rp|Rs\.?|Kr\.?|zł|Kč|lei|Дин\.?|лв\.?|грн\.?|SR|TL|KD|BD|JD|LL|LE|DH|DHS|DA|DT|{_ARABIC_CUR_RE})"
)
_LOCALIZED_SUFFIX_CURRENCY_RE = (
    rf"(?:US\$|CA\$|AU\$|NZ\$|HK\$|SG\$|NT\$|R\$|C\$|A\$|S\$|CHF|RMB|Rp|Rs\.?|Kr\.?|zł|Kč|lei|Дин\.?|лв\.?|грн\.?|SR|TL|KD|BD|JD|LL|LE|DH|DHS|DA|DT|{_ARABIC_CUR_RE})"
)
_PREFIX_CUR_TOKEN_RE = re.compile(
    rf"^(?:(?P<loc>{_LOCALIZED_PREFIX_CURRENCY_RE})\.?|(?P<iso>[A-Za-z]{{3}})\.?)(?=[ \t]|[+\-(0-9.])",
    re.IGNORECASE,
)
_SUFFIX_CUR_TOKEN_RE = re.compile(
    rf"(?<=[ \t0-9)\-])(?:[ \t]*(?P<loc>{_LOCALIZED_SUFFIX_CURRENCY_RE})\.?|[ \t]+(?P<iso>[A-Za-z]{{3}})\.?|[ \t]*(?<=[\d)])(?P<iso_tight>[A-Za-z]{{3}})\.?)$",
    re.IGNORECASE,
)


def resolve_currency_decimals(
    currency: str | None = None,
    explicit_decimals: int | str | None = None,
) -> int:
    """Resolve minor-unit decimal places for any ISO-4217 currency or explicit override (0..6)."""
    if explicit_decimals is not None and str(explicit_decimals).strip() != "":
        d = int(str(explicit_decimals).strip())
        if not (0 <= d <= 6):
            raise ValueError(f"currency_decimals must be between 0 and 6, got {explicit_decimals!r}")
        return d
    if currency:
        code = re.sub(r"[^A-Za-z]", "", str(currency)).upper()
        if code in ISO4217_ZERO_DECIMAL_CURRENCIES:
            return 0
        if code in ISO4217_THREE_DECIMAL_CURRENCIES or code in {"KD", "BD", "JD", "DT"}:
            return 3
        if code in ISO4217_FOUR_DECIMAL_CURRENCIES:
            return 4
    return 2


def resolve_rate_decimals(
    currency_decimals: int = 2,
    explicit_rate_decimals: int | str | None = None,
) -> int:
    """Resolve decimal places for unit rates (defaults to currency_decimals, configurable up to 6 for micro-rates)."""
    if explicit_rate_decimals is not None and str(explicit_rate_decimals).strip() != "":
        d = int(str(explicit_rate_decimals).strip())
        if not (0 <= d <= 6):
            raise ValueError(f"rate_decimals must be between 0 and 6, got {explicit_rate_decimals!r}")
        return d
    return currency_decimals


def quantize_dec(val: Decimal, decimals: int = 2) -> Decimal:
    """Quantize Decimal with commercial ROUND_HALF_UP to `decimals` places."""
    quantum = Decimal(10) ** (-decimals) if decimals > 0 else Decimal("1")
    return val.quantize(quantum, rounding=ROUND_HALF_UP)


def excel_number_format(decimals: int = 2) -> str:
    """Build Excel numeric format string matching `decimals` (e.g., `#,##0`, `#,##0.00`, `#,##0.000`)."""
    if decimals <= 0:
        return "#,##0"
    return "#,##0." + ("0" * decimals)


def is_caps_banner(text: str) -> bool:
    """Script-safe structural check for ALL-CAPS section banners.

    Requires cased letters (Latin/Cyrillic/Greek) to form a majority (>= 55%) of ALL alphabetic
    characters in `text` before testing uppercase ratio (>= 78%), preventing short English acronyms
    (e.g., `UPVC`, `ASTM`, `HVAC`) embedded inside Arabic/CJK/unicameral specification lines from
    falsely triggering banner classification.
    """
    alpha_chars = [ch for ch in text if ch.isalpha()]
    if not alpha_chars:
        return False
    cased_chars = [ch for ch in alpha_chars if ch.isupper() or ch.islower()]
    if not cased_chars or (len(cased_chars) / len(alpha_chars)) < 0.55:
        return False
    return (sum(1 for ch in cased_chars if ch.isupper()) / len(cased_chars)) >= 0.78


def _is_unicode_currency_symbol(ch: str) -> bool:
    return unicodedata.category(ch) == "Sc"


def _strip_one_currency(text: str, extra_tokens: set[str] | None = None) -> tuple[str, bool]:
    s = text.strip()
    if not s:
        return s, False

    # 1. Any leading or trailing Unicode currency symbol (category 'Sc': $, €, £, ¥, ₹, ₺, ﷼, ₦, ₩, ₪, ₽, ₫, ₱, etc.)
    if _is_unicode_currency_symbol(s[0]):
        return s[1:].strip(), True
    if _is_unicode_currency_symbol(s[-1]):
        return s[:-1].strip(), True

    # 2. Schema-supplied custom currency tokens
    if extra_tokens:
        s_low = s.lower()
        for tok in sorted(extra_tokens, key=len, reverse=True):
            if not tok:
                continue
            if s_low.startswith(tok) and len(s) > len(tok) and not s[len(tok)].isalpha():
                return s[len(tok) :].strip(), True
            if s_low.endswith(tok) and len(s) > len(tok) and not s[-len(tok) - 1].isalpha():
                return s[: -len(tok)].strip(), True

    # 3. Prefix localized or 3-letter ISO-4217 currency code
    m_pre = _PREFIX_CUR_TOKEN_RE.match(s)
    if m_pre:
        tok_up = (m_pre.group("iso") or m_pre.group("loc") or "").upper().rstrip(".")
        if m_pre.group("loc") and tok_up == "RM":
            return s[m_pre.end() :].strip(), True
        if not tok_up or tok_up not in _MEASUREMENT_UNIT_DENYLIST:
            return s[m_pre.end() :].strip(), True

    # 4. Suffix localized or 3-letter ISO-4217 currency code (rejecting measurement units like "100 SQM", "20ft", "250kN", "50 RM")
    m_suf = _SUFFIX_CUR_TOKEN_RE.search(s)
    if m_suf:
        tok_up = (m_suf.group("iso") or m_suf.group("iso_tight") or m_suf.group("loc") or "").upper().rstrip(".")
        if not tok_up or tok_up not in _MEASUREMENT_UNIT_DENYLIST:
            return s[: m_suf.start()].strip(), True

    return s, False


def to_decimal(
    val: Any,
    null_tokens: set[str] | None = None,
    decimal_comma_mode: str = "auto",
    currency_tokens: set[str] | None = None,
) -> Decimal | None:
    r"""Convert raw cell value to exact Decimal with zero locale or currency hardcodes.

    Handles:
    - Eastern Arabic & Persian digits (`٠-٩`, `۰-۹`) and decimal/thousands marks (`٫`, `٬`)
    - Invisible BiDi marks & NBSP/narrow-NBSP spaces
    - Universal Unicode `Sc` currency symbols + 3-letter ISO-4217 & localized currency codes (prefix/suffix, inside/outside parens, before/after trailing sign e.g. `"1,250.50 SAR-"`)
    - Swiss/international apostrophe thousands (`1'250.50`, `1’250.50`) and space thousands (`165 315,00`)
    - Accounting parentheses negatives `(25,000.00)` and leading/trailing signs
    - Safe comma/dot separator disambiguation across `"auto"`, `"true"`, and `"false"` modes:
      * `"0,125"` (`^0,\d+$`) and `"12,3750"` (`^\d+,\d{4,}$`) are NEVER valid thousands groupings, so `"auto"` always parses them as `0.125` and `12.375` instead of 1,000x/10,000x integer inflation!
      * Multi-dot integers `"1.250.000"` (`^[1-9]\d{0,2}(?:\.\d{3}){2,}$`) parse as `1250000`, and in `decimal_comma_mode="true"` single-dot thousands `"25.000"` parse as `25000`.
    """
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, Decimal):
        return val if val.is_finite() else None
    if isinstance(val, (int, float)):
        try:
            d = Decimal(str(val))
            return d if d.is_finite() else None
        except InvalidOperation:
            return None
    if not isinstance(val, str):
        return None

    cleaned = _INVISIBLE_BIDI_RE.sub("", val).translate(_ARABIC_DIGITS_MAP).strip()
    if not cleaned or "\n" in cleaned or "\r" in cleaned:
        return None
    if null_tokens and cleaned.lower() in null_tokens:
        return None

    extra_cur = {t.strip().lower() for t in currency_tokens if t and t.strip()} if currency_tokens else None
    neg = False
    has_sign = False
    has_currency = False

    # 1. Optional outer leading or trailing sign before currency stripping (e.g. "-$1,250.50", "1,250.50 SAR-")
    if cleaned[0] in "+-":
        rem = cleaned[1:].strip()
        if not rem:
            return None
        _, probe_cur = _strip_one_currency(rem, extra_cur)
        if probe_cur or rem[0].isdigit() or rem[0] == ".":
            neg = cleaned[0] == "-"
            has_sign = True
            cleaned = rem
    elif cleaned.endswith("-") and len(cleaned) > 1:
        rem = cleaned[:-1].strip()
        if rem:
            _, probe_cur = _strip_one_currency(rem, extra_cur)
            if probe_cur or rem[-1].isdigit():
                neg = True
                has_sign = True
                cleaned = rem

    # 2. Strip outer currency prefix or suffix
    cleaned, stripped_cur = _strip_one_currency(cleaned, extra_cur)
    if stripped_cur:
        has_currency = True
    if not cleaned:
        return None

    # 3. Accounting parentheses negative: "(25,000.00)", "($1,250.50)", "(1,250.50 EGP)"
    if cleaned.startswith("(") and cleaned.endswith(")") and len(cleaned) > 2:
        if has_sign:
            return None
        neg = True
        has_sign = True
        cleaned = cleaned[1:-1].strip()
        if not has_currency:
            cleaned, stripped_inner = _strip_one_currency(cleaned, extra_cur)
            if stripped_inner:
                has_currency = True
        if not cleaned:
            return None

    # 4. Trailing percentage sign: "15%" -> Decimal("15") (never combined with currency)
    if cleaned.endswith("%"):
        if has_currency:
            return None
        cleaned = cleaned[:-1].strip()
        if not cleaned:
            return None

    # 5. Remaining inner leading or trailing sign after currency stripping (e.g. "SAR -1,250.50", "USD 1,250.50-")
    if cleaned[0] in "+-":
        if has_sign:
            return None
        neg = cleaned[0] == "-"
        has_sign = True
        cleaned = cleaned[1:].strip()
    elif cleaned.endswith("-"):
        if has_sign:
            return None
        neg = True
        has_sign = True
        cleaned = cleaned[:-1].strip()

    if not cleaned:
        return None

    # Second chance suffix currency if sign sat at very end before currency or vice versa
    if not has_currency:
        cleaned, stripped_late = _strip_one_currency(cleaned, extra_cur)
        if stripped_late:
            has_currency = True
        if not cleaned:
            return None

    # 6. Scientific notation ("1.5e6", "2.5E-3")
    if _SCI_NOTATION_RE.fullmatch(cleaned):
        try:
            d = Decimal(("-" if neg else "") + cleaned)
            return d if d.is_finite() else None
        except InvalidOperation:
            return None

    # 7. Strip apostrophe thousands ("1'250'000.50") and horizontal space thousands ("165 315,00")
    cleaned = _APOSTROPHE_THOUSANDS_RE.sub("", cleaned)
    if re.fullmatch(r"\d[\d \t.,]*\d", cleaned):
        cleaned = re.sub(r"[ \t]+", "", cleaned)

    # Reject any remaining non-numeric characters ("Pour Mémoire", "100m2", "Item 10", "NaN", "Inf")
    if not re.fullmatch(r"[\d.,]+", cleaned) or not any(ch.isdigit() for ch in cleaned):
        return None

    mode = (decimal_comma_mode or "auto").strip().lower()

    if "," in cleaned and "." in cleaned:
        # Whichever separator appears LAST is the decimal separator ("1.250,50" vs "1,250.50")
        if cleaned.rfind(",") > cleaned.rfind("."):
            cleaned = cleaned.replace(".", "").replace(",", ".")
        else:
            cleaned = cleaned.replace(",", "")
    elif "," in cleaned:
        comma_count = cleaned.count(",")
        if mode == "true":
            if comma_count == 1:
                cleaned = cleaned.replace(",", ".")
            elif re.fullmatch(r"[1-9]\d{0,2}(?:,\d{3})+", cleaned):
                cleaned = cleaned.replace(",", "")
            else:
                return None
        elif mode == "false":
            if re.fullmatch(r"[1-9]\d{0,2}(?:,\d{3})+", cleaned):
                cleaned = cleaned.replace(",", "")
            else:
                return None
        else:
            # "auto" mode:
            # - Single comma with 1-2 fractional digits ("125,5", "125,50"), OR leading zero ("0,125", "00,500"),
            #   OR >=4 fractional digits ("12,3750") can ONLY be a decimal comma (never valid thousands grouping!).
            # - Multi-comma valid grouping ("1,250,000") or "[1-9]\d{0,2},\d{3}" defaults to US thousands unless mode="true".
            if comma_count == 1 and (
                re.fullmatch(r"\d+,\d{1,2}", cleaned)
                or re.fullmatch(r"0+,\d+", cleaned)
                or re.fullmatch(r"\d+,\d{4,}", cleaned)
            ):
                cleaned = cleaned.replace(",", ".")
            elif re.fullmatch(r"[1-9]\d{0,2}(?:,\d{3})+", cleaned):
                cleaned = cleaned.replace(",", "")
            else:
                return None
    elif "." in cleaned:
        dot_count = cleaned.count(".")
        if dot_count > 1:
            # Multiple dots are valid ONLY as EU thousands separators ("1.250.000" -> "1250000")
            if re.fullmatch(r"[1-9]\d{0,2}(?:\.\d{3}){2,}", cleaned):
                cleaned = cleaned.replace(".", "")
            else:
                return None
        elif mode == "true" and re.fullmatch(r"[1-9]\d{0,2}\.\d{3}", cleaned):
            # In explicit decimal-comma locale ("true"), "25.000" is 25,000 (thousands dot)
            cleaned = cleaned.replace(".", "")

    try:
        d = Decimal(("-" if neg else "") + cleaned)
        return d if d.is_finite() else None
    except InvalidOperation:
        return None


@dataclass
class ParsedBOQRow:
    master_boq_id: str
    sheet_name: str
    row_number: int
    item_code: str
    row_kind: str  # HEADER | HEADING | PREAMBLE | MEASURED_ITEM | PROVISIONAL_SUM | RATE_ONLY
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
    unrepaired_raw_description: str = ""
    font_repair_method: str = ""
    raw_qty_fragments: list[str] = field(default_factory=list)
