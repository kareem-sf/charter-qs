#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "openpyxl>=3.1.2",
# ]
# ///
"""CharterQS v0.0.1 Zero-Hardcode Consultant RFI Log vs. Internal Commercial Risk Tracker Exporter.

Zero hardcoded linguistic regexes:
1. Every `SEND_RFI` item must carry explicit `"agent_zero_leak_certified": true` after the Agent verifies
   in the project's native language that zero internal cost, margin, markup, or commercial strategy appears.
2. Deterministically blocks (`exit 4`, `[CONFIDENTIAL_PRICE_LEAK_BLOCKED]`) any `SEND_RFI` whose
   `neutral_consultant_query` leaks confidential numeric `estimated_cost_exposure` values (including 3-decimal
   KWD/BHD `.500` amounts, EU/US/space/Arabic-Indic grouping, scaled shorthand like `1.25M` / `1,250k`, and
   decimal unit rates `< 100`), internal graph `unit_rate`/`total_amount` figures on `linked_boq_id` /
   `master_boq_id`, or any project-specific `confidential_terms_to_block` passed in the JSON payload.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import sys
import tempfile
from decimal import ROUND_DOWN, ROUND_HALF_UP, Decimal, InvalidOperation
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_core_math import (  # noqa: E402
    _ARABIC_DIGITS_MAP,
    _INVISIBLE_BIDI_RE,
    excel_number_format,
    quantize_dec,
    resolve_currency_decimals,
    to_decimal,
)
from qs_excel_engine import (  # noqa: E402
    FILL_ALERT,
    FILL_NAVY,
    FONT_FORMULA,
    FONT_HEADER,
    GRID_BORDER,
    auto_fit_columns,
    recalculate_and_verify_xlsx,
)
from qs_graph_db import GraphEdge, GraphNode, TenderGraphDB  # noqa: E402

_ZERO_WIDTH_BIDI_RE = re.compile(r"[\u00ad\u200b-\u200f\u202a-\u202e\u2060-\u206f\ufeff]")
_NBSP_SPACE_RE = re.compile(r"[\u00a0\u202f]")
_ARABIC_ALEF_RE = re.compile(r"[أإآٱ]")
_ARABIC_TASHKEEL_TATWEEL_RE = re.compile(r"[\u0640\u064b-\u065f\u0670]")

# Single combined non-overlapping numeric span extractor (space-grouped 3-digit thousands, punctuation-grouped/decimals, or plain digits)
_CANDIDATE_NUM_SPAN_RE = re.compile(
    r"(?<![A-Za-z0-9_])"
    r"(?P<num>"
    r"[1-9]\d{0,2}(?:[ \t]+\d{3})+(?:[.,]\d+)?"
    r"|\d+(?:[,.'\u2019\u02bc]\d+)+"
    r"|\d+"
    r")"
    r"(?:(?P<scale_ws>[ \t]*)(?P<scale>"
    r"bn|billion|million|thousand|مليارات|مليار|ملايين|مليون|آلاف|الاف|ألف|الف|[kKmMbB]"
    r")(?![A-Za-z\u0600-\u06FF0-9_]))?",
)

_PHYSICAL_UNIT_SUFFIX_RE = re.compile(
    r"^[ \t]*(?:mm2|mm3|mm|cm2|cm3|cm|km2|km|m2|m3|kg|kgs|gm|gr|ton|tons|tr|kw|kwh|kva|mw|amp|amps|volt|volts|hz|bar|psi|pa|kpa|mpa|deg|hr|hrs|day|days|%)\b",
    re.IGNORECASE,
)
_REF_PREFIX_RE = re.compile(
    r"(?:clause|sub-clause|section|sec|page|pg|item|rev|revision|drawing|drw|dwg|fig|table|appendix|annex|بند|فقرة|مادة|صفحة|لوحة|مخطط)\s*[:#-]?\s*$",
    re.IGNORECASE,
)

_SCALE_FACTORS: dict[str, Decimal] = {
    "k": Decimal("1000"),
    "thousand": Decimal("1000"),
    "ألف": Decimal("1000"),
    "الف": Decimal("1000"),
    "آلاف": Decimal("1000"),
    "الاف": Decimal("1000"),
    "m": Decimal("1000000"),
    "million": Decimal("1000000"),
    "مليون": Decimal("1000000"),
    "ملايين": Decimal("1000000"),
    "b": Decimal("1000000000"),
    "bn": Decimal("1000000000"),
    "billion": Decimal("1000000000"),
    "مليار": Decimal("1000000000"),
    "مليارات": Decimal("1000000000"),
}


def _parse_numeric_interpretations(raw_num: str) -> set[Decimal]:
    """Parse a single numeric token into all plausible Decimal interpretations (US, EU, space-grouped, 3-dp KWD/BHD)."""
    s = re.sub(r"[ \t'\u2019\u02bc]+", "", raw_num)
    if not s or not any(ch.isdigit() for ch in s):
        return set()

    out: set[Decimal] = set()

    def _add(dec_str: str) -> None:
        try:
            d = Decimal(dec_str)
            if d.is_finite():
                out.add(abs(d))
        except InvalidOperation:
            pass

    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            _add(s.replace(".", "").replace(",", "."))
        else:
            _add(s.replace(",", ""))
    elif "," in s:
        if s.count(",") > 1:
            if re.fullmatch(r"[1-9]\d{0,2}(?:,\d{3}){2,}", s):
                _add(s.replace(",", ""))
        else:
            # Single comma: if 3 trailing digits ("12,500" or "1,250"), could be US integer OR EU 3-dp decimal!
            if re.fullmatch(r"[1-9]\d{0,2},\d{3}", s):
                _add(s.replace(",", ""))
                _add(s.replace(",", "."))
            else:
                _add(s.replace(",", "."))
    elif "." in s:
        if s.count(".") > 1:
            if re.fullmatch(r"[1-9]\d{0,2}(?:\.\d{3}){2,}", s):
                _add(s.replace(".", ""))
        else:
            # Single dot: always add exact decimal ("12500.500", "45.75", "1.25", "12.500");
            # if "[1-9]\d{0,2}\.\d{3}" ("25.000"), also add EU thousands integer interpretation ("25000")
            _add(s)
            if re.fullmatch(r"[1-9]\d{0,2}\.\d{3}", s):
                _add(s.replace(".", ""))
    else:
        _add(s)

    return out


def _leaks_figure(text: str, amount: Decimal) -> bool:
    """Return True if confidential `amount` appears inside `text` in any locale, decimal precision, or scaled shorthand.

    - Normalizes Eastern Arabic-Indic / Persian digits (`_ARABIC_DIGITS_MAP`) and strips invisible BiDi marks.
    - Preserves full 3-decimal KWD/BHD precision (`12,500.500` -> `Decimal("12500.500")`) without false-matching
      longer drawing/reference codes (`12500001` != `1250000`).
    - Catches scaled shorthand (`1.25M`, `1,250k`, `1.25 million`) and decimal unit rates `< 100` (`45.75`).
    """
    target = abs(amount)
    if target == Decimal("0"):
        return False

    # Strip zero-width BiDi marks cleanly and turn NBSP/narrow-NBSP into regular spaces
    cleaned_bidi = _NBSP_SPACE_RE.sub(" ", _ZERO_WIDTH_BIDI_RE.sub("", text))
    # Also ensure full `_INVISIBLE_BIDI_RE` characters are normalized before digit translation
    norm = _INVISIBLE_BIDI_RE.sub(
        lambda m: " " if m.group(0) in ("\u00a0", "\u202f") else "",
        cleaned_bidi,
    ).translate(_ARABIC_DIGITS_MAP)

    target_has_fraction = target != target.to_integral_value(rounding=ROUND_DOWN)
    whole_targets: set[Decimal] = set()
    if target >= Decimal("100"):
        whole_targets.add(target.quantize(Decimal("1"), rounding=ROUND_HALF_UP))
        whole_targets.add(target.to_integral_value(rounding=ROUND_DOWN))

    for m in _CANDIDATE_NUM_SPAN_RE.finditer(norm):
        raw_num = m.group("num")
        raw_scale = m.group("scale") or ""
        scale_ws = m.group("scale_ws") or ""
        base_vals = _parse_numeric_interpretations(raw_num)
        if not base_vals:
            continue

        candidate_vals: set[Decimal] = set(base_vals)
        if raw_scale:
            scale_key = raw_scale.lower()
            # Lowercase "m" separated by space ("3 m") could be meters; treat "m" as million when uppercase "M",
            # attached tight to a decimal ("1.25m"), or multi-char word ("million", "مليون")
            is_ambiguous_meter = (raw_scale == "m") and bool(scale_ws)
            if not is_ambiguous_meter and scale_key in _SCALE_FACTORS:
                mult = _SCALE_FACTORS[scale_key]
                for bv in base_vals:
                    candidate_vals.add(bv * mult)

        after_span = norm[m.end() : m.end() + 12]
        before_span = norm[max(0, m.start() - 24) : m.start()]
        has_phys_unit = bool(_PHYSICAL_UNIT_SUFFIX_RE.match(after_span)) or (raw_scale == "m" and bool(scale_ws))
        has_ref_prefix = bool(_REF_PREFIX_RE.search(before_span))
        token_has_decimal_sep = ("," in raw_num) or ("." in raw_num)

        for cv in candidate_vals:
            if target >= Decimal("100"):
                if cv == target or cv in whole_targets:
                    return True
                # Scaled shorthand rounded to 2 sig decimals (e.g. 1.25M for 1,250,000)
                if raw_scale and abs(cv - target) <= Decimal("0.005") * target and target >= Decimal("10000"):
                    if cv == target.quantize(Decimal("1000"), rounding=ROUND_HALF_UP):
                        return True
            else:
                # Confidential unit rate or exposure < 100 (e.g. 45.75, 12.500, or integer rate 85)
                if cv == target:
                    if target_has_fraction or token_has_decimal_sep:
                        return True
                    if not has_phys_unit and not has_ref_prefix:
                        return True

    return False


def _norm_leak_text(raw: str) -> str:
    """Strip invisible BiDi/zero-width marks and normalize Arabic alef/tashkeel before blocked-term matching."""
    cleaned = _NBSP_SPACE_RE.sub(" ", _ZERO_WIDTH_BIDI_RE.sub("", raw))
    cleaned = _INVISIBLE_BIDI_RE.sub(
        lambda m: " " if m.group(0) in ("\u00a0", "\u202f") else "",
        cleaned,
    )
    cleaned = _ARABIC_TASHKEEL_TATWEEL_RE.sub("", cleaned)
    cleaned = _ARABIC_ALEF_RE.sub("ا", cleaned)
    return " ".join(cleaned.split()).casefold()


def _append_row_safe_text(
    ws: Any,
    row_vals: list[Any],
    formula_cols: set[int] | frozenset[int] = frozenset(),
) -> int:
    ws.append(row_vals)
    r_idx = ws.max_row
    for c_idx, val in enumerate(row_vals, start=1):
        if c_idx not in formula_cols and isinstance(val, str) and val.startswith("="):
            ws.cell(r_idx, c_idx).data_type = "s"
    return r_idx


def _set_text_cell_safe(ws: Any, row: int, col: int, val: Any) -> Any:
    cell = ws.cell(row, col, val)
    if isinstance(val, str) and val.startswith("="):
        cell.data_type = "s"
    return cell


def _load_graph_boq_secrets(db_path: Path | None) -> dict[str, list[tuple[str, Decimal]]]:
    """Load `(field_name, Decimal)` confidential unit_rate / total_amount values by `node_id` from `tender_graph.db`."""
    secrets: dict[str, list[tuple[str, Decimal]]] = {}
    if not db_path or not db_path.exists():
        return secrets
    db = TenderGraphDB(db_path)
    try:
        rows = db.conn.execute(
            "SELECT node_id, unit_rate, total_amount FROM nodes WHERE unit_rate IS NOT NULL OR total_amount IS NOT NULL"
        ).fetchall()
        for r in rows:
            nid = str(r["node_id"])
            vals: list[tuple[str, Decimal]] = []
            ur = to_decimal(r["unit_rate"])
            if ur is not None and abs(ur) > Decimal("0"):
                vals.append(("unit_rate", ur))
            ta = to_decimal(r["total_amount"])
            if ta is not None and abs(ta) > Decimal("0"):
                vals.append(("total_amount", ta))
            if vals:
                secrets[nid] = vals
    finally:
        db.close()
    return secrets


def export_logs(
    items_json_path: Path,
    out_dir: Path,
    db_path: Path | None = None,
) -> dict[str, Any]:
    data = json.loads(items_json_path.read_text(encoding="utf-8-sig"))
    findings = data.get("findings") or []
    if not findings:
        print("[FAIL] Zero RFI/conflict findings provided in input JSON.", file=sys.stderr)
        sys.exit(2)

    try:
        dp = resolve_currency_decimals(data.get("currency"), data.get("currency_decimals"))
    except ValueError as exc:
        print(f"[FAIL] {exc}", file=sys.stderr)
        sys.exit(3)
    num_fmt = excel_number_format(dp)
    rtl = bool(data.get("rtl", False))

    blocked_terms = [
        _norm_leak_text(str(t))
        for t in (data.get("confidential_terms_to_block") or [])
        if _norm_leak_text(str(t))
    ]
    ui_labels: dict[str, str] = data.get("rfi_labels") or {}
    graph_secrets = _load_graph_boq_secrets(db_path)

    # Pass 1: Fail-closed Zero-Leak validation BEFORE writing any files to out_dir!
    validated_exposures: list[Decimal] = []
    for f in findings:
        fid_lbl = str(f.get("id") or "UNKNOWN")
        exp_raw = f.get("estimated_cost_exposure")
        exp_val = to_decimal(exp_raw)
        if exp_raw not in (None, "") and exp_val is None:
            print(
                f"[FAIL] RFI '{fid_lbl}': estimated_cost_exposure {exp_raw!r} is not a valid number.",
                file=sys.stderr,
            )
            sys.exit(3)
        validated_exposures.append(quantize_dec(exp_val or Decimal("0"), dp))

        if f.get("eitl_disposition") != "SEND_RFI":
            continue

        query_txt = str(f.get("neutral_consultant_query") or "").strip()
        query_norm = _norm_leak_text(query_txt)

        if f.get("agent_zero_leak_certified") is not True:
            print(
                f"[CONFIDENTIAL_PRICE_LEAK_BLOCKED] Commercial Price-Leak Guard blocked RFI '{fid_lbl}': "
                "missing `agent_zero_leak_certified: true` or flagged by Agent semantic leak review!",
                file=sys.stderr,
            )
            sys.exit(4)

        if exp_val is not None and abs(exp_val) > Decimal("0"):
            if _leaks_figure(query_txt, exp_val):
                print(
                    f"[CONFIDENTIAL_PRICE_LEAK_BLOCKED] Commercial Price-Leak Guard blocked RFI '{fid_lbl}': "
                    f"leaks confidential exposure figure {exp_val}!",
                    file=sys.stderr,
                )
                sys.exit(4)

        linked_ids = [
            str(x).strip()
            for x in (f.get("linked_boq_id"), f.get("master_boq_id"))
            if x is not None and str(x).strip()
        ]
        for bid in dict.fromkeys(linked_ids):
            for field_nm, sec_dec in graph_secrets.get(bid, ()):
                if _leaks_figure(query_txt, sec_dec):
                    print(
                        f"[CONFIDENTIAL_PRICE_LEAK_BLOCKED] Commercial Price-Leak Guard blocked RFI '{fid_lbl}': "
                        f"leaks graph BOQ {field_nm} ({sec_dec}) for '{bid}'!",
                        file=sys.stderr,
                    )
                    sys.exit(4)

        if any(bt in query_norm for bt in blocked_terms):
            print(
                f"[CONFIDENTIAL_PRICE_LEAK_BLOCKED] Commercial Price-Leak Guard blocked RFI '{fid_lbl}': "
                "contains confidential commercial term!",
                file=sys.stderr,
            )
            sys.exit(4)

    consultant_path = out_dir / "Consultant_RFI_Log.xlsx"
    internal_path = out_dir / "Internal_RFI_Risk_Tracker.xlsx"

    wb_ext = openpyxl.Workbook()
    ws_ext = wb_ext.active
    ws_ext.title = "Consultant_RFI_Log"
    if rtl:
        ws_ext.views.sheetView[0].rightToLeft = True

    ext_headers = [
        ui_labels.get("rfi_no", "RFI No."),
        ui_labels.get("discipline", "Discipline"),
        ui_labels.get("doc_a", "Document A Reference"),
        ui_labels.get("doc_b", "Document B / Drawing Reference"),
        ui_labels.get("query", "Technical / Contractual Clarification Query"),
        ui_labels.get("response", "Consultant Response"),
        ui_labels.get("date", "Response Date"),
    ]
    _append_row_safe_text(ws_ext, ext_headers)
    for c in range(1, len(ext_headers) + 1):
        cell = ws_ext.cell(1, c)
        cell.font = FONT_HEADER
        cell.fill = FILL_NAVY
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ext_count = 0
    for f in findings:
        if f.get("eitl_disposition") != "SEND_RFI":
            continue
        query_txt = str(f.get("neutral_consultant_query") or "").strip()
        ext_count += 1
        rfi_code = f"RFI-{ext_count:03d}"
        row_ext = _append_row_safe_text(
            ws_ext,
            [
                rfi_code,
                f.get("discipline", "General"),
                f.get("doc_a_ref", ""),
                f.get("doc_b_ref", ""),
                query_txt,
                "",
                "",
            ],
        )
        for c in range(1, len(ext_headers) + 1):
            ws_ext.cell(row_ext, c).border = GRID_BORDER
            ws_ext.cell(row_ext, c).font = FONT_FORMULA
            ws_ext.cell(row_ext, c).alignment = Alignment(
                horizontal="right" if rtl else "left",
                vertical="top",
                wrap_text=True,
            )

    auto_fit_columns(ws_ext, rtl=rtl)

    wb_int = openpyxl.Workbook()
    ws_int = wb_int.active
    ws_int.title = "Internal_Risk_Tracker"
    if rtl:
        ws_int.views.sheetView[0].rightToLeft = True

    int_headers = [
        ui_labels.get("finding_id", "Finding ID"),
        ui_labels.get("disposition", "EITL Disposition"),
        ui_labels.get("discipline", "Discipline"),
        ui_labels.get("linked_boq_id", "Linked BOQ ID"),
        ui_labels.get("summary", "Discrepancy Summary"),
        ui_labels.get("exposure", "Estimated Cost Exposure"),
        ui_labels.get("fallback_assumption", "Fallback Pricing Assumption (If Unanswered)"),
        ui_labels.get("status", "Status"),
    ]
    _append_row_safe_text(ws_int, int_headers)
    for c in range(1, len(int_headers) + 1):
        cell = ws_int.cell(1, c)
        cell.font = FONT_HEADER
        cell.fill = FILL_NAVY
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for idx, (f, exposure_dec) in enumerate(zip(findings, validated_exposures), start=1):
        boq_link = f.get("linked_boq_id") or f.get("master_boq_id") or ""
        internal_sum = (
            f.get("internal_summary")
            or f.get("internal_commercial_note")
            or f.get("neutral_consultant_query", "")
        )
        row_idx = _append_row_safe_text(
            ws_int,
            [
                f.get("id") or f"FND-{idx:03d}",
                f.get("eitl_disposition", "INTERNAL_NOTE"),
                f.get("discipline", "General"),
                boq_link,
                internal_sum,
                exposure_dec,
                f.get("fallback_pricing_assumption", ""),
                ui_labels.get("status_open", "OPEN"),
            ],
        )
        for c in range(1, len(int_headers) + 1):
            ws_int.cell(row_idx, c).border = GRID_BORDER
            if f.get("severity") == "HIGH":
                ws_int.cell(row_idx, c).fill = FILL_ALERT
        ws_int.cell(row_idx, 6).number_format = num_fmt

    tot_row = ws_int.max_row + 1
    _set_text_cell_safe(ws_int, tot_row, 5, ui_labels.get("total_exposure", "Total Estimated Exposure")).font = FONT_HEADER
    ws_int.cell(tot_row, 5).fill = FILL_NAVY
    ws_int.cell(tot_row, 6, f"=ROUND(SUM(F2:F{tot_row - 1}),{dp})").number_format = num_fmt
    auto_fit_columns(ws_int, rtl=rtl)

    with tempfile.TemporaryDirectory() as tmp_dir:
        staged_ext = Path(tmp_dir) / consultant_path.name
        staged_int = Path(tmp_dir) / internal_path.name
        wb_ext.save(str(staged_ext))
        wb_ext.close()
        wb_int.save(str(staged_int))
        wb_int.close()

        recalc_ext = recalculate_and_verify_xlsx(staged_ext)
        recalc_int = recalculate_and_verify_xlsx(staged_int)
        if recalc_ext.get("status") != "ok" or recalc_int.get("status") != "ok":
            print(
                f"[FAIL] Formula verification failed: consultant={recalc_ext.get('status')}, internal={recalc_int.get('status')}",
                file=sys.stderr,
            )
            sys.exit(3)

        out_dir.mkdir(parents=True, exist_ok=True)
        for src_p, dst_p in ((staged_ext, consultant_path), (staged_int, internal_path)):
            tmp_dst = dst_p.parent / f".{dst_p.name}.{os.getpid()}.tmp"
            shutil.copy2(src_p, tmp_dst)
            os.replace(tmp_dst, dst_p)

    if db_path and db_path.exists():
        db = TenderGraphDB(db_path)
        g_nodes: list[GraphNode] = []
        g_edges: list[GraphEdge] = []
        for idx, (f, exposure_dec) in enumerate(zip(findings, validated_exposures), start=1):
            fid = f"RFI:{f.get('id') or f'FND-{idx:03d}'}"
            g_nodes.append(
                GraphNode(
                    node_id=fid,
                    node_type="RFI",
                    title=f"{fid} ({f.get('eitl_disposition', 'INTERNAL_NOTE')})",
                    body=str(
                        f.get("internal_summary")
                        or f.get("internal_commercial_note")
                        or f.get("neutral_consultant_query")
                        or ""
                    ),
                    discipline=f.get("discipline", "General"),
                    total_amount=str(exposure_dec),
                    confidence_mode="ENGINEER_CONFIRMED",
                    status_flag="RFI_CONFLICT",
                    source_file=f.get("doc_a_ref", ""),
                    source_locator=f.get("doc_b_ref", ""),
                )
            )
            boq_id = f.get("linked_boq_id") or f.get("master_boq_id")
            if boq_id:
                g_edges.append(
                    GraphEdge(
                        source_id=fid,
                        target_id=str(boq_id),
                        edge_type="CONFLICTS_WITH",
                        reason=str(f.get("fallback_pricing_assumption") or "Cross-document discrepancy"),
                        confidence_mode="ENGINEER_CONFIRMED",
                    )
                )
                with db.conn:
                    db.conn.execute(
                        "UPDATE nodes SET status_flag='RFI_CONFLICT' WHERE node_id=?",
                        (str(boq_id),),
                    )
        db.upsert_nodes(g_nodes)
        db.upsert_edges(g_edges)
        db.close()

    return {
        "status": "ok",
        "currency_decimals": dp,
        "rtl": rtl,
        "consultant_rfi_xlsx": str(consultant_path),
        "consultant_rfi_count": ext_count,
        "consultant_formula_verification": recalc_ext,
        "internal_tracker_xlsx": str(internal_path),
        "total_findings_tracked": len(findings),
        "formula_verification": recalc_int,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Zero-Hardcode Consultant RFI Log & Internal Risk Tracker Exporter.")
    parser.add_argument("--input-json", required=True, help="JSON file of triaged findings")
    parser.add_argument("--out-dir", required=True, help="Output folder for Excel logs")
    parser.add_argument("--db", help="Optional path to tender_graph.db")
    args = parser.parse_args()

    in_path = Path(args.input_json)
    if not in_path.exists():
        print(f"[FAIL] Input JSON not found: {in_path}", file=sys.stderr)
        sys.exit(2)
    res = export_logs(in_path, Path(args.out_dir), Path(args.db) if args.db else None)
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
