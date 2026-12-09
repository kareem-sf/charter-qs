#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""Audit Main Contractor RFQ `.xlsx` Attendance Matrix & Scope Completeness for Trade Subcontractors."""

from __future__ import annotations

import argparse
import json
import re
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import column_index_from_string

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_core_math import to_decimal  # noqa: E402
from qs_excel_engine import (  # noqa: E402
    parse_boq_with_schema,
    probe_workbook_structure,
    resolve_uncached_cell,
)

# Whole-word / phrase patterns ONLY — never bare substring "sub" (which falsely matches "substation", "substructure", "submit", "subject to")
_SUB_EN_RE = re.compile(
    r"\b(?:"
    r"sub[-\s]?contractors?"
    r"|by\s+sub"
    r"|sub['’]?s\s+(?:scope|cost|account|supply|work|responsibility)"
    r"|trade\s+contractors?"
    r"|specialist\s+contractors?"
    r"|by\s+specialist"
    r"|specialist"
    r"|vendors?"
    r"|suppliers?"
    r"|sellers?"
    r"|bidders?"
    r"|tenderers?"
    r")\b",
    re.IGNORECASE,
)

_MC_EN_RE = re.compile(
    r"\b(?:"
    r"main\s+contractors?"
    r"|general\s+contractors?"
    r"|prime\s+contractors?"
    r"|principal\s+contractors?"
    r"|by\s+mc"
    r"|mc['’]?s?\s+(?:scope|cost|account|supply)"
    r"|by\s+gc"
    r"|employers?"
    r"|clients?"
    r"|owners?"
    r")\b",
    re.IGNORECASE,
)

_SHARED_EN_RE = re.compile(
    r"\b(?:shared|split|joint(?:ly)?|both\s+parties|mutual)\b|50\s*/\s*50",
    re.IGNORECASE,
)

_AR_DIACRITICS_RE = re.compile(r"[\u0640\u064b-\u065f\u0670]")
_AR_NORM_MAP = str.maketrans({"أ": "ا", "إ": "ا", "آ": "ا", "ة": "ه", "ى": "ي"})

_SUB_AR_PHRASES = (
    "مقاول الباطن",
    "المقاول الباطن",
    "مقاولي الباطن",
    "مقاولين الباطن",
    "لمقاول الباطن",
    "بمقاول الباطن",
    "مقاول فرعي",
    "المقاول الفرعي",
    "للمقاول الفرعي",
    "مقاولين فرعيين",
    "مقاولون فرعيون",
    "علي عاتق مقاول",
    "علي حساب مقاول الباطن",
    "علي حساب المقاول الباطن",
    "علي حساب المقاول الفرعي",
    "بمعرفه المقاول الفرعي",
    "بمعرفه مقاول الباطن",
    "بمعرفه المقاول الباطن",
    "مسؤوليه مقاول الباطن",
    "مسؤوليه المقاول الفرعي",
    "التزام مقاول الباطن",
    "التزام المقاول الفرعي",
    "المورد",
    "بمعرفه المورد",
    "علي عاتق المورد",
    "علي حساب المورد",
)

_MC_AR_PHRASES = (
    "المقاول الرئيسي",
    "مقاول رئيسي",
    "للمقاول الرئيسي",
    "بمعرفه المقاول الرئيسي",
    "علي حساب المقاول الرئيسي",
    "علي عاتق المقاول الرئيسي",
    "المقاول العام",
    "مقاول عام",
    "بمعرفه المقاول العام",
    "علي حساب المقاول العام",
    "رب العمل",
    "صاحب العمل",
    "المالك",
)

_SHARED_AR_PHRASES = ("مشترك", "مناصفه", "للطرفين", "بين الطرفين")

_UNTICKED_TOKENS = frozenset(
    {"", "0", "0.0", "no", "false", "n", "none", "-", "—", "–", "nil", "n/a", "na", "لا"}
)


def _norm_ar(text: str) -> str:
    return _AR_DIACRITICS_RE.sub("", text).translate(_AR_NORM_MAP)


def _col_idx(val: Any) -> int:
    if val is None or val == "":
        return 0
    if isinstance(val, int):
        return val
    s = str(val).strip()
    if s.isdigit():
        return int(s)
    return column_index_from_string(s)


def _is_ticked(val: Any) -> bool:
    if val is None:
        return False
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float, Decimal)):
        return Decimal(str(val)) != Decimal("0")
    s = str(val).strip().lower()
    return s not in _UNTICKED_TOKENS


def _matches_custom_tokens(text: str, ar_norm_text: str, tokens: list[str]) -> bool:
    for tok in tokens:
        t = tok.strip()
        if not t:
            continue
        if re.fullmatch(r"[A-Za-z0-9_\-\s]+", t):
            if re.search(rf"\b{re.escape(t)}\b", text, flags=re.IGNORECASE):
                return True
        else:
            if _norm_ar(t) in ar_norm_text:
                return True
    return False


def _classify_allocation_text(
    text: str,
    extra_sub_tokens: list[str] | None = None,
    extra_mc_tokens: list[str] | None = None,
) -> tuple[bool, bool, bool]:
    """Return (sub_matched, mc_matched, shared_matched) for an allocation string."""
    s = text.strip()
    if not s:
        return False, False, False
    ar_s = _norm_ar(s)
    sub_hit = bool(_SUB_EN_RE.search(s)) or any(p in ar_s for p in _SUB_AR_PHRASES)
    mc_hit = bool(_MC_EN_RE.search(s)) or any(p in ar_s for p in _MC_AR_PHRASES)
    shared_hit = bool(_SHARED_EN_RE.search(s)) or any(p in ar_s for p in _SHARED_AR_PHRASES)
    if extra_sub_tokens and _matches_custom_tokens(s, ar_s, extra_sub_tokens):
        sub_hit = True
    if extra_mc_tokens and _matches_custom_tokens(s, ar_s, extra_mc_tokens):
        mc_hit = True
    return sub_hit, mc_hit, shared_hit


def _is_verified_charterqs_rfq(wb_f: Any) -> bool:
    if "RFQ_BOQ_Pricing" not in wb_f.sheetnames:
        return False
    ws = wb_f["RFQ_BOQ_Pricing"]
    if (ws.max_column or 0) < 9:
        return False
    h1 = re.sub(r"[\s_-]+", " ", str(ws.cell(1, 1).value or "").lower()).strip()
    h5 = re.sub(r"[\s_-]+", " ", str(ws.cell(1, 5).value or "").lower()).strip()
    h6 = re.sub(r"[\s_-]+", " ", str(ws.cell(1, 6).value or "").lower()).strip()
    h7 = re.sub(r"[\s_-]+", " ", str(ws.cell(1, 7).value or "").lower()).strip()
    if h1 not in ("master id", "master boq id"):
        return False
    if not any(k in h5 for k in ("qty", "quantity", "كمي")):
        return False
    if not any(k in h6 for k in ("supply", "توريد")):
        return False
    if not any(k in h7 for k in ("install", "تركيب")):
        return False
    return True


def _select_schema(raw_sc: dict[str, Any], rfq_xlsx: Path) -> dict[str, Any]:
    excel_map = raw_sc.get("excel_schemas")
    if isinstance(excel_map, dict) and excel_map:
        if rfq_xlsx.name in excel_map:
            return excel_map[rfq_xlsx.name]
        first_sc = next(iter(excel_map.values()))
        if isinstance(first_sc, dict):
            return first_sc
    return raw_sc


def audit_rfq(rfq_xlsx: Path, schema_json: Path | None = None) -> dict[str, Any]:
    wb_v = openpyxl.load_workbook(str(rfq_xlsx), data_only=True)
    wb_f = openpyxl.load_workbook(str(rfq_xlsx), data_only=False)

    attendance_rows: list[dict[str, str]] = []
    sub_obligations: list[str] = []
    mc_obligations: list[str] = []
    shared_obligations: list[str] = []
    unallocated_items: list[str] = []
    items_cnt = 0
    zero_or_missing_qty: list[str] = []

    try:
        if schema_json is None:
            if not _is_verified_charterqs_rfq(wb_f):
                print(
                    f"[FAIL] [AGENT_SCHEMA_REQUIRED] Workbook '{rfq_xlsx.name}' is not a standard CharterQS RFQ layout "
                    "and --schema-json was not provided. Run with --probe-only first and synthesize --schema-json.",
                    file=sys.stderr,
                )
                sys.exit(3)

            if "Instructions_&_Attendance" in wb_v.sheetnames:
                ws_a = wb_v["Instructions_&_Attendance"]
                in_att_table = False
                for r in range(1, (ws_a.max_row or 0) + 1):
                    k = str(resolve_uncached_cell(wb_v, wb_f, "Instructions_&_Attendance", r, 1) or "").strip()
                    v = str(resolve_uncached_cell(wb_v, wb_f, "Instructions_&_Attendance", r, 2) or "").strip()
                    if k.lower() in (
                        "responsibility / attendance item",
                        "attendance item",
                        "بند التسهيلات والمسؤوليات",
                        "بند التسهيلات",
                    ):
                        in_att_table = True
                        continue
                    if not k and not v:
                        continue
                    if k and v:
                        attendance_rows.append({"item": k, "allocation": v})
                    elif in_att_table and k:
                        attendance_rows.append({"item": k, "allocation": ""})

                    if in_att_table and k:
                        if not v:
                            unallocated_items.append(k)
                        else:
                            sub_hit, mc_hit, shared_hit = _classify_allocation_text(v)
                            entry_str = f"{k}: {v}"
                            if (sub_hit and mc_hit) or shared_hit:
                                shared_obligations.append(entry_str)
                            elif sub_hit:
                                sub_obligations.append(entry_str)
                            elif mc_hit:
                                mc_obligations.append(entry_str)
                            else:
                                unallocated_items.append(entry_str)

            ws_b_f = wb_f["RFQ_BOQ_Pricing"]
            for r in range(2, (ws_b_f.max_row or 0) + 1):
                mid_val = resolve_uncached_cell(wb_v, wb_f, "RFQ_BOQ_Pricing", r, 1)
                mid = str(mid_val or "").strip()
                if not mid:
                    continue
                items_cnt += 1
                q_raw = resolve_uncached_cell(wb_v, wb_f, "RFQ_BOQ_Pricing", r, 5)
                q = to_decimal(q_raw)
                if q is None or q <= Decimal("0"):
                    zero_or_missing_qty.append(mid)

        else:
            raw_sc = json.loads(schema_json.read_text(encoding="utf-8-sig"))
            sc = _select_schema(raw_sc, rfq_xlsx)

            global_sub_toks = [str(x) for x in (sc.get("subcontractor_tokens") or [])]
            global_mc_toks = [str(x) for x in (sc.get("main_contractor_tokens") or [])]

            # 1. Collect Attendance Sheet specifications
            att_specs: list[dict[str, Any]] = list(sc.get("attendance_sheets") or [])
            if isinstance(sc.get("attendance_sheet"), dict):
                att_specs.append(sc["attendance_sheet"])
            for s_entry in sc.get("sheets") or []:
                if isinstance(s_entry, dict) and str(s_entry.get("sheet_role", "")).upper() in (
                    "ATTENDANCE",
                    "ATTENDANCE_MATRIX",
                ):
                    att_specs.append(s_entry)

            for a_spec in att_specs:
                sname = str(a_spec.get("sheet_name") or "").strip()
                if not sname or sname not in wb_v.sheetnames:
                    print(
                        f"[FAIL] Attendance sheet '{sname}' specified in schema not found in '{rfq_xlsx.name}'.",
                        file=sys.stderr,
                    )
                    sys.exit(3)
                ws_a = wb_f[sname]
                start_r = int(a_spec.get("data_start_row") or 2)
                end_r = min(ws_a.max_row or 0, int(a_spec.get("data_end_row") or (ws_a.max_row or 0)))
                skip_rows = {int(x) for x in (a_spec.get("skip_exact_rows") or [])}

                cols_a = a_spec.get("columns") if isinstance(a_spec.get("columns"), dict) else a_spec
                item_c = _col_idx(cols_a.get("item_col", a_spec.get("item_col", 1)))
                alloc_c = _col_idx(cols_a.get("allocation_col", a_spec.get("allocation_col", 0)))
                sub_chk_c = _col_idx(
                    cols_a.get(
                        "subcontractor_check_col",
                        cols_a.get("sub_check_col", a_spec.get("subcontractor_check_col", a_spec.get("sub_check_col", 0))),
                    )
                )
                mc_chk_c = _col_idx(
                    cols_a.get(
                        "main_contractor_check_col",
                        cols_a.get("mc_check_col", a_spec.get("main_contractor_check_col", a_spec.get("mc_check_col", 0))),
                    )
                )
                shared_chk_c = _col_idx(cols_a.get("shared_check_col", a_spec.get("shared_check_col", 0)))
                remarks_c = _col_idx(cols_a.get("remarks_col", a_spec.get("remarks_col", 0)))

                if item_c <= 0 or (alloc_c <= 0 and sub_chk_c <= 0 and mc_chk_c <= 0):
                    print(
                        f"[FAIL] Attendance sheet '{sname}' schema requires 'item_col' and either 'allocation_col' "
                        "or 'subcontractor_check_col'/'main_contractor_check_col'.",
                        file=sys.stderr,
                    )
                    sys.exit(3)

                sub_toks = global_sub_toks + [str(x) for x in (a_spec.get("subcontractor_tokens") or [])]
                mc_toks = global_mc_toks + [str(x) for x in (a_spec.get("main_contractor_tokens") or [])]

                for r in range(start_r, end_r + 1):
                    if r in skip_rows:
                        continue
                    item_val = resolve_uncached_cell(wb_v, wb_f, sname, r, item_c)
                    item_str = str(item_val or "").strip()
                    if not item_str:
                        continue

                    if sub_chk_c > 0 or mc_chk_c > 0:
                        sub_tick = _is_ticked(resolve_uncached_cell(wb_v, wb_f, sname, r, sub_chk_c)) if sub_chk_c > 0 else False
                        mc_tick = _is_ticked(resolve_uncached_cell(wb_v, wb_f, sname, r, mc_chk_c)) if mc_chk_c > 0 else False
                        sh_tick = _is_ticked(resolve_uncached_cell(wb_v, wb_f, sname, r, shared_chk_c)) if shared_chk_c > 0 else False
                        rem_str = (
                            str(resolve_uncached_cell(wb_v, wb_f, sname, r, remarks_c) or "").strip()
                            if remarks_c > 0
                            else ""
                        )
                        alloc_txt = (
                            str(resolve_uncached_cell(wb_v, wb_f, sname, r, alloc_c) or "").strip()
                            if alloc_c > 0
                            else ""
                        )
                        note_suffix = f" ({rem_str})" if rem_str else ""

                        # Fallback to text classification if neither tick box was checked but allocation/remarks text exists
                        txt_sub, txt_mc, txt_sh = _classify_allocation_text(
                            f"{alloc_txt} {rem_str}".strip(), sub_toks, mc_toks
                        ) if not (sub_tick or mc_tick or sh_tick) else (False, False, False)

                        eff_sub = sub_tick or txt_sub
                        eff_mc = mc_tick or txt_mc
                        eff_sh = sh_tick or txt_sh

                        if (eff_sub and eff_mc) or eff_sh:
                            lbl = f"Shared / Split{note_suffix}"
                            attendance_rows.append({"sheet": sname, "row": str(r), "item": item_str, "allocation": lbl})
                            shared_obligations.append(f"{item_str}: {lbl}")
                        elif eff_sub:
                            lbl = f"By Subcontractor{note_suffix}"
                            attendance_rows.append({"sheet": sname, "row": str(r), "item": item_str, "allocation": lbl})
                            sub_obligations.append(f"{item_str}: {lbl}")
                        elif eff_mc:
                            lbl = f"By Main Contractor{note_suffix}"
                            attendance_rows.append({"sheet": sname, "row": str(r), "item": item_str, "allocation": lbl})
                            mc_obligations.append(f"{item_str}: {lbl}")
                        else:
                            attendance_rows.append({"sheet": sname, "row": str(r), "item": item_str, "allocation": "UNALLOCATED"})
                            unallocated_items.append(item_str)
                    else:
                        alloc_val = resolve_uncached_cell(wb_v, wb_f, sname, r, alloc_c)
                        alloc_str = str(alloc_val or "").strip()
                        attendance_rows.append({"sheet": sname, "row": str(r), "item": item_str, "allocation": alloc_str})
                        if not alloc_str:
                            unallocated_items.append(item_str)
                        else:
                            sub_hit, mc_hit, shared_hit = _classify_allocation_text(alloc_str, sub_toks, mc_toks)
                            entry_str = f"{item_str}: {alloc_str}"
                            if (sub_hit and mc_hit) or shared_hit:
                                shared_obligations.append(entry_str)
                            elif sub_hit:
                                sub_obligations.append(entry_str)
                            elif mc_hit:
                                mc_obligations.append(entry_str)
                            else:
                                unallocated_items.append(entry_str)

            # 2. Parse BOQ Pricing Sheet(s) via parse_boq_with_schema + resolve_uncached_cell
            raw_boq_specs: list[dict[str, Any]] = list(sc.get("boq_sheets") or [])
            if not raw_boq_specs:
                for s_entry in sc.get("sheets") or []:
                    if not isinstance(s_entry, dict):
                        continue
                    role = str(s_entry.get("sheet_role", "BOQ_BILL")).upper()
                    if role == "BOQ_BILL":
                        raw_boq_specs.append(s_entry)

            if not raw_boq_specs:
                print(
                    "[FAIL] [AGENT_SCHEMA_REQUIRED] Schema must define at least one BOQ pricing sheet in 'boq_sheets' or 'sheets'.",
                    file=sys.stderr,
                )
                sys.exit(3)

            norm_boq_sheets: list[dict[str, Any]] = []
            master_col_by_sheet: dict[str, int] = {}
            for bs in raw_boq_specs:
                sname = str(bs.get("sheet_name") or "").strip()
                if not sname or sname not in wb_v.sheetnames:
                    print(
                        f"[FAIL] BOQ sheet '{sname}' specified in schema not found in '{rfq_xlsx.name}'.",
                        file=sys.stderr,
                    )
                    sys.exit(3)
                raw_cols = dict(bs.get("columns") or {})
                mid_c = _col_idx(raw_cols.get("master_id_col", bs.get("master_id_col", 0)))
                code_c = _col_idx(raw_cols.get("code_col", bs.get("code_col", 0)))
                desc_c = _col_idx(raw_cols.get("description_col", bs.get("description_col", 0)))
                unit_c = _col_idx(raw_cols.get("unit_col", bs.get("unit_col", 0)))
                qty_c = _col_idx(raw_cols.get("qty_col", bs.get("qty_col", 0)))
                rate_c = _col_idx(
                    raw_cols.get("rate_col", raw_cols.get("supply_rate_col", bs.get("rate_col", bs.get("supply_rate_col", 0))))
                )
                amt_c = _col_idx(raw_cols.get("amount_col", bs.get("amount_col", 0)))

                if mid_c > 0:
                    master_col_by_sheet[sname] = mid_c

                norm_cols = {
                    **raw_cols,
                    "code_col": code_c if code_c > 0 else mid_c,
                    "description_col": desc_c,
                    "unit_col": unit_c,
                    "qty_col": qty_c,
                    "rate_col": rate_c,
                    "amount_col": amt_c,
                }
                norm_boq_sheets.append({
                    **bs,
                    "sheet_name": sname,
                    "sheet_role": "BOQ_BILL",
                    "columns": norm_cols,
                })

            boq_contract = {
                "currency": sc.get("currency"),
                "currency_decimals": sc.get("currency_decimals"),
                "sheets": norm_boq_sheets,
            }
            rep = parse_boq_with_schema(rfq_xlsx, boq_contract, include_hidden_rows=False)
            for row in rep.rows:
                if row.row_kind not in ("MEASURED_ITEM", "RATE_ONLY"):
                    continue
                items_cnt += 1
                mid_c = master_col_by_sheet.get(row.sheet_name, 0)
                explicit_mid = (
                    str(resolve_uncached_cell(wb_v, wb_f, row.sheet_name, row.row_number, mid_c) or "").strip()
                    if mid_c > 0
                    else ""
                )
                item_label = explicit_mid or row.item_code or row.master_boq_id
                q_dec = to_decimal(row.quantity) if row.quantity is not None else None
                if row.row_kind == "RATE_ONLY" or q_dec is None or q_dec <= Decimal("0"):
                    zero_or_missing_qty.append(item_label)
    finally:
        wb_v.close()
        wb_f.close()

    return {
        "status": "ok",
        "rfq_file": rfq_xlsx.name,
        "line_items_count": items_cnt,
        "subcontractor_cost_obligations_in_attendance": sub_obligations,
        "main_contractor_provided_attendance": mc_obligations,
        "shared_or_ambiguous_obligations": shared_obligations,
        "unallocated_attendance_items": unallocated_items,
        "zero_or_rate_only_items": zero_or_missing_qty,
        "all_header_and_attendance_entries": attendance_rows,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Audit Main Contractor RFQ workbook for Subcontractor risk.")
    parser.add_argument("--rfq", required=True, help="Path to Main Contractor RFQ .xlsx/.xlsm workbook")
    parser.add_argument("--probe-only", action="store_true", help="Pass 1 structural X-ray of external RFQ workbook")
    parser.add_argument("--schema-json", help="Agent-synthesized RFQ schema JSON for external Main Contractor RFQs")
    args = parser.parse_args()

    rfq_path = Path(args.rfq)
    if args.probe_only:
        print(json.dumps(probe_workbook_structure(rfq_path), ensure_ascii=False, indent=2))
        return

    res = audit_rfq(rfq_path, Path(args.schema_json) if args.schema_json else None)
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
