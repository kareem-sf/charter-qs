#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "pymupdf>=1.24.0,<2.0.0",
#     "pdfplumber>=0.11.0",
#     "pypdf>=4.0.0",
#     "openpyxl>=3.1.2",
# ]
# ///
"""CharterQS v0.0.1 PDF BOQ -> Clean Formula-Verified Excel BOQ Exporter.

Converts schema-bound parsed PDF Schedules of Quantities (`parse_pdf_boq_with_schema` or saved
`parse-boq` JSON) into a clean, multi-sheet, RTL-aware, live-formula `.xlsx` Client BOQ workbook
that feeds directly into `boq-packager`, `dry-cost-builder`, and `commercial-closer`.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import sys
import tempfile
from collections import OrderedDict
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_core_math import (  # noqa: E402
    excel_number_format,
    quantize_dec,
    resolve_currency_decimals,
    resolve_rate_decimals,
    to_decimal,
)
from qs_excel_engine import (  # noqa: E402
    FILL_ALERT,
    FILL_INPUT,
    FILL_NAVY,
    FILL_SECTION,
    FONT_FORMULA,
    FONT_FORMULA_BOLD,
    FONT_HEADER,
    FONT_INPUT,
    GRID_BORDER,
    auto_fit_columns,
    recalculate_and_verify_xlsx,
)
from qs_pdf_vision import parse_pdf_boq_with_schema  # noqa: E402

_RTL_CHAR_RE = re.compile(r"[\u0590-\u05FF\u0600-\u06FF\u0750-\u077F]")
_INVALID_SHEET_CHARS_RE = re.compile(r"[\\/*?:\[\]]")


def _safe_sheet_name(raw: str, used: set[str]) -> str:
    cleaned = _INVALID_SHEET_CHARS_RE.sub("_", str(raw or "BOQ_Bill")).strip(" '")
    base = (cleaned or "BOQ_Bill")[:31]
    cand = base
    n = 2
    while cand.lower() in used:
        suf = f"_{n}"
        cand = f"{base[: 31 - len(suf)]}{suf}"
        n += 1
    used.add(cand.lower())
    return cand


def _quote_sheet(name: str) -> str:
    return "'" + name.replace("'", "''") + "'"


def _append_row_safe_text(
    ws: Any,
    row_vals: list[Any],
    formula_cols: set[int] | frozenset[int] = frozenset(),
) -> int:
    """Append a row while forcing formula-like strings in non-formula columns to literal string data_type='s'
    (prevents Excel formula injection without mutating normal '- Supply...' descriptions)."""
    ws.append(row_vals)
    r_idx = ws.max_row
    for c_idx, val in enumerate(row_vals, start=1):
        if c_idx not in formula_cols and isinstance(val, str):
            stripped = val.lstrip(" \t\r\n")
            if stripped.startswith(("=", "@")) or (stripped.startswith(("+", "-")) and len(stripped) > 1 and stripped[1] == "="):
                ws.cell(r_idx, c_idx).data_type = "s"
    return r_idx


def _resolve_pdf_boq_schema(raw_schema: dict[str, Any], pdf_path: Path) -> dict[str, Any]:
    pdf_schemas = raw_schema.get("pdf_boq_schemas")
    if isinstance(pdf_schemas, dict):
        if pdf_path.name in pdf_schemas and isinstance(pdf_schemas[pdf_path.name], dict):
            return pdf_schemas[pdf_path.name]
        if len(pdf_schemas) == 1:
            only_val = next(iter(pdf_schemas.values()))
            if isinstance(only_val, dict):
                return only_val
    return raw_schema


def export_parsed_pdf_boq_to_xlsx(
    report: dict[str, Any],
    out_xlsx: Path,
    *,
    currency: str | None = None,
    currency_decimals: int | None = None,
    rtl: bool | None = None,
    force_unpriced: bool = False,
) -> dict[str, Any]:
    """Build a formula-verified Excel BOQ workbook from a `parse_pdf_boq_with_schema(..., return_report=True)` dict."""
    rows: list[dict[str, Any]] = [
        r for r in (report.get("rows") or []) if str(r.get("row_kind") or "").upper() != "HEADER"
    ]
    if not rows:
        print("[FAIL] Zero parsed PDF BOQ rows available to export.", file=sys.stderr)
        sys.exit(3)

    cur = str(currency or report.get("currency") or "").strip().upper()
    dp = resolve_currency_decimals(cur or None, currency_decimals)
    rdp = resolve_rate_decimals(dp)
    amt_fmt = excel_number_format(dp)
    rate_fmt = excel_number_format(rdp)
    qty_fmt = "#,##0.00"

    if rtl is None:
        sample_txt = " ".join(str(r.get("raw_description") or "") for r in rows[:40])
        rtl = bool(_RTL_CHAR_RE.search(sample_txt))

    is_unpriced_boq = force_unpriced or (report.get("boq_pricing_status") == "UNPRICED_TENDER_BOQ")

    grouped: OrderedDict[str, list[dict[str, Any]]] = OrderedDict()
    for r in rows:
        zone = str(r.get("sheet_name") or "BOQ_Bill").strip() or "BOQ_Bill"
        grouped.setdefault(zone, []).append(r)

    wb = openpyxl.Workbook()
    ws_sum = wb.active
    ws_sum.title = "BOQ_Summary"

    used_names: set[str] = {"boq_summary", "qa_audit_notes", "font_repair_audit"}
    cur_suf = f" ({cur})" if cur else ""
    schema_sheets_out: list[dict[str, Any]] = []
    summary_links: list[tuple[str, str, int, int, int, int]] = []
    qa_rows: list[list[Any]] = []

    font_corrupt_pages = list(report.get("font_encoding_corrupted_pages") or [])
    if font_corrupt_pages:
        qa_rows.append(
            [
                "PDF_FONT_CORRUPTION",
                report.get("file_name", ""),
                f"Pages {font_corrupt_pages[:15]}" + ("..." if len(font_corrupt_pages) > 15 else ""),
                report.get("font_corruption_warning")
                or f"Broken ToUnicode/Arabic glyph encoding detected on {len(font_corrupt_pages)} page(s); verify against 300-DPI Vision crops.",
            ]
        )

    font_repair_rows: list[list[Any]] = []

    for zone_name, z_rows in grouped.items():
        sname = _safe_sheet_name(zone_name, used_names)
        ws = wb.create_sheet(sname)
        headers = [
            "Item Code",
            "Description",
            "Unit",
            "Quantity",
            f"Unit Rate{cur_suf}",
            f"Total Amount{cur_suf}",
            "Row Kind",
            "Discipline",
            "QA Flags",
        ]
        _append_row_safe_text(ws, headers)
        for c in range(1, len(headers) + 1):
            ws.cell(1, c).font = FONT_HEADER
            ws.cell(1, c).fill = FILL_NAVY

        meas_cnt = 0
        ro_cnt = 0
        ps_cnt = 0
        first_data_r = 2
        sheet_row_overrides: dict[str, dict[str, Any]] = {}

        for r in z_rows:
            rk = str(r.get("row_kind") or "MEASURED_ITEM").upper()
            if rk == "HEADER":
                continue
            code = str(r.get("item_code") or "").strip()
            desc = str(r.get("raw_description") or "").strip()
            unit = str(r.get("unit") or "").strip()
            disc = str(r.get("discipline") or "General").strip()
            anoms = [str(a) for a in (r.get("anomalies") or []) if str(a).strip()]
            anom_str = "; ".join(anoms)

            unrep_desc = str(r.get("unrepaired_raw_description") or "").strip()
            rep_method = str(r.get("font_repair_method") or "").strip()
            if unrep_desc and unrep_desc != desc:
                font_repair_rows.append([sname, code or f"Row {ws.max_row + 1}", desc, unrep_desc, rep_method or "font_repair"])

            if rk in ("HEADING", "PREAMBLE"):
                r_idx = _append_row_safe_text(ws, ["", desc, "", None, None, None, rk, disc, ""])
                sheet_row_overrides[str(r_idx)] = {"row_kind": rk}
                if rk == "HEADING":
                    ws.cell(r_idx, 2).font = FONT_FORMULA_BOLD
                    for cc in range(1, 10):
                        ws.cell(r_idx, cc).fill = FILL_SECTION
                continue

            q_dec = to_decimal(r.get("quantity"))
            r_dec = None if is_unpriced_boq else to_decimal(r.get("rate"))
            a_dec = None if is_unpriced_boq else to_decimal(r.get("amount"))

            r_idx = ws.max_row + 1
            if rk == "PROVISIONAL_SUM":
                ps_cnt += 1
                sheet_row_overrides[str(r_idx)] = {"row_kind": "PROVISIONAL_SUM"}
            elif rk == "RATE_ONLY":
                ro_cnt += 1
                if not unit and q_dec is None and r_dec is None and a_dec is None:
                    sheet_row_overrides[str(r_idx)] = {"row_kind": "RATE_ONLY"}
            else:
                meas_cnt += 1

            # Use standard =ROUND(D*E, dp) formula so openpyxl uncached round-trips into boq-packager
            # and commercial-closer evaluate cleanly with zero ZEROED_EXTENSION_ERROR!
            if rk == "PROVISIONAL_SUM" and a_dec is not None and not is_unpriced_boq:
                amt_cell: Any = quantize_dec(a_dec, dp)
                is_formula = False
            elif q_dec is not None:
                amt_cell = f"=ROUND(D{r_idx}*E{r_idx},{dp})"
                is_formula = True
            else:
                amt_cell = None
                is_formula = False

            _append_row_safe_text(
                ws,
                [
                    code,
                    desc,
                    unit,
                    q_dec,
                    quantize_dec(r_dec, rdp) if r_dec is not None else None,
                    amt_cell,
                    rk,
                    disc,
                    anom_str,
                ],
                formula_cols={6} if is_formula else frozenset(),
            )
            ws.cell(r_idx, 4).number_format = qty_fmt
            ws.cell(r_idx, 5).number_format = rate_fmt
            ws.cell(r_idx, 5).fill = FILL_INPUT
            ws.cell(r_idx, 5).font = FONT_INPUT
            ws.cell(r_idx, 6).number_format = amt_fmt
            if is_formula:
                ws.cell(r_idx, 6).font = FONT_FORMULA
            if anoms:
                ws.cell(r_idx, 9).fill = FILL_ALERT
                qa_rows.append([sname, code or f"Row {r_idx}", rk, anom_str])
            for cc in range(1, 10):
                ws.cell(r_idx, cc).border = GRID_BORDER

        has_data_rows = ws.max_row >= first_data_r
        last_data_r = ws.max_row if has_data_rows else first_data_r
        tot_r = _append_row_safe_text(
            ws,
            [
                "",
                f"TOTAL - {zone_name}",
                "",
                None,
                None,
                f"=SUM(F{first_data_r}:F{last_data_r})" if has_data_rows else Decimal("0"),
                "SUBTOTAL",
                "",
                "",
            ],
            formula_cols={6} if has_data_rows else frozenset(),
        )
        for cc in (2, 6):
            ws.cell(tot_r, cc).font = FONT_FORMULA_BOLD
            ws.cell(tot_r, cc).fill = FILL_SECTION
        ws.cell(tot_r, 6).number_format = amt_fmt
        auto_fit_columns(ws, rtl=rtl)

        summary_links.append((zone_name, sname, meas_cnt, ro_cnt, ps_cnt, tot_r))
        sheet_schema: dict[str, Any] = {
            "sheet_name": sname,
            "sheet_role": "BOQ_BILL",
            "data_start_row": 2,
            "data_end_row": last_data_r,
            "row_semantics": {
                "subtotal_phrases": ["total -"],
                "min_unquantified_preamble_len": 121,
            },
            "columns": {
                "code_col": 1,
                "description_col": 2,
                "unit_col": 3,
                "qty_col": 4,
                "rate_col": 5,
                "amount_col": 6,
            },
        }
        if sheet_row_overrides:
            sheet_schema["row_overrides"] = sheet_row_overrides
        schema_sheets_out.append(sheet_schema)

    # Populate BOQ_Summary
    sum_headers = [
        "Bill / Lot",
        "Worksheet",
        "Measured Items",
        "Rate-Only Items",
        "Provisional Sums",
        f"Total Amount{cur_suf}",
        "Pricing Status",
    ]
    _append_row_safe_text(ws_sum, sum_headers)
    for c in range(1, len(sum_headers) + 1):
        ws_sum.cell(1, c).font = FONT_HEADER
        ws_sum.cell(1, c).fill = FILL_NAVY

    for z_name, sname, m_c, ro_c, ps_c, tot_r in summary_links:
        rr = _append_row_safe_text(
            ws_sum,
            [
                z_name,
                sname,
                m_c,
                ro_c,
                ps_c,
                f"={_quote_sheet(sname)}!F{tot_r}",
                "UNPRICED_TENDER_BOQ" if is_unpriced_boq else "PRICED_BOQ",
            ],
            formula_cols={6},
        )
        ws_sum.cell(rr, 6).font = FONT_FORMULA
        ws_sum.cell(rr, 6).number_format = amt_fmt
        for cc in range(1, 8):
            ws_sum.cell(rr, cc).border = GRID_BORDER

    sum_last = max(2, ws_sum.max_row)
    sum_tot_r = _append_row_safe_text(
        ws_sum,
        [
            "GRAND TOTAL",
            "",
            f"=SUM(C2:C{sum_last})",
            f"=SUM(D2:D{sum_last})",
            f"=SUM(E2:E{sum_last})",
            f"=SUM(F2:F{sum_last})",
            "UNPRICED_TENDER_BOQ" if is_unpriced_boq else "PRICED_BOQ",
        ],
        formula_cols={3, 4, 5, 6},
    )
    for cc in (1, 3, 4, 5, 6):
        ws_sum.cell(sum_tot_r, cc).font = FONT_FORMULA_BOLD
        ws_sum.cell(sum_tot_r, cc).fill = FILL_SECTION
    ws_sum.cell(sum_tot_r, 6).number_format = amt_fmt
    auto_fit_columns(ws_sum, rtl=rtl)

    if qa_rows:
        ws_qa = wb.create_sheet("QA_Audit_Notes")
        _append_row_safe_text(ws_qa, ["Scope / Sheet", "Item / Pages", "Category", "Detail"])
        for c in range(1, 5):
            ws_qa.cell(1, c).font = FONT_HEADER
            ws_qa.cell(1, c).fill = FILL_NAVY
        for qr in qa_rows:
            _append_row_safe_text(ws_qa, qr)
        auto_fit_columns(ws_qa, rtl=rtl)

    if font_repair_rows:
        ws_fr = wb.create_sheet("Font_Repair_Audit")
        _append_row_safe_text(
            ws_fr,
            ["Worksheet", "Item Code", "Repaired Description", "Unrepaired Raw Description", "Repair Method"],
        )
        for c in range(1, 6):
            ws_fr.cell(1, c).font = FONT_HEADER
            ws_fr.cell(1, c).fill = FILL_NAVY
        for fr in font_repair_rows:
            _append_row_safe_text(ws_fr, fr)
        auto_fit_columns(ws_fr, rtl=rtl)

    # Atomic staged write + formula verification
    with tempfile.TemporaryDirectory() as tmp_dir:
        staged = Path(tmp_dir) / out_xlsx.name
        wb.save(str(staged))
        wb.close()
        recalc = recalculate_and_verify_xlsx(staged)
        if recalc.get("status") != "ok":
            print(f"[FAIL] Formula verification failed on exported BOQ '{out_xlsx.name}': {recalc}", file=sys.stderr)
            sys.exit(3)
        out_xlsx.parent.mkdir(parents=True, exist_ok=True)
        tmp_commit = out_xlsx.parent / f".{out_xlsx.name}.{os.getpid()}.tmp"
        try:
            shutil.copy2(staged, tmp_commit)
            os.replace(tmp_commit, out_xlsx)
        except Exception:
            if tmp_commit.exists():
                try:
                    tmp_commit.unlink()
                except OSError:
                    pass
            raise

    return {
        "status": "ok",
        "exported_xlsx": str(out_xlsx),
        "currency": cur,
        "currency_decimals": dp,
        "rtl": rtl,
        "boq_pricing_status": "UNPRICED_TENDER_BOQ" if is_unpriced_boq else "PRICED_BOQ",
        "sheets_exported": [s[1] for s in summary_links],
        "items_by_sheet": {
            s[1]: {"measured": s[2], "rate_only": s[3], "provisional_sums": s[4], "total_items": s[2] + s[3] + s[4]}
            for s in summary_links
        },
        "qa_notes_count": len(qa_rows),
        "font_repaired_items_count": len(font_repair_rows),
        "font_repair_summary": report.get("font_repair_summary") or {},
        "formula_verification": recalc,
        "workbook_schema_contract": {
            "currency": cur,
            "row_semantics": {"subtotal_phrases": ["total -"]},
            "sheets": schema_sheets_out,
        },
    }


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Export parsed PDF BOQ rows into a clean, formula-verified Excel BOQ workbook."
    )
    parser.add_argument("--pdf", help="Source PDF path (requires --schema-json)")
    parser.add_argument("--schema-json", help="PDF BOQ schema JSON path (used with --pdf)")
    parser.add_argument("--parsed-json", help="Pre-parsed JSON output from `pdf_triage_and_crop.py parse-boq`")
    parser.add_argument("--out", required=True, help="Output Excel BOQ .xlsx path")
    parser.add_argument("--currency", default=None, help="Optional ISO-4217 currency code (e.g. EGP, SAR, USD)")
    parser.add_argument("--currency-decimals", type=int, default=None, help="Optional currency decimal places")
    parser.add_argument("--rtl", action="store_true", default=False, help="Force Right-to-Left Excel sheet layout")
    parser.add_argument("--ltr", action="store_true", default=False, help="Force Left-to-Right Excel sheet layout")
    parser.add_argument(
        "--unpriced",
        action="store_true",
        help="Ensure Rate/Amount columns remain cleanly blank (Unpriced Client BOQ)",
    )
    parser.add_argument(
        "--ocr-repair-json",
        default=None,
        help="Optional JSON with Vision/OCR item overrides when using --pdf",
    )
    parser.add_argument(
        "--no-auto-repair-fonts",
        action="store_true",
        help="Disable automatic embedded FontFile2 ToUnicode repair when using --pdf",
    )
    args = parser.parse_args()

    if args.rtl and args.ltr:
        parser.error("Cannot pass both --rtl and --ltr.")

    if args.parsed_json:
        pj = Path(args.parsed_json)
        if not pj.exists():
            print(f"[FAIL] Parsed JSON not found: {pj}", file=sys.stderr)
            sys.exit(2)
        report = json.loads(pj.read_text(encoding="utf-8-sig"))
    elif args.pdf and args.schema_json:
        pdf_p = Path(args.pdf)
        sp = Path(args.schema_json)
        if not pdf_p.exists() or not sp.exists():
            print(f"[FAIL] Input PDF or schema JSON not found: {pdf_p}, {sp}", file=sys.stderr)
            sys.exit(2)
        raw_schema = json.loads(sp.read_text(encoding="utf-8-sig"))
        pdf_schema = _resolve_pdf_boq_schema(raw_schema, pdf_p)
        ocr_overrides = None
        if args.ocr_repair_json:
            op = Path(args.ocr_repair_json)
            if not op.exists():
                print(f"[FAIL] OCR repair JSON not found: {op}", file=sys.stderr)
                sys.exit(2)
            ocr_overrides = json.loads(op.read_text(encoding="utf-8-sig"))
        report = parse_pdf_boq_with_schema(
            pdf_p,
            pdf_schema,
            return_report=True,
            auto_repair_fonts=not bool(args.no_auto_repair_fonts),
            ocr_repair_overrides=ocr_overrides,
        )
        assert isinstance(report, dict)
    else:
        parser.error("Provide either --parsed-json <file.json> OR both --pdf <file.pdf> and --schema-json <schema.json>.")

    eff_rtl: bool | None = True if args.rtl else (False if args.ltr else None)
    res = export_parsed_pdf_boq_to_xlsx(
        report,
        Path(args.out),
        currency=args.currency,
        currency_decimals=args.currency_decimals,
        rtl=eff_rtl,
        force_unpriced=bool(args.unpriced),
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
