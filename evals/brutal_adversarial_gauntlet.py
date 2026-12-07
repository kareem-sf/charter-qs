#!/usr/bin/env python3
"""CharterQS — Brutal Adversarial & Extreme-Scale Gauntlet (35 Cases across 9 Pillars).

100% self-contained, zero external fixture dependencies, CI-runnable hard benchmark
and adversarial evaluation suite covering every critical engineering, commercial,
parsing, CAD/BIM, scheduling, concurrency, scale, and bilingual routing invariant:

- Pillar 1 (P1.01 - P1.04): PDF Multi-line Cell Inflation (Fayoum pp.48-49 Trap) & Vision OCR Math Verification
- Pillar 2 (P2.01 - P2.06): Excel Sheet-Name Collision Write-Back Torture, Formula Resolution, Negative Audit, `to_decimal`, 50k-Row Probe & 5k-Row Write-Back Speed
- Pillar 3 (P3.01 - P3.03): Commercial Closer 1,200 Fractional-Qty Penny Reconciliation (`0.00` Drift), Zero-Markup `lag > duration` & Client BOQ Write-Back Consistency
- Pillar 4 (P4.01 - P4.04): Bid Leveler Strict Zero-Assumption FX, VAT, Confirmed-Zero Rate & Custom Plug-Rate Gates
- Pillar 5 (P5.01 - P5.03): BOQ Packager Atomic Rollback (Zero Leaked Files on Unknown ID / Duplicate ID / Conservation Failure)
- Pillar 6 (P6.01 - P6.03): PQS Auditor (`veryHidden` + Hardcoded PTE Amount Sanitization) & Tender Evaluation (`discount_pct` + `"UNRANKED"`)
- Pillar 7 (P7.01 - P7.03): CAD DXF `$INSUNITS` (mm->m) + `LWPOLYLINE` Bulge Arc Semicircle & Multi-line IFC STEP-21 Streaming
- Pillar 8 (P8.01 - P8.04): Schedule DCMA-14 Torture (`cp1256`/`cp1252` XER Auto-Decode, Empty MSP XML, Cycles & Dangling Predecessors)
- Pillar 9 (P9.01 - P9.05): Extreme Scale (100k WAL+FTS5, 1,000-Page Mixed PDF, 15k GZIP HTML Map), WAL Concurrency Stress & 48-Arabic / 48-English Paraphrase + OOD Skill Routing Eval

Exits 0 ONLY when 100% of cases pass; exits 1 on any failure. Prints structured JSON summary.
"""

from __future__ import annotations

import json
import math
import re
import statistics
import subprocess
import sys
import tempfile
import threading
import time
import tracemalloc
from collections import Counter
from decimal import Decimal
from pathlib import Path
from typing import Any

import ezdxf
import openpyxl
import pymupdf
import yaml
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "_shared"))
sys.path.insert(0, str(REPO_ROOT / "scripts"))

from qs_excel_engine import (  # noqa: E402
    find_soffice,
    parse_boq_with_schema,
    probe_workbook_structure,
    to_decimal,
    writeback_rates_to_client_boq,
)
from qs_graph_db import (  # noqa: E402
    GraphEdge,
    GraphNode,
    TenderGraphDB,
    parse_dxf_drawing,
    probe_dxf_structure,
    probe_ifc_structure,
    stream_parse_ifc,
)
# Without LibreOffice nothing is recalculated, so the only honest status is NOT_VERIFIED (never "ok").
RECALC_STATUS = "ok" if find_soffice() else "NOT_VERIFIED"

from qs_pdf_vision import (  # noqa: E402
    PDFBOQParseResult,
    parse_pdf_boq_with_schema,
    probe_pdf_structure,
    triage_and_extract_pdf,
    verify_vision_quote_math,
)
from qs_schedule_engine import (  # noqa: E402
    assess_schedule_quality,
    parse_msp_xml_file,
    parse_xer_file,
)
from run_evals_and_benchmarks import tokenize  # noqa: E402


# ---------------------------------------------------------------------------
# Runner & Shared Utilities
# ---------------------------------------------------------------------------

class GauntletRunner:
    def __init__(self) -> None:
        self.cases: list[dict[str, Any]] = []
        self.benchmarks: dict[str, Any] = {}

    def record(
        self,
        pillar: str,
        case_id: str,
        title: str,
        passed: bool,
        actual: Any,
        expected: Any,
        elapsed_ms: float | None = None,
    ) -> None:
        entry: dict[str, Any] = {
            "pillar": pillar,
            "id": case_id,
            "title": title,
            "passed": bool(passed),
            "actual": actual,
            "expected": expected,
        }
        if elapsed_ms is not None:
            entry["elapsed_ms"] = round(elapsed_ms, 2)
        self.cases.append(entry)


def _cli(rel: str, args: list[str]) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        [sys.executable, str(REPO_ROOT / rel), *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )


def _write_json(path: Path, data: Any) -> Path:
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    return path


def _build_ruled_pdf_table(pdf_path: Path, rows: list[list[str]], col_widths: list[int] | None = None) -> Path:
    doc = SimpleDocTemplate(str(pdf_path), pagesize=A4, leftMargin=24, rightMargin=24, topMargin=24, bottomMargin=24)
    tbl = Table(rows, colWidths=col_widths or [55, 235, 45, 65, 65, 75])
    tbl.setStyle(
        TableStyle(
            [
                ("GRID", (0, 0), (-1, -1), 0.7, colors.black),
                ("FONTNAME", (0, 0), (-1, -1), "Helvetica"),
                ("FONTSIZE", (0, 0), (-1, -1), 8),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ]
        )
    )
    doc.build([tbl])
    return pdf_path


# ---------------------------------------------------------------------------
# Pillar 1: PDF Multi-line Cell Inflation & Vision OCR Math Verification
# ---------------------------------------------------------------------------

def run_pillar_1_pdf_and_vision(runner: GauntletRunner, tmp: Path) -> None:
    pillar = "P1_PDF_Multiline_and_Vision_OCR"

    # P1.01: Fayoum pp.48-49 aligned multi-line "360\n360" + 3rd blank-code sub-row + continuation spec
    t0 = time.perf_counter()
    pdf_ok = _build_ruled_pdf_table(
        tmp / "p1_fayoum_aligned.pdf",
        [
            ["Item", "Description", "Unit", "Qty", "Rate", "Amount"],
            ["BILL 3", "POTABLE WATER NETWORK", "", "", "", ""],
            [
                "C-14.1",
                "Supply and lay ductile iron pipes:\nDN 200mm Class K9\nDN 250mm Class K9",
                "m\nm",
                "360\n360",
                "",
                "",
            ],
            ["", "DN 300mm Class K9", "m", "180", "", ""],
            ["", "Hydrostatic test to 16 bar per BS EN 545.", "", "", "", ""],
            ["C-14.2", "Extra over for rock trenching", "m3", "Rate Only", "", ""],
            ["C-14.3", "Decommissioned stub valve", "Nr", "0", "", ""],
        ],
    )
    probe = probe_pdf_structure(pdf_ok)
    schema = {
        "sections": [{"zone": "Bill_3_Water", "start_page": 1, "end_page": 1}],
        "columns": {"code_idx": 0, "description_idx": 1, "unit_idx": 2, "qty_idx": 3, "rate_idx": 4, "amount_idx": 5},
        "row_semantics": {
            "skip_col0_tokens": ["item"],
            "rate_only_tokens": ["rate only", "r.o."],
            "null_tokens": ["-", "nil"],
            "subtotal_phrases": ["total", "carried forward"],
        },
        "discipline_rules": [{"keyword": "water", "discipline": "Infrastructure"}],
    }
    res = parse_pdf_boq_with_schema(pdf_ok, schema)
    c14 = [r for r in res if r.item_code == "C-14.1"]
    qtys_all = [r.quantity for r in res]
    ok_1 = (
        isinstance(res, PDFBOQParseResult)
        and bool(probe["sampled_tables_preview"])
        and probe["sampled_tables_preview"][0]["has_multiline_cells"] is True
        and "360360" not in qtys_all
        and len(c14) == 3
        and [r.quantity for r in c14] == ["360", "360", "180"]
        and "BS EN 545" in c14[2].raw_description
        and "BS EN 545" in c14[2].full_inherited_description
        and res.pricing_ready is True
        and res.unverified_qty_rows_count == 0
    )
    runner.record(
        pillar,
        "P1.01",
        "Fayoum aligned multi-line '360\\n360' split + parent code inheritance + continuation spec",
        ok_1,
        {"c14_qtys": [r.quantity for r in c14], "pricing_ready": res.pricing_ready, "has_multiline": probe["sampled_tables_preview"][0]["has_multiline_cells"]},
        {"c14_qtys": ["360", "360", "180"], "pricing_ready": True, "has_multiline": True},
        (time.perf_counter() - t0) * 1000,
    )

    # P1.02: Unaligned multi-line "360\n360" fails closed (never 360360, pricing_ready=False)
    t0 = time.perf_counter()
    pdf_unaligned = _build_ruled_pdf_table(
        tmp / "p1_unaligned.pdf",
        [
            ["Item", "Description", "Unit", "Qty", "Rate", "Amount"],
            ["D-01", "Single-line description with ambiguous stacked qty", "m", "360\n360", "", ""],
        ],
    )
    res_u = parse_pdf_boq_with_schema(pdf_unaligned, schema)
    d01 = res_u[0] if res_u else None
    ok_2 = (
        d01 is not None
        and d01.row_kind == "MEASURED_ITEM"
        and d01.quantity is None
        and "MULTILINE_CELL_UNVERIFIED" in d01.anomalies
        and "UNVERIFIED_PDF_QTY" in d01.anomalies
        and res_u.pricing_ready is False
        and res_u.unverified_qty_rows_count == 1
    )
    runner.record(
        pillar,
        "P1.02",
        "Unaligned multi-line PDF qty fails closed & blocks pricing_ready gate",
        ok_2,
        {"kind": d01.row_kind if d01 else None, "qty": d01.quantity if d01 else None, "anomalies": d01.anomalies if d01 else [], "pricing_ready": res_u.pricing_ready},
        {"kind": "MEASURED_ITEM", "qty": None, "anomalies": ["MULTILINE_CELL_UNVERIFIED", "UNVERIFIED_PDF_QTY"], "pricing_ready": False},
        (time.perf_counter() - t0) * 1000,
    )

    # P1.03: Unreadable PDF qty tokens never become RATE_ONLY vs explicit Rate Only & 0
    t0 = time.perf_counter()
    pdf_corrupt = _build_ruled_pdf_table(
        tmp / "p1_corrupt_qty.pdf",
        [
            ["Item", "Description", "Unit", "Qty", "Rate", "Amount"],
            ["E-01", "OCR corrupted quantity pipe", "m", "3O0?", "", ""],
            ["E-02", "Question-mark corrupted qty", "m", "???", "", ""],
            ["E-03", "Explicit rate only excavation", "m3", "Rate Only", "", ""],
            ["E-04", "Explicit zero qty stub", "Nr", "0", "", ""],
        ],
    )
    res_c = parse_pdf_boq_with_schema(pdf_corrupt, schema)
    by_c = {r.item_code: r for r in res_c}
    ok_3 = (
        by_c["E-01"].row_kind == "MEASURED_ITEM"
        and by_c["E-01"].quantity is None
        and "UNREADABLE_PDF_QTY" in by_c["E-01"].anomalies
        and by_c["E-02"].row_kind == "MEASURED_ITEM"
        and "UNREADABLE_PDF_QTY" in by_c["E-02"].anomalies
        and by_c["E-03"].row_kind == "RATE_ONLY"
        and by_c["E-04"].row_kind == "MEASURED_ITEM"
        and by_c["E-04"].quantity == "0"
        and res_c.pricing_ready is False
        and res_c.unverified_qty_rows_count == 2
    )
    runner.record(
        pillar,
        "P1.03",
        "Unreadable PDF qty tokens stay MEASURED_ITEM + block pricing_ready (never RATE_ONLY)",
        ok_3,
        {"e01": (by_c["E-01"].row_kind, by_c["E-01"].anomalies), "e03": by_c["E-03"].row_kind, "e04": by_c["E-04"].quantity, "pricing_ready": res_c.pricing_ready},
        {"e01": "MEASURED_ITEM+UNREADABLE_PDF_QTY", "e03": "RATE_ONLY", "e04": "0", "pricing_ready": False},
        (time.perf_counter() - t0) * 1000,
    )

    # P1.04: Vision OCR verify_vision_quote_math false-OK trap matrix
    t0 = time.perf_counter()
    valid_items = [{"description": "Pump", "quantity": "4", "unit_rate": "250.00", "amount": "1000.00"}]
    traps = {
        "empty_items": verify_vision_quote_math([], printed_grand_total="0.00"),
        "missing_qty": verify_vision_quote_math([{"description": "A", "unit_rate": "100", "amount": "100"}]),
        "missing_rate": verify_vision_quote_math([{"description": "A", "quantity": "2", "amount": "200"}]),
        "multiline_qty": verify_vision_quote_math([{"description": "A", "quantity": "360\n360", "unit_rate": "10", "amount": "3600"}]),
        "unparseable_total": verify_vision_quote_math(valid_items, printed_grand_total="TBD/N/A"),
        "wrong_grand_total": verify_vision_quote_math(valid_items, printed_subtotal="1000.00", printed_vat="150.00", printed_grand_total="1200.00"),
        "sub_ne_grand_no_vat": verify_vision_quote_math(valid_items, printed_subtotal="1000.00", printed_grand_total="1150.00"),
    }
    valid_res = verify_vision_quote_math(valid_items, printed_subtotal="1000.00", printed_vat="150.00", printed_grand_total="1150.00")
    no_false_ok = all(r["status"] != "ok" and r["verified"] is False for r in traps.values())
    ok_4 = no_false_ok and valid_res["status"] == "ok" and valid_res["verified"] is True
    runner.record(
        pillar,
        "P1.04",
        "Vision OCR verify_vision_quote_math closes all 7 false-OK traps while passing exact quote",
        ok_4,
        {"trap_statuses": {k: v["status"] for k, v in traps.items()}, "valid_status": valid_res["status"]},
        {"all_traps_not_ok": True, "valid_status": "ok"},
        (time.perf_counter() - t0) * 1000,
    )


# ---------------------------------------------------------------------------
# Pillar 2: Excel Collision Write-Back, Formulas, Audit, to_decimal & Scale
# ---------------------------------------------------------------------------

def run_pillar_2_excel_engine(runner: GauntletRunner, tmp: Path) -> None:
    pillar = "P2_Excel_Collision_Formulas_and_Scale"

    # P2.01: 4 colliding sheet-name pairs (8 sheets) on identical rows -> unique IDs, exact 319 (not 495), 0 mutated
    t0 = time.perf_counter()
    boq_path = tmp / "p2_colliding.xlsx"
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    sheet_specs = [
        ("Electrical Area A", 10, Decimal("11.00")),
        ("Electrical Area B", 11, Decimal("19.00")),
        ("Bill-1", 5, Decimal("12.50")),
        ("Bill 1", 8, Decimal("20.00")),
        ("أعمال الكهرباء", 4, Decimal("30.00")),
        ("أعمال الميكانيكا", 6, Decimal("45.00")),
        ("Superstructure_Tower_North", 3, Decimal("100.00")),
        ("Superstructure_Tower_South", 7, Decimal("50.00")),
    ]
    schema_sheets = []
    for sname, qty, _rate in sheet_specs:
        ws = wb.create_sheet(sname)
        ws.append(["Code", "Description", "Unit", "Qty", "Rate", "Amount"])
        ws.append(["01.01", f"Measured work in {sname}", "m2", qty, None, "=ROUND(D2*E2,2)"])
        ws.append(["01.02", "Second row non-target check", "m2", 2, None, "=ROUND(D3*E3,2)"])
        schema_sheets.append(
            {
                "sheet_name": sname,
                "sheet_role": "BOQ_BILL",
                "header_row": 1,
                "data_start_row": 2,
                "columns": {"code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6},
                "discipline": "General",
            }
        )
    wb.save(boq_path)
    wb.close()

    schema = {"sheets": schema_sheets}
    rep = parse_boq_with_schema(boq_path, schema)
    measured = [r for r in rep.rows if r.row_kind == "MEASURED_ITEM"]
    ids = [r.master_boq_id for r in measured]
    rate_by_sheet = {sname: rate for sname, _q, rate in sheet_specs}
    rates_map = {
        r.master_boq_id: (rate_by_sheet[r.sheet_name] if r.row_number == 2 else Decimal("5.00"))
        for r in measured
    }
    out_wb = tmp / "p2_colliding_out.xlsx"
    wb_res = writeback_rates_to_client_boq(boq_path, out_wb, schema, rates_map)

    wb_chk = openpyxl.load_workbook(out_wb, data_only=False)
    elec_a_r2 = Decimal(str(wb_chk["Electrical Area A"]["E2"].value))
    elec_b_r2 = Decimal(str(wb_chk["Electrical Area B"]["E2"].value))
    elec_pair_sum = Decimal("10") * elec_a_r2 + Decimal("11") * elec_b_r2
    wb_chk.close()

    expected_total = sum(Decimal(q) * r + Decimal("2") * Decimal("5.00") for _s, q, r in sheet_specs)
    ok_1 = (
        len(ids) == 16
        and len(set(ids)) == 16
        and elec_pair_sum == Decimal("319.00")
        and Decimal(wb_res["computed_measured_selling_total"]) == expected_total
        and wb_res["mutated_non_rate_cells_count"] == 0
    )
    runner.record(
        pillar,
        "P2.01",
        "8 colliding sheets (4 pairs) -> 100% unique master_boq_ids, exact 319.00 pair total, 0 mutated cells",
        ok_1,
        {"unique_ids": len(set(ids)), "elec_pair_sum": str(elec_pair_sum), "total": wb_res["computed_measured_selling_total"], "mutated": wb_res["mutated_non_rate_cells_count"]},
        {"unique_ids": 16, "elec_pair_sum": "319.00", "total": str(expected_total), "mutated": 0},
        (time.perf_counter() - t0) * 1000,
    )

    # P2.02: Zero-qty vs uncached =SUM(...) (local + cross-sheet) vs unresolvable/cyclic formula vs RATE_ONLY
    t0 = time.perf_counter()
    f_path = tmp / "p2_formulas.xlsx"
    wb = openpyxl.Workbook()
    ws_ref = wb.active
    ws_ref.title = "Ref Sheet"
    ws_ref.append(["Val"])
    ws_ref.append([25])
    ws_ref.append([75])
    ws = wb.create_sheet("Bill_Formulas")
    ws.append(["Code", "Description", "Unit", "Qty", "Rate", "Amount"])
    ws.append(["Z1", "Zero quantity item", "m2", 0, None, None])
    ws.append(["S1", "Local SUM part 1", "m2", 30, 10, 300])
    ws.append(["S2", "Local SUM part 2", "m2", 70, 10, 700])
    ws.append(["S3", "Uncached local SUM", "m2", "=SUM(D3:D4)", 15, None])
    ws.append(["S4", "Uncached cross-sheet SUM", "m2", "=SUM('Ref Sheet'!A2:A3)", 15, None])
    ws.append(["U1", "Unresolvable INDIRECT qty", "m2", '=INDIRECT("D3")', None, None])
    ws.append(["C1", "Cyclic qty A", "m2", "=D9+1", None, None])
    ws.append(["C2", "Cyclic qty B", "m2", "=D8+1", None, None])
    ws.append(["R1", "Rate only blank qty", "m2", None, None, None])
    wb.save(f_path)
    wb.close()

    f_schema = {
        "sheets": [
            {
                "sheet_name": "Bill_Formulas",
                "sheet_role": "BOQ_BILL",
                "header_row": 1,
                "data_start_row": 2,
                "columns": {"code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6},
                "discipline": "Civil",
            }
        ]
    }
    f_rep = parse_boq_with_schema(f_path, f_schema)
    fb = {r.item_code: r for r in f_rep.rows}
    ok_2 = (
        fb["Z1"].row_kind == "MEASURED_ITEM" and fb["Z1"].quantity == "0" and "ZERO_QUANTITY" in fb["Z1"].anomalies
        and Decimal(fb["S3"].quantity) == Decimal("100")
        and Decimal(fb["S4"].quantity) == Decimal("100")
        and fb["U1"].row_kind == "MEASURED_ITEM" and fb["U1"].quantity is None and "UNCACHED_QTY_FORMULA" in fb["U1"].anomalies
        and fb["C1"].row_kind == "MEASURED_ITEM" and fb["C1"].quantity is None and "UNCACHED_QTY_FORMULA" in fb["C1"].anomalies
        and fb["R1"].row_kind == "RATE_ONLY" and fb["R1"].quantity is None
    )
    runner.record(
        pillar,
        "P2.02",
        "Zero-qty, local & cross-sheet =SUM(), unresolvable/cyclic qty formulas & RATE_ONLY classification",
        ok_2,
        {"Z1": (fb["Z1"].quantity, fb["Z1"].anomalies), "S3": fb["S3"].quantity, "S4": fb["S4"].quantity, "U1": fb["U1"].anomalies, "C1": fb["C1"].anomalies, "R1": fb["R1"].row_kind},
        {"Z1": ("0", ["ZERO_QUANTITY"]), "S3": "100", "S4": "100", "U1": ["UNCACHED_QTY_FORMULA"], "C1": ["UNCACHED_QTY_FORMULA"], "R1": "RATE_ONLY"},
        (time.perf_counter() - t0) * 1000,
    )

    # P2.03: Negative / Omission BOQ Math Audit
    t0 = time.perf_counter()
    neg_path = tmp / "p2_neg.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Omissions"
    ws.append(["Code", "Description", "Unit", "Qty", "Rate", "Amount"])
    ws.append(["OM-1", "Omission with arithmetic error", "m2", -100, 50, -4000])
    ws.append(["OM-2", "Omission with exact extension", "m2", -100, 50, -5000])
    wb.save(neg_path)
    wb.close()

    neg_rep = parse_boq_with_schema(
        neg_path,
        {
            "sheets": [
                {
                    "sheet_name": "Omissions",
                    "sheet_role": "BOQ_BILL",
                    "header_row": 1,
                    "data_start_row": 2,
                    "columns": {"code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6},
                    "discipline": "Civil",
                }
            ]
        },
    )
    nb = {r.item_code: r for r in neg_rep.rows}
    om1_caught = any("MATH" in a or "MISMATCH" in a for a in nb["OM-1"].anomalies) or any(
        d.get("row") == nb["OM-1"].row_number for d in neg_rep.formula_anomalies
    )
    om2_clean = not any("MATH" in a or "MISMATCH" in a for a in nb["OM-2"].anomalies)
    runner.record(
        pillar,
        "P2.03",
        "Negative / omission BOQ math audit catches -100*50 != -4000 while passing -5000",
        om1_caught and om2_clean,
        {"om1_anomalies": nb["OM-1"].anomalies, "formula_anomalies": neg_rep.formula_anomalies, "om2_clean": om2_clean},
        {"om1_caught": True, "om2_clean": True},
        (time.perf_counter() - t0) * 1000,
    )

    # P2.04: to_decimal Currency / TrailingMinus / Percent / Scientific / Prose Rejection
    t0 = time.perf_counter()
    # Each accepted case carries the currency token(s) and decimal mark the Agent read from that document (the
    # engine keeps no built-in currency list). The same text with the token undeclared must be refused.
    accepted = [
        ("$1,250.50", ["$"], "auto", Decimal("1250.50")),
        ("€3.450,25", ["€"], "auto", Decimal("3450.25")),
        ("£999.99", ["£"], "auto", Decimal("999.99")),
        ("US$ 4,200.00", ["US$"], "auto", Decimal("4200.00")),
        ("SAR 45,000.00", ["SAR"], "auto", Decimal("45000.00")),
        ("12,500.75 EGP", ["EGP"], "auto", Decimal("12500.75")),
        ("AED 8,750.50", ["AED"], "auto", Decimal("8750.50")),
        ("KWD 1,234.567", ["KWD"], "auto", Decimal("1234.567")),
        ("ر.س 980.25", ["ر.س"], "auto", Decimal("980.25")),
        ("ج.م 15,000", ["ج.م"], "false", Decimal("15000")),
        ("(1,250.50)", [], "auto", Decimal("-1250.50")),
        ("($2,500.00)", ["$"], "auto", Decimal("-2500.00")),
        ("(SAR 3,000.00)", ["SAR"], "auto", Decimal("-3000.00")),
        ("1250.50-", [], "auto", Decimal("-1250.50")),
        ("SAR 1,250.50-", ["SAR"], "auto", Decimal("-1250.50")),
        ("1,250.50- EGP", ["EGP"], "auto", Decimal("-1250.50")),
        ("15%", [], "auto", Decimal("15")),
        ("12.5%", [], "auto", Decimal("12.5")),
        ("1.5e6", [], "auto", Decimal("1500000")),
        ("-2.5E-2", [], "auto", Decimal("-0.025")),
    ]
    rejected = [
        "Pour Mémoire",
        "100m2",
        "Item 10",
        "NaN",
        "Inf",
        "-Infinity",
        "360\n360",
        "--50",
        "++10",
        "SAR 15%",
        "$100%",
        "Rate Only",
        "Included",
        "N/A",
        "TBD",
    ]
    bad_acc = {}
    for raw, toks, mode, want in accepted:
        got = to_decimal(raw, decimal_comma_mode=mode, currency_tokens=toks)
        if got != want:
            bad_acc[raw] = str(got)
        elif toks and to_decimal(raw, decimal_comma_mode=mode) is not None:
            bad_acc[raw] = "undeclared token was stripped"
    bad_rej = {
        k: str(to_decimal(k, decimal_comma_mode="auto", currency_tokens=["SAR", "$"]))
        for k in rejected
        if to_decimal(k, decimal_comma_mode="auto", currency_tokens=["SAR", "$"]) is not None
    }
    runner.record(
        pillar,
        "P2.04",
        f"to_decimal hardening ({len(accepted)} accepted + {len(rejected)} prose/corrupt rejected)",
        not bad_acc and not bad_rej,
        {"accepted_failures": bad_acc, "rejected_failures": bad_rej},
        {"accepted_failures": {}, "rejected_failures": {}},
        (time.perf_counter() - t0) * 1000,
    )

    # P2.05: 50,000-row probe_workbook_structure accuracy
    t0 = time.perf_counter()
    big_probe_xlsx = tmp / "p2_50k_probe.xlsx"
    wb_big = openpyxl.Workbook(write_only=True)
    ws_big = wb_big.create_sheet("Mega_50k")
    ws_big.append(["Code", "Description", "Unit", "Qty", "Rate", "Amount"])
    for i in range(1, 50001):
        ws_big.append([f"M-{i:05d}", f"Concrete element {i}", "m3", i % 50 + 1, None, None])
    wb_big.save(big_probe_xlsx)

    t_probe = time.perf_counter()
    pr = probe_workbook_structure(big_probe_xlsx)
    probe_sec = round(time.perf_counter() - t_probe, 3)
    sh = pr["sheets"][0]
    ok_5 = (
        sh["max_row"] == 50001
        and sh["non_empty_rows_count"] == 50001
        and sh["truncated_scan"] is True
        and sh["scanned_rows_cap"] == 3000
        and sh["bottom_rows"][-1]["row"] == 50001
    )
    runner.benchmarks["excel_50k_probe_sec"] = probe_sec
    runner.record(
        pillar,
        "P2.05",
        "50,000-row probe_workbook_structure exact tail count (50,001) & truncated_scan flag",
        ok_5,
        {"max_row": sh["max_row"], "non_empty": sh["non_empty_rows_count"], "truncated_scan": sh["truncated_scan"], "last_bottom_row": sh["bottom_rows"][-1]["row"], "probe_sec": probe_sec},
        {"max_row": 50001, "non_empty": 50001, "truncated_scan": True, "last_bottom_row": 50001},
        (time.perf_counter() - t0) * 1000,
    )

    # P2.06: 5,000-row Client BOQ Write-Back speed (< 5.0s) & zero-mutation
    t0 = time.perf_counter()
    wb5k_path = tmp / "p2_5k_boq.xlsx"
    wb5k = openpyxl.Workbook(write_only=True)
    ws5k = wb5k.create_sheet("Bill_5K")
    ws5k.append(["Code", "Description", "Unit", "Qty", "Rate", "Amount"])
    for i in range(1, 5001):
        ws5k.append([f"B-{i:04d}", f"Item {i}", "m2", (i % 20) + 1, None, f"=ROUND(D{i + 1}*E{i + 1},2)"])
    wb5k.save(wb5k_path)

    s5k = {
        "sheets": [
            {
                "sheet_name": "Bill_5K",
                "sheet_role": "BOQ_BILL",
                "header_row": 1,
                "data_start_row": 2,
                "columns": {"code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6},
                "discipline": "Civil",
            }
        ]
    }
    rep5k = parse_boq_with_schema(wb5k_path, s5k)
    rates5k = {r.master_boq_id: Decimal("123.45") for r in rep5k.rows if r.row_kind == "MEASURED_ITEM"}

    t_wb = time.perf_counter()
    res5k = writeback_rates_to_client_boq(wb5k_path, tmp / "p2_5k_priced.xlsx", s5k, rates5k)
    wb5k_sec = round(time.perf_counter() - t_wb, 3)
    runner.benchmarks["excel_5k_writeback_sec"] = wb5k_sec
    wb_engine = (res5k.get("formula_verification") or {}).get("engine", "static_xml_scan")
    wb5k_limit = 30.0 if wb_engine == "libreoffice_headless" else 15.0
    ok_6 = (
        res5k["items_written"] == 5000
        and res5k["mutated_non_rate_cells_count"] == 0
        and wb5k_sec < wb5k_limit
    )
    runner.record(
        pillar,
        "P2.06",
        f"5,000-row Client BOQ Write-Back speed (< {wb5k_limit:.0f}s under {wb_engine}) & zero-mutation audit",
        ok_6,
        {"items_written": res5k["items_written"], "mutated": res5k["mutated_non_rate_cells_count"], "writeback_sec": wb5k_sec, "engine": wb_engine},
        {"items_written": 5000, "mutated": 0, "writeback_sec": f"< {wb5k_limit:.1f}"},
        (time.perf_counter() - t0) * 1000,
    )


# ---------------------------------------------------------------------------
# Pillar 3: Commercial Closer Penny-Exact Reconciliation & Edge Cases
# ---------------------------------------------------------------------------

def _src(value, locator="Appendix to Tender"):
    """A document-cited Fact (the closer accepts nothing else)."""
    return {"value": value, "source": {"type": "document", "file": "Tender.pdf", "locator": locator}}


def _closer_facts(duration: int, profile: list[str], *, ohp: str, risk: str, adv: str, ret: str, lag: int,
                  coc: str, prelims: list[dict], items: list[dict]) -> dict:
    terms = {
        "progress_profile_pct": _src(profile, "Programme cash-flow forecast"),
        "cost_payment_lag_months": _src(0, "Engineer: costs paid in the month incurred"),
        "advance_payment_pct": _src(adv, "Clause 14.2"),
        "retention_pct": _src(ret, "Clause 14.3(c)"),
        "payment_lag_months": _src(lag, "Clause 14.7"),
        "annual_cost_of_capital_pct": _src(coc, "Engineer: finance cost"),
        "interest_method": _src("nominal_annual_div_12_simple", "Engineer: finance cost"),
    }
    if prelims:
        terms["preliminaries_outflow_profile"] = _src("uniform_over_duration", "Engineer")
    if Decimal(risk) > 0:
        terms["risk_contingency_in_cost_outflow"] = _src(True, "Engineer")
    if Decimal(adv) > 0:
        terms.update({
            "advance_payment_base": _src("tender_sum_incl_ps", "Clause 14.2"),
            "advance_payment_month": _src(0, "Clause 14.2"),
            "advance_recovery_pct_of_certificate": _src("25", "Clause 14.2"),
            "advance_recovery_starts_after_certified_pct": _src("10", "Clause 14.2"),
        })
    if Decimal(ret) > 0:
        terms.update({
            "retention_limit_pct_of_tender_sum": _src("no_limit", "Clause 14.3(c)"),
            "retention_release_schedule": _src([{"months_after_completion": 0, "pct_of_retention": "50"},
                                                {"months_after_completion": duration, "pct_of_retention": "50"}],
                                               "Clause 14.9"),
        })
    cfg = {
        "duration_months": _src(duration, "Clause 8.2"),
        "ohp_markup_pct": _src(ohp, "Engineer"),
        "risk_contingency_pct": _src(risk, "Engineer"),
        "markup_spread_method": _src("uniform", "Engineer"),
        "cashflow_terms": terms,
        "preliminaries": _src(prelims, "Preliminaries build-up"),
        "dry_cost_items": _src(items, "Master_Dry_Cost_Workbook.xlsx Dry_Cost"),
        "rate_rounding_decimals": _src(2, "Form of Tender"),
        "rate_rounding_mode": _src("ROUND_HALF_UP", "Form of Tender"),
        "amount_rounding_mode": _src("ROUND_HALF_UP", "Bill =ROUND(D*E,2)"),
        "amount_rounding_decimals": _src(2, "Bill =ROUND(D*E,2)"),
        "rounding_drift_policy": _src("absorb_by_rate_adjustment", "Engineer"),
    }
    if Decimal(ohp) > 0:
        cfg["ohp_base"] = _src("cost_incl_financing", "Engineer")
    if Decimal(risk) > 0:
        cfg["risk_base"] = _src("dry_plus_preliminaries", "Engineer")
    return cfg


def run_pillar_3_commercial_closer(runner: GauntletRunner, tmp: Path) -> None:
    pillar = "P3_Commercial_Closer_Penny_Reconciliation"
    closer = "contractor/skills/commercial-closer/scripts/close_tender_and_writeback.py"

    # P3.01: 1,200 fractional-qty items penny reconciliation -> 0.00 drift
    t0 = time.perf_counter()
    qtys = ["0.333", "7.777", "13.131", "19.995"]
    items = [
        {
            "master_boq_id": f"BOQ-F-R{i:04d}",
            "item_code": f"F.{i:04d}",
            "description": f"Fractional item {i}",
            "discipline": "Civil" if i % 2 == 0 else "MEP",
            "unit": "m2",
            "quantity": qtys[i % len(qtys)],
            "dry_unit_rate": f"{45 + (i % 17) * 3.17:.2f}",
            "row_kind": "MEASURED_ITEM",
        }
        for i in range(1, 1201)
    ]
    cfg = _closer_facts(
        12, ["4", "6", "8", "9", "10", "11", "11", "10", "9", "8", "8", "6"], ohp="11.25", risk="3.5", adv="10",
        ret="5", lag=2, coc="9.5",
        prelims=[{"code": "P-01", "description": "Site Staff", "unit": "mth", "quantity": "12", "unit_rate": "8500"}],
        items=items,
    )
    p1 = _cli(closer, ["--config-json", str(_write_json(tmp / "p3_1200.json", cfg)), "--out-settlement", str(tmp / "p3_1200.xlsx")])
    r1 = json.loads(p1.stdout) if p1.returncode == 0 else {}
    ok_1 = (
        p1.returncode == 0
        and Decimal(r1["rounding_variance"]) == Decimal("0.00")
        and r1["rounded_measured_selling_sum"] == r1["target_measured_selling_sum"]
        and r1["settlement_formula_verification"]["status"] == RECALC_STATUS
    )
    runner.record(
        pillar,
        "P3.01",
        "1,200 fractional-qty items penny reconciliation achieves exact 0.00 drift",
        ok_1,
        {"rc": p1.returncode, "variance": r1.get("rounding_variance"), "target": r1.get("target_measured_selling_sum"), "rounded": r1.get("rounded_measured_selling_sum")},
        {"rc": 0, "variance": "0.00"},
        (time.perf_counter() - t0) * 1000,
    )

    # P3.02: Zero-markup + payment_lag_months > duration_months edge case
    t0 = time.perf_counter()
    lag_items = [
        {"master_boq_id": "L1", "item_code": "01", "description": "Concrete", "discipline": "Civil", "unit": "m3", "quantity": "10", "dry_unit_rate": "250.00", "row_kind": "MEASURED_ITEM"},
        {"master_boq_id": "L2", "item_code": "02", "description": "Rebar", "discipline": "Civil", "unit": "t", "quantity": "7", "dry_unit_rate": "3100.00", "row_kind": "MEASURED_ITEM"},
        {"master_boq_id": "L3", "item_code": "03", "description": "Mobilization", "discipline": "Civil", "unit": "LS", "quantity": "1", "dry_unit_rate": "1500.00", "row_kind": "MEASURED_ITEM"},
    ]
    cfg_lag = _closer_facts(3, ["30", "40", "30"], ohp="0", risk="0", adv="0", ret="10", lag=6, coc="12",
                            prelims=[], items=lag_items)
    p2 = _cli(closer, ["--config-json", str(_write_json(tmp / "p3_lag.json", cfg_lag)), "--out-settlement", str(tmp / "p3_lag.xlsx")])
    r2 = json.loads(p2.stdout) if p2.returncode == 0 else {}
    ok_2 = (
        p2.returncode == 0
        and Decimal(r2["rounding_variance"]) == Decimal("0.00")
        and Decimal(r2["net_financing_cost"]) > Decimal("0.00")
        and r2["settlement_formula_verification"]["status"] == RECALC_STATUS
    )
    runner.record(
        pillar,
        "P3.02",
        "Zero-markup payment_lag_months (6) > duration_months (3) edge case",
        ok_2,
        {"rc": p2.returncode, "variance": r2.get("rounding_variance"), "financing": r2.get("net_financing_cost")},
        {"rc": 0, "variance": "0.00", "financing": "> 0.00"},
        (time.perf_counter() - t0) * 1000,
    )

    # P3.03: End-to-end Commercial Closer + Client BOQ Write-Back exact parity
    t0 = time.perf_counter()
    cboq = tmp / "p3_client_boq.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bill_01"
    ws.append(["Code", "Description", "Unit", "Qty", "Rate", "Amount"])
    ws.append(["01", "Concrete slab", "m3", 10, None, "=ROUND(D2*E2,2)"])
    ws.append(["02", "Steel frame", "t", 7, None, "=ROUND(D3*E3,2)"])
    ws.append(["03", "Site setup", "LS", 1, None, "=ROUND(D4*E4,2)"])
    wb.save(cboq)
    wb.close()

    sc = {
        "sheets": [
            {
                "sheet_name": "Bill_01",
                "sheet_role": "BOQ_BILL",
                "header_row": 1,
                "data_start_row": 2,
                "columns": {"code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6},
                "discipline": "Civil",
            }
        ]
    }
    rep_c = parse_boq_with_schema(cboq, sc)
    mids = [r.master_boq_id for r in rep_c.rows if r.row_kind == "MEASURED_ITEM"]
    cfg_wb = _closer_facts(3, ["30", "40", "30"], ohp="8.75", risk="2.5", adv="0", ret="10", lag=6, coc="12",
                           prelims=[], items=[
        {"master_boq_id": mids[0], "item_code": "01", "description": "Concrete slab", "discipline": "Civil", "unit": "m3", "quantity": "10", "dry_unit_rate": "312.33", "row_kind": "MEASURED_ITEM"},
        {"master_boq_id": mids[1], "item_code": "02", "description": "Steel frame", "discipline": "Civil", "unit": "t", "quantity": "7", "dry_unit_rate": "2841.17", "row_kind": "MEASURED_ITEM"},
        {"master_boq_id": mids[2], "item_code": "03", "description": "Site setup", "discipline": "Civil", "unit": "LS", "quantity": "1", "dry_unit_rate": "4500.00", "row_kind": "MEASURED_ITEM"},
    ])
    p3 = _cli(
        closer,
        [
            "--config-json", str(_write_json(tmp / "p3_wb.json", cfg_wb)),
            "--out-settlement", str(tmp / "p3_wb_settle.xlsx"),
            "--client-boq", str(cboq),
            "--schema-json", str(_write_json(tmp / "p3_sc.json", sc)),
            "--out-priced-boq", str(tmp / "p3_priced.xlsx"),
        ],
    )
    r3 = json.loads(p3.stdout) if p3.returncode == 0 else {}
    wb_rep = r3.get("client_boq_writeback") or {}
    ok_3 = (
        p3.returncode == 0
        and Decimal(r3["rounding_variance"]) == Decimal("0.00")
        and wb_rep.get("computed_measured_selling_total") == r3.get("rounded_measured_selling_sum")
        and wb_rep.get("mutated_non_rate_cells_count") == 0
    )
    runner.record(
        pillar,
        "P3.03",
        "Commercial Closer + Client BOQ Write-Back exact cent-for-cent parity & 0 mutations",
        ok_3,
        {"rc": p3.returncode, "settlement_sum": r3.get("rounded_measured_selling_sum"), "writeback_sum": wb_rep.get("computed_measured_selling_total"), "mutated": wb_rep.get("mutated_non_rate_cells_count")},
        {"rc": 0, "parity": True, "mutated": 0},
        (time.perf_counter() - t0) * 1000,
    )


# ---------------------------------------------------------------------------
# Pillar 4: Bid Leveler Strict Zero-Assumption Gates
# ---------------------------------------------------------------------------

def _lv_facts(bidder: dict) -> dict:
    """Wrap a bidder's commercial basis as Facts cited from its own quotation (values kept as given, even invalid)."""
    out = {"name": bidder["name"], "quoted_items": bidder["quoted_items"],
           "confirmed_exclusions_loading": _src("0", "Engineer: no excluded scope"),
           "confirmed_financing_loading": _src("0", "Engineer: terms as tender"),
           "quote_units_match_boq": _src(True, f"{bidder['name']} quote, unit column")}
    for k in ("currency", "fx_to_base", "prices_include_vat", "vat_rate_pct"):
        if k in bidder:
            out[k] = _src(bidder[k], f"{bidder['name']} quote, cover page")
    return out


def _lv_cfg(pkg: str, items: list, bidders: list, strategy: str = "MAX_PEER", **extra) -> dict:
    return {"package_code": pkg, "base_currency": _src("SAR", "Form of Tender"),
            "plug_rate_strategy": _src(strategy, "Engineer"), "boq_items": items,
            "bidders": [_lv_facts(b) for b in bidders], **extra}


def _ask(proc: subprocess.CompletedProcess) -> str | None:
    try:
        return json.loads(proc.stdout)["ask_now"]["field"] if proc.returncode == 3 else None
    except (ValueError, KeyError, TypeError):
        return None


def run_pillar_4_bid_leveler(runner: GauntletRunner, tmp: Path) -> None:
    pillar = "P4_Bid_Leveler_Zero_Assumption_Gates"
    leveler = "contractor/skills/bid-leveler/scripts/audit_and_level_bids.py"
    items = [
        {"master_boq_id": "X1", "item_code": "01", "description": "Chiller", "unit": "Nr", "quantity": "10"},
        {"master_boq_id": "X2", "item_code": "02", "description": "Included controls", "unit": "LS", "quantity": "1"},
    ]

    # P4.01: Missing FX on non-base currency + null/zero/negative FX -> exit 3
    t0 = time.perf_counter()
    fx_cases = [
        ("missing_non_base", {"name": "EU", "currency": "EUR", "prices_include_vat": False, "quoted_items": [{"master_boq_id": "X1", "raw_rate": "100"}, {"master_boq_id": "X2", "raw_rate": "50"}]}),
        ("explicit_null", {"name": "NL", "currency": "USD", "fx_to_base": None, "prices_include_vat": False, "quoted_items": [{"master_boq_id": "X1", "raw_rate": "100"}, {"master_boq_id": "X2", "raw_rate": "50"}]}),
        ("zero_fx", {"name": "ZR", "currency": "USD", "fx_to_base": "0", "prices_include_vat": False, "quoted_items": [{"master_boq_id": "X1", "raw_rate": "100"}, {"master_boq_id": "X2", "raw_rate": "50"}]}),
        ("neg_fx", {"name": "NG", "currency": "USD", "fx_to_base": "-3.75", "prices_include_vat": False, "quoted_items": [{"master_boq_id": "X1", "raw_rate": "100"}, {"master_boq_id": "X2", "raw_rate": "50"}]}),
    ]
    rcs = {}
    for tag, bidder in fx_cases:
        cfg = _lv_cfg("WP-FX", items, [bidder])
        p = _cli(leveler, ["--input-json", str(_write_json(tmp / f"p4_fx_{tag}.json", cfg)), "--out", str(tmp / f"p4_fx_{tag}.xlsx")])
        rcs[tag] = _ask(p)
    runner.record(
        pillar,
        "P4.01",
        "Bid Leveler rejects missing/null/zero/negative FX on non-base currency (exit 3, one question naming that FX)",
        all(f is not None and f.endswith("].fx_to_base") for f in rcs.values()),
        rcs,
        {k: "bidders[<name>].fx_to_base" for k in rcs},
        (time.perf_counter() - t0) * 1000,
    )

    # P4.02: Missing/null/invalid vat_rate_pct when prices_include_vat=True -> exit 3
    t0 = time.perf_counter()
    vat_cases = [
        ("missing_vat", {"name": "V1", "currency": "SAR", "fx_to_base": "1", "prices_include_vat": True, "quoted_items": [{"master_boq_id": "X1", "raw_rate": "115"}, {"master_boq_id": "X2", "raw_rate": "115"}]}),
        ("null_vat", {"name": "V2", "currency": "SAR", "fx_to_base": "1", "prices_include_vat": True, "vat_rate_pct": None, "quoted_items": [{"master_boq_id": "X1", "raw_rate": "115"}, {"master_boq_id": "X2", "raw_rate": "115"}]}),
        ("neg_vat", {"name": "V3", "currency": "SAR", "fx_to_base": "1", "prices_include_vat": True, "vat_rate_pct": "-5", "quoted_items": [{"master_boq_id": "X1", "raw_rate": "115"}, {"master_boq_id": "X2", "raw_rate": "115"}]}),
        ("over_vat", {"name": "V4", "currency": "SAR", "fx_to_base": "1", "prices_include_vat": True, "vat_rate_pct": "120", "quoted_items": [{"master_boq_id": "X1", "raw_rate": "115"}, {"master_boq_id": "X2", "raw_rate": "115"}]}),
    ]
    vrcs = {}
    for tag, bidder in vat_cases:
        cfg = _lv_cfg("WP-VAT", items, [bidder])
        p = _cli(leveler, ["--input-json", str(_write_json(tmp / f"p4_{tag}.json", cfg)), "--out", str(tmp / f"p4_{tag}.xlsx")])
        vrcs[tag] = _ask(p)
    runner.record(
        pillar,
        "P4.02",
        "Bid Leveler rejects missing/null/invalid vat_rate_pct when prices_include_vat=True (exit 3, one question)",
        all(f is not None and f.endswith("].vat_rate_pct") for f in vrcs.values()),
        vrcs,
        {k: "bidders[<name>].vat_rate_pct" for k in vrcs},
        (time.perf_counter() - t0) * 1000,
    )

    # P4.03: Confirmed 0 / "0" rate accepted without plugging
    t0 = time.perf_counter()
    cfg_zero = _lv_cfg("WP-ZERO", items, [
        {"name": "ZeroValid", "currency": "SAR", "prices_include_vat": False, "quoted_items": [{"master_boq_id": "X1", "raw_rate": "500"}, {"master_boq_id": "X2", "raw_rate": 0}]},
        {"name": "PeerHigh", "currency": "SAR", "prices_include_vat": False, "quoted_items": [{"master_boq_id": "X1", "raw_rate": "550"}, {"master_boq_id": "X2", "raw_rate": "2000"}]},
    ])
    pz = _cli(leveler, ["--input-json", str(_write_json(tmp / "p4_zero.json", cfg_zero)), "--out", str(tmp / "p4_zero.xlsx")])
    rz = json.loads(pz.stdout) if pz.returncode == 0 else {}
    zv = next((b for b in rz.get("leveled_ranking", []) if b["bidder"] == "ZeroValid"), {})
    ok_3 = pz.returncode == 0 and rz.get("plugged_items_log") == [] and Decimal(zv.get("base_with_plugs", "-1")) == Decimal("5000")
    runner.record(
        pillar,
        "P4.03",
        "Bid Leveler accepts confirmed 0 rate without plugging (eliminating Decimal('0') falsy trap)",
        ok_3,
        {"rc": pz.returncode, "plugged": rz.get("plugged_items_log"), "base_with_plugs": zv.get("base_with_plugs")},
        {"rc": 0, "plugged": [], "base_with_plugs": "5000.00"},
        (time.perf_counter() - t0) * 1000,
    )

    # P4.04: Invalid / negative / null custom_plug_rates -> exit 3
    t0 = time.perf_counter()
    prcs = {}
    for tag, bad_val in [("negative", "-10"), ("null", None), ("text", "TBA"), ("bare", "25")]:
        plug = bad_val if tag == "bare" else _src(bad_val, "Engineer plug rate")
        cfg = _lv_cfg("WP-CP", items, [{"name": "A", "currency": "SAR", "prices_include_vat": False, "quoted_items": [{"master_boq_id": "X1", "raw_rate": "100"}]}],
                      "CUSTOM", custom_plug_rates={"X2": plug})
        p = _cli(leveler, ["--input-json", str(_write_json(tmp / f"p4_cp_{tag}.json", cfg)), "--out", str(tmp / f"p4_cp_{tag}.xlsx")])
        prcs[tag] = _ask(p)
    runner.record(
        pillar,
        "P4.04",
        "Bid Leveler rejects negative/null/non-numeric/unsourced custom_plug_rates (exit 3, one question)",
        all(f == "custom_plug_rates.X2" for f in prcs.values()),
        prcs,
        {k: "custom_plug_rates.X2" for k in prcs},
        (time.perf_counter() - t0) * 1000,
    )


# ---------------------------------------------------------------------------
# Pillar 5: BOQ Packager Atomic Rollback
# ---------------------------------------------------------------------------

def run_pillar_5_boq_packager(runner: GauntletRunner, tmp: Path) -> None:
    pillar = "P5_BOQ_Packager_Atomic_Rollback"
    packager = "contractor/skills/boq-packager/scripts/generate_rfq_packages.py"

    boq_path = tmp / "p5_boq.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bill_01"
    ws.append(["Code", "Description", "Unit", "Qty", "Rate", "Amount"])
    ws.append(["01", "Excavation", "m3", 100, None, None])
    ws.append(["02", "Concrete", "m3", 50, None, None])
    wb.save(boq_path)
    wb.close()

    sc = {
        "sheets": [
            {
                "sheet_name": "Bill_01",
                "sheet_role": "BOQ_BILL",
                "header_row": 1,
                "data_start_row": 2,
                "columns": {"code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6},
                "discipline": "Civil",
            }
        ]
    }
    rep = parse_boq_with_schema(boq_path, sc)
    id1, id2 = [r.master_boq_id for r in rep.rows if r.row_kind == "MEASURED_ITEM"]
    sc_path = _write_json(tmp / "p5_sc.json", sc)
    att = {"value": {"Temporary power": "By Main Contractor"}, "source": {"type": "engineer", "question": "Who provides each site attendance?", "answer": "as listed", "confirmed_at": "2026-12-06T10:00:00Z"}}

    specs = [
        ("P5.01", "Package 2 unknown master_boq_id atomic rollback (0 files leaked)", 3, [
            {"package_code": "WP-01", "package_name": "Earth", "procurement_mode": "SUBCONTRACT_SUPPLY_APPLY", "master_boq_ids": [id1]},
            {"package_code": "WP-02", "package_name": "Conc", "procurement_mode": "SUBCONTRACT_SUPPLY_APPLY", "master_boq_ids": [id2, "BOQ-GHOST-R9999"]},
        ]),
        ("P5.02", "Package 2 duplicate master_boq_id atomic rollback (0 files leaked)", 3, [
            {"package_code": "WP-01", "package_name": "Earth", "procurement_mode": "SUBCONTRACT_SUPPLY_APPLY", "master_boq_ids": [id1]},
            {"package_code": "WP-02", "package_name": "Conc", "procurement_mode": "SUBCONTRACT_SUPPLY_APPLY", "master_boq_ids": [id1, id2]},
        ]),
        ("P5.03", "Incomplete coverage conservation failure: exit 3 Make-vs-Buy question, atomic rollback (0 files leaked)", 3, [
            {"package_code": "WP-01", "package_name": "Earth", "procurement_mode": "SUBCONTRACT_SUPPLY_APPLY", "master_boq_ids": [id1]},
        ]),
    ]
    for cid, title, exp_rc, pkgs in specs:
        t0 = time.perf_counter()
        out_dir = tmp / f"p5_out_{cid}"
        plan = {"attendance_matrix": att, "packages": pkgs}
        p = _cli(packager, ["--boq", str(boq_path), "--schema-json", str(sc_path), "--plan-json", str(_write_json(tmp / f"{cid}.json", plan)), "--out-dir", str(out_dir)])
        leaked = list(out_dir.rglob("*")) if out_dir.exists() else []
        runner.record(
            pillar,
            cid,
            title,
            p.returncode == exp_rc and len(leaked) == 0,
            {"rc": p.returncode, "files_in_out_dir": len(leaked)},
            {"rc": exp_rc, "files_in_out_dir": 0},
            (time.perf_counter() - t0) * 1000,
        )


# ---------------------------------------------------------------------------
# Pillar 6: PQS Auditor & Tender Evaluation
# ---------------------------------------------------------------------------

def run_pillar_6_pqs_and_ter(runner: GauntletRunner, tmp: Path) -> None:
    pillar = "P6_PQS_Auditor_and_Tender_Evaluation"
    pqs = "consultant/skills/pte-and-boq-auditor/scripts/audit_unpriced_boq_and_pte.py"
    ter = "consultant/skills/tender-evaluation-report/scripts/evaluate_contractor_tenders.py"

    # P6.01: veryHidden sheet + hardcoded leaked PTE amount_col cleared, formulas & PS preserved
    t0 = time.perf_counter()
    boq = tmp / "p6_leaky.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bill_1"
    ws.append(["Code", "Description", "Unit", "Qty", "Rate", "Amount"])
    ws.append(["01", "Concrete C40", "m3", 100, 350, 35000])
    ws.append(["02", "Rebar", "t", 10, None, 42000])
    ws.append(["03", "Formwork", "m2", 200, None, "=ROUND(D4*E4,2)"])
    ws.append(["04", "Provisional Sum for utilities", "PS", 1, None, 50000])
    ws_h = wb.create_sheet("VeryHidden_PTE_Cost")
    ws_h.append(["Secret", 999999])
    ws_h.sheet_state = "veryHidden"
    wb.save(boq)
    wb.close()

    sc = {
        "sheets": [
            {
                "sheet_name": "Bill_1",
                "sheet_role": "BOQ_BILL",
                "header_row": 1,
                "data_start_row": 2,
                "columns": {"code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6},
                "discipline": "Civil",
                "row_semantics": {"provisional_phrases": ["provisional sum"]},
            }
        ]
    }
    clean_out = tmp / "p6_sanitized.xlsx"
    sc_path = str(_write_json(tmp / "p6_sc.json", sc))
    # EITL: removing a hidden sheet is the Engineer's decision. Without it the auditor must stop (exit 3) and write nothing.
    p_ask = _cli(pqs, ["--boq", str(boq), "--schema-json", sc_path, "--export-clean-unpriced", str(clean_out)])
    asked = p_ask.returncode == 3 and json.loads(p_ask.stdout).get("ask_now", {}).get("field") == "hidden_sheet_decisions" and not clean_out.exists()
    eng = {"type": "engineer", "question": "Remove hidden sheet VeryHidden_PTE_Cost before issue?", "answer": "remove",
           "confirmed_at": "2026-12-06T10:00:00Z"}
    facts = _write_json(tmp / "p6_facts.json", {"hidden_sheet_decisions": {"value": {"VeryHidden_PTE_Cost": "remove"}, "source": eng},
                                                 "clear_bound_rate_and_amount_values": {"value": True, "source": eng}})
    p = _cli(pqs, ["--boq", str(boq), "--schema-json", sc_path, "--export-clean-unpriced", str(clean_out), "--facts-json", str(facts)])
    r = json.loads(p.stdout) if p.returncode == 0 else {}
    wb_c = openpyxl.load_workbook(clean_out, data_only=False)
    wsc = wb_c["Bill_1"]
    ok_1 = (
        asked
        and p.returncode == 0
        and r.get("publication_ready_as_is") is False
        and r.get("removed_hidden_sheets_count") == 1
        and r.get("leaked_pte_amounts_detected") == 2
        and wb_c.sheetnames == ["Bill_1"]
        and wsc["E2"].value is None
        and wsc["F2"].value is None
        and wsc["F3"].value is None
        and wsc["F4"].value == "=ROUND(D4*E4,2)"
        and wsc["F5"].value == 50000
    )
    wb_c.close()
    runner.record(
        pillar,
        "P6.01",
        "PQS Auditor asks before removing a veryHidden sheet, then strips it + hardcoded leaked PTE amounts while preserving formulas & PS",
        ok_1,
        {"sheets_after": wb_c.sheetnames, "leaked_amounts": r.get("leaked_pte_amounts_detected"), "F3": wsc["F3"].value, "F4": wsc["F4"].value, "F5": wsc["F5"].value},
        {"sheets_after": ["Bill_1"], "leaked_amounts": 2, "F3": None, "F4": "=ROUND(D4*E4,2)", "F5": 50000},
        (time.perf_counter() - t0) * 1000,
    )

    # P6.02: Tender Evaluation rejects 110%, 100%, negative discount_pct -> exit 3
    t0 = time.perf_counter()
    # Every commercial parameter is a sourced Fact (strict EITL rule): no built-in rounding, thresholds or reference.
    doc = {"type": "document", "file": "Tender_Docs.pdf", "locator": "Form of Tender"}
    na = {"value": "not_applied", "source": {"type": "engineer", "question": "Apply an unbalanced-rate / front-loading test?",
                                             "answer": "Not for this package", "confirmed_at": "2026-12-06T10:00:00Z"}}
    # Rule-type facts cite the clause that states the rule in words (a rule read off printed figures is refused).
    rule = {"type": "document", "file": "Tender_Docs.pdf", "locator": "Instructions to Tenderers, Clause 31.3"}
    base_ter = {
        "rounding": {"minor_unit_decimals": {"value": 2, "source": doc}, "mode": {"value": "half_up", "source": rule}},
        "extension_rounding": {"value": "line", "source": rule},
        "provisional_sum_total": {"value": "1000", "source": doc},
        "unbalanced_reference": {"value": "pte", "source": rule},
        "unbalanced_rate_ratio_limit": na,
        "unbalanced_low_ratio_limit": na,
        "frontload_share_delta_limit_pct": na,
        "abnormally_low_pct_of_pte": na,
        "pte_items": [
            {"master_boq_id": "I1", "pricing_basis": "measured", "quantity": "100", "pte_unit_rate": "50", "source": doc},
            {"master_boq_id": "I2", "pricing_basis": "measured", "quantity": "10", "pte_unit_rate": "1000", "source": doc},
        ],
        "contractors": [
            {"name": "Complete_A", "discount_pct": "5", "discount_applies_to_provisional_sum": False,
             "submitted_rates": {"I1": "52", "I2": "990"}, "source": doc},
            {"name": "Incomplete_Cheap", "discount_pct": "0", "submitted_rates": {"I1": "30"}, "source": doc},
        ],
    }
    drcs = {}
    for bad in ("110", "100", "-5", "abc"):
        c = {**base_ter, "contractors": [{**base_ter["contractors"][0], "discount_pct": bad}]}
        pr_d = _cli(ter, ["--config-json", str(_write_json(tmp / f"p6_d_{bad}.json", c)), "--out", str(tmp / f"p6_d_{bad}.xlsx")])
        drcs[bad] = pr_d.returncode
    runner.record(
        pillar,
        "P6.02",
        "Tender Evaluation rejects 110%, 100%, negative, and non-numeric discount_pct (exit 3)",
        all(rc == 3 for rc in drcs.values()),
        drcs,
        {k: 3 for k in drcs},
        (time.perf_counter() - t0) * 1000,
    )

    # P6.03: Incomplete cheaper bid cannot win AND gets "UNRANKED" in Excel rank column
    t0 = time.perf_counter()
    ter_xlsx = tmp / "p6_ter.xlsx"
    pt = _cli(ter, ["--config-json", str(_write_json(tmp / "p6_ter.json", base_ter)), "--out", str(ter_xlsx)])
    rt = json.loads(pt.stdout) if pt.returncode == 0 else {}
    wb_t = openpyxl.load_workbook(ter_xlsx, data_only=False)
    ws_t = wb_t["PQS_Tender_Evaluation"]
    ranks = {ws_t.cell(r, 2).value: ws_t.cell(r, 1).value for r in range(2, ws_t.max_row + 1) if ws_t.cell(r, 2).value}
    wb_t.close()
    ok_3 = (
        pt.returncode == 0
        and rt.get("lowest_corrected_bidder") == "Complete_A"
        and rt.get("incomplete_bidders_not_rankable") == ["Incomplete_Cheap"]
        and ranks.get("Complete_A") == 1
        and ranks.get("Incomplete_Cheap") == "UNRANKED"
    )
    runner.record(
        pillar,
        "P6.03",
        "Incomplete cheaper bid cannot win & receives 'UNRANKED' in Excel rank column",
        ok_3,
        {"winner": rt.get("lowest_corrected_bidder"), "excel_ranks": ranks},
        {"winner": "Complete_A", "excel_ranks": {"Complete_A": 1, "Incomplete_Cheap": "UNRANKED"}},
        (time.perf_counter() - t0) * 1000,
    )


# ---------------------------------------------------------------------------
# Pillar 7: CAD DXF $INSUNITS & Bulge Arcs + Multi-line IFC STEP-21
# ---------------------------------------------------------------------------

def run_pillar_7_cad_bim(runner: GauntletRunner, tmp: Path) -> None:
    pillar = "P7_CAD_DXF_and_BIM_IFC"

    # P7.01: DXF $INSUNITS=4 (mm -> m) linear & area normalization
    t0 = time.perf_counter()
    mm_dxf = tmp / "p7_mm.dxf"
    doc = ezdxf.new("R2010")
    doc.header["$INSUNITS"] = 4
    msp = doc.modelspace()
    msp.add_line((0, 0), (12500, 0), dxfattribs={"layer": "A-WALL"})  # 12.5m
    msp.add_lwpolyline([(0, 0), (5000, 0), (5000, 4000), (0, 4000)], close=True, dxfattribs={"layer": "A-ROOM"})  # 20.0 m2
    doc.saveas(mm_dxf)

    pr = probe_dxf_structure(mm_dxf)
    nodes, _ = parse_dxf_drawing(mm_dxf, discipline="Architectural", drawing_code="A-101")
    lq = nodes[0].metadata["layer_qto_summary"]
    ok_1 = (
        pr["insunits_code"] == 4
        and pr["insunits_name"] == "Millimeters"
        and abs(pr["unit_scale_to_meters"] - 0.001) < 1e-9
        and Decimal(lq["A-WALL"]["open_linear_length"]) == Decimal("12.5000")
        and Decimal(lq["A-ROOM"]["closed_area"]) == Decimal("20.0000")
        and Decimal(lq["A-ROOM"]["raw_closed_area"]) == Decimal("20000000.0000")
    )
    runner.record(
        pillar,
        "P7.01",
        "DXF $INSUNITS=4 (mm->m) scales linear & area to meters/m2 while preserving raw metrics",
        ok_1,
        {"insunits": pr["insunits_name"], "wall_m": lq["A-WALL"]["open_linear_length"], "room_m2": lq["A-ROOM"]["closed_area"]},
        {"insunits": "Millimeters", "wall_m": "12.5000", "room_m2": "20.0000"},
        (time.perf_counter() - t0) * 1000,
    )

    # P7.02: LWPOLYLINE bulge arc semicircle (diameter 200 -> 314.16 arc length, 15707.9633 curved area)
    t0 = time.perf_counter()
    b_dxf = tmp / "p7_bulge.dxf"
    doc_b = ezdxf.new("R2010")
    doc_b.header["$INSUNITS"] = 0
    msp_b = doc_b.modelspace()
    msp_b.add_lwpolyline([(0, 0, 0, 0, 1.0), (200, 0, 0, 0, 0.0)], close=False, dxfattribs={"layer": "ARC-OPEN"})
    msp_b.add_lwpolyline([(0, 0, 0, 0, 1.0), (200, 0, 0, 0, 0.0)], close=True, dxfattribs={"layer": "SEMI-CLOSED"})
    doc_b.saveas(b_dxf)

    nodes_b, _ = parse_dxf_drawing(b_dxf, discipline="Civil", drawing_code="C-201")
    lqb = nodes_b[0].metadata["layer_qto_summary"]
    # $INSUNITS=0 is unitless: metric values stay null (no metre assumption); geometry is checked in drawing units.
    open_len = Decimal(lqb["ARC-OPEN"]["raw_open_linear_length"])
    semi_area = Decimal(lqb["SEMI-CLOSED"]["raw_closed_area"])
    semi_perim = Decimal(lqb["SEMI-CLOSED"]["raw_closed_perimeter"])
    ok_2 = (
        lqb["ARC-OPEN"]["open_linear_length"] is None
        and abs(open_len - Decimal("314.1593")) <= Decimal("0.01")
        and abs(semi_area - Decimal("15707.9633")) <= Decimal("0.05")
        and abs(semi_perim - Decimal("514.1593")) <= Decimal("0.01")
    )
    runner.record(
        pillar,
        "P7.02",
        "DXF LWPOLYLINE bulge arc semicircle exact length (314.16) & curved area (15707.9633)",
        ok_2,
        {"open_len": str(open_len), "semi_area": str(semi_area), "semi_perim": str(semi_perim)},
        {"open_len": "314.1593", "semi_area": "15707.9633", "semi_perim": "514.1593"},
        (time.perf_counter() - t0) * 1000,
    )

    # P7.03: Multi-line IFC STEP-21 streaming with comments, escaped quotes & embedded semicolons
    t0 = time.perf_counter()
    ifc_path = tmp / "p7_multiline.ifc"
    ifc_path.write_text(
        "\n".join(
            [
                "ISO-10303-21;",
                "HEADER;",
                "FILE_SCHEMA(('IFC4'));",
                "ENDSEC;",
                "DATA;",
                "/* comment with ; inside */",
                "#100 = IFCWALL(",
                "  '1A2B3C4D5E6F7G8H9I0J1K',",
                "  $,",
                "  'Shear Wall; Core ''A'' North',",
                "  'RC 300mm /* not a comment in string */',",
                "  $,$,$,$",
                ");",
                "#200 = IFCBEAM(",
                "  '2B3C4D5E6F7G8H9I0J1K2L',",
                "  $,",
                "  'Transfer Beam; Span 14m',",
                "  'Post-Tensioned',",
                "  $,$,$,$",
                ");",
                "#300 = IFCCOLUMN(",
                "  '3C4D5E6F7G8H9I0J1K2L3M',",
                "  $,",
                "  'Mega Column C-01',",
                "  'C60 Concrete',",
                "  $,$,$,$",
                ");",
                "ENDSEC;",
                "END-ISO-10303-21;",
            ]
        ),
        encoding="utf-8",
    )
    pr_ifc = probe_ifc_structure(ifc_path)
    streamed = list(stream_parse_ifc(ifc_path, discipline="Structural"))
    titles = [n.title for n in streamed]
    ok_3 = (
        pr_ifc["entity_class_counts"].get("IFCWALL") == 1
        and pr_ifc["entity_class_counts"].get("IFCBEAM") == 1
        and pr_ifc["entity_class_counts"].get("IFCCOLUMN") == 1
        and len(streamed) == 3
        and any("Shear Wall; Core 'A' North" in t for t in titles)
        and any("Transfer Beam; Span 14m" in t for t in titles)
    )
    runner.record(
        pillar,
        "P7.03",
        "Multi-line IFC STEP-21 streaming preserves embedded semicolons, escaped quotes & comments",
        ok_3,
        {"counts": pr_ifc["entity_class_counts"], "streamed_count": len(streamed)},
        {"counts": {"IFCWALL": 1, "IFCBEAM": 1, "IFCCOLUMN": 1}, "streamed_count": 3},
        (time.perf_counter() - t0) * 1000,
    )


# ---------------------------------------------------------------------------
# Pillar 8: Schedule DCMA-14 Torture & Legacy XER Encoding Auto-Decode
# ---------------------------------------------------------------------------

def run_pillar_8_schedule_dcma14(runner: GauntletRunner, tmp: Path) -> None:
    pillar = "P8_Schedule_DCMA14_and_Encodings"

    def _xer_text(name1: str, name2: str) -> str:
        return "\n".join(
            [
                "ERMHDR\t20.12\t2026-12-01\tProject\tadmin\tCharterQS\tdb\tPM\tSAR",
                "%T\tCALENDAR",
                "%F\tclndr_id\tclndr_name\tday_hr_cnt",
                "%R\t1\tStd\t8",
                "%T\tTASK",
                "%F\ttask_id\twbs_id\tclndr_id\ttask_code\ttask_name\ttask_type\ttarget_drtn_hr_cnt\tremain_drtn_hr_cnt\ttotal_float_hr_cnt\tcstr_type\tearly_start_date\tearly_end_date",
                f"%R\t10\t1\t1\tA10\t{name1}\tTT_Task\t80\t80\t0\t\t2026-01-01\t2026-01-12",
                f"%R\t20\t1\t1\tA20\t{name2}\tTT_Task\t80\t80\t0\t\t2026-01-13\t2026-01-24",
                "%T\tTASKPRED",
                "%F\ttask_pred_id\ttask_id\tpred_task_id\tpred_type\tlag_hr_cnt",
                "%R\t1\t20\t10\tPR_FS\t0",
                "%E",
            ]
        )

    # P8.01: Arabic cp1256 & Western cp1252 XER auto-decode without mojibake
    t0 = time.perf_counter()
    ar_xer = tmp / "p8_ar_cp1256.xer"
    ar_xer.write_bytes(_xer_text("أعمال الحفر والردم للأساسات", "توريد وتركيب شبكات التكييف المركزي").encode("cp1256"))
    res_ar = parse_xer_file(ar_xer)
    ar_names = [a["activity_name"] for a in res_ar["activities"]]

    w_xer = tmp / "p8_west_cp1252.xer"
    w_xer.write_bytes(_xer_text("Béton armé Ø16mm – Façade", "Maçonnerie extérieure étage").encode("cp1252"))
    res_w = parse_xer_file(w_xer)
    w_names = [a["activity_name"] for a in res_w["activities"]]

    ok_1 = (
        "أعمال الحفر والردم للأساسات" in ar_names
        and "توريد وتركيب شبكات التكييف المركزي" in ar_names
        and "Béton armé Ø16mm – Façade" in w_names
        and "Maçonnerie extérieure étage" in w_names
    )
    runner.record(
        pillar,
        "P8.01",
        "Auto-decode Arabic cp1256 XER (zero mojibake) & Western cp1252 XER intact",
        ok_1,
        {"ar_names": ar_names, "west_names": w_names},
        {"ar_intact": True, "west_intact": True},
        (time.perf_counter() - t0) * 1000,
    )

    # Integrity failures (empty file, loops, dangling links) make the assessment NOT_ASSESSABLE before any
    # threshold is asked: no standard can pass a schedule whose logic cannot be trusted, so the config is empty.
    def _overall(parsed: dict) -> str:
        return assess_schedule_quality(parsed, {})["overall"]

    # P8.02: Empty MSP XML -> empty_schedule=True, NOT_ASSESSABLE
    t0 = time.perf_counter()
    empty_xml = tmp / "p8_empty.xml"
    empty_xml.write_text('<?xml version="1.0" encoding="UTF-8"?><Project xmlns="http://schemas.microsoft.com/project"><Name>Empty</Name><Tasks></Tasks></Project>', encoding="utf-8")
    re_xml = parse_msp_xml_file(empty_xml)
    ok_2 = re_xml["dcma_14_health"]["empty_schedule"] is True and _overall(re_xml) == "NOT_ASSESSABLE"
    runner.record(
        pillar,
        "P8.02",
        "Empty MSP XML is NOT_ASSESSABLE (empty_schedule=True), never a pass",
        ok_2,
        {"empty_schedule": re_xml["dcma_14_health"]["empty_schedule"], "overall": _overall(re_xml)},
        {"empty_schedule": True, "overall": "NOT_ASSESSABLE"},
        (time.perf_counter() - t0) * 1000,
    )

    # P8.03: Circular dependency cycle (3-node + self-loop, excluding tail) in XER & MSP XML
    t0 = time.perf_counter()
    cyc_xer = tmp / "p8_cyc.xer"
    cyc_xer.write_text(
        "\n".join(
            [
                "ERMHDR\t20.12\t2026-12-01\tProject\tadmin\tCharterQS\tdb\tPM\tUSD",
                "%T\tCALENDAR",
                "%F\tclndr_id\tclndr_name\tday_hr_cnt",
                "%R\t1\tStd\t8",
                "%T\tTASK",
                "%F\ttask_id\twbs_id\tclndr_id\ttask_code\ttask_name\ttask_type\ttarget_drtn_hr_cnt\tremain_drtn_hr_cnt\ttotal_float_hr_cnt\tcstr_type\tearly_start_date\tearly_end_date",
                "%R\t1\t1\t1\tC1\tC1\tTT_Task\t40\t40\t0\t\t2026-01-01\t2026-01-05",
                "%R\t2\t1\t1\tC2\tC2\tTT_Task\t40\t40\t0\t\t2026-01-06\t2026-01-10",
                "%R\t3\t1\t1\tC3\tC3\tTT_Task\t40\t40\t0\t\t2026-01-11\t2026-01-15",
                "%R\t4\t1\t1\tSELF\tSelfLoop\tTT_Task\t40\t40\t0\t\t2026-01-01\t2026-01-05",
                "%R\t5\t1\t1\tTAIL\tNonCyclicTail\tTT_Task\t40\t40\t0\t\t2026-01-16\t2026-01-20",
                "%T\tTASKPRED",
                "%F\ttask_pred_id\ttask_id\tpred_task_id\tpred_type\tlag_hr_cnt",
                "%R\t1\t2\t1\tPR_FS\t0",
                "%R\t2\t3\t2\tPR_FS\t0",
                "%R\t3\t1\t3\tPR_FS\t0",
                "%R\t4\t4\t4\tPR_FS\t0",
                "%R\t5\t5\t3\tPR_FS\t0",
                "%E",
            ]
        ),
        encoding="utf-8",
    )
    rx_cyc = parse_xer_file(cyc_xer)
    cyc_xml = tmp / "p8_cyc.xml"
    cyc_xml.write_text(
        """<?xml version="1.0" encoding="UTF-8"?>
<Project xmlns="http://schemas.microsoft.com/project"><Name>Cyc</Name><Tasks>
  <Task><UID>1</UID><Name>A</Name><Summary>0</Summary><Milestone>0</Milestone><Duration>PT40H0M0S</Duration>
    <PredecessorLink><PredecessorUID>2</PredecessorUID><Type>1</Type></PredecessorLink></Task>
  <Task><UID>2</UID><Name>B</Name><Summary>0</Summary><Milestone>0</Milestone><Duration>PT40H0M0S</Duration>
    <PredecessorLink><PredecessorUID>1</PredecessorUID><Type>1</Type></PredecessorLink></Task>
</Tasks></Project>""",
        encoding="utf-8",
    )
    rm_cyc = parse_msp_xml_file(cyc_xml)
    ok_3 = (
        rx_cyc["dcma_14_health"]["cycle_count"] == 2
        and _overall(rx_cyc) == "NOT_ASSESSABLE"
        and set(rx_cyc["dcma_14_health"]["cyclic_activity_ids"]) == {"C1", "C2", "C3", "SELF"}
        and rm_cyc["dcma_14_health"]["cycle_count"] == 1
        and _overall(rm_cyc) == "NOT_ASSESSABLE"
    )
    runner.record(
        pillar,
        "P8.03",
        "Circular dependency cycles (incl. self-loop, excluding tail) caught in XER & MSP XML",
        ok_3,
        {"xer_cycles": rx_cyc["dcma_14_health"]["cycle_count"], "xer_cyclic_ids": rx_cyc["dcma_14_health"]["cyclic_activity_ids"], "xml_cycles": rm_cyc["dcma_14_health"]["cycle_count"]},
        {"xer_cycles": 2, "xer_cyclic_ids": ["C1", "C2", "C3", "SELF"], "xml_cycles": 1},
        (time.perf_counter() - t0) * 1000,
    )

    # P8.04: Dangling / broken predecessor link in XER & MSP XML
    t0 = time.perf_counter()
    dang_xer = tmp / "p8_dang.xer"
    dang_xer.write_text(
        "\n".join(
            [
                "ERMHDR\t20.12\t2026-12-01\tProject\tadmin\tCharterQS\tdb\tPM\tUSD",
                "%T\tCALENDAR",
                "%F\tclndr_id\tclndr_name\tday_hr_cnt",
                "%R\t1\tStd\t8",
                "%T\tTASK",
                "%F\ttask_id\twbs_id\tclndr_id\ttask_code\ttask_name\ttask_type\ttarget_drtn_hr_cnt\tremain_drtn_hr_cnt\ttotal_float_hr_cnt\tcstr_type\tearly_start_date\tearly_end_date",
                "%R\t1\t1\t1\tS1\tStart\tTT_Mile\t0\t0\t0\t\t2026-01-01\t2026-01-01",
                "%R\t2\t1\t1\tW1\tWork\tTT_Task\t40\t40\t0\t\t2026-01-02\t2026-01-06",
                "%R\t3\t1\t1\tF1\tFinish\tTT_FinMile\t0\t0\t0\t\t2026-01-07\t2026-01-07",
                "%T\tTASKPRED",
                "%F\ttask_pred_id\ttask_id\tpred_task_id\tpred_type\tlag_hr_cnt",
                "%R\t1\t2\t1\tPR_FS\t0",
                "%R\t2\t3\t2\tPR_FS\t0",
                "%R\t3\t2\t88888\tPR_FS\t0",
                "%E",
            ]
        ),
        encoding="utf-8",
    )
    rx_d = parse_xer_file(dang_xer)
    dang_xml = tmp / "p8_dang.xml"
    dang_xml.write_text(
        """<?xml version="1.0" encoding="UTF-8"?>
<Project xmlns="http://schemas.microsoft.com/project"><Name>Dang</Name><Tasks>
  <Task><UID>1</UID><Name>Start</Name><Summary>0</Summary><Milestone>1</Milestone><Duration>PT0H0M0S</Duration></Task>
  <Task><UID>2</UID><Name>Work</Name><Summary>0</Summary><Milestone>0</Milestone><Duration>PT40H0M0S</Duration>
    <PredecessorLink><PredecessorUID>1</PredecessorUID><Type>1</Type></PredecessorLink>
    <PredecessorLink><PredecessorUID>77777</PredecessorUID><Type>1</Type></PredecessorLink></Task>
</Tasks></Project>""",
        encoding="utf-8",
    )
    rm_d = parse_msp_xml_file(dang_xml)
    ok_4 = (
        rx_d["dcma_14_health"]["broken_links_count"] == 1
        and _overall(rx_d) == "NOT_ASSESSABLE"
        and rm_d["dcma_14_health"]["broken_links_count"] == 1
        and _overall(rm_d) == "NOT_ASSESSABLE"
    )
    runner.record(
        pillar,
        "P8.04",
        "Dangling/broken predecessor link caught in both XER & MSP XML (NOT_ASSESSABLE)",
        ok_4,
        {"xer_broken": rx_d["dcma_14_health"]["broken_links_count"], "xml_broken": rm_d["dcma_14_health"]["broken_links_count"]},
        {"xer_broken": 1, "xml_broken": 1},
        (time.perf_counter() - t0) * 1000,
    )


# ---------------------------------------------------------------------------
# Pillar 9: Extreme Scale, WAL Concurrency & Hard Bilingual Skill Routing
# ---------------------------------------------------------------------------

ARABIC_ROUTING_CASES: list[tuple[str, str]] = [
    # 1. bid-leveler (2)
    ("قارن عروض اسعار مقاولين الباطن ووحد العملة وفصل ضريبة القيمة المضافة", "bid-leveler"),
    ("فرغ عروض الموردين في مصفوفة المقارنة التجارية مع سد البنود الناقصة وتحميل السقالات", "bid-leveler"),
    # 2. boq-packager (2)
    ("قسم المقايسة إلى حزم الأعمال وباقات مقاولين الباطن واطلع شيتات طلبات عروض اسعار بدون اسعار", "boq-packager"),
    ("تجزئة جدول الكميات لفصل بنود توريد فقط وتوريد وتركيب وتنفيذ ذاتي ومنع تسريب الاسعار", "boq-packager"),
    # 3. commercial-closer (2)
    ("اعمل الإغلاق التجاري واحسب المصاريف العمومية ومصاريف الموقع والتدفق النقدي وهامش الربح", "commercial-closer"),
    ("تسوية العطاء النهائي وحساب تكلفة التمويل وضخ الأسعار النهائية في مقايسة المالك", "commercial-closer"),
    # 4. company-branding (2)
    ("تطبيق الهوية البصرية للشركة وإضافة لوجو وشعار الشركة وتلوين الشيتات بترويسة سرية", "company-branding"),
    ("توحيد مظهر ملفات المناقصة بألوان العلامة التجارية واسم الشركة بالعربي والانجليزي", "company-branding"),
    # 5. contractor-router (2)
    ("أنا مكتب فني مقاول عام واستلمت ملفات مناقصة جديدة ابدأ منين خطوات دراسة العطاء", "contractor-router"),
    ("رفعت ملفات المشروع كمقاول رئيسي عايز دليل التسعير للمقاول ومن أين أبدأ", "contractor-router"),
    # 6. docx (2)
    ("إنشاء مستند وورد رسمي لصياغة خطاب التحفظات التجارية وخطاب تقديم العطاء", "docx"),
    ("تعديل عقد مقاول باطن وإضافة تعديلات شروط العقد الخاصة بتتبع التغييرات في ملف وورد", "docx"),
    # 7. dry-cost-builder (2)
    ("اعمل التسعير المباشر وكروت تحليل أسعار البنود بالخامات والهالك والمصنعيات وإنتاجية أطقم العمالة", "dry-cost-builder"),
    ("بناء شيت التكلفة المباشرة والتكلفة الجافة مع المعدات وتحليل باريتو والمبالغ الاحتياطية", "dry-cost-builder"),
    # 8. pdf (2)
    ("فحص ملف بي دي اف فيه صفحات ممسوحة ضوئيا سكان واستخراج الجداول وصور عالية الدقة", "pdf"),
    ("القراءة البصرية والتحقق الحسابي من أرقام عرض السعر المصور ومطابقة الجمع في ملف بي دي إف", "pdf"),
    # 9. pptx (2)
    ("جهز عرض باوربوينت تنفيذي وبرنتيشن شرائح لاجتماع الإدارة العليا ولجنة التسعير لمراجعة العطاء", "pptx"),
    ("تلخيص العطاء في شرائح عرض تقديمي فني وتجاري لاجتماع القيادة ومراجعة العطاء", "pptx"),
    # 10. qto-takeoff-verifier (2)
    ("اعمل حصر الكميات الهندسي من لوحات الاوتوكاد ونموذج البيم ومطابقة الكميات مع المقايسة", "qto-takeoff-verifier"),
    ("قياس مساحات وأطوال وأحجام المخططات لكشف فرق الكميات والبنود غير المدرجة في عقد مقطوعية", "qto-takeoff-verifier"),
    # 11. tender-brief (2)
    ("لخصلي كراسة الشروط والمواصفات وطلع قرار ندخل المناقصة ولا نعتذر والضمان الابتدائي وغرامة التأخير", "tender-brief"),
    ("إعداد ملخص تنفيذي للعطاء يوضح المخاطر التعاقدية وشروط الدفع والدفعة المقدمة وموعد تقديم العطاء", "tender-brief"),
    # 12. tender-graph (2)
    ("فهرسة ملفات المناقصة وبناء خريطة المناقصة التفاعلية ومقارنة الملاحق وفروقات الملحق الجديد", "tender-graph"),
    ("قارن التعديلات على جدول الكميات في ملحق تعديل جديد وحدد الباقات المتأثرة في قاعدة معرفة المشروع", "tender-graph"),
    # 13. tender-rfi-hunter (2)
    ("استخراج التعارضات والتناقضات بين المقايسة واللوحات وإعداد سجل استفسارات الاستشاري الفنية", "tender-rfi-hunter"),
    ("كشف تضارب المواصفات ونواقص التقارير مثل تقرير التربة وصياغة أسئلة المناقصة قبل العطاء", "tender-rfi-hunter"),
    # 14. xlsx (2)
    ("فحص أخطاء المعادلات في ملف الاكسل وإعادة حساب المعادلات المكسورة ومراجعة حسابات الضرب والجمع", "xlsx"),
    ("تدقيق شيت إكسل وإصلاح أخطاء المعادلات وتطبيق ألوان الخلايا المالية", "xlsx"),
    # 15. consultant-router (2)
    ("أعمل كاستشاري تكاليف في المكتب الاستشاري عايز دليل مسار عمل الاستشاري قبل التعاقد", "consultant-router"),
    ("مرشد استشاري التكاليف ومراحل شغل مهندس تكاليف استشاري في المشروع", "consultant-router"),
    # 16. cost-plan-nrm (2)
    ("إعداد خطة التكاليف العنصرية وتقدير التكلفة المبدئية وحساب تكلفة المتر المربع في مراحل التصميم", "cost-plan-nrm"),
    ("تقدير سعر المتر المسطح على المساحة الإجمالية وتوزيع العناصر الإنشائية والمعمارية وحدود التكلفة", "cost-plan-nrm"),
    # 17. pte-and-boq-auditor (2)
    ("تدقيق المقايسة الفارغة قبل الطرح ومسح الشيتات المخفية والمستخلصات القديمة قبل النشر", "pte-and-boq-auditor"),
    ("كشف تسريب الأسعار المسربة ومسح أسعار التقدير الاسترشادي السرية وفحص تكرار أرقام البنود", "pte-and-boq-auditor"),
    # 18. tender-evaluation-report (2)
    ("إعداد تقرير تقييم عطاءات المقاولين بعد فتح المظاريف المالية وتصحيح الأخطاء الحسابية", "tender-evaluation-report"),
    ("كشف التحميل الأمامي والأسعار غير المتوازنة وفحص الخصم المشروط مع استبعاد المبالغ الاحتياطية", "tender-evaluation-report"),
    # 19. scope-and-attendance-auditor (2)
    ("فحص شروط التسهيلات والسقالات والأوناش والكهرباء المؤقتة ورفع المخلفات في طلب السعر الوارد للباطن", "scope-and-attendance-auditor"),
    ("مراجعة مصفوفة التسهيلات والخدمات الموقعية والتزامات مقاول الباطن والكميات المبهمة قبل التسعير", "scope-and-attendance-auditor"),
    # 20. subcontractor-router (2)
    ("كمقاول باطن تخصصي تكييف وكهروميكانيك استلمنا طلب تسعير من المقاول العام نعمل ايه وكيف أبدأ", "subcontractor-router"),
    ("مرشد مقاول الباطن للواجهات والتشطيبات والعزل ودليل خطوات مقاول الباطن مع المقاول الرئيسي", "subcontractor-router"),
    # 21. trade-quotation-builder (2)
    ("تجهيز عرض سعر مقاول باطن وتعبئة شيت طلب السعر للمقاول الرئيسي بدون تخريب المعادلات", "trade-quotation-builder"),
    ("تسعير أسعار التوريد والتركيب للباقة التخصصية بحساب نسبة التحميل وهامش الربح الإجمالي والماركات المقترحة", "trade-quotation-builder"),
    # 22. award-governance-gate (2)
    ("مراجعة حوكمة الترسية وتوصية الترسية أمام مجلس الإدارة ولجنة المناقصات قبل خطاب الإسناد", "award-governance-gate"),
    ("فحص قيمة الترسية مقابل الميزانية المعتمدة وعدد المتنافسين وضمان حسن التنفيذ قبل خطاب الترسية", "award-governance-gate"),
    # 23. capex-feasibility-cashflow (2)
    ("إعداد الميزانية الرأسمالية وميزانية المالك وبناء جدول التمويل الشهري ومنحنى التدفقات النقدية للمطور", "capex-feasibility-cashflow"),
    ("تخطيط جدول السحب وصرف واسترداد الدفعة المقدمة وحجز وإفراج ضمان الأعمال واحتياطي الطوارئ وسيولة التمويل", "capex-feasibility-cashflow"),
    # 24. client-router (2)
    ("أنا كمالك ومطور عقاري وصاحب المشروع عايز مسار الحوكمة وإدارة العقود والميزانيات", "client-router"),
    ("مرشد المالك ورب العمل لخطوات الحوكمة وقرارات التطوير وإدارة العقود للمطور العقاري", "client-router"),
]

ENGLISH_ROUTING_CASES: list[tuple[str, str]] = [
    # 1. bid-leveler (2)
    ("Compare three subcontractor quotes in different currencies, strip VAT, and plug missing items in a bid tab", "bid-leveler"),
    ("Normalize supplier offers apples-to-apples with AVL verification and scaffolding exclusion loadings", "bid-leveler"),
    # 2. boq-packager (2)
    ("Slice the client BOQ by Make-vs-Buy into separate MEP and finishes trade packs with sanitized unpriced RFQs", "boq-packager"),
    ("Break down the bill of quantities into subcontract supply-and-apply and supply-only inquiry sheets with no price leak", "boq-packager"),
    # 3. commercial-closer (2)
    ("Close the bid by building site preliminaries, S-curve cash-flow financing interest, OH&P margin, and writing selling rates back to client BOQ", "commercial-closer"),
    ("Compute tender settlement with advance payment, retention, payment lag financing, risk contingency, and final BOQ rate write-back", "commercial-closer"),
    # 4. company-branding (2)
    ("Apply our corporate visual identity, logo, brand hex colors, and confidential header footer stamp across all spreadsheets", "company-branding"),
    ("White-label generated RFQ and dry cost workbooks with bilingual company name typography and corporate branding", "company-branding"),
    # 5. contractor-router (2)
    ("I just uploaded a new tender folder as a main contractor estimator; where should I begin on this bid?", "contractor-router"),
    ("Guide me through the general contractor tendering workflow from start to finish on these mixed project files", "contractor-router"),
    # 6. docx (2)
    ("Draft a formal Word cover letter, commercial qualification letter, and tracked-change contract redlines on particular conditions", "docx"),
    ("Generate a construction subcontract agreement and executive brief as a validated Word docx document", "docx"),
    # 7. dry-cost-builder (2)
    ("Build bottom-up first-principles unit-rate analysis cards with materials wastage, labor gang productivity, and crane plant rental", "dry-cost-builder"),
    ("Synthesize the master direct dry cost workbook with Pareto 80/20 cost drivers and provisional sums", "dry-cost-builder"),
    # 8. pdf (2)
    ("Triage a 400-page tender PDF, export 300-DPI PNG crops of scanned pages for vision reading, and verify transcribed quote math", "pdf"),
    ("Extract ruled tables from a vector PDF specification and run post-vision decimal OCR verification on supplier line totals", "pdf"),
    # 9. pptx (2)
    ("Create a widescreen 16:9 executive PowerPoint slide deck for the bid review committee summarizing Go/No-Go and Pareto drivers", "pptx"),
    ("Build a leadership tender adjudication presentation deck highlighting scope and commercial risks for management", "pptx"),
    # 10. qto-takeoff-verifier (2)
    ("Extract polyline pipe lengths, room closed areas, and BIM IFC volumes to reconcile drawing take-off against client BOQ quantities", "qto-takeoff-verifier"),
    ("Run deterministic CAD DXF and AutoCAD floor plan quantity take-off to catch lump-sum shortfalls and unmeasured scope", "qto-takeoff-verifier"),
    # 11. tender-brief (2)
    ("Summarize the ITT and FIDIC contract conditions with bid bond, liquidated damages, payment terms, and a Go/No-Go decision matrix", "tender-brief"),
    ("Help us decide whether to bid or pass by producing a fact-locked executive tender synopsis and contract risk review", "tender-brief"),
    # 12. tender-graph (2)
    ("Index the tender folder into a SQLite FTS5 knowledge graph, render tender-map.html, and diff Addendum revision changes", "tender-graph"),
    ("Compare what changed in Addendum 2 versus baseline tender and flag stale affected trade packages", "tender-graph"),
    # 13. tender-rfi-hunter (2)
    ("Hunt technical contradictions and clashes between BOQ, drawings, and specs, then export a Consultant RFI and TQ log", "tender-rfi-hunter"),
    ("Spot missing geotechnical reports and scope omissions across tender documents to draft pre-bid consultant questions", "tender-rfi-hunter"),
    # 14. xlsx (2)
    ("Audit and recalculate our QS Excel workbook to detect broken cell references, #REF! #DIV/0! errors, and arithmetic mismatches", "xlsx"),
    ("Fix spreadsheet formula errors and enforce financial cell color coding in this construction xlsx file", "xlsx"),
    # 15. consultant-router (2)
    ("I am acting as the project Cost Consultant and Chartered PQS advisor; which pre-contract stage comes first?", "consultant-router"),
    ("Give me the PQS workflow roadmap for design advisory, pre-issue hygiene, and bidder evaluation", "consultant-router"),
    # 16. cost-plan-nrm (2)
    ("Prepare an RICS NRM1 elemental cost plan and GIFA cost-per-square-meter benchmark for RIBA Stage 2 concept design", "cost-plan-nrm"),
    ("Estimate preliminary building order-of-cost elemental breakdown across substructure, superstructure, finishes, and services", "cost-plan-nrm"),
    # 17. pte-and-boq-auditor (2)
    ("Audit our draft unpriced BOQ before publishing to strip hidden IPC tabs, purge leaked engineer PTE rates, and catch duplicate codes", "pte-and-boq-auditor"),
    ("Run pre-publication BOQ hygiene sanitization to remove confidential consultant cost backup sheets before issuing to bidders", "pte-and-boq-auditor"),
    # 18. tender-evaluation-report (2)
    ("Evaluate competing contractor tenders against our Pre-Tender Estimate, correct arithmetic errors, and detect front-loading", "tender-evaluation-report"),
    ("Produce a PQS tender evaluation report checking conditional discounts excluding provisional sums and flagging incomplete unpriced bids", "tender-evaluation-report"),
    # 19. scope-and-attendance-auditor (2)
    ("Audit the main contractor RFQ attendance matrix to see who pays for scaffolding, craneage, temporary power, and waste removal", "scope-and-attendance-auditor"),
    ("Check site facilities obligations, hoisting, builders work, and back-to-back commercial traps in a received subcontract inquiry", "scope-and-attendance-auditor"),
    # 20. subcontractor-router (2)
    ("We are a specialist MEP and HVAC trade subcontractor who got an inquiry from a general contractor; guide our next steps", "subcontractor-router"),
    ("Subcontractor workflow roadmap for facade and fit-out specialists reviewing subcontract risks before preparing an offer", "subcontractor-router"),
    # 21. trade-quotation-builder (2)
    ("Price our specialist trade supply-plus-install quotation using gross margin vs markup and fill the main contractor RFQ without breaking formulas", "trade-quotation-builder"),
    ("Populate an unpriced main contractor RFQ spreadsheet with supply and install rates and proposed brands while preserving Master BOQ IDs", "trade-quotation-builder"),
    # 22. award-governance-gate (2)
    ("Run the employer board award governance check before signing a Letter of Acceptance against CapEx headroom and performance security", "award-governance-gate"),
    ("Audit consultant award recommendation for tender committee sign-off verifying minimum compliant bidders and front-loading safeguards", "award-governance-gate"),
    # 23. capex-feasibility-cashflow (2)
    ("Build the real-estate developer total Development CapEx budget and monthly capital funding drawdown S-curve with treasury outflows", "capex-feasibility-cashflow"),
    ("Forecast employer cash outflows including advance payment recovery, retention holdback release, and owner development contingency", "capex-feasibility-cashflow"),
    # 24. client-router (2)
    ("I am acting on the Project Owner and real-estate developer side; which capital governance workflow should I start?", "client-router"),
    ("Employer representative entry point for overseeing capital investment planning and executive contract sign-off", "client-router"),
]

OOD_NEGATIVE_PROMPTS: list[str] = [
    "How do I bake crusty sourdough bread at home using a wild yeast starter?",
    "Explain the Sicilian Defense Najdorf variation in tournament chess",
    "What is the ideal espresso grind size for pulling a balanced double shot?",
    "Recommended veterinary vaccination schedule for an indoor tabby kitten",
    "How to configure dark mode color palettes in Python matplotlib scatter plots",
    "Best jazz guitar voicings for a ii-V-I progression in B-flat major",
    "Tips for photographing a total solar eclipse with a telephoto lens",
    "How to buy a regional rail pass for traveling between Tokyo and Kyoto",
    "طريقة تحضير كبسة الدجاج السعودية بالبهارات الصحيحة والرز البسمتي",
    "جدول تمارين الجري للمبتدئين للاستعداد لسباق نصف الماراثون",
]


def run_pillar_9_scale_concurrency_and_routing(runner: GauntletRunner, tmp: Path) -> None:
    pillar = "P9_Extreme_Scale_Concurrency_and_Routing"

    # P9.01: 100,000 nodes + 100,000 edges SQLite WAL + FTS5 ingest, peak RAM, DB size, 100-query p50/p95/p99
    t0 = time.perf_counter()
    db_path = tmp / "p9_100k.db"
    tracemalloc.start()
    t_ing = time.perf_counter()
    db = TenderGraphDB(db_path)

    def _gen_nodes():
        for i in range(1, 100001):
            yield GraphNode(
                node_id=f"BOQ-100K-R{i:06d}",
                node_type="BOQ_ITEM",
                title=f"09.{i:06d}: Supply & install chilled water acoustic partition zone {i % 80}",
                body="Measured net per RICS NRM2 including hangers, firestopping, acoustic sealant, and commissioning",
                discipline="MEP" if i % 2 == 0 else "Architectural",
                package_code=f"WP-{(i % 20) + 1:02d}",
                quantity="125.50",
                unit="m2",
                unit_rate="210.00",
                total_amount="26355.00",
                source_file="Mega_Airport_BOQ.xlsx",
                source_locator=f"Bill_{(i % 12) + 1}!R{i}",
            )

    def _gen_edges():
        for i in range(1, 100001):
            yield GraphEdge(
                source_id=f"BOQ-100K-R{i:06d}",
                target_id=f"SPEC:09 51 {(i % 90) + 10:02d}",
                edge_type="SPECIFIES",
                reason="CSI spec ref",
            )

    db.upsert_nodes(_gen_nodes())
    db.upsert_edges(_gen_edges())
    ingest_sec = round(time.perf_counter() - t_ing, 3)

    latencies_ms: list[float] = []
    queries = [
        "chilled water firestopping zone 14",
        "acoustic sealant commissioning zone 42",
        "RICS NRM2 hangers zone 7",
        "partition acoustic zone 65",
    ]
    total_hits = 0
    for q_idx in range(100):
        q = queries[q_idx % len(queries)]
        tq = time.perf_counter()
        hits = db.search_fts(q, limit=25)
        latencies_ms.append((time.perf_counter() - tq) * 1000.0)
        total_hits += len(hits)

    _, peak_ram = tracemalloc.get_traced_memory()
    tracemalloc.stop()
    node_count = db.conn.execute("SELECT COUNT(*) FROM nodes").fetchone()[0]
    edge_count = db.conn.execute("SELECT COUNT(*) FROM edges").fetchone()[0]
    db.close()

    lat_sorted = sorted(latencies_ms)
    p50 = round(statistics.median(lat_sorted), 3)
    p95 = round(lat_sorted[int(0.95 * len(lat_sorted)) - 1], 3)
    p99 = round(lat_sorted[int(0.99 * len(lat_sorted)) - 1], 3)
    db_mb = round(db_path.stat().st_size / (1024 * 1024), 2)
    peak_mb = round(peak_ram / (1024 * 1024), 2)

    runner.benchmarks["sqlite_100k_wal_fts5"] = {
        "nodes": node_count,
        "edges": edge_count,
        "ingest_sec": ingest_sec,
        "peak_python_ram_mb": peak_mb,
        "db_size_mb": db_mb,
        "query_100_p50_ms": p50,
        "query_100_p95_ms": p95,
        "query_100_p99_ms": p99,
    }
    ok_1 = node_count == 100000 and edge_count == 100000 and total_hits > 0 and p99 < 500.0
    runner.record(
        pillar,
        "P9.01",
        "100,000 nodes + 100,000 edges SQLite WAL+FTS5 ingest, RAM, DB size & 100-query p50/p95/p99",
        ok_1,
        runner.benchmarks["sqlite_100k_wal_fts5"],
        {"nodes": 100000, "edges": 100000, "p99_ms": "< 500"},
        (time.perf_counter() - t0) * 1000,
    )

    # P9.02: 1,000-page mixed vector (980) + scanned (20) PDF streaming speed & peak RAM
    t0 = time.perf_counter()
    pdf_1k = tmp / "p9_1000pages_mixed.pdf"
    doc = pymupdf.open()
    for pno in range(1, 1001):
        page = doc.new_page(width=595, height=842)
        if pno % 50 != 0:  # 980 vector pages, 20 blank/scanned pages (every 50th page)
            page.insert_text(
                (50, 72),
                f"Section {pno:04d} Technical Specification - Mechanical & Structural Works\n"
                f"Supply, install, test, and commission equipment per BS EN & ASTM standards. Ref page {pno}.",
                fontsize=10,
            )
    doc.save(str(pdf_1k))
    doc.close()

    tracemalloc.start()
    t_pdf = time.perf_counter()
    tri = triage_and_extract_pdf(pdf_1k, crops_dir=tmp / "p9_crops", max_scanned_crops=5, extract_ruled_tables=False)
    pdf_sec = round(time.perf_counter() - t_pdf, 3)
    _, peak_pdf_ram = tracemalloc.get_traced_memory()
    tracemalloc.stop()
    peak_pdf_mb = round(peak_pdf_ram / (1024 * 1024), 2)

    runner.benchmarks["pdf_1000page_mixed_stream"] = {
        "total_pages": tri.total_pages,
        "vector_pages": tri.vector_pages_count,
        "scanned_pages": tri.scanned_pages_count,
        "crops_exported": len(tri.scanned_crops_for_llm_vision),
        "stream_sec": pdf_sec,
        "peak_python_ram_mb": peak_pdf_mb,
    }
    ok_2 = (
        tri.total_pages == 1000
        and tri.vector_pages_count == 980
        and tri.scanned_pages_count == 20
        and len(tri.scanned_crops_for_llm_vision) == 5
    )
    runner.record(
        pillar,
        "P9.02",
        "1,000-page mixed vector (980) / scanned (20) PDF streaming speed & peak RAM",
        ok_2,
        runner.benchmarks["pdf_1000page_mixed_stream"],
        {"total_pages": 1000, "vector_pages": 980, "scanned_pages": 20, "crops_exported": 5},
        (time.perf_counter() - t0) * 1000,
    )

    # P9.03: 15,000-node GZIP HTML tender-map.html render time & compressed size
    t0 = time.perf_counter()
    db_15k = tmp / "p9_15k_map.db"
    dbm = TenderGraphDB(db_15k)
    dbm.upsert_nodes(
        GraphNode(
            node_id=f"BOQ-MAP-R{i:05d}",
            node_type="BOQ_ITEM",
            title=f"Item {i:05d}: Supply and install architectural & MEP system assembly zone {i % 30}",
            body="Detailed specification body text with compliance requirements, testing, commissioning, and warranty notes per RICS NRM2.",
            discipline="MEP" if i % 2 == 0 else "Architectural",
            package_code=f"WP-{(i % 15) + 1:02d}",
            quantity="100.00",
            unit="m2",
            unit_rate="175.00",
            total_amount="17500.00",
            source_file="Client_Master_BOQ.xlsx",
            source_locator=f"Bill_{(i % 8) + 1}!R{i}",
        )
        for i in range(1, 15001)
    )
    dbm.close()

    html_out = tmp / "p9_tender_map_15k.html"
    render_script = "contractor/skills/tender-graph/scripts/render_tender_map.py"
    t_rnd = time.perf_counter()
    pr_map = _cli(render_script, ["--db", str(db_15k), "--out", str(html_out), "--title", "15k Mega Tender Map", "--max-nodes", "15000", "--json"])
    render_sec = round(time.perf_counter() - t_rnd, 3)
    map_meta = json.loads(pr_map.stdout) if pr_map.returncode == 0 else {}
    html_text = html_out.read_text(encoding="utf-8") if html_out.exists() else ""
    html_mb = round(html_out.stat().st_size / (1024 * 1024), 3) if html_out.exists() else 0.0
    uses_gzip = "DecompressionStream" in html_text

    runner.benchmarks["tender_map_15k_gzip_html"] = {
        "nodes_rendered": map_meta.get("nodes_rendered", 15000),
        "render_sec": render_sec,
        "html_size_mb": html_mb,
        "gzip_compressed": uses_gzip,
    }
    ok_3 = pr_map.returncode == 0 and html_out.exists() and uses_gzip and html_mb < 3.0
    runner.record(
        pillar,
        "P9.03",
        "15,000-node GZIP HTML tender-map.html render time & compressed size (< 3 MB)",
        ok_3,
        runner.benchmarks["tender_map_15k_gzip_html"],
        {"rc": 0, "gzip_compressed": True, "html_size_mb": "< 3.0"},
        (time.perf_counter() - t0) * 1000,
    )

    # P9.04: Concurrent SQLite WAL reader + writer stress test
    t0 = time.perf_counter()
    conc_db_path = tmp / "p9_wal_concurrent.db"
    init_db = TenderGraphDB(conc_db_path)
    init_db.upsert_nodes(
        GraphNode(node_id=f"SEED-{i:04d}", node_type="BOQ_ITEM", title=f"Seed pipework valve {i}", body="Initial baseline scope")
        for i in range(1, 201)
    )
    init_db.close()

    errors: list[str] = []
    read_counts: list[int] = []
    stop_event = threading.Event()

    def _writer() -> None:
        try:
            wdb = TenderGraphDB(conc_db_path)
            for batch in range(10):
                base = batch * 100
                wdb.upsert_nodes(
                    GraphNode(
                        node_id=f"CONC-W-{base + j:05d}",
                        node_type="BOQ_ITEM",
                        title=f"Concurrent HVAC ducting damper {base + j}",
                        body="Written under live concurrent WAL reader load",
                    )
                    for j in range(100)
                )
            wdb.close()
        except Exception as exc:
            errors.append(f"writer: {exc!r}")
        finally:
            stop_event.set()

    def _reader(rid: int) -> None:
        local_reads = 0
        try:
            rdb = TenderGraphDB(conc_db_path)
            while not stop_event.is_set() or local_reads < 25:
                hits = rdb.search_fts("pipework valve", limit=10)
                if not hits:
                    errors.append(f"reader-{rid}: zero hits on seeded rows")
                    break
                local_reads += 1
                if local_reads >= 60 and stop_event.is_set():
                    break
            rdb.close()
            read_counts.append(local_reads)
        except Exception as exc:
            errors.append(f"reader-{rid}: {exc!r}")

    w_thr = threading.Thread(target=_writer)
    r_thrs = [threading.Thread(target=_reader, args=(r_i,)) for r_i in range(4)]
    for t in r_thrs:
        t.start()
    w_thr.start()
    w_thr.join()
    for t in r_thrs:
        t.join()

    chk_db = TenderGraphDB(conc_db_path)
    final_rows = chk_db.conn.execute("SELECT COUNT(*) FROM nodes").fetchone()[0]
    chk_db.close()

    ok_4 = not errors and final_rows == 1200 and sum(read_counts) >= 100
    runner.benchmarks["wal_concurrent_stress"] = {
        "final_rows": final_rows,
        "total_concurrent_fts_reads": sum(read_counts),
        "errors": errors,
    }
    runner.record(
        pillar,
        "P9.04",
        "Concurrent SQLite WAL 1-writer + 4-FTS5-readers stress test (0 lock errors)",
        ok_4,
        runner.benchmarks["wal_concurrent_stress"],
        {"final_rows": 1200, "errors": []},
        (time.perf_counter() - t0) * 1000,
    )

    # P9.05: Hard Bilingual & Paraphrase Skill Routing Eval (48 Pure Arabic + 48 Paraphrased English + 10 OOD)
    t0 = time.perf_counter()
    docs: dict[str, list[str]] = {}
    descs: dict[str, list[str]] = {}
    for role in sorted({p.parent.parent.parent.name for p in REPO_ROOT.glob("*/skills/*/SKILL.md")}):
        for sdir in sorted((REPO_ROOT / role / "skills").iterdir()):
            if sdir.is_dir() and (sdir / "SKILL.md").exists():
                raw = (sdir / "SKILL.md").read_text(encoding="utf-8-sig")
                parts = raw.split("---\n", 2)
                fm = yaml.safe_load(parts[1])
                desc = fm["description"]
                headers = " ".join(ln for ln in parts[2].splitlines() if ln.startswith("#"))
                docs[sdir.name] = tokenize(f"{sdir.name.replace('-', ' ')} {desc} {headers}")
                descs[sdir.name] = tokenize(desc)

    n_docs = len(docs)
    df: Counter[str] = Counter()
    for toks in docs.values():
        for tok in set(toks):
            df[tok] += 1

    def _vec(toks: list[str]) -> dict[str, float]:
        tf = Counter(toks)
        v = {t: (cnt / max(1, len(toks))) * (math.log((n_docs + 1) / (df[t] + 1)) + 1.0) for t, cnt in tf.items()}
        norm = math.sqrt(sum(val * val for val in v.values())) or 1.0
        return {t: val / norm for t, val in v.items()}

    def _cos(v1: dict[str, float], v2: dict[str, float]) -> float:
        return sum(val * v2.get(k, 0.0) for k, val in v1.items())

    skill_vecs = {k: _vec(v) for k, v in docs.items()}
    desc_vecs = {k: _vec(v) for k, v in descs.items()}

    names = sorted(desc_vecs.keys())
    max_pair_sim = 0.0
    max_pair = ("", "")
    for i in range(len(names)):
        for j in range(i + 1, len(names)):
            sim = _cos(desc_vecs[names[i]], desc_vecs[names[j]])
            if sim > max_pair_sim:
                max_pair_sim = sim
                max_pair = (names[i], names[j])

    ar_ascii_violations = [p for p, _exp in ARABIC_ROUTING_CASES if re.search(r"[A-Za-z]", p)]
    ar_hits = 0
    ar_misses: list[dict[str, Any]] = []
    for prompt, expected in ARABIC_ROUTING_CASES:
        qv = _vec(tokenize(prompt))
        top2 = sorted(skill_vecs.keys(), key=lambda k: _cos(qv, skill_vecs[k]), reverse=True)[:2]
        if expected in top2:
            ar_hits += 1
        else:
            ar_misses.append({"expected": expected, "top2": top2, "prompt": prompt})

    en_hits = 0
    en_misses: list[dict[str, Any]] = []
    for prompt, expected in ENGLISH_ROUTING_CASES:
        qv = _vec(tokenize(prompt))
        top2 = sorted(skill_vecs.keys(), key=lambda k: _cos(qv, skill_vecs[k]), reverse=True)[:2]
        if expected in top2:
            en_hits += 1
        else:
            en_misses.append({"expected": expected, "top2": top2, "prompt": prompt})

    ood_scores = []
    for prompt in OOD_NEGATIVE_PROMPTS:
        qv = _vec(tokenize(prompt))
        best_skill = max(skill_vecs.keys(), key=lambda k: _cos(qv, skill_vecs[k]))
        best_sim = round(_cos(qv, skill_vecs[best_skill]), 4)
        ood_scores.append({"prompt": prompt[:55], "best_skill": best_skill, "max_cosine": best_sim})

    ar_pct = round(100.0 * ar_hits / len(ARABIC_ROUTING_CASES), 2)
    en_pct = round(100.0 * en_hits / len(ENGLISH_ROUTING_CASES), 2)
    max_ood = max(x["max_cosine"] for x in ood_scores)

    runner.benchmarks["bilingual_routing_eval"] = {
        "arabic_prompts_count": len(ARABIC_ROUTING_CASES),
        "arabic_top2_accuracy_pct": ar_pct,
        "arabic_ascii_violations": len(ar_ascii_violations),
        "english_prompts_count": len(ENGLISH_ROUTING_CASES),
        "english_top2_accuracy_pct": en_pct,
        "ood_prompts_count": len(OOD_NEGATIVE_PROMPTS),
        "ood_max_cosine": max_ood,
        "max_pairwise_description_similarity": round(max_pair_sim, 4),
        "closest_skill_pair": list(max_pair),
        "arabic_misses": ar_misses,
        "english_misses": en_misses,
    }
    ok_5 = (
        len(ARABIC_ROUTING_CASES) == 48
        and len(ENGLISH_ROUTING_CASES) == 48
        and len(ar_ascii_violations) == 0
        and ar_pct >= 95.0
        and en_pct >= 95.0
        and max_ood < 0.15
        and max_pair_sim < 0.50
    )
    runner.record(
        pillar,
        "P9.05",
        "Hard Bilingual Routing Eval (48 pure-Arabic + 48 English paraphrases + 10 OOD + pairwise < 0.50)",
        ok_5,
        {
            "ar_top2_pct": ar_pct,
            "en_top2_pct": en_pct,
            "ood_max_cosine": max_ood,
            "max_pair_sim": round(max_pair_sim, 4),
            "ar_misses": len(ar_misses),
            "en_misses": len(en_misses),
        },
        {"ar_top2_pct": ">= 95.0", "en_top2_pct": ">= 95.0", "ood_max_cosine": "< 0.15", "max_pair_sim": "< 0.50"},
        (time.perf_counter() - t0) * 1000,
    )


# ---------------------------------------------------------------------------
# Entrypoint
# ---------------------------------------------------------------------------

def main() -> None:
    t_suite = time.perf_counter()
    runner = GauntletRunner()

    with tempfile.TemporaryDirectory(prefix="charterqs_brutal_gauntlet_") as tmp_str:
        tmp = Path(tmp_str)
        run_pillar_1_pdf_and_vision(runner, tmp)
        run_pillar_2_excel_engine(runner, tmp)
        run_pillar_3_commercial_closer(runner, tmp)
        run_pillar_4_bid_leveler(runner, tmp)
        run_pillar_5_boq_packager(runner, tmp)
        run_pillar_6_pqs_and_ter(runner, tmp)
        run_pillar_7_cad_bim(runner, tmp)
        run_pillar_8_schedule_dcma14(runner, tmp)
        run_pillar_9_scale_concurrency_and_routing(runner, tmp)

    total = len(runner.cases)
    passed = sum(1 for c in runner.cases if c["passed"])
    failed_cases = [c for c in runner.cases if not c["passed"]]
    pillars_summary: dict[str, dict[str, int]] = {}
    for c in runner.cases:
        ps = pillars_summary.setdefault(c["pillar"], {"passed": 0, "total": 0})
        ps["total"] += 1
        if c["passed"]:
            ps["passed"] += 1

    summary = {
        "suite": "CharterQS Brutal Adversarial & Extreme-Scale Gauntlet",
        "status": "PASS" if passed == total else "FAIL",
        "cases_passed": passed,
        "cases_total": total,
        "pass_rate_pct": round(100.0 * passed / max(1, total), 2),
        "total_wall_time_sec": round(time.perf_counter() - t_suite, 2),
        "pillars_summary": pillars_summary,
        "scale_and_routing_benchmarks": runner.benchmarks,
        "failed_cases": failed_cases,
        "all_cases": runner.cases,
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    sys.exit(0 if passed == total else 1)


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
