"""Deterministic regression test suite for CharterQS hardening fixes.

Guards all 12 hardening pillars permanently in CI (`pytest -q`) with zero external
fixture dependencies and fast execution (< 10s):

1. PDF multi-line cell inflation (Fayoum pp.48-49 trap), parent code inheritance,
   unreadable PDF qty vs RATE_ONLY, continuation spec rows, and `pricing_ready` gate.
2. Vision OCR `verify_vision_quote_math` false-OK closure.
3. Excel sheet-name collision BOQ write-back & unique `master_boq_id`s + upfront guards.
4. Excel zero-qty vs uncached `=SUM(...)` vs unresolvable/cyclic formula vs `RATE_ONLY`,
   negative omission math audit, `to_decimal` hardening, and truncated tail probe accuracy.
5. Commercial Closer fractional-qty penny reconciliation (`0.00` drift) & zero-markup
   `payment_lag_months > duration_months` edge case.
6. Bid Leveler strict zero-assumption FX/VAT/zero-rate/custom-plug-rate gates.
7. BOQ Packager atomic rollback on unknown ID, duplicate ID, and conservation failure.
8. PQS Auditor (`veryHidden` + hardcoded leaked PTE `amount_col` sanitization) &
   Tender Evaluation (`discount_pct` validation + `"UNRANKED"` incomplete bid rank).
9. DXF `$INSUNITS` (mm -> m) + `LWPOLYLINE` bulge arc semicircle + multi-line IFC STEP-21.
10. Schedule DCMA-14 hardening: `cp1256` Arabic & `cp1252` Western XER auto-decode,
    empty MSP XML, circular dependency cycles, and dangling predecessor links.
11. Bilingual Arabic/English paraphrase skill routing & OOD rejection gate.

Note on pre-sync vendoring:
Unit tests for shared engines import directly from `_shared/`. CLI tests exercise the
five hardened role-pack/commercial scripts directly; any CLI path that passes colliding
sheet names through a skill's vendored copy of `qs_excel_engine.py` requires
`scripts/sync_skills.py` to have synced `_shared/` first.
"""

from __future__ import annotations

import json
import math
import re
import subprocess
import sys
import zipfile
from collections import Counter
from decimal import Decimal
from pathlib import Path
from typing import Any

import ezdxf
import openpyxl
from openpyxl.comments import Comment
from openpyxl.workbook.defined_name import DefinedName
import pymupdf
import pytest
import yaml
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "_shared"))
sys.path.insert(0, str(REPO_ROOT / "scripts"))

from qs_excel_engine import (  # noqa: E402
    parse_boq_with_schema,
    probe_workbook_structure,
    to_decimal,
    writeback_rates_to_client_boq,
)
from qs_graph_db import (  # noqa: E402
    TenderGraphDB,
    parse_dxf_drawing,
    probe_dxf_structure,
    probe_ifc_structure,
    stream_parse_ifc,
)
from qs_pdf_vision import (  # noqa: E402
    PDFBOQParseResult,
    parse_pdf_boq_with_schema,
    probe_pdf_structure,
    verify_vision_quote_math,
)
from qs_schedule_engine import (  # noqa: E402
    ASSESSMENT_THRESHOLDS,
    assess_schedule_quality,
    parse_msp_xml_file,
    parse_xer_file,
)
from run_evals_and_benchmarks import tokenize  # noqa: E402


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _cli(rel: str, args: list[str], expect_code: int = 0) -> subprocess.CompletedProcess[str]:
    proc = subprocess.run(
        [sys.executable, str(REPO_ROOT / rel), *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    assert proc.returncode == expect_code, (
        f"{rel} exited {proc.returncode} (expected {expect_code})\n"
        f"STDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
    )
    return proc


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
# 1. PDF Multi-line Cell Inflation (Fayoum pp.48-49 trap) & Readiness Gate
# ---------------------------------------------------------------------------

def test_pdf_fayoum_multiline_split_parent_code_continuation_and_readiness(tmp_path: Path) -> None:
    pdf_path = _build_ruled_pdf_table(
        tmp_path / "fayoum_aligned.pdf",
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
            ["", "Tested to 16 bar hydrostatic pressure per BS EN 545.", "", "", "", ""],
            ["C-14.2", "Extra over for rock trenching", "m3", "Rate Only", "", ""],
            ["C-14.3", "Decommissioned stub valve", "Nr", "0", "", ""],
        ],
    )
    probe = probe_pdf_structure(pdf_path)
    assert probe["sampled_tables_preview"], "Expected table preview from vector PDF"
    assert probe["sampled_tables_preview"][0]["has_multiline_cells"] is True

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
    res = parse_pdf_boq_with_schema(pdf_path, schema)
    assert isinstance(res, PDFBOQParseResult)
    assert res.pricing_ready is True
    assert res.unverified_qty_rows_count == 0

    qtys = [r.quantity for r in res]
    assert "360360" not in qtys, "Multi-line '360\\n360' must NEVER concatenate into 360360"

    c14_rows = [r for r in res if r.item_code == "C-14.1"]
    assert len(c14_rows) == 3, f"Expected 2 split sub-rows + 3rd blank-code sub-row under C-14.1, got {len(c14_rows)}"
    assert [r.quantity for r in c14_rows] == ["360", "360", "180"]
    assert "DN 200mm" in c14_rows[0].raw_description
    assert "DN 250mm" in c14_rows[1].raw_description
    assert "DN 300mm" in c14_rows[2].raw_description
    assert "BS EN 545" in c14_rows[2].raw_description, "Continuation spec line must merge into preceding item"
    assert "BS EN 545" in c14_rows[2].full_inherited_description

    ro_row = next(r for r in res if r.item_code == "C-14.2")
    assert ro_row.row_kind == "RATE_ONLY" and ro_row.quantity is None

    zero_row = next(r for r in res if r.item_code == "C-14.3")
    assert zero_row.row_kind == "MEASURED_ITEM" and zero_row.quantity == "0"


def test_pdf_unaligned_multiline_and_unreadable_qty_fail_closed_gate(tmp_path: Path) -> None:
    pdf_path = _build_ruled_pdf_table(
        tmp_path / "fayoum_corrupt.pdf",
        [
            ["Item", "Description", "Unit", "Qty", "Rate", "Amount"],
            ["D-01", "Ductile iron header pipe (single desc line)", "m", "360\n360", "", ""],
            ["D-02", "Corrupted OCR quantity pipe item", "m", "3O0?", "", ""],
            ["D-03", "Valid measured gate valve", "Nr", "12", "", ""],
        ],
    )
    schema = {
        "sections": [{"zone": "Bill_4", "start_page": 1, "end_page": 1}],
        "columns": {"code_idx": 0, "description_idx": 1, "unit_idx": 2, "qty_idx": 3, "rate_idx": 4, "amount_idx": 5},
        "row_semantics": {"skip_col0_tokens": ["item"], "rate_only_tokens": ["rate only"], "null_tokens": ["-"]},
    }
    res = parse_pdf_boq_with_schema(pdf_path, schema)
    assert res.pricing_ready is False
    assert res.unverified_qty_rows_count == 2

    by_code = {r.item_code: r for r in res}
    assert by_code["D-01"].row_kind == "MEASURED_ITEM"
    assert by_code["D-01"].quantity is None
    assert "MULTILINE_CELL_UNVERIFIED" in by_code["D-01"].anomalies
    assert "UNVERIFIED_PDF_QTY" in by_code["D-01"].anomalies

    assert by_code["D-02"].row_kind == "MEASURED_ITEM", "Unreadable qty token must NEVER become RATE_ONLY"
    assert by_code["D-02"].quantity is None
    assert "UNREADABLE_PDF_QTY" in by_code["D-02"].anomalies
    assert "UNVERIFIED_PDF_QTY" in by_code["D-02"].anomalies

    assert by_code["D-03"].quantity == "12"
    rep = res.to_dict()
    assert rep["pricing_ready"] is False and len(rep["unverified_qty_rows"]) == 2


# ---------------------------------------------------------------------------
# 2. Vision OCR `verify_vision_quote_math` False-OK Traps
# ---------------------------------------------------------------------------

def test_vision_ocr_math_verification_blocks_all_false_ok_traps() -> None:
    # 1. Empty items -> unverifiable, never ok
    r_empty = verify_vision_quote_math([], printed_grand_total="0.00")
    assert r_empty["status"] != "ok" and r_empty["verified"] is False

    # 2. Missing qty -> unverifiable
    r_no_qty = verify_vision_quote_math([{"description": "Chiller", "unit_rate": "500", "amount": "500"}])
    assert r_no_qty["status"] == "unverifiable" and len(r_no_qty["unverifiable_lines"]) == 1

    # 3. Missing rate -> unverifiable
    r_no_rate = verify_vision_quote_math([{"description": "Chiller", "quantity": "2", "amount": "1000"}])
    assert r_no_rate["status"] == "unverifiable" and len(r_no_rate["unverifiable_lines"]) == 1

    # 4. Multi-line qty string -> unverifiable
    r_ml = verify_vision_quote_math([{"description": "Pipe", "quantity": "360\n360", "unit_rate": "10", "amount": "3600"}])
    assert r_ml["status"] != "ok" and r_ml["verified"] is False

    # 5. Unparseable grand total -> verification_failed
    valid_items = [{"description": "Pump", "quantity": "4", "unit_rate": "250.00", "amount": "1000.00"}]
    r_bad_tot = verify_vision_quote_math(valid_items, printed_grand_total="TBC / N/A")
    assert r_bad_tot["status"] == "verification_failed" and r_bad_tot["verified"] is False

    # 6. Wrong grand total -> verification_failed
    r_wrong = verify_vision_quote_math(valid_items, printed_subtotal="1000.00", printed_vat="150.00", printed_grand_total="1250.00")
    assert r_wrong["status"] == "verification_failed" and r_wrong["summary_mismatches"]

    # 7. Valid arithmetic -> ok
    r_ok = verify_vision_quote_math(valid_items, printed_subtotal="1000.00", printed_vat="150.00", printed_grand_total="1150.00")
    assert r_ok["status"] == "ok" and r_ok["verified"] is True


# ---------------------------------------------------------------------------
# 3. Sheet-Name Collision Client BOQ Write-Back Torture
# ---------------------------------------------------------------------------

def test_excel_sheet_name_collisions_unique_ids_and_exact_writeback(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    boq_path = tmp_path / "colliding_boq.xlsx"
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # 4 colliding sheet-name pairs + 1 classic 319-vs-495 pair
    sheet_specs = [
        ("Electrical Area A", 10, Decimal("11.00")),       # 110
        ("Electrical Area B", 11, Decimal("19.00")),       # 209 -> pair sum = 319 (not 495!)
        ("Bill-1", 5, Decimal("12.50")),                   # 62.50
        ("Bill 1", 8, Decimal("20.00")),                   # 160.00
        ("أعمال الكهرباء", 4, Decimal("30.00")),           # 120.00
        ("أعمال الميكانيكا", 6, Decimal("45.00")),         # 270.00
        ("Superstructure_Tower_North", 3, Decimal("100.00")),  # 300.00
        ("Superstructure_Tower_South", 7, Decimal("50.00")),   # 350.00
    ]

    schema_sheets = []
    for sname, qty, _rate in sheet_specs:
        ws = wb.create_sheet(sname)
        ws.append(["Code", "Description", "Unit", "Qty", "Rate", "Amount"])
        ws.append(["01.01", f"Measured work in {sname}", "m2", qty, None, "=ROUND(D2*E2,2)"])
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
    ids = [r.master_boq_id for r in rep.rows if r.row_kind == "MEASURED_ITEM"]
    assert len(ids) == len(sheet_specs)
    assert len(set(ids)) == len(sheet_specs), f"Collision detected in master_boq_id: {ids}"

    rate_by_sheet = {sname: rate for sname, _qty, rate in sheet_specs}
    rates_map = {r.master_boq_id: rate_by_sheet[r.sheet_name] for r in rep.rows if r.row_kind == "MEASURED_ITEM"}

    out_path = tmp_path / "colliding_priced.xlsx"
    wb_res = writeback_rates_to_client_boq(boq_path, out_path, schema, rates_map)
    assert wb_res["status"] == "ok"
    assert wb_res["items_written"] == len(sheet_specs)
    assert wb_res["mutated_non_rate_cells_count"] == 0

    expected_total = sum(Decimal(qty) * rate for _s, qty, rate in sheet_specs)
    assert Decimal(wb_res["computed_measured_selling_total"]) == expected_total

    # Verify Electrical Area A/B exact 319 (not 495 from cross-sheet overwrite!)
    wb_out = openpyxl.load_workbook(out_path, data_only=False)
    a_rate = Decimal(str(wb_out["Electrical Area A"]["E2"].value))
    b_rate = Decimal(str(wb_out["Electrical Area B"]["E2"].value))
    assert a_rate == Decimal("11") and b_rate == Decimal("19")
    assert Decimal("10") * a_rate + Decimal("11") * b_rate == Decimal("319")
    for sname, _qty, rate in sheet_specs:
        assert Decimal(str(wb_out[sname]["E2"].value)) == rate
    wb_out.close()

    # Verify upfront duplicate master_boq_id guard fires BEFORE creating output workbook
    import qs_excel_engine as _qex
    from dataclasses import replace

    dup_rep = replace(rep, rows=[rep.rows[0], replace(rep.rows[1], master_boq_id=rep.rows[0].master_boq_id)])
    monkeypatch.setattr(_qex, "parse_boq_with_schema", lambda *_a, **_kw: dup_rep)
    dup_out = tmp_path / "dup_should_fail.xlsx"
    with pytest.raises(ValueError, match="DUPLICATE_MASTER_BOQ_ID"):
        writeback_rates_to_client_boq(boq_path, dup_out, schema, rates_map)
    assert not dup_out.exists()


# ---------------------------------------------------------------------------
# 4. Excel Formulas, Negative Audit, `to_decimal` & Truncated Probe Accuracy
# ---------------------------------------------------------------------------

def test_excel_zero_qty_sum_formula_unresolvable_rate_only_and_negative_audit(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "edge_boq.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bill_Main"
    ws.append(["Code", "Description", "Unit", "Qty", "Rate", "Amount"])
    ws.append(["A1", "Explicit zero quantity item", "m2", 0, None, None])
    ws.append(["A2", "Sub-item 1 for SUM", "m2", 40, 10, 400])
    ws.append(["A3", "Sub-item 2 for SUM", "m2", 60, 10, 600])
    ws.append(["A4", "Uncached SUM quantity item", "m2", "=SUM(D3:D4)", 25, None])
    ws.append(["A5", "Unresolvable INDIRECT qty formula", "m2", '=INDIRECT("D3")', None, None])
    ws.append(["A6", "Rate only blank qty item", "m2", None, None, None])
    ws.append(["A7", "Omission credit with wrong amount", "m2", -100, 50, -4000])
    ws.append(["A8", "Omission credit with exact amount", "m2", -100, 50, -5000])
    wb.save(xlsx_path)
    wb.close()

    schema = {
        "sheets": [
            {
                "sheet_name": "Bill_Main",
                "sheet_role": "BOQ_BILL",
                "header_row": 1,
                "data_start_row": 2,
                "columns": {"code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6},
                "discipline": "Civil",
            }
        ]
    }
    rep = parse_boq_with_schema(xlsx_path, schema)
    by_code = {r.item_code: r for r in rep.rows}

    assert by_code["A1"].row_kind == "MEASURED_ITEM" and by_code["A1"].quantity == "0"
    assert "ZERO_QUANTITY" in by_code["A1"].anomalies

    assert by_code["A4"].row_kind == "MEASURED_ITEM" and Decimal(by_code["A4"].quantity) == Decimal("100")

    assert by_code["A5"].row_kind == "MEASURED_ITEM" and by_code["A5"].quantity is None
    assert "UNCACHED_QTY_FORMULA" in by_code["A5"].anomalies

    assert by_code["A6"].row_kind == "RATE_ONLY" and by_code["A6"].quantity is None

    # Negative omission math error (-100 * 50 = -5000 != -4000) must be caught!
    assert any("MATH" in a or "MISMATCH" in a for a in by_code["A7"].anomalies) or any(
        d.get("row") == by_code["A7"].row_number for d in rep.formula_anomalies + rep.reconciliation_diagnostics
    )
    assert not any("MATH" in a or "MISMATCH" in a for a in by_code["A8"].anomalies)


def test_to_decimal_hardening_valid_and_rejected_tokens() -> None:
    # Each case carries the currency token(s) and decimal mark the Agent read from that document; nothing is assumed.
    valid_cases = [
        ("$1,250.50", ["$"], "auto", Decimal("1250.50")),
        ("SAR 45,000.00", ["SAR"], "auto", Decimal("45000.00")),
        ("12,500.75 EGP", ["EGP"], "auto", Decimal("12500.75")),
        ("ر.س 980.25", ["ر.س"], "auto", Decimal("980.25")),
        ("(1,250.50)", [], "auto", Decimal("-1250.50")),
        ("($2,500.00)", ["$"], "auto", Decimal("-2500.00")),
        ("1250.50-", [], "auto", Decimal("-1250.50")),
        ("SAR 1,250.50-", ["SAR"], "auto", Decimal("-1250.50")),
        ("1,250.50- EGP", ["EGP"], "auto", Decimal("-1250.50")),
        ("15%", [], "auto", Decimal("15")),
        ("1.5e6", [], "auto", Decimal("1500000")),
        ("€3.450,25", ["€"], "auto", Decimal("3450.25")),
        ("ج.م 15,000", ["ج.م"], "false", Decimal("15000")),
    ]
    for raw, tokens, mode, expected in valid_cases:
        got = to_decimal(raw, decimal_comma_mode=mode, currency_tokens=tokens)
        assert got == expected, f"to_decimal({raw!r}) -> {got!r}, expected {expected!r}"
        if tokens:
            # The same text with its token undeclared is refused, never stripped by a built-in list.
            assert to_decimal(raw, decimal_comma_mode=mode) is None, raw

    rejected_cases = [
        "Pour Mémoire",
        "100m2",
        "Item 10",
        "NaN",
        "Inf",
        "-Infinity",
        "360\n360",
        "--50",
        "SAR 15%",
        "Rate Only",
    ]
    for raw in rejected_cases:
        got = to_decimal(raw, decimal_comma_mode="auto", currency_tokens=["SAR"])
        assert got is None, f"to_decimal({raw!r}) should return None, got {got!r}"


def test_probe_workbook_structure_truncated_scan_tail_accuracy(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "tall_boq.xlsx"
    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet("Tall_Bill")
    ws.append(["Code", "Description", "Unit", "Qty"])
    for i in range(1, 3501):
        ws.append([f"I-{i:04d}", f"Item row {i}", "m2", i])
    wb.save(xlsx_path)

    probe = probe_workbook_structure(xlsx_path)
    sh = probe["sheets"][0]
    assert sh["max_row"] == 3501
    assert sh["non_empty_rows_count"] == 3501
    assert sh["truncated_scan"] is True
    assert sh["scanned_rows_cap"] == 3000
    assert sh["bottom_rows"][-1]["row"] == 3501


# ---------------------------------------------------------------------------
# 5. Commercial Closer Penny Reconciliation & Payment Lag > Duration Edge Case
# ---------------------------------------------------------------------------

CLOSER = "contractor/skills/commercial-closer/scripts/close_tender_and_writeback.py"


def _src(value, locator="Appendix to Tender"):
    return {"value": value, "source": {"type": "document", "file": "Tender.pdf", "locator": locator}}


def _closer_terms(duration: int, profile: list[str], *, adv: str, ret: str, lag: int, coc: str) -> dict:
    terms = {
        "progress_profile_pct": _src(profile, "Programme cash-flow forecast"),
        "cost_payment_lag_months": _src(0, "Engineer: costs paid in the month incurred"),
        "advance_payment_pct": _src(adv, "Clause 14.2"),
        "retention_pct": _src(ret, "Clause 14.3(c)"),
        "payment_lag_months": _src(lag, "Clause 14.7"),
        "annual_cost_of_capital_pct": _src(coc, "Engineer: finance cost"),
        "interest_method": _src("nominal_annual_div_12_simple", "Engineer: finance cost"),
        "preliminaries_outflow_profile": _src("progress_profile", "Engineer"),
    }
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
    return terms


def test_commercial_closer_1200_fractional_items_zero_drift_and_lag_gt_duration(tmp_path: Path, recalc_status: str) -> None:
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
    rounding = {
        "rate_rounding_decimals": _src(2, "Form of Tender"),
        "rate_rounding_mode": _src("ROUND_HALF_UP", "Form of Tender"),
        "amount_rounding_mode": _src("ROUND_HALF_UP", "Bill =ROUND(D*E,2)"),
        "amount_rounding_decimals": _src(2, "Bill =ROUND(D*E,2)"),
        "rounding_drift_policy": _src("absorb_by_rate_adjustment", "Engineer"),
    }
    cfg = {
        "project_name": "Fractional Reconciliation Test",
        "duration_months": _src(12),
        "ohp_markup_pct": _src("11.25"),
        "ohp_base": _src("cost_incl_financing"),
        "risk_contingency_pct": _src("3.5"),
        "risk_base": _src("dry_plus_preliminaries"),
        "markup_spread_method": _src("uniform"),
        "cashflow_terms": {
            **_closer_terms(12, ["4", "6", "8", "9", "10", "11", "11", "10", "9", "8", "8", "6"],
                            adv="10", ret="5", lag=2, coc="9.5"),
            "risk_contingency_in_cost_outflow": _src(True, "Engineer"),
        },
        "preliminaries": _src([{"code": "P-01", "description": "Site Staff", "unit": "mth", "quantity": "12", "unit_rate": "8500"}]),
        "dry_cost_items": _src(items, "Master_Dry_Cost_Workbook.xlsx Dry_Cost"),
        **rounding,
    }
    res = json.loads(
        _cli(
            CLOSER,
            ["--config-json", str(_write_json(tmp_path / "c1200.json", cfg)), "--out-settlement", str(tmp_path / "s1200.xlsx")],
        ).stdout
    )
    assert Decimal(res["rounding_variance"]) == Decimal("0.00")
    assert res["rounded_measured_selling_sum"] == res["target_measured_selling_sum"]
    assert res["settlement_formula_verification"]["status"] == recalc_status

    # Zero-markup & payment_lag_months (6) > duration_months (3)
    cfg_lag = {
        "project_name": "Zero Markup Lag Edge",
        "duration_months": _src(3),
        "ohp_markup_pct": _src("0"),
        "risk_contingency_pct": _src("0"),
        "markup_spread_method": _src("uniform"),
        "cashflow_terms": _closer_terms(3, ["30", "40", "30"], adv="0", ret="10", lag=6, coc="12"),
        "preliminaries": _src([], "Engineer: no separate preliminaries"),
        "dry_cost_items": _src([
            {"master_boq_id": "M1", "item_code": "01", "description": "Concrete", "row_kind": "MEASURED_ITEM", "unit": "m3", "quantity": "10", "dry_unit_rate": "250.00"},
            {"master_boq_id": "M2", "item_code": "02", "description": "Rebar", "row_kind": "MEASURED_ITEM", "unit": "t", "quantity": "7", "dry_unit_rate": "3100.00"},
            {"master_boq_id": "M3", "item_code": "03", "description": "Mobilization", "row_kind": "MEASURED_ITEM", "unit": "LS", "quantity": "1", "dry_unit_rate": "1500.00"},
        ]),
        **rounding,
    }
    res_lag = json.loads(
        _cli(
            CLOSER,
            ["--config-json", str(_write_json(tmp_path / "clag.json", cfg_lag)), "--out-settlement", str(tmp_path / "slag.xlsx")],
        ).stdout
    )
    assert Decimal(res_lag["rounding_variance"]) == Decimal("0.00")
    assert Decimal(res_lag["net_financing_cost"]) > Decimal("0.00")
    assert res_lag["settlement_formula_verification"]["status"] == recalc_status


# ---------------------------------------------------------------------------
# 6. Bid Leveler Strict Zero-Assumption Gates
# ---------------------------------------------------------------------------

LEVELER = "contractor/skills/bid-leveler/scripts/audit_and_level_bids.py"


def _lv_bidder(name: str, ccy: str, quoted: list, *, fx=None, vat=False, vat_pct=None) -> dict:
    """A bidder whose commercial basis is cited from its own quotation (every field is a Fact)."""
    b = {
        "name": name,
        "currency": _src(ccy, f"{name} quotation, cover page"),
        "prices_include_vat": _src(vat, f"{name} quotation, price basis"),
        "confirmed_exclusions_loading": _src("0", "Engineer: no excluded scope"),
        "confirmed_financing_loading": _src("0", "Engineer: payment terms as tender"),
        "quote_units_match_boq": _src(True, f"{name} quotation, unit column"),
        "quoted_items": quoted,
    }
    if fx is not None:
        b["fx_to_base"] = fx
    if vat_pct is not None:
        b["vat_rate_pct"] = vat_pct
    return b


def _lv_cfg(bidders: list, strategy: str = "MAX_PEER", **extra) -> dict:
    return {"package_code": "WP", "base_currency": _src("SAR", "Form of Tender"),
            "plug_rate_strategy": _src(strategy, "Engineer"), "boq_items": [
                {"master_boq_id": "B1", "item_code": "01", "description": "Pipe", "unit": "m", "quantity": "100"},
                {"master_boq_id": "B2", "item_code": "02", "description": "Included fitting", "unit": "Nr", "quantity": "20"},
            ], "bidders": bidders, **extra}


def test_bid_leveler_strict_fx_vat_zero_rate_and_custom_plug_gates(tmp_path: Path) -> None:
    two = [{"master_boq_id": "B1", "raw_rate": "10"}, {"master_boq_id": "B2", "raw_rate": "5"}]

    def ask(cfg: dict, name: str) -> str:
        proc = _cli(LEVELER, ["--input-json", str(_write_json(tmp_path / f"{name}.json", cfg)), "--out", str(tmp_path / f"{name}.xlsx")], expect_code=3)
        return json.loads(proc.stdout)["ask_now"]["field"]

    # 1. Bidder currency differs from the base currency and no FX is cited -> one question naming that FX
    assert ask(_lv_cfg([_lv_bidder("EuroCo", "EUR", two)]), "fx") == "bidders[EuroCo].fx_to_base"
    # 2. Explicit null / zero / bare FX -> refused
    assert ask(_lv_cfg([_lv_bidder("EuroCo", "EUR", two, fx=None) | {"fx_to_base": None}]), "fxn") == "bidders[EuroCo].fx_to_base"
    assert ask(_lv_cfg([_lv_bidder("EuroCo", "EUR", two, fx=_src("0", "Treasury rate"))]), "fx0") == "bidders[EuroCo].fx_to_base"
    assert ask(_lv_cfg([_lv_bidder("EuroCo", "EUR", two, fx="4.1")]), "fxb") == "bidders[EuroCo].fx_to_base"
    # 3. Prices include VAT but the rate is not cited -> asked (no silent VAT rate)
    assert ask(_lv_cfg([_lv_bidder("VatCo", "SAR", two, vat=True)]), "vat") == "bidders[VatCo].vat_rate_pct"

    # 4. A 0 rate transcribed from the quote is levelled as 0, not plugged
    cfg_zero = _lv_cfg([
        _lv_bidder("ZeroOkCo", "SAR", [{"master_boq_id": "B1", "raw_rate": "100"}, {"master_boq_id": "B2", "raw_rate": "0"}]),
        _lv_bidder("PeerCo", "SAR", [{"master_boq_id": "B1", "raw_rate": "110"}, {"master_boq_id": "B2", "raw_rate": "50"}]),
    ])
    res_zero = json.loads(
        _cli(LEVELER, ["--input-json", str(_write_json(tmp_path / "zero.json", cfg_zero)), "--out", str(tmp_path / "zero.xlsx")]).stdout
    )
    assert res_zero["plugged_items_log"] == [], "Confirmed 0 rate must NOT be plugged!"
    z_entry = next(b for b in res_zero["leveled_ranking"] if b["bidder"] == "ZeroOkCo")
    assert Decimal(z_entry["base_with_plugs"]) == Decimal("10000")

    # 5. CUSTOM plug: negative or bare plug rates are refused and asked for that line
    one = [{"master_boq_id": "B1", "raw_rate": "10"}]
    assert ask(_lv_cfg([_lv_bidder("A", "SAR", one)], "CUSTOM", custom_plug_rates={"B2": _src("-25", "Engineer")}), "pneg") == "custom_plug_rates.B2"
    assert ask(_lv_cfg([_lv_bidder("A", "SAR", one)], "CUSTOM", custom_plug_rates={"B2": "25"}), "pbare") == "custom_plug_rates.B2"


# ---------------------------------------------------------------------------
# 7. BOQ Packager Atomic Rollback
# ---------------------------------------------------------------------------

PACKAGER = "contractor/skills/boq-packager/scripts/generate_rfq_packages.py"


def test_boq_packager_atomic_rollback_leaves_zero_files_on_failure(tmp_path: Path) -> None:
    boq_path = tmp_path / "clean_boq.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bill_1"
    ws.append(["Code", "Description", "Unit", "Qty", "Rate", "Amount"])
    ws.append(["01", "Excavation", "m3", 100, None, None])
    ws.append(["02", "Concrete", "m3", 50, None, None])
    wb.save(boq_path)
    wb.close()

    schema = {
        "sheets": [
            {
                "sheet_name": "Bill_1",
                "sheet_role": "BOQ_BILL",
                "header_row": 1,
                "data_start_row": 2,
                "columns": {"code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6},
                "discipline": "Civil",
            }
        ]
    }
    rep = parse_boq_with_schema(boq_path, schema)
    id1, id2 = [r.master_boq_id for r in rep.rows if r.row_kind == "MEASURED_ITEM"]
    schema_file = _write_json(tmp_path / "schema.json", schema)

    base_att = {"value": {"Temporary power": "By Main Contractor"}, "source": {"type": "engineer", "question": "Who provides each site attendance?", "answer": "as listed", "confirmed_at": "2026-12-06T10:00:00Z"}}

    # Case A: Package 2 references unknown master_boq_id -> exit 3, 0 files written
    out_a = tmp_path / "out_unknown"
    plan_a = {
        "attendance_matrix": base_att,
        "packages": [
            {"package_code": "WP-01", "package_name": "Earthworks", "procurement_mode": "SUBCONTRACT_SUPPLY_APPLY", "master_boq_ids": [id1]},
            {"package_code": "WP-02", "package_name": "Concrete", "procurement_mode": "SUBCONTRACT_SUPPLY_APPLY", "master_boq_ids": [id2, "BOQ-NONEXISTENT-R9999"]},
        ],
    }
    _cli(PACKAGER, ["--boq", str(boq_path), "--schema-json", str(schema_file), "--plan-json", str(_write_json(tmp_path / "pa.json", plan_a)), "--out-dir", str(out_a)], expect_code=3)
    assert not out_a.exists() or list(out_a.iterdir()) == [], "Package 1 RFQ must NOT leak on Package 2 unknown ID failure!"

    # Case B: Package 2 duplicates id1 -> exit 3, 0 files written
    out_b = tmp_path / "out_dup"
    plan_b = {
        "attendance_matrix": base_att,
        "packages": [
            {"package_code": "WP-01", "package_name": "Earthworks", "procurement_mode": "SUBCONTRACT_SUPPLY_APPLY", "master_boq_ids": [id1]},
            {"package_code": "WP-02", "package_name": "Concrete", "procurement_mode": "SUBCONTRACT_SUPPLY_APPLY", "master_boq_ids": [id1, id2]},
        ],
    }
    _cli(PACKAGER, ["--boq", str(boq_path), "--schema-json", str(schema_file), "--plan-json", str(_write_json(tmp_path / "pb.json", plan_b)), "--out-dir", str(out_b)], expect_code=3)
    assert not out_b.exists() or list(out_b.iterdir()) == []

    # Case C: Missing id2 (conservation failure) -> exit 3 with the Make-vs-Buy question, 0 files written
    out_c = tmp_path / "out_cons"
    plan_c = {
        "attendance_matrix": base_att,
        "packages": [
            {"package_code": "WP-01", "package_name": "Earthworks", "procurement_mode": "SUBCONTRACT_SUPPLY_APPLY", "master_boq_ids": [id1]},
        ],
    }
    _cli(PACKAGER, ["--boq", str(boq_path), "--schema-json", str(schema_file), "--plan-json", str(_write_json(tmp_path / "pc.json", plan_c)), "--out-dir", str(out_c)], expect_code=3)
    assert not out_c.exists() or list(out_c.iterdir()) == []


# ---------------------------------------------------------------------------
# 8. PQS Auditor (`veryHidden` + Hardcoded PTE Amount) & Tender Evaluation
# ---------------------------------------------------------------------------

PQS_AUDIT = "consultant/skills/pte-and-boq-auditor/scripts/audit_unpriced_boq_and_pte.py"
TER_EVAL = "consultant/skills/tender-evaluation-report/scripts/evaluate_contractor_tenders.py"
_DOC = {"type": "document", "file": "Tender_Docs.pdf", "locator": "Form of Tender"}
_ENG = {"type": "engineer", "question": "Remove the hidden sheets before issue?", "answer": "Yes, remove them", "confirmed_at": "2026-12-06T10:00:00Z"}


def _fact(value: Any, source: dict[str, Any] = _DOC) -> dict[str, Any]:
    return {"value": value, "source": source}


def test_pqs_auditor_strips_veryhidden_and_hardcoded_pte_amounts_preserving_formulas_and_ps(tmp_path: Path) -> None:
    boq_path = tmp_path / "leaky_pte.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bill_A"
    ws.append(["Code", "Description", "Unit", "Qty", "Rate", "Amount"])
    ws.append(["01", "Concrete grade C40", "m3", 100, 350, 35000])                  # leaked hardcoded rate + amount
    ws.append(["02", "Steel reinforcement", "t", 10, None, 42000])                 # leaked hardcoded amount ONLY
    ws.append(["03", "Formwork", "m2", 200, None, "=ROUND(D4*E4,2)"])              # clean live formula (must survive!)
    ws.append(["04", "Provisional Sum for utility diversion", "PS", 1, None, 50000])  # Provisional Sum (must survive!)

    ws_sec = wb.create_sheet("Secret_IPC_Backup")
    ws_sec.append(["Confidential PTE Total", 127000])
    ws_sec.sheet_state = "veryHidden"
    wb.save(boq_path)
    wb.close()

    schema = {
        "sheets": [
            {
                "sheet_name": "Bill_A",
                "sheet_role": "BOQ_BILL",
                "header_row": 1,
                "data_start_row": 2,
                "columns": {"code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6},
                "discipline": "Civil",
                "row_semantics": {"provisional_phrases": ["provisional sum"]},
            }
        ],
    }
    clean_out = tmp_path / "sanitized_boq.xlsx"
    sc = str(_write_json(tmp_path / "sc.json", schema))
    # Removing a hidden sheet is the Engineer's decision, never automatic: without it the auditor stops and asks.
    env = json.loads(_cli(PQS_AUDIT, ["--boq", str(boq_path), "--schema-json", sc, "--export-clean-unpriced", str(clean_out)], expect_code=3).stdout)
    assert env["ask_now"]["field"] == "hidden_sheet_decisions" and not clean_out.exists()
    facts = _write_json(tmp_path / "facts.json", {"hidden_sheet_decisions": _fact({"Secret_IPC_Backup": "remove"}, _ENG),
                                                  "clear_bound_rate_and_amount_values": _fact(True, _ENG)})
    res = json.loads(
        _cli(
            PQS_AUDIT,
            ["--boq", str(boq_path), "--schema-json", sc, "--export-clean-unpriced", str(clean_out), "--facts-json", str(facts)],
        ).stdout
    )
    assert res["publication_ready_as_is"] is False
    assert "Secret_IPC_Backup" in res["hidden_sheets_detected_leak_risk"]
    assert res["removed_hidden_sheets_count"] == 1
    assert res["leaked_pte_amounts_detected"] == 2

    wb_clean = openpyxl.load_workbook(clean_out, data_only=False)
    assert wb_clean.sheetnames == ["Bill_A"]
    wsc = wb_clean["Bill_A"]
    assert wsc["E2"].value is None and wsc["F2"].value is None
    assert wsc["F3"].value is None
    assert wsc["F4"].value == "=ROUND(D4*E4,2)"
    assert wsc["F5"].value == 50000
    wb_clean.close()


def test_tender_evaluation_rejects_bad_discount_and_marks_incomplete_unranked(tmp_path: Path) -> None:
    na = _fact("not_applied", _ENG)
    # Rule-type facts cite the words of the rule (a clause), never just a form or a printed figure.
    rule = {"type": "document", "file": "Tender_Docs.pdf", "locator": "Instructions to Tenderers, Clause 31.3"}
    base_cfg = {
        "rounding": {"minor_unit_decimals": _fact(2), "mode": _fact("half_up", rule)},
        "extension_rounding": _fact("line", rule),
        "provisional_sum_total": _fact("1000"),
        "unbalanced_reference": _fact("pte", rule),
        "unbalanced_rate_ratio_limit": na,
        "unbalanced_low_ratio_limit": na,
        "frontload_share_delta_limit_pct": na,
        "abnormally_low_pct_of_pte": na,
        "pte_items": [
            {"master_boq_id": "I1", "pricing_basis": "measured", "quantity": "100", "pte_unit_rate": "50", "source": _DOC},
            {"master_boq_id": "I2", "pricing_basis": "measured", "quantity": "10", "pte_unit_rate": "1000", "source": _DOC},
        ],
        "contractors": [
            {"name": "Complete_A", "discount_pct": "5", "discount_applies_to_provisional_sum": False,
             "submitted_rates": {"I1": "52", "I2": "990"}, "source": _DOC},
            {"name": "Cheaper_Incomplete", "discount_pct": "0", "submitted_rates": {"I1": "35"}, "source": _DOC},
        ],
    }

    # Reject 110% and negative discount_pct -> exit 3
    for bad_disc in ("110", "-5", "100"):
        bad_cfg = {**base_cfg, "contractors": [{**base_cfg["contractors"][0], "discount_pct": bad_disc}]}
        _cli(TER_EVAL, ["--config-json", str(_write_json(tmp_path / f"d_{bad_disc}.json", bad_cfg)), "--out", str(tmp_path / f"d_{bad_disc}.xlsx")], expect_code=3)

    out_xlsx = tmp_path / "ter.xlsx"
    res = json.loads(_cli(TER_EVAL, ["--config-json", str(_write_json(tmp_path / "ter.json", base_cfg)), "--out", str(out_xlsx)]).stdout)
    assert res["lowest_corrected_bidder"] == "Complete_A"
    assert res["incomplete_bidders_not_rankable"] == ["Cheaper_Incomplete"]

    wb = openpyxl.load_workbook(out_xlsx, data_only=False)
    ws = wb["PQS_Tender_Evaluation"]
    rank_by_contractor = {ws.cell(r, 2).value: ws.cell(r, 1).value for r in range(2, ws.max_row + 1) if ws.cell(r, 2).value}
    assert rank_by_contractor["Complete_A"] == 1
    assert rank_by_contractor["Cheaper_Incomplete"] == "UNRANKED"
    wb.close()


# ---------------------------------------------------------------------------
# 9. DXF `$INSUNITS` + Bulge Arc Semicircle & Multi-line IFC STEP-21 Streaming
# ---------------------------------------------------------------------------

def test_dxf_insunits_mm_scaling_and_lwpolyline_bulge_semicircle(tmp_path: Path) -> None:
    # A: Millimeters ($INSUNITS=4) -> meters & m2
    mm_dxf = tmp_path / "mm_plan.dxf"
    doc_mm = ezdxf.new("R2010")
    doc_mm.header["$INSUNITS"] = 4
    msp = doc_mm.modelspace()
    msp.add_line((0, 0), (5000, 0), dxfattribs={"layer": "A-WALL"})  # 5000mm = 5.0m
    msp.add_lwpolyline([(0, 0), (4000, 0), (4000, 3000), (0, 3000)], close=True, dxfattribs={"layer": "A-ROOM"})  # 12.0 m2
    doc_mm.saveas(mm_dxf)

    probe_mm = probe_dxf_structure(mm_dxf)
    assert probe_mm["insunits_code"] == 4
    assert probe_mm["insunits_name"] == "Millimeters"
    assert abs(probe_mm["unit_scale_to_meters"] - 0.001) < 1e-9

    nodes_mm, _ = parse_dxf_drawing(mm_dxf, discipline="Architectural", drawing_code="A-101")
    meta_mm = nodes_mm[0].metadata
    assert Decimal(meta_mm["layer_qto_summary"]["A-WALL"]["open_linear_length"]) == Decimal("5.0000")
    assert Decimal(meta_mm["layer_qto_summary"]["A-ROOM"]["closed_area"]) == Decimal("12.0000")
    assert Decimal(meta_mm["layer_qto_summary"]["A-ROOM"]["closed_perimeter"]) == Decimal("14.0000")

    # B: LWPOLYLINE bulge semicircle (diameter=200, bulge=1.0 -> arc length = 100*pi = 314.1593, area = 0.5*pi*100^2 = 15707.9633)
    bulge_dxf = tmp_path / "bulge_semicircle.dxf"
    doc_b = ezdxf.new("R2010")
    doc_b.header["$INSUNITS"] = 0  # Unitless: no metre assumption, geometry stays in drawing units (raw_*)
    msp_b = doc_b.modelspace()
    msp_b.add_lwpolyline([(0, 0, 0, 0, 1.0), (200, 0, 0, 0, 0.0)], close=False, dxfattribs={"layer": "OPEN-ARC"})
    msp_b.add_lwpolyline([(0, 0, 0, 0, 1.0), (200, 0, 0, 0, 0.0)], close=True, dxfattribs={"layer": "CLOSED-SEMI"})
    doc_b.saveas(bulge_dxf)

    nodes_b, _ = parse_dxf_drawing(bulge_dxf, discipline="Civil", drawing_code="C-101")
    lq_b = nodes_b[0].metadata["layer_qto_summary"]
    assert nodes_b[0].metadata["unit_scale_to_meters"] is None
    assert lq_b["OPEN-ARC"]["open_linear_length"] is None  # strict rule: never silently scale 1.0
    open_len = Decimal(lq_b["OPEN-ARC"]["raw_open_linear_length"])
    closed_area = Decimal(lq_b["CLOSED-SEMI"]["raw_closed_area"])
    closed_perim = Decimal(lq_b["CLOSED-SEMI"]["raw_closed_perimeter"])
    assert abs(open_len - Decimal("314.1593")) <= Decimal("0.01")
    assert abs(closed_area - Decimal("15707.9633")) <= Decimal("0.05")
    assert abs(closed_perim - Decimal("514.1593")) <= Decimal("0.01")


def test_ifc_multiline_step21_streaming_with_comments_and_escaped_quotes(tmp_path: Path) -> None:
    ifc_path = tmp_path / "multiline.ifc"
    ifc_path.write_text(
        "\n".join(
            [
                "ISO-10303-21;",
                "HEADER;",
                "FILE_SCHEMA(('IFC4'));",
                "ENDSEC;",
                "DATA;",
                "/* multi-line entity with embedded ; and '' escape */",
                "#10 = IFCWALL(",
                "  '2O2Fr$t4X7Zf8NOew3FLOH',",
                "  $,",
                "  'Core Wall; Fire ''2HR'' Rated',",
                "  'Concrete 250mm',",
                "  $,$,$,$",
                ");",
                "#20 = IFCSLAB(",
                "  '3P3Gs$u5Y8Ag9OPfx4GMPI',",
                "  $,",
                "  'Podium Slab Level 01',",
                "  'PT Slab 300mm',",
                "  $,$,$,$",
                ");",
                "ENDSEC;",
                "END-ISO-10303-21;",
            ]
        ),
        encoding="utf-8",
    )
    probe = probe_ifc_structure(ifc_path)
    assert probe["entity_class_counts"].get("IFCWALL") == 1
    assert probe["entity_class_counts"].get("IFCSLAB") == 1

    nodes = list(stream_parse_ifc(ifc_path, discipline="Structural"))
    titles = [n.title for n in nodes]
    assert len(nodes) == 2
    assert any("Core Wall; Fire '2HR' Rated" in t for t in titles)
    assert any("Podium Slab Level 01" in t for t in titles)


# ---------------------------------------------------------------------------
# 10. Schedule DCMA-14 Torture & Legacy XER Auto-Decode
# ---------------------------------------------------------------------------

def test_xer_arabic_cp1256_and_western_cp1252_auto_decode(tmp_path: Path) -> None:
    def _make_xer(task_name_1: str, task_name_2: str) -> str:
        return "\n".join(
            [
                "ERMHDR\t20.12\t2026-12-01\tProject\tadmin\tCharterQS\tdb\tPM\tSAR",
                "%T\tPROJECT",
                "%F\tproj_id\tproj_short_name",
                "%R\t1\tP1",
                "%T\tCALENDAR",
                "%F\tclndr_id\tclndr_name\tday_hr_cnt",
                "%R\t1\tStd\t8",
                "%T\tTASK",
                "%F\ttask_id\twbs_id\tclndr_id\ttask_code\ttask_name\ttask_type\ttarget_drtn_hr_cnt\tremain_drtn_hr_cnt\ttotal_float_hr_cnt\tcstr_type\tearly_start_date\tearly_end_date",
                f"%R\t10\t1\t1\tA10\t{task_name_1}\tTT_Task\t80\t80\t0\t\t2026-01-01\t2026-01-12",
                f"%R\t20\t1\t1\tA20\t{task_name_2}\tTT_Task\t80\t80\t0\t\t2026-01-13\t2026-01-24",
                "%T\tTASKPRED",
                "%F\ttask_pred_id\ttask_id\tpred_task_id\tpred_type\tlag_hr_cnt",
                "%R\t1\t20\t10\tPR_FS\t0",
                "%E",
            ]
        )

    ar_xer = tmp_path / "arabic_cp1256.xer"
    ar_xer.write_bytes(_make_xer("أعمال الخرسانة المسلحة للأساسات", "توريد وتركيب التشطيبات المعمارية").encode("cp1256"))
    res_ar = parse_xer_file(ar_xer)
    ar_names = [a["activity_name"] for a in res_ar["activities"]]
    assert "أعمال الخرسانة المسلحة للأساسات" in ar_names
    assert "توريد وتركيب التشطيبات المعمارية" in ar_names

    west_xer = tmp_path / "western_cp1252.xer"
    west_xer.write_bytes(_make_xer("Béton armé Ø16mm – Façade", "Maçonnerie extérieure étage").encode("cp1252"))
    res_w = parse_xer_file(west_xer)
    w_names = [a["activity_name"] for a in res_w["activities"]]
    assert "Béton armé Ø16mm – Façade" in w_names
    assert "Maçonnerie extérieure étage" in w_names


def _sched_facts() -> dict:
    """Assessment facts cited from a fixture standard; the engine holds no threshold of its own."""
    std = {"type": "document", "file": "Fixture_Schedule_Standard.pdf", "locator": "Table 1"}
    return {
        "assessment_standard": {"value": "Fixture standard", "source": std},
        "definitions": {
            "hard_constraint_types": {"value": ["CS_MSO", "CS_MEO"], "source": std},
            "zero_duration_task_is_milestone": {"value": False, "source": std},
            "exempt_one_open_start_and_one_open_finish": {"value": False, "source": std},
        },
        "thresholds": {k.split(".", 1)[1]: {"value": 0 if kind == "int" else "5", "source": std}
                       for k, kind, *_ in ASSESSMENT_THRESHOLDS},
    }


def test_schedule_dcma14_empty_cycle_and_dangling_predecessor_gates(tmp_path: Path) -> None:
    # Loops, dangling links and an empty file make any assessment NOT_ASSESSABLE (never a PASS).
    # 1. Empty MSP XML
    empty_xml = tmp_path / "empty.xml"
    empty_xml.write_text(
        '<?xml version="1.0" encoding="UTF-8"?><Project xmlns="http://schemas.microsoft.com/project"><Name>Empty</Name><Tasks></Tasks></Project>',
        encoding="utf-8",
    )
    res_empty = parse_msp_xml_file(empty_xml)
    assert res_empty["dcma_14_health"]["empty_schedule"] is True
    out = assess_schedule_quality(res_empty, _sched_facts())
    assert out["overall"] == "NOT_ASSESSABLE" and "empty_schedule" in out["integrity_issues"]

    # 2. Cyclic XER (10 -> 20 -> 30 -> 10, plus downstream non-cyclic 40)
    cyc_xer = tmp_path / "cyclic.xer"
    cyc_xer.write_text(
        "\n".join(
            [
                "ERMHDR\t20.12\t2026-12-01\tProject\tadmin\tCharterQS\tdb\tPM\tUSD",
                "%T\tCALENDAR",
                "%F\tclndr_id\tclndr_name\tday_hr_cnt",
                "%R\t1\tStd\t8",
                "%T\tTASK",
                "%F\ttask_id\twbs_id\tclndr_id\ttask_code\ttask_name\ttask_type\ttarget_drtn_hr_cnt\tremain_drtn_hr_cnt\ttotal_float_hr_cnt\tcstr_type\tearly_start_date\tearly_end_date",
                "%R\t10\t1\t1\tC1\tAct 1\tTT_Task\t40\t40\t0\t\t2026-01-01\t2026-01-05",
                "%R\t20\t1\t1\tC2\tAct 2\tTT_Task\t40\t40\t0\t\t2026-01-06\t2026-01-10",
                "%R\t30\t1\t1\tC3\tAct 3\tTT_Task\t40\t40\t0\t\t2026-01-11\t2026-01-15",
                "%R\t40\t1\t1\tTAIL\tDownstream Tail\tTT_Task\t40\t40\t0\t\t2026-01-16\t2026-01-20",
                "%T\tTASKPRED",
                "%F\ttask_pred_id\ttask_id\tpred_task_id\tpred_type\tlag_hr_cnt",
                "%R\t1\t20\t10\tPR_FS\t0",
                "%R\t2\t30\t20\tPR_FS\t0",
                "%R\t3\t10\t30\tPR_FS\t0",
                "%R\t4\t40\t30\tPR_FS\t0",
                "%E",
            ]
        ),
        encoding="utf-8",
    )
    res_cyc_xer = parse_xer_file(cyc_xer)
    assert res_cyc_xer["dcma_14_health"]["cycle_count"] >= 1
    assert "logic_loops" in assess_schedule_quality(res_cyc_xer, _sched_facts())["integrity_issues"]
    assert set(res_cyc_xer["dcma_14_health"]["cyclic_activity_ids"]) == {"C1", "C2", "C3"}

    # 3. Cyclic + dangling predecessor MSP XML
    cyc_xml = tmp_path / "cyclic_dangling.xml"
    cyc_xml.write_text(
        """<?xml version="1.0" encoding="UTF-8"?>
<Project xmlns="http://schemas.microsoft.com/project">
  <Name>CyclicBroken</Name>
  <Tasks>
    <Task><UID>1</UID><Name>T1</Name><Summary>0</Summary><Milestone>0</Milestone><Duration>PT40H0M0S</Duration>
      <PredecessorLink><PredecessorUID>2</PredecessorUID><Type>1</Type></PredecessorLink>
    </Task>
    <Task><UID>2</UID><Name>T2</Name><Summary>0</Summary><Milestone>0</Milestone><Duration>PT40H0M0S</Duration>
      <PredecessorLink><PredecessorUID>1</PredecessorUID><Type>1</Type></PredecessorLink>
      <PredecessorLink><PredecessorUID>999</PredecessorUID><Type>1</Type></PredecessorLink>
    </Task>
  </Tasks>
</Project>""",
        encoding="utf-8",
    )
    res_cyc_xml = parse_msp_xml_file(cyc_xml)
    assert res_cyc_xml["dcma_14_health"]["cycle_count"] >= 1
    assert res_cyc_xml["dcma_14_health"]["broken_links_count"] >= 1
    out = assess_schedule_quality(res_cyc_xml, _sched_facts())
    assert out["overall"] == "NOT_ASSESSABLE" and {"logic_loops", "dangling_links"} <= set(out["integrity_issues"])

    # 4. Dangling predecessor only in XER
    dang_xer = tmp_path / "dangling.xer"
    dang_xer.write_text(
        "\n".join(
            [
                "ERMHDR\t20.12\t2026-12-01\tProject\tadmin\tCharterQS\tdb\tPM\tUSD",
                "%T\tCALENDAR",
                "%F\tclndr_id\tclndr_name\tday_hr_cnt",
                "%R\t1\tStd\t8",
                "%T\tTASK",
                "%F\ttask_id\twbs_id\tclndr_id\ttask_code\ttask_name\ttask_type\tstatus_code\ttarget_drtn_hr_cnt\tremain_drtn_hr_cnt\ttotal_float_hr_cnt\tcstr_type\trestart_date\treend_date",
                "%R\t10\t1\t1\tS1\tStart\tTT_Mile\tTK_NotStart\t0\t0\t0\t\t2026-01-01\t2026-01-01",
                "%R\t20\t1\t1\tT1\tWork\tTT_Task\tTK_NotStart\t40\t40\t0\t\t2026-01-02\t2026-01-06",
                "%R\t30\t1\t1\tF1\tFinish\tTT_FinMile\tTK_NotStart\t0\t0\t0\t\t2026-01-07\t2026-01-07",
                "%T\tTASKPRED",
                "%F\ttask_pred_id\ttask_id\tpred_task_id\tpred_type\tlag_hr_cnt",
                "%R\t1\t20\t10\tPR_FS\t0",
                "%R\t2\t30\t20\tPR_FS\t0",
                "%R\t3\t20\t99999\tPR_FS\t0",
                "%E",
            ]
        ),
        encoding="utf-8",
    )
    res_dang = parse_xer_file(dang_xer)
    assert res_dang["dcma_14_health"]["broken_links_count"] == 1
    out = assess_schedule_quality(res_dang, _sched_facts())
    assert out["overall"] == "NOT_ASSESSABLE" and out["integrity_issues"] == ["dangling_links"]


# ---------------------------------------------------------------------------
# 11. Bilingual Arabic & Paraphrased English Skill Routing + OOD Rejection
# ---------------------------------------------------------------------------

def _build_tfidf_router() -> tuple[dict[str, dict[str, float]], dict[str, dict[str, float]], Any]:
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
        for t in set(toks):
            df[t] += 1

    def vec(toks: list[str]) -> dict[str, float]:
        tf = Counter(toks)
        v = {t: (cnt / max(1, len(toks))) * (math.log((n_docs + 1) / (df[t] + 1)) + 1.0) for t, cnt in tf.items()}
        norm = math.sqrt(sum(val * val for val in v.values())) or 1.0
        return {t: val / norm for t, val in v.items()}

    return {k: vec(v) for k, v in docs.items()}, {k: vec(v) for k, v in descs.items()}, vec


def _cos(v1: dict[str, float], v2: dict[str, float]) -> float:
    return sum(val * v2.get(k, 0.0) for k, val in v1.items())


def test_bilingual_arabic_english_routing_and_ood_rejection_smoke() -> None:
    skill_vecs, desc_vecs, vec_fn = _build_tfidf_router()
    assert len(skill_vecs) == len(list(REPO_ROOT.glob("*/skills/*/SKILL.md")))

    # Pairwise description similarity gate < 0.50
    names = sorted(desc_vecs.keys())
    max_pair_sim = max(
        _cos(desc_vecs[names[i]], desc_vecs[names[j]])
        for i in range(len(names))
        for j in range(i + 1, len(names))
    )
    assert max_pair_sim < 0.50, f"Max pairwise description similarity too high: {max_pair_sim:.3f}"

    # Pure Arabic smoke across all 4 roles (ZERO ASCII letters)
    ar_cases = [
        ("قارن عروض اسعار مقاولين الباطن ووحد العملة وفصل الضريبة", "bid-leveler"),
        ("قسم المقايسة إلى حزم الأعمال وباقات مقاولين الباطن بدون اسعار", "boq-packager"),
        ("احسب الإغلاق التجاري ومصاريف الموقع والتدفق النقدي وضخ الأسعار", "commercial-closer"),
        ("عمل حصر الكميات من لوحات الاوتوكاد ومطابقة الكميات مع المقايسة", "qto-takeoff-verifier"),
        ("تنظيف المقايسة الفارغة ومسح الشيتات المخفية والاسعار المسربة قبل الطرح", "pte-and-boq-auditor"),
        ("تقييم عطاءات المقاولين وكشف التحميل الامامي والخصم المشروط", "tender-evaluation-report"),
        ("مراجعة شروط التسهيلات والسقالات والاوناش والكهرباء المؤقتة لمقاول الباطن", "scope-and-attendance-auditor"),
        ("فحص حوكمة الترسية وتوصية الترسية أمام مجلس الادارة قبل خطاب الاسناد", "award-governance-gate"),
    ]
    for prompt, expected in ar_cases:
        assert not re.search(r"[A-Za-z]", prompt), f"Arabic prompt must contain zero English letters: {prompt}"
        qv = vec_fn(tokenize(prompt))
        top2 = sorted(skill_vecs.keys(), key=lambda k: _cos(qv, skill_vecs[k]), reverse=True)[:2]
        assert expected in top2, f"Expected {expected} in top-2 {top2} for Arabic prompt: {prompt}"

    # Out-of-domain prompts must score < 0.15
    ood_prompts = [
        "How do I bake crusty sourdough bread at home with wild yeast starter?",
        "Explain the Sicilian Defense opening theory in tournament chess",
        "Best recipe for espresso grind size and milk microfoam latte art",
        "طريقة تحضير كبسة الدجاج السعودية مع البهارات والرز البسمتي",
    ]
    for prompt in ood_prompts:
        qv = vec_fn(tokenize(prompt))
        best = max(_cos(qv, v) for v in skill_vecs.values())
        assert best < 0.15, f"OOD prompt scored {best:.3f} >= 0.15: {prompt}"


# ---------------------------------------------------------------------------
# 12. Hand-Grader Deep Audit Regressions (#17/#18/#21/#22/#24/#25/#28/#29)
# ---------------------------------------------------------------------------

def test_pdf_bookmarkless_30plus_page_table_discovery_and_merged_subtotal_banner_suppression(tmp_path: Path) -> None:
    # Build a 1-page ruled BOQ table containing a single-cell merged grand-total banner in col 0/1
    table_pdf = tmp_path / "boq_table_page.pdf"
    doc_rl = SimpleDocTemplate(str(table_pdf), pagesize=A4, leftMargin=24, rightMargin=24, topMargin=24, bottomMargin=24)
    rows = [
        ["Item", "Description", "Unit", "Qty", "Rate", "Amount"],
        ["BILL 1", "WATER NETWORK", "", "", "", ""],
        ["W-01", "Ductile iron pipe DN200", "m", "120", "", ""],
        ["W-02", "Gate valve DN200", "Nr", "4", "", ""],
        ["Grand Total Carried Forward to Summary", "", "", "", "", ""],
        ["", "Sub-Total Bill 1", "", "", "", ""],
    ]
    tbl = Table(rows, colWidths=[65, 225, 45, 65, 65, 75])
    tbl.setStyle(
        TableStyle(
            [
                ("GRID", (0, 0), (-1, -1), 0.7, colors.black),
                ("SPAN", (0, 4), (5, 4)),
                ("FONTNAME", (0, 0), (-1, -1), "Helvetica"),
                ("FONTSIZE", (0, 0), (-1, -1), 8),
            ]
        )
    )
    doc_rl.build([tbl])

    # Assemble a 32-page bookmarkless PDF with prose + curved logos on pp.1-29 & 32, BOQ table on pp.30-31
    full_pdf = tmp_path / "bookmarkless_32p.pdf"
    doc = pymupdf.open()
    for pno in range(1, 30):
        page = doc.new_page(width=595, height=842)
        page.insert_text((50, 72), f"General Specification Page {pno} - Tender Conditions and Standard Clauses.", fontsize=10)
        shape = page.new_shape()
        shape.draw_circle((520, 60), 18)
        shape.finish(color=(0, 0, 0), width=0.5)
        shape.commit()
    tbl_doc = pymupdf.open(str(table_pdf))
    doc.insert_pdf(tbl_doc)  # page 30
    doc.insert_pdf(tbl_doc)  # page 31
    tbl_doc.close()
    last_page = doc.new_page(width=595, height=842)
    last_page.insert_text((50, 72), "Appendix A - Tender Closing Notes and Sign-off Block.", fontsize=10)
    doc.save(str(full_pdf))
    doc.close()

    probe = probe_pdf_structure(full_pdf)
    assert probe["total_pages"] == 32
    assert probe["toc_bookmarks"] == []
    discovered_pages = [tp["page"] for tp in probe["sampled_tables_preview"]]
    assert 30 in discovered_pages or 31 in discovered_pages, f"Expected pp.30/31 discovered, got {discovered_pages}"

    schema = {
        "sections": [{"zone": "Water_Network", "start_page": 30, "end_page": 30}],
        "columns": {"code_idx": 0, "description_idx": 1, "unit_idx": 2, "qty_idx": 3, "rate_idx": 4, "amount_idx": 5},
        "row_semantics": {
            "skip_col0_tokens": ["item"],
            "subtotal_phrases": ["grand total", "carried forward", "sub-total"],
        },
    }
    parsed = parse_pdf_boq_with_schema(full_pdf, schema)
    assert [r.item_code for r in parsed if r.row_kind == "MEASURED_ITEM"] == ["W-01", "W-02"]
    assert not any(
        "grand total" in r.raw_description.lower() or "sub-total" in r.raw_description.lower()
        for r in parsed
    ), f"Merged subtotal banner leaked into parsed rows: {[(r.row_kind, r.raw_description) for r in parsed]}"


def test_pqs_auditor_strips_confidential_comments_and_dangling_defined_names(tmp_path: Path) -> None:
    boq_path = tmp_path / "leaky_comments_names.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bill_A"
    ws.append(["Code", "Description", "Unit", "Qty", "Rate", "Amount"])
    ws.append(["01", "Concrete grade C40", "m3", 100, 85, "=ROUND(D2*E2,2)"])
    ws.append(["02", "Steel reinforcement", "t", 10, None, 180000])
    ws["E2"].comment = Comment("CONFIDENTIAL PTE RATE = 85 EGP/m3!", "PQS")
    ws["F3"].comment = Comment("Internal budget 180k", "PQS")

    ws_hidden = wb.create_sheet("PTE_Board_VeryHidden")
    ws_hidden.append(["Secret Budget", 265000])
    ws_hidden.sheet_state = "veryHidden"

    wb.defined_names.add(DefinedName("SecretPTEBudget", attr_text="PTE_Board_VeryHidden!$B$1"))
    wb.defined_names.add(DefinedName("ValidBOQTotal", attr_text="Bill_A!$F$2:$F$3"))
    wb.save(boq_path)
    wb.close()

    schema = {
        "sheets": [
            {
                "sheet_name": "Bill_A",
                "sheet_role": "BOQ_BILL",
                "header_row": 1,
                "data_start_row": 2,
                "columns": {"code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6},
                "discipline": "Civil",
            }
        ]
    }
    sc_path = _write_json(tmp_path / "sc_comments.json", schema)
    clean_out = tmp_path / "sanitized_comments.xlsx"
    env = json.loads(_cli(PQS_AUDIT, ["--boq", str(boq_path), "--schema-json", str(sc_path), "--export-clean-unpriced", str(clean_out)], expect_code=3).stdout)
    assert {m["field"] for m in env["missing"]} == {"hidden_sheet_decisions", "strip_cell_comments", "clear_bound_rate_and_amount_values"}
    facts = _write_json(tmp_path / "facts_c.json", {"hidden_sheet_decisions": _fact({"PTE_Board_VeryHidden": "remove"}, _ENG),
                                                    "strip_cell_comments": _fact(True, _ENG),
                                                    "clear_bound_rate_and_amount_values": _fact(True, _ENG)})
    res = json.loads(
        _cli(PQS_AUDIT, ["--boq", str(boq_path), "--schema-json", str(sc_path), "--export-clean-unpriced", str(clean_out),
                         "--facts-json", str(facts)]).stdout
    )
    assert res["publication_ready_as_is"] is False
    assert res["leaked_comments_detected"] == 2
    assert res["removed_defined_names_count"] == 1

    # Inspect raw ZIP XML to guarantee 0 comments*.xml parts survive
    with zipfile.ZipFile(clean_out, "r") as zf:
        comment_xmls = [n for n in zf.namelist() if "comment" in n.lower()]
    assert comment_xmls == [], f"Confidential comments XML survived in sanitized workbook: {comment_xmls}"

    wb_clean = openpyxl.load_workbook(clean_out, data_only=False)
    assert "SecretPTEBudget" not in wb_clean.defined_names
    assert "ValidBOQTotal" in wb_clean.defined_names
    wb_clean.close()

    # Re-auditing the sanitized BOQ must pass publication readiness cleanly
    re_audit = json.loads(_cli(PQS_AUDIT, ["--boq", str(clean_out), "--schema-json", str(sc_path)]).stdout)
    assert re_audit["publication_ready_as_is"] is True
    assert re_audit["leaked_comments_detected"] == 0


def test_ifc_step21_arabic_unicode_escapes_and_fts5_search(tmp_path: Path) -> None:
    ifc_path = tmp_path / "arabic_step21_escapes.ifc"
    ifc_path.write_text(
        "\n".join(
            [
                "ISO-10303-21;",
                "HEADER;",
                "FILE_SCHEMA(('IFC4'));",
                "ENDSEC;",
                "DATA;",
                "#10 = IFCWALL(",
                "  '1A2B3C4D5E6F7G8H9I0J1K',",
                "  $,",
                "  '\\X2\\062D0627062606370020062E0631063306270646064A\\X0\\',",
                "  'B\\X\\E9ton 100 m\\S\\2',",
                "  $,$,$,$",
                ");",
                "ENDSEC;",
                "END-ISO-10303-21;",
            ]
        ),
        encoding="utf-8",
    )
    probe = probe_ifc_structure(ifc_path)
    assert any("حائط خرساني" in s for s in probe["sample_entities"])

    nodes = list(stream_parse_ifc(ifc_path, discipline="Structural"))
    assert len(nodes) == 1
    assert "حائط خرساني" in nodes[0].title
    assert "Béton" in nodes[0].body or "Béton" in nodes[0].title
    assert "100 m²" in nodes[0].body or "100 m²" in nodes[0].title

    db = TenderGraphDB(tmp_path / "ifc_ar.db")
    db.upsert_nodes(nodes)
    hits = db.search_fts("حائط خرساني", limit=5)
    db.close()
    assert len(hits) == 1 and hits[0]["node_id"] == nodes[0].node_id


def test_dxf_nested_insert_blocks_and_nested_geometry_qto(tmp_path: Path) -> None:
    dxf_path = tmp_path / "nested_blocks_mm.dxf"
    doc = ezdxf.new("R2010")
    doc.header["$INSUNITS"] = 4  # Millimeters

    blk_inner = doc.blocks.new(name="INNER_LIGHT")
    blk_inner.add_circle((0, 0), radius=100, dxfattribs={"layer": "0"})  # inherits parent INSERT layer

    blk_outer = doc.blocks.new(name="OUTER_MODULE")
    blk_outer.add_blockref("INNER_LIGHT", (0, 0), dxfattribs={"layer": "0"})
    blk_outer.add_blockref("INNER_LIGHT", (500, 0), dxfattribs={"layer": "0"})
    blk_outer.add_line((0, 0), (1000, 0), dxfattribs={"layer": "E-CONDUIT"})  # 1.0m per outer module

    msp = doc.modelspace()
    for i in range(3):
        msp.add_blockref("OUTER_MODULE", (i * 2000, 0), dxfattribs={"layer": "E-LIGHT"})
    doc.saveas(dxf_path)

    nodes, _ = parse_dxf_drawing(dxf_path, discipline="MEP", drawing_code="E-101")
    meta = nodes[0].metadata
    assert meta["block_counts"]["OUTER_MODULE"] == 3
    assert meta["block_counts"]["INNER_LIGHT"] == 6
    assert Decimal(meta["layer_qto_summary"]["E-CONDUIT"]["open_linear_length"]) == Decimal("3.0000")
    # 6 circles of r=0.1m = 6 * pi * 0.01 = 0.1885 m2 inherited onto E-LIGHT, NOT layer "0"
    assert "E-LIGHT" in meta["layer_qto_summary"]
    assert abs(Decimal(meta["layer_qto_summary"]["E-LIGHT"]["closed_area"]) - Decimal("0.1885")) <= Decimal("0.001")
    assert "0" not in meta["layer_qto_summary"]


def test_writeback_zero_blank_gate_leaves_no_output_file_on_failure(tmp_path: Path) -> None:
    boq_path = tmp_path / "unpriced_atomic.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bill_1"
    ws.append(["Code", "Description", "Unit", "Qty", "Rate", "Amount"])
    ws.append(["01", "Concrete C35", "m3", 50, None, "=ROUND(D2*E2,2)"])
    ws.append(["02", "Rebar", "t", 5, None, "=ROUND(D3*E3,2)"])
    wb.save(boq_path)
    wb.close()

    schema = {
        "sheets": [
            {
                "sheet_name": "Bill_1",
                "sheet_role": "BOQ_BILL",
                "header_row": 1,
                "data_start_row": 2,
                "columns": {"code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6},
                "discipline": "Civil",
            }
        ]
    }
    out_path = tmp_path / "should_not_exist_after_gate_failure.xlsx"
    with pytest.raises(ValueError, match="ZERO_BLANK_WRITEBACK_GATE"):
        writeback_rates_to_client_boq(boq_path, out_path, schema, {})
    assert not out_path.exists(), "Failed ZERO_BLANK_WRITEBACK_GATE must NOT leave an unpriced copy on disk!"
