"""Regression guards for defects found by agentic evaluation on REAL public tender BOQs (round 01, agent A1).

Every fixture here is a small SYNTHETIC reproduction of a layout seen in a real document (no third-party
content is vendored). Each test names the real-world trap it guards:

- Legacy `.xls` client BOQs (India CPPP, South African SARS) were rejected outright.
- CPPP "BoQ_Ver3.x" bills live on a HIDDEN sheet; binding it as BOQ_BILL must parse it (and say so).
- Amount formulas far right of the profile window (CPPP column BA) must be visible in the probe X-ray.
- SA ASAQS heading markers in the unit column (H1/H2/H3), literal-0 narrative rows, free-text quantities.
- Un-valued provisional sums ("contingency equal to 10% of the total") must never be carried at zero.
- Local currency prefixes ("R180 000,00", "Rs. 29,67,560.00", "KShs 1,250.00").
- Vector SoQ PDFs: description typeset on the line after the item number, "Rate Only" in the amount column,
  "%" adjustment lines (qty = money base), "Prov Sum" units, dash-only unit cells, and pages drawn with
  vertical column rules but no row rules (word-row reconstruction).
- Hidden measured rows must never silently vanish from RFQ packaging.
"""

from __future__ import annotations

import json
import subprocess
import sys
from decimal import Decimal
from pathlib import Path

import openpyxl
import pytest
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "_shared"))

from qs_excel_engine import (  # noqa: E402
    find_soffice,
    parse_boq_with_schema,
    probe_workbook_structure,
    to_decimal,
)
from qs_pdf_vision import parse_pdf_boq_with_schema  # noqa: E402

CLOSER = REPO_ROOT / "contractor/skills/commercial-closer/scripts/close_tender_and_writeback.py"
RFQ_GEN = REPO_ROOT / "contractor/skills/boq-packager/scripts/generate_rfq_packages.py"


def _sheet_schema(sheet: str, start: int, cols: dict, sem: dict | None = None, end: int | None = None, role: str = "BOQ_BILL") -> dict:
    spec = {
        "sheet_name": sheet,
        "sheet_role": role,
        "default_discipline": "Civil",
        "data_start_row": start,
        "columns": {"code_col": 1, "category_col": 0, "description_col": 2, "extra_attribute_cols": [], "default_unit": "", **cols},
        "row_semantics": {"min_unquantified_preamble_len": 100000, **(sem or {})},
        "discipline_rules": [],
    }
    if end:
        spec["data_end_row"] = end
    return spec


# --------------------------------------------------------------------------------------------------------------
# Currency parsing
# --------------------------------------------------------------------------------------------------------------
def test_to_decimal_local_tender_currency_prefixes() -> None:
    # Currency tokens are document facts: only a token the contract declared (read from the bill) is stripped.
    assert to_decimal("R180 000,00", decimal_comma_mode="auto", currency_tokens=["R"]) == Decimal("180000.00")
    assert to_decimal("R1 080 000,00", decimal_comma_mode="auto", currency_tokens=["R"]) == Decimal("1080000.00")
    assert to_decimal("R0,00", decimal_comma_mode="auto", currency_tokens=["R"]) == Decimal("0.00")
    assert to_decimal("Rs. 29,67,560.00", decimal_comma_mode="auto", currency_tokens=["Rs."]) == Decimal("2967560.00")
    assert to_decimal("KShs 1,250.00", decimal_comma_mode="auto", currency_tokens=["KShs"]) == Decimal("1250.00")
    assert to_decimal("JD 500", decimal_comma_mode="auto", currency_tokens=["JD"]) == Decimal("500")
    for prose in ("Rate Only", "Item 10", "R", "Rs.", "Ref 12", "Rock", "N/A"):
        assert to_decimal(prose, decimal_comma_mode="auto", currency_tokens=["R", "Rs.", "JD"]) is None, prose


def test_undeclared_currency_and_ambiguous_decimal_mark_are_refused_not_guessed() -> None:
    from qs_excel_engine import parse_number_text

    # No token list in the code: an undeclared token is refused and reported as a candidate, never stripped.
    assert parse_number_text("R180 000,00", decimal_comma_mode="auto") == (None, "UNDECLARED_CURRENCY_TOKEN", "R")
    assert parse_number_text("KShs 1,250.00", decimal_comma_mode="auto")[1:] == ("UNDECLARED_CURRENCY_TOKEN", "KShs")
    # "1,250" / "1.250" read two ways (1250 or 1.25): refused until the decimal mark is a sourced fact.
    assert parse_number_text("1,250", decimal_comma_mode="auto")[:2] == (None, "AMBIGUOUS_DECIMAL_SEPARATOR")
    assert parse_number_text("1.250", decimal_comma_mode="auto")[:2] == (None, "AMBIGUOUS_DECIMAL_SEPARATOR")
    assert to_decimal("1,250", decimal_comma_mode="true") == Decimal("1.250")
    assert to_decimal("1.250", decimal_comma_mode="true") == Decimal("1250")
    assert to_decimal("1,250", decimal_comma_mode="false") == Decimal("1250")
    # Unambiguous text needs no declaration.
    assert to_decimal("1,250.50", decimal_comma_mode="auto") == Decimal("1250.50")
    assert to_decimal("1.250,50", decimal_comma_mode="auto") == Decimal("1250.50")
    assert to_decimal("29,67,560.00", decimal_comma_mode="auto") == Decimal("2967560.00")


# --------------------------------------------------------------------------------------------------------------
# Excel: hidden bound bill, far-right formulas, SA heading markers, narrative zero rows, free-text qty, PS amount
# --------------------------------------------------------------------------------------------------------------
def _cppp_like_workbook(path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "BoQ1"
    ws.append(["Sl.", "Item Description", "Code", "Quantity", "Units", "Estimated Rate"])
    ws.append([1, "Demolishing brick work", None, 13, "Cum", 2060.2])
    ws.append([2, "Earth work in surface excavation", None, 100, "Cum", 305.15])
    ws.append([3, "Lettering with black paint", None, "7000 letters", "Per letter", 6.15])
    for r in (2, 3, 4):
        ws.cell(r, 53).value = f"=D{r}*F{r}"
    ws.sheet_state = "hidden"
    notes = wb.create_sheet("Macros")
    notes["A1"] = "Enable macros"
    legacy = wb.create_sheet("Old_Backup")
    legacy.sheet_state = "hidden"
    legacy["A1"] = "legacy"
    wb.save(path)


def test_hidden_bound_bill_far_right_formulas_and_free_text_qty(tmp_path: Path) -> None:
    p = tmp_path / "cppp_like.xlsx"
    _cppp_like_workbook(p)
    probe = probe_workbook_structure(p)
    boq = next(s for s in probe["sheets"] if s["sheet_name"] == "BoQ1")
    beyond = {c["col_letter"]: c for c in boq["columns_beyond_profile_window"]}
    assert "BA" in beyond and beyond["BA"]["formula_cells"] == 3

    schema = {"sheets": [_sheet_schema("BoQ1", 2, {"unit_col": 5, "qty_col": 4, "rate_col": 6, "amount_col": 0}),
                         {"sheet_name": "Macros", "sheet_role": "COVER_OR_NOTES"}]}
    rep = parse_boq_with_schema(p, schema)
    assert rep.measured_items_count == 2, "hidden-but-bound BOQ_BILL must be parsed"
    types = [a["type"] for a in rep.formula_anomalies]
    assert "HIDDEN_SHEET_BOUND_AS_BOQ_BILL" in types
    assert "NON_NUMERIC_QTY_TEXT" in types
    assert "Old_Backup" in rep.hidden_sheets
    diag = rep.reconciliation_diagnostics[0]
    assert diag["computed_qty_x_rate_sum"] == "57297.60"  # 13*2060.2 + 100*305.15, independent of cached amounts


def test_sa_heading_unit_markers_zero_narrative_and_unvalued_provisional_sum(tmp_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bill"
    ws.append(["No", "Description", "Unit", "Qty", "Rate", "Amount"])
    ws.append([None, "SECTION 1 EARTHWORKS", "H1", None, None, None])
    ws.append([None, "Excavation", "H2", None, None, None])
    ws.append([1, "Trenches not exceeding 2m deep", "m3", 250, None, None])
    ws.append([None, "The contractor is referred to the general notes", None, 0, None, None])
    ws.append([2, "Provide an amount of R50 000,00 for testing", "Item", 1, 50000, 50000])
    ws.append([3, "Provide an amount for contingencies equal to 10% of the total", "Item", 1, None, None])
    wb.save(tmp_path / "sa.xlsx")
    sem = {"heading_unit_tokens": {"H1": "SECTION", "H2": "SUB"},
           "provisional_phrases": ["provide an amount"]}
    schema = {"sheets": [_sheet_schema("Bill", 2, {"unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6}, sem)]}
    rep = parse_boq_with_schema(tmp_path / "sa.xlsx", schema)
    by_row = {r.row_number: r for r in rep.rows}
    assert by_row[2].row_kind == "HEADING" and by_row[3].row_kind == "HEADING"
    assert by_row[4].row_kind == "MEASURED_ITEM" and "SECTION 1 EARTHWORKS" in by_row[4].parent_heading
    assert by_row[5].row_kind not in ("MEASURED_ITEM", "RATE_ONLY"), "literal-0 narrative row is not a measured item"
    assert by_row[6].row_kind == "PROVISIONAL_SUM" and by_row[6].amount == "50000"
    assert by_row[7].row_kind == "PROVISIONAL_SUM"
    assert any(a["type"] == "PROVISIONAL_SUM_WITHOUT_AMOUNT" and a["row"] == 7 for a in rep.formula_anomalies)


def _closer_cfg(ps_amount: str | None) -> dict:
    def f(v, loc="Engineer confirmation"):
        return {"value": v, "source": {"type": "engineer", "question": loc, "answer": str(v), "confirmed_at": "2026-12-06T10:00:00Z"}}

    item = {"master_boq_id": "BOQ-BILL-R0007", "row_kind": "PROVISIONAL_SUM", "discipline": "PS"}
    if ps_amount is not None:
        item["dry_amount"] = ps_amount
    return {
        "duration_months": f(6),
        "ohp_markup_pct": f("8"), "ohp_base": f("cost_excl_financing"),
        "risk_contingency_pct": f("2"), "risk_base": f("dry_only"),
        "markup_spread_method": f("uniform"),
        "cashflow_terms": {
            "progress_profile_pct": f(["10", "20", "20", "20", "20", "10"]),
            "cost_payment_lag_months": f(0), "risk_contingency_in_cost_outflow": f(False),
            "provisional_sums_in_cashflow": f("excluded"),
            "advance_payment_pct": f("0"), "retention_pct": f("0"), "payment_lag_months": f(1),
            "annual_cost_of_capital_pct": f("10"), "interest_method": f("nominal_annual_div_12_simple"),
        },
        "rate_rounding_decimals": f(2), "rate_rounding_mode": f("ROUND_HALF_UP"),
        "amount_rounding_mode": f("ROUND_HALF_UP"), "amount_rounding_decimals": f(2),
        "rounding_drift_policy": f("report_variance"),
        "preliminaries": f([]),
        "dry_cost_items": f([
            {"master_boq_id": "BOQ-BILL-R0004", "row_kind": "MEASURED_ITEM", "quantity": "250", "dry_unit_rate": "100", "discipline": "Civil"},
            item,
        ]),
    }


def test_closer_zero_blank_gate_rejects_unvalued_provisional_sum(tmp_path: Path) -> None:
    cfg = tmp_path / "close.json"
    cfg.write_text(json.dumps(_closer_cfg(None)))
    proc = subprocess.run([sys.executable, str(CLOSER), "--config-json", str(cfg), "--out-settlement", str(tmp_path / "s.xlsx")],
                          capture_output=True, text=True, encoding="utf-8")
    env = json.loads(proc.stdout)
    assert proc.returncode == 3 and env["ask_now"]["field"] == "dry_cost_items[BOQ-BILL-R0007].dry_amount"
    assert "provisional sum BOQ-BILL-R0007 has no dry_amount" in env["missing"][0]["reason"]
    cfg.write_text(json.dumps(_closer_cfg("0")))  # explicit Engineer answer is accepted
    proc = subprocess.run([sys.executable, str(CLOSER), "--config-json", str(cfg), "--out-settlement", str(tmp_path / "s.xlsx")],
                          capture_output=True, text=True, encoding="utf-8")
    assert proc.returncode == 0, proc.stdout + proc.stderr


@pytest.mark.skipif(find_soffice() is None, reason="LibreOffice required for legacy .xls conversion")
def test_legacy_xls_is_converted_and_parsed(tmp_path: Path) -> None:
    src = tmp_path / "bill.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bill"
    ws.append(["No", "Description", "Unit", "Qty", "Rate", "Amount"])
    ws.append([1, "Concrete 25MPa in footings", "m3", 12.5, None, None])
    wb.save(src)
    soffice = find_soffice()
    subprocess.run([soffice, f"-env:UserInstallation={(tmp_path / 'lo').as_uri()}", "--headless", "--convert-to", "xls",
                    "--outdir", str(tmp_path / "x"), str(src)], capture_output=True, timeout=180, check=True)
    xls = tmp_path / "x" / "bill.xls"
    probe = probe_workbook_structure(xls)
    assert probe["workbook_file"] == "bill.xls" and probe["converted_from_legacy_format"]["source_format"].lower().lstrip(".") == "xls"
    rep = parse_boq_with_schema(xls, {"sheets": [_sheet_schema("Bill", 2, {"unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6})]})
    assert rep.measured_items_count == 1 and rep.rows[-1].quantity == "12.5"


# --------------------------------------------------------------------------------------------------------------
# PDF: ruled table with next-line description + "R" currency PS; word-row reconstruction on column-ruled pages
# --------------------------------------------------------------------------------------------------------------
def _ruled_table_pdf(path: Path) -> None:
    from reportlab.lib import colors
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle

    data = [
        ["Item No", "Description", "Unit", "Quantity", "Rate", "Amount"],
        ["", "EXCAVATION", "", "", "", ""],
        ["1", "", "m3", "250", "", ""],
        ["", "Trenches", "", "", "", ""],
        ["", "Keeping excavations free of water", "-", "", "", ""],
        ["2", "Provide the amount of R180 000,00 for electric fence", "", "Sum", "", "R180 000,00"],
    ]
    t = Table(data, colWidths=[50, 230, 40, 60, 50, 80])
    t.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black)]))
    SimpleDocTemplate(str(path), pagesize=A4).build([t])


def test_pdf_next_line_description_currency_ps_and_dash_unit(tmp_path: Path) -> None:
    p = tmp_path / "soq.pdf"
    _ruled_table_pdf(p)
    schema = {
        "expected_cols": 6,
        "skip_col0_tokens": ["item no"],
        "columns": {"code_idx": 0, "description_idx": 1, "unit_idx": 2, "qty_idx": 3, "rate_idx": 4, "amount_idx": 5},
        "row_semantics": {"rate_only_tokens": ["sum", "item"], "provisional_phrases": ["provide the amount of"]},
        "sections": [{"zone_name": "Bill 1", "start_page": 1, "end_page": 1}],
    }
    # The "R" on the PS amount is not declared yet: the amount is refused and ONE question asks which token it is.
    blind = parse_pdf_boq_with_schema(p, schema)
    assert blind.pricing_ready is False
    q = blind.open_questions[0]["question"]
    assert q["field"].endswith("currency_tokens") and q["options"][0]["value"] == ["R"]
    assert q["options"][0]["source"]["type"] == "document" and "R180 000,00" in q["options"][0]["source"]["locator"]
    # The Agent cites the bill and re-runs.
    schema["row_semantics"]["currency_tokens"] = {
        "value": ["R"], "source": {"type": "document", "file": "soq.pdf", "locator": "Page 1, item 2 amount 'R180 000,00'"}}
    rows = parse_pdf_boq_with_schema(p, schema)
    assert rows.open_questions == [] and rows.fact_ledger[0]["value"] == "['R']"
    items = [r for r in rows if r.row_kind == "MEASURED_ITEM"]
    assert len(items) == 1 and items[0].item_code == "1" and items[0].quantity == "250" and items[0].unit == "m3"
    assert "Trenches" in items[0].raw_description, "description typeset on the next line must attach to item 1"
    assert not any(r.row_kind == "RATE_ONLY" and "Keeping" in r.raw_description for r in rows), "dash unit is not a unit"
    ps = [r for r in rows if r.row_kind == "PROVISIONAL_SUM"]
    assert len(ps) == 1 and ps[0].amount == "180000.00"


def _column_ruled_pdf(path: Path) -> None:
    """Vertical column rules only (no row rules): pdfplumber collapses such pages into one multi-line row."""
    c = canvas.Canvas(str(path), pagesize=A4)
    xs = [50, 90, 330, 370, 430, 480, 545]
    for x in xs:
        c.line(x, 780, x, 80)
    c.setFont("Helvetica", 9)
    lines = [
        (760, {0: "Item", 1: "Description", 2: "Unit", 3: "Qty", 4: "Rate", 5: "Amount"}),
        (730, {1: "Provision of soil testing", 2: "Prov", 3: "1", 4: "100 000,00", 5: "100 000,00"}),
        (718, {0: "43", 2: "Sum"}),
        (700, {0: "44", 1: "Overheads and profit on item 43", 2: "%", 3: "100 000,00"}),
        (680, {1: "Protection layer around stone", 2: "m²"}),
        (668, {0: "45", 1: "in the drainage sump", 3: "2 020"}),
        (648, {0: "46", 1: "Rumble blocks fixed to asphalt", 2: "m", 3: "18", 5: "Rate Only"}),
        (628, {0: "47", 1: "Kerbing 250mm", 2: "m", 3: "411", 4: "-", 5: "-"}),
    ]
    for y, cells in lines:
        for i, txt in cells.items():
            c.drawString(xs[i] + 3, y, txt)
    c.save()


def test_pdf_word_rows_on_column_ruled_pages(tmp_path: Path) -> None:
    p = tmp_path / "ruled_cols.pdf"
    _column_ruled_pdf(p)
    schema = {
        "expected_cols": 6,
        "skip_col0_tokens": ["item"],
        "columns": {"code_idx": 0, "description_idx": 1, "unit_idx": 2, "qty_idx": 3, "rate_idx": 4, "amount_idx": 5},
        "word_rows": {"bands_x": "vertical_rulings", "y_tolerance": 3, "x_tolerance": 1.5, "blank_gap_factor": 1.8,
                      "min_ruling_len": 20, "ruling_cluster_tol": 3},
        "row_semantics": {"null_tokens": ["-"], "rate_only_tokens": ["rate only"],
                          "decimal_comma_mode": {"value": "true", "source": {
                              "type": "document", "file": "ruled_cols.pdf", "locator": "Page 1, item 43 '100 000,00'"}},
                          "provisional_unit_tokens": ["prov"], "percentage_unit_tokens": ["%"]},
        "sections": [{"zone_name": "Bill A", "start_page": 1, "end_page": 1}],
    }
    rep = parse_pdf_boq_with_schema(p, schema, return_report=True)
    assert rep["word_rows_pages"] == [1]
    rows = rep["rows"]
    ps = [r for r in rows if r["row_kind"] == "PROVISIONAL_SUM"]
    assert len(ps) == 1 and ps[0]["amount"] == "100000.00"
    pct = [r for r in rows if "PERCENTAGE_OF_BASE_ITEM" in r["anomalies"]]
    assert len(pct) == 1 and pct[0]["item_code"] == "44" and pct[0]["unit"] == "%"
    by_code = {r["item_code"]: r for r in rows if r["row_kind"] in ("MEASURED_ITEM", "RATE_ONLY")}
    assert by_code["45"]["unit"] == "m²" and by_code["45"]["quantity"] == "2020", "unit on the line above the qty"
    assert by_code["46"]["row_kind"] == "RATE_ONLY", "'Rate Only' printed in the amount column"
    assert by_code["47"]["quantity"] == "411" and by_code["47"]["row_kind"] == "MEASURED_ITEM"
    assert not any(r["row_kind"] == "RATE_ONLY" and r["unit"] == "m²" for r in rows), "no phantom unit-only rows"

    # Without the agent-declared word_rows mode pdfplumber cannot tabulate the page: the empty extraction must be
    # loud (never "pricing ready") rather than a silently empty bill.
    plain = {k: v for k, v in schema.items() if k != "word_rows"}
    rep2 = parse_pdf_boq_with_schema(p, plain, return_report=True)
    assert rep2["no_actionable_rows"] is True and rep2["pricing_ready"] is False


    # C08 (round 2): when the schema declares the description is typeset above the item number, the text printed on
    # the unit's line travels down with the unit to its item instead of being glued to the previous item.
    above = json.loads(json.dumps(schema))
    above["row_semantics"]["description_position"] = "above"
    rows3 = parse_pdf_boq_with_schema(p, above, return_report=True)["rows"]
    item45 = next(r for r in rows3 if r["item_code"] == "45")
    assert item45["raw_description"].startswith("Protection layer around stone"), item45["raw_description"]
    assert item45["quantity"] == "2020" and item45["unit"] == "m²"


# --------------------------------------------------------------------------------------------------------------
# RFQ packaging: hidden measured rows are never silently dropped
# --------------------------------------------------------------------------------------------------------------
def test_rfq_hidden_measured_row_is_reported_or_requires_engineer(tmp_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bill"
    ws.append(["No", "Description", "Unit", "Qty", "Rate", "Amount"])
    ws.append([1, "Kerb stone M-25", "m", 48, None, None])
    ws.append([2, "Paver blocks 80mm", "m2", 350, None, None])
    ws.row_dimensions[3].hidden = True
    boq = tmp_path / "client.xlsx"
    wb.save(boq)
    schema = tmp_path / "schema.json"
    schema.write_text(json.dumps({"excel_schemas": {"client.xlsx": {"sheets": [
        _sheet_schema("Bill", 2, {"unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6})]}}}))
    base_plan = {"attendance_matrix": {"Scaffolding": "Main Contractor"},
                 "packages": [{"package_code": "SP", "package_name": "Self", "procurement_mode": "SELF_PERFORM",
                               "approved_vendors": [], "master_boq_ids": ["BOQ-BILL-R0002"]}]}
    plan = tmp_path / "plan.json"
    plan.write_text(json.dumps(base_plan))
    proc = subprocess.run([sys.executable, str(RFQ_GEN), "--boq", str(boq), "--schema-json", str(schema), "--plan-json", str(plan),
                           "--out-dir", str(tmp_path / "out")], capture_output=True, text=True, encoding="utf-8")
    # No default either way: a bill with a hidden priceable row asks ONE question, citing the hidden row.
    assert proc.returncode == 3, proc.stdout + proc.stderr
    env = json.loads(proc.stdout)
    assert env["ask_now"]["field"] == "include_hidden_rows" and env["missing_count"] == 1
    assert any(o.get("value") == "BOQ-BILL-R0003" and "row 3 (hidden)" in o["source"]["locator"] for o in env["ask_now"]["options"])

    def fact(v):
        return {"value": v, "source": {"type": "engineer", "question": "Are hidden rows scope?", "answer": str(v),
                                       "confirmed_at": "2026-12-06T10:00:00Z"}}

    base_plan["include_hidden_rows"] = fact(False)
    plan.write_text(json.dumps(base_plan))
    proc = subprocess.run([sys.executable, str(RFQ_GEN), "--boq", str(boq), "--schema-json", str(schema), "--plan-json", str(plan),
                           "--out-dir", str(tmp_path / "out1")], capture_output=True, text=True, encoding="utf-8")
    assert proc.returncode == 0, proc.stderr
    res = json.loads(proc.stdout)
    assert res["excluded_hidden_items_count"] == 1 and res["excluded_hidden_items"][0]["master_boq_id"] == "BOQ-BILL-R0003"

    base_plan["packages"][0]["master_boq_ids"].append("BOQ-BILL-R0003")
    plan.write_text(json.dumps(base_plan))
    proc = subprocess.run([sys.executable, str(RFQ_GEN), "--boq", str(boq), "--schema-json", str(schema), "--plan-json", str(plan),
                           "--out-dir", str(tmp_path / "out2")], capture_output=True, text=True, encoding="utf-8")
    env = json.loads(proc.stdout)
    assert proc.returncode == 3 and env["ask_now"]["field"] == "packages[SP].master_boq_ids[BOQ-BILL-R0003]"
    assert "HIDDEN client row" in env["missing"][0]["reason"]

    base_plan["include_hidden_rows"] = fact(True)
    plan.write_text(json.dumps(base_plan))
    proc = subprocess.run([sys.executable, str(RFQ_GEN), "--boq", str(boq), "--schema-json", str(schema), "--plan-json", str(plan),
                           "--out-dir", str(tmp_path / "out3")], capture_output=True, text=True, encoding="utf-8")
    assert proc.returncode == 0, proc.stderr
    assert json.loads(proc.stdout)["excluded_hidden_items_count"] == 0
