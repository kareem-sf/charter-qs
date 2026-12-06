"""Regression tests for the Subcontractor pack defects found on real tender documents (round-01, A4).

Each expected figure is computed by hand in the test with explicit ROUND_HALF_UP cent rounding;
none is read back from the code under test.
"""

from __future__ import annotations

import json
import subprocess
import sys
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import pymupdf as fitz
import openpyxl
import pytest

REPO_ROOT = Path(__file__).resolve().parent.parent
AUDIT = "subcontractor/skills/scope-and-attendance-auditor/scripts/audit_main_contractor_rfq.py"
FILL = "subcontractor/skills/trade-quotation-builder/scripts/fill_subcontractor_rfq.py"
PAY = "subcontractor/skills/subcontract-payment-application/scripts/build_payment_application.py"
TERMS = "subcontractor/skills/subcontract-terms-risk-review/scripts/review_subcontract_terms.py"


def _cli(rel: str, args: list[str], expect_code: int = 0) -> subprocess.CompletedProcess[str]:
    proc = subprocess.run([sys.executable, str(REPO_ROOT / rel), *args], capture_output=True, text=True,
                          encoding="utf-8", errors="replace")
    assert proc.returncode == expect_code, f"{rel} exited {proc.returncode}\nSTDOUT: {proc.stdout}\nSTDERR: {proc.stderr}"
    return proc


def _json(tmp: Path, name: str, data: object) -> Path:
    p = tmp / name
    p.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    return p


def c2(x: Decimal) -> Decimal:
    return x.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


# --------------------------------------------------------------------------------------------
# Attendance: exact allocation mapping (the old auditor matched the substring "subcontractor")
# --------------------------------------------------------------------------------------------
def _attendance_wb(path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Attendances"
    ws.append(["No", "Facility", "Provided by"])
    rows = [
        ("1", "Scaffold over 2 m", "Sub-contractor"),
        ("2", "Temporary lighting", "Main Contractor (not Sub-contractor)"),
        ("3", "Skips", ""),
        ("4", "Hoisting", "Main Contractor"),
        ("6", "Water", "Main Contractor"),
    ]
    for r in rows:
        ws.append(list(r))
    wb.create_sheet("Pricing").append(["Ref", "Item", "Unit", "Qty", "Rate", "Amount"])
    wb["Pricing"].append(["A1", "Cable tray", "m", 10, None, "=D2*E2"])
    wb.save(path)
    return path


def test_attendance_exact_mapping_never_matches_substrings(tmp_path: Path) -> None:
    wb = _attendance_wb(tmp_path / "rfq.xlsx")
    contract = {
        "pricing": {"sheets": [{"sheet_name": "Pricing", "first_data_row": 2,
                                "columns": {"id_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4,
                                            "rate_col": 5, "amount_col": 6}}]},
        "attendance": {"kind": "xlsx_allocation_text", "sheet_name": "Attendances", "first_data_row": 2,
                       "item_col": 1, "description_col": 2, "allocation_col": 3, "our_party": "SUBCONTRACTOR",
                       "allocation_value_map": {"Sub-contractor": "SUBCONTRACTOR", "Main Contractor": "MAIN_CONTRACTOR"}},
    }
    res = json.loads(_cli(AUDIT, ["--rfq", str(wb), "--schema-json", str(_json(tmp_path, "c.json", contract)),
                                  "--out-xlsx", str(tmp_path / "reg.xlsx")]).stdout)
    att = res["attendance"]
    ours = [a["item"] for a in att["allocated_to_our_party"]]
    assert ours == ["1"]
    assert [a["item"] for a in att["unmapped_allocation_text"]] == ["2"]
    assert [a["item"] for a in att["unallocated"]] == ["3"]
    assert {"after_item": 4, "next_item": 6, "missing_count": 1} in att["numbering_anomalies"]
    assert (tmp_path / "reg.xlsx").exists()


# --------------------------------------------------------------------------------------------
# Attendance: PDF tick-box schedule (the old auditor crashed on any PDF)
# --------------------------------------------------------------------------------------------
def _tickbox_pdf(path: Path) -> Path:
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    cols = [40, 80, 360, 440, 520]
    rows = [(1, "Item", "Attendance", "Main", "Sub"),
            (2, "1", "Scaffold over 2 m", "O", "X"),
            (3, "2", "Temporary power", "X", "O"),
            (4, "3", "Waste skips", "O", "O"),
            (5, "4", "Storage", "X", "X")]
    top, h = 60, 24
    for i in range(len(rows) + 1):
        page.draw_line((cols[0], top + i * h), (cols[-1], top + i * h))
    for x in cols:
        page.draw_line((x, top), (x, top + len(rows) * h))
    for idx, item, desc, mc, sc in rows:
        y = top + (idx - 1) * h + 16
        for x, t in zip(cols[:-1], (item, desc, mc, sc)):
            page.insert_text((x + 4, y), t, fontsize=10)
    doc.save(str(path))
    return path


def test_pdf_tickbox_attendance_is_extracted_with_exact_allocations(tmp_path: Path) -> None:
    pdf = _tickbox_pdf(tmp_path / "attendances.pdf")
    probe = json.loads(_cli(AUDIT, ["--rfq", str(pdf), "--probe"]).stdout)
    assert probe["pages_with_tables"][0]["tables"][0]["header_rows"][0] == ["Item", "Attendance", "Main", "Sub"]
    contract = {"attendance": {"kind": "pdf_tickbox_table", "pages": [1], "item_header": "Item",
                               "description_header": "Attendance", "our_party": "SUBCONTRACTOR",
                               "party_columns": [{"header": "Main", "party": "MAIN_CONTRACTOR"},
                                                 {"header": "Sub", "party": "SUBCONTRACTOR"}],
                               "ticked_glyphs": ["X"], "unticked_glyphs": ["O"]}}
    res = json.loads(_cli(AUDIT, ["--rfq", str(pdf), "--schema-json", str(_json(tmp_path, "c.json", contract))]).stdout)
    att = res["attendance"]
    assert [a["item"] for a in att["allocated_to_our_party"]] == ["1"]
    assert [a["item"] for a in att["unallocated"]] == ["3"]
    assert [a["item"] for a in att["conflicting_multiple_allocation"]] == ["4"]
    assert att["allocation_counts"]["MAIN_CONTRACTOR"] == 1


def test_unknown_layout_without_contract_requires_agent_schema(tmp_path: Path) -> None:
    _cli(AUDIT, ["--rfq", str(_attendance_wb(tmp_path / "rfq.xlsx"))], 4)


# --------------------------------------------------------------------------------------------
# Quotation: lump sum, provisional sum, percentage line, VAT-inclusive basis, reconciled totals
# --------------------------------------------------------------------------------------------
def _bill_wb(path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bill 3"
    ws.append(["ITEM", "DESCRIPTION", "UNIT", "QTY", "RATE", "AMOUNT"])
    ws.append(["3.01", "Mobilisation", "", "Item", None, "=E2"])
    ws.append(["3.02", "Cable 4mm2", "m", 120, None, "=D3*E3"])
    ws.append(["3.03", "Earth pit (rate only)", "nr", None, None, None])
    ws.append(["3.04", "Provisional sum for generator", "", "", 250000, "=E5"])
    ws.append(["3.05", "Profit and attendance on 3.04", "%", "", None, None])
    ws.append([None, "Total carried to summary", None, None, None, "=SUM(F2:F6)"])
    wb.save(path)
    return path


BILL_CONTRACT = {"pricing": {
    "sheets": [{"sheet_name": "Bill 3", "first_data_row": 2, "last_data_row": 6,
                "columns": {"id_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6}}],
    "lump_sum_qty_tokens": ["Item"],
    "row_kind_overrides": {"3.04": "PROVISIONAL_SUM", "3.05": "PERCENTAGE_ADJUSTMENT"},
    "total_cells": [{"sheet_name": "Bill 3", "cell": "F7"}]}}


def test_quotation_vat_inclusive_lump_sum_ps_and_percentage_reconcile(tmp_path: Path, recalc_status: str) -> None:
    rfq = _bill_wb(tmp_path / "bill.xlsx")
    contract = _json(tmp_path, "c.json", BILL_CONTRACT)
    aud = json.loads(_cli(AUDIT, ["--rfq", str(rfq), "--schema-json", str(contract)]).stdout)
    assert aud["pricing"]["row_kind_counts"] == {"LUMP_SUM": 1, "MEASURED": 1, "RATE_ONLY": 1,
                                                 "PROVISIONAL_SUM": 1, "PERCENTAGE_ADJUSTMENT": 1}
    quote = {"markup_pct": "10", "rates_tax_basis": "INCLUSIVE", "vat_pct": "16",
             "items": [{"line_key": "3.01", "supply_dry_cost": "40000", "install_dry_cost": "0"},
                       {"line_key": "3.02", "supply_dry_cost": "333.33", "install_dry_cost": "41.67"},
                       {"line_key": "3.03", "supply_dry_cost": "1500", "install_dry_cost": "500"}],
             "percentage_adjustments": [{"line_key": "3.05", "pct": "12.5", "applies_to": ["3.04"]}]}
    out = tmp_path / "priced.xlsx"
    res = json.loads(_cli(FILL, ["--rfq-in", str(rfq), "--quote-json", str(_json(tmp_path, "q.json", quote)),
                                 "--schema-json", str(contract), "--out", str(out)]).stdout)
    # Hand computation: rate = round(round(cost x 1.10) x 1.16) per component.
    mob = c2(c2(Decimal("40000") * Decimal("1.10")) * Decimal("1.16"))
    cable_rate = c2(c2(Decimal("333.33") * Decimal("1.10")) * Decimal("1.16")) + c2(c2(Decimal("41.67") * Decimal("1.10")) * Decimal("1.16"))
    cable = c2(cable_rate * 120)
    pct = c2(Decimal("250000") * Decimal("0.125"))
    expected = mob + cable + Decimal("250000.00") + pct
    assert res["total_quotation_incl_tax"] == str(expected)
    assert res["formula_verification"]["status"] == recalc_status
    assert [str(r).split(" ")[0] for r in res["rate_only_items_priced_not_extended"]] == ["3.03"]
    ws = openpyxl.load_workbook(out)["Bill 3"]
    assert ws["F7"].value == "=SUM(F2:F6)" and ws["E5"].value == 250000

    bad = dict(quote, rates_tax_basis="INCLUSIVE")
    bad.pop("vat_pct")
    _cli(FILL, ["--rfq-in", str(rfq), "--quote-json", str(_json(tmp_path, "bad.json", bad)),
                "--schema-json", str(contract), "--out", str(tmp_path / "x.xlsx")], 3)
    missing = dict(quote, items=quote["items"][:2])
    _cli(FILL, ["--rfq-in", str(rfq), "--quote-json", str(_json(tmp_path, "m.json", missing)),
                "--schema-json", str(contract), "--out", str(tmp_path / "y.xlsx")], 3)


def test_quotation_refuses_to_overwrite_main_contractor_formula_in_rate_cell(tmp_path: Path) -> None:
    rfq = _bill_wb(tmp_path / "bill.xlsx")
    wb = openpyxl.load_workbook(rfq)
    wb["Bill 3"]["E3"] = "=E2/100"
    wb.save(rfq)
    quote = {"markup_pct": "10", "rates_tax_basis": "EXCLUSIVE",
             "items": [{"line_key": k, "supply_dry_cost": "1", "install_dry_cost": "1"} for k in ("3.01", "3.02", "3.03")],
             "percentage_adjustments": [{"line_key": "3.05", "pct": "5", "applies_to": ["3.04"]}]}
    _cli(FILL, ["--rfq-in", str(rfq), "--quote-json", str(_json(tmp_path, "q.json", quote)),
                "--schema-json", str(_json(tmp_path, "c.json", BILL_CONTRACT)), "--out", str(tmp_path / "o.xlsx")], 3)


# --------------------------------------------------------------------------------------------
# Payment application
# --------------------------------------------------------------------------------------------
PAY_CFG = {
    "application_no": 2, "application_date": "2026-03-31", "subcontract_sum": "100000.00",
    "measured_work": [
        {"line_key": "1", "description": "Trunking", "unit": "m", "contract_qty": "100", "rate": "250.00", "cum_qty": "60"},
        {"line_key": "2", "description": "Prelims", "unit": "Item", "contract_amount": "15000.00", "cum_pct": "33.33"},
        {"line_key": "3", "description": "Lights", "unit": "nr", "contract_qty": "10", "rate": "1000.00", "cum_qty": "12"},
    ],
    "variations": [{"ref": "V1", "description": "Extra DB", "status": "AGREED", "value": "4000.00", "cum_pct": "50"},
                   {"ref": "V2", "description": "Reroute", "status": "PENDING", "value": "9000.00", "cum_pct": "100"}],
    "include_variation_statuses": ["AGREED"],
    "dayworks": [],
    "materials_on_site": [{"ref": "M1", "description": "Cable drums", "invoice_value": "3000.00", "delivered_to_site": True, "incorporated": False},
                          {"ref": "M2", "description": "At factory", "invoice_value": "5000.00", "delivered_to_site": False, "incorporated": False}],
    "mos_pct_allowed": "80",
    "retention": {"pct": "5", "applies_to": ["MEASURED", "VARIATIONS"], "limit_pct_of_subcontract_sum": "3", "release_pct": "0"},
    "contra_charges": [{"ref": "C1", "description": "Cleaning", "status": "AGREED", "amount": "500.00"},
                       {"ref": "C2", "description": "Delay", "status": "DISPUTED", "amount": "7000.00"}],
    "deduct_contra_statuses": ["AGREED"],
    "previously_certified_net": "10000.00",
    "vat_pct": "15",
    "payment_terms": {"due_date_days_after_application": 7, "final_date_days_after_due_date": 21,
                      "pay_less_notice_days_before_final_date": 5},
}


def test_payment_application_matches_hand_valuation_and_libreoffice(tmp_path: Path, recalc_status: str) -> None:
    out = tmp_path / "pa.xlsx"
    res = json.loads(_cli(PAY, ["--config-json", str(_json(tmp_path, "pa.json", PAY_CFG)), "--out", str(out)]).stdout)
    t = res["totals"]
    measured = Decimal("15000.00") + c2(Decimal("15000") * Decimal("0.3333")) + Decimal("12000.00")
    var = Decimal("2000.00")
    mos = Decimal("2400.00")
    gross = measured + var + mos
    ret = min(c2((measured + var) * Decimal("0.05")), Decimal("3000.00"))
    net = gross - ret - Decimal("500.00")
    due = net - Decimal("10000.00")
    assert t["measured_work"] == str(measured)
    assert t["gross_valuation"] == str(gross)
    assert t["retention_held"] == str(ret)
    assert t["amount_due_excl_vat"] == str(due)
    assert t["amount_due_incl_vat"] == str(due + c2(due * Decimal("0.15")))
    assert res["timeline"] == {"application_date": "2026-03-31", "due_date": "2026-04-07",
                               "final_date_for_payment": "2026-04-28", "pay_less_notice_deadline": "2026-04-23"}
    assert res["exposure"]["unagreed_variations_not_applied"] == "9000.00"
    assert res["exposure"]["disputed_contra_charges_not_deducted"] == "7000.00"
    assert res["warnings"], "over-measure of line 3 (12 of 10) must be flagged"
    assert res["formula_verification"]["status"] == recalc_status


@pytest.mark.parametrize("drop", ["vat_pct", "previously_certified_net", "include_variation_statuses"])
def test_payment_application_zero_assumption_gates(tmp_path: Path, drop: str) -> None:
    cfg = {k: v for k, v in PAY_CFG.items() if k != drop}
    _cli(PAY, ["--config-json", str(_json(tmp_path, "pa.json", cfg)), "--out", str(tmp_path / "pa.xlsx")], 3)


def test_payment_application_retention_limit_must_be_explicit(tmp_path: Path) -> None:
    cfg = json.loads(json.dumps(PAY_CFG))
    cfg["retention"].pop("limit_pct_of_subcontract_sum")
    _cli(PAY, ["--config-json", str(_json(tmp_path, "pa.json", cfg)), "--out", str(tmp_path / "pa.xlsx")], 3)


# --------------------------------------------------------------------------------------------
# Terms risk review
# --------------------------------------------------------------------------------------------
def test_terms_review_cites_clauses_and_reports_silent_topics(tmp_path: Path) -> None:
    doc = tmp_path / "subcontract.txt"
    doc.write_text("\n".join([
        "1 General",
        "1.1 The Subcontractor shall be paid within 14 days of the Contractor receiving payment from the Employer.",
        "1.2 Retention of 5% shall be deducted and half released at practical completion.",
        "2 Programme",
        "2.1 The Subcontractor shall complete within 12 weeks of the start date.",
    ]), encoding="utf-8")
    _cli(TERMS, ["--input", str(doc)], 4)
    tax = {"duration_unit_tokens": ["days", "weeks"], "risk_topics": [
        {"topic": "Pay when paid", "severity": "HIGH", "match_any": ["receiving payment from the employer"]},
        {"topic": "Retention", "severity": "MEDIUM", "match_any": ["retention"]},
        {"topic": "Liquidated damages", "severity": "HIGH", "severity_if_absent": "HIGH", "match_any": ["liquidated"]}]}
    res = json.loads(_cli(TERMS, ["--input", str(doc), "--schema-json", str(_json(tmp_path, "t.json", tax)),
                                  "--out-xlsx", str(tmp_path / "reg.xlsx")]).stdout)
    by_topic = {r["topic"]: r for r in res["register"]}
    assert by_topic["Pay when paid"]["clause"] == "1.1" and "14 days" in by_topic["Pay when paid"]["durations"]
    assert by_topic["Retention"]["clause"] == "1.2" and "5" in by_topic["Retention"]["percentages"]
    assert [n["topic"] for n in res["not_found"]] == ["Liquidated damages"]
    assert res["eitl_next_question"]
