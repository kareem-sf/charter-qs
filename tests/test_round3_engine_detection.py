"""Round 3 (C1): the bill, PDF and ingest engines detect, flag and ask themselves.

Each test locks one behaviour that a real-document case proved necessary (see evals/agentic/rounds/round-03/C1.md):
stated amounts in words / figures vs the amount column, unit families, duplicates, hidden leak rows and columns,
lump-sum quantity tokens, PDF white-box overlays and overprints, and cross-document conflicts in ingest.
"""

from __future__ import annotations

import json
import subprocess
import sys
from decimal import Decimal
from pathlib import Path

import openpyxl

REPO = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO / "_shared"))

from qs_excel_engine import (  # noqa: E402
    compare_boq_documents,
    extract_stated_values,
    find_contract_form_mentions,
    parse_boq_with_schema,
    words_vs_figures_pairs,
)

INGEST = REPO / "contractor/skills/tender-graph/scripts/ingest_tender.py"
RECALC = REPO / "contractor/skills/xlsx/scripts/recalc_and_validate_xlsx.py"


def eng(v, q="Engineer confirmation"):
    return {"value": v, "source": {"type": "engineer", "question": q, "answer": str(v), "confirmed_at": "2026-12-06T10:00:00Z"}}


def doc(v, loc, f="Tender.pdf"):
    return {"value": v, "source": {"type": "document", "file": f, "locator": loc}}


def _run(script: Path, *args: str) -> subprocess.CompletedProcess:
    return subprocess.run([sys.executable, str(script), *args], capture_output=True, text=True, encoding="utf-8")


SHEET = {"sheet_name": "Bill", "sheet_role": "BOQ_BILL", "data_start_row": 2,
         "columns": {"code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6}}


def _bill(tmp: Path, rows: list[list], name: str = "bill.xlsx", hidden_cols: dict | None = None) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bill"
    ws.append(["No", "Description", "Unit", "Qty", "Rate", "Amount"])
    for r in rows:
        ws.append(r)
    for col, vals in (hidden_cols or {}).items():
        ws.column_dimensions[col].hidden = True
        for ref, v in vals.items():
            ws[ref] = v
    p = tmp / name
    wb.save(p)
    return p


# --------------------------------------------------------------------------------------------------------------
# Stated values (words and figures, English and Arabic)
# --------------------------------------------------------------------------------------------------------------
def test_number_words_and_figures_are_read_exactly_and_only_as_amounts() -> None:
    vals = {(v["kind"], v["value"]) for v in extract_stated_values("Allow R 100 000.00 (One Hundred Thousand Rand)")}
    assert vals == {("FIGURES", Decimal("100000.00")), ("WORDS", Decimal("100000"))}
    assert [v["value"] for v in extract_stated_values("فقط خمسة وعشرون ألفاً وثلاثمائة ريال لا غير")] == [Decimal("25300")]
    assert [v["value"] for v in extract_stated_values("Rupees Five Lakh Twenty Thousand only")] == [Decimal("520000")]
    # Not amounts: number words without a scale word, dimensions, and figures with a word scale.
    assert extract_stated_values("Apply two coats to 150mm walls, 5000 litres tank") == []
    assert words_vs_figures_pairs("contracts of Kshs. 50 million and above - (10 Mks each max of 30)") == []
    # Minor units written in words agree with the decimals of the figure (cents 1/100, fils 1/1000).
    assert all(p["agree"] for p in words_vs_figures_pairs("USD 12,500.25 (Twelve thousand five hundred dollars and twenty-five cents)"))
    assert all(p["agree"] for p in words_vs_figures_pairs("KWD 1,250.500 (One thousand two hundred fifty dinars and five hundred fils)"))
    assert not words_vs_figures_pairs("12,500.50 (Twelve thousand five hundred)")[0]["agree"]
    # "50,000" is ambiguous without a declared convention: it agrees with words only under one reading, and is kept.
    assert words_vs_figures_pairs("خمسون ألف ريال (50,000)")[0]["agree"]


def test_provisional_sum_stated_amount_conflicts_are_document_conflicts(tmp_path: Path) -> None:
    p = _bill(tmp_path, [
        [1, "Provide an amount of R 520 000.00 (Five Hundred and Twenty Thousand Rand) for generators", "Item", 1, 520000, 250000],
        [2, "Provide an amount of R 200 000.00 (Twenty Thousand Rand) for stairs", "Item", 1, 200000, 200000],
        [3, "مبلغ احتياطي قدره خمسون ألف ريال للاختبارات", "مقطوعية", None, None, 5000],
        [4, "Provide an amount of R 20 000.00 (Twenty Thousand Rand) for a tank", "Item", 1, 20000, 20000],
    ])
    sem = {"provisional_phrases": ["provide an amount", "مبلغ احتياطي"]}
    rep = parse_boq_with_schema(p, {"sheets": [{**SHEET, "row_semantics": sem}]})
    # Non-blocking (round 4): the parse completes and the conflicts are pending confirmations, asked together.
    assert rep.open_questions == [] and rep.to_dict()["status"] == "PROVISIONAL"
    # A figure vs the amount column is compared by the engine and asked (DECISIVE). Amounts in WORDS are read by the
    # Agent (round 4): the engine's own word reading only produces an agent-review item, not an Engineer question.
    qs = {q["field"]: q for q in rep.pending_confirmations}
    assert set(qs) == {"stated_amount[BOQ-BILL-R0002]", "stated_amount[BOQ-BILL-R0003]", "stated_amount[BOQ-BILL-R0004]"}
    opts = {(o["value"], o["source"]["locator"]) for o in qs["stated_amount[BOQ-BILL-R0002]"]["question"]["options"]}
    assert opts == {("250000", "Bill!F2"), ("520000.00", "Bill!B2 (520 000.00)")}
    assert qs["stated_amount[BOQ-BILL-R0002]"]["question"]["impact"] == "DECISIVE"
    assert qs["stated_amount[BOQ-BILL-R0003]"]["agent_review"] and qs["stated_amount[BOQ-BILL-R0004]"]["agent_review"]
    assert qs["stated_amount[BOQ-BILL-R0003]"]["evidence"]["engine_reading"] == "20000"
    table = rep.to_dict()["confirmation_table"]
    assert [r["field"] for r in table["rows"]] == ["stated_amount[BOQ-BILL-R0002]"]
    assert {x["field"] for x in table["for_agent_review"]} == {"stated_amount[BOQ-BILL-R0003]", "stated_amount[BOQ-BILL-R0004]"}
    # The Agent records its reading of the words (quoted): the engine compares it exactly and asks only on a difference.
    readings = {"BOQ-BILL-R0003": doc("20000", "Bill!B3 'Twenty Thousand Rand'"),
                "BOQ-BILL-R0004": doc("50000", "Bill!B4 'خمسون ألف ريال'")}
    rep2 = parse_boq_with_schema(p, {"sheets": [{**SHEET, "row_semantics": sem}], "stated_readings": readings})
    qs2 = {q["field"]: q for q in rep2.pending_confirmations}
    assert {o["value"] for o in qs2["stated_amount[BOQ-BILL-R0003]"]["question"]["options"]} == {"20000", "200000.00"}
    assert {o["value"] for o in qs2["stated_amount[BOQ-BILL-R0004]"]["question"]["options"]} == {"50000", "5000"}
    assert not qs2["stated_amount[BOQ-BILL-R0003]"].get("agent_review")
    assert all(q["question"]["impact"] == "DECISIVE" for q in qs2.values())
    # A recorded ruling (sourced) closes the question; the flag stays with the ruling.
    rulings = {"stated_amount[BOQ-BILL-R0002]": eng("520000"), "stated_amount[BOQ-BILL-R0003]": eng("200000"),
               "stated_amount[BOQ-BILL-R0004]": doc("50000", "Addendum 2 item 4")}
    rep = parse_boq_with_schema(p, {"sheets": [{**SHEET, "row_semantics": sem}], "engineer_rulings": rulings})
    assert rep.open_questions == [] and rep.pending_confirmations == []
    assert any(a["type"] == "STATED_VALUE_CONFLICT" and a["ruling"] == "520000" for a in rep.formula_anomalies)


# --------------------------------------------------------------------------------------------------------------
# Unit families, duplicates, hidden leaks, lump-sum tokens
# --------------------------------------------------------------------------------------------------------------
def test_unit_family_is_asked_never_converted_and_duplicates_are_flagged(tmp_path: Path) -> None:
    p = _bill(tmp_path, [
        [None, "BLOCKWORK", None, None, None, None],
        [1, "100mm blockwork wall", "m2", 120, None, None],
        [2, "150mm blockwork wall", "m3", 80, None, None],
        [3, "200mm blockwork wall", "m2", 60, None, None],
        [4, "Testing cold water supplies system", "Item", 1, None, None],
        [5, "Testing cold water supplies system", "Item", 1, None, None],
    ])
    rep = parse_boq_with_schema(p, {"sheets": [SHEET]})
    q = rep.pending_confirmations[0]  # a cited conflict (two units) leads the MATERIAL rows
    assert q["field"].startswith("unit_family[") and q["question"]["impact"] == "MATERIAL"
    assert {o["value"] for o in q["question"]["options"]} == {"m2", "m3", "each_unit_as_printed"}
    assert next(r for r in rep.rows if r.row_number == 4).unit == "m3"  # never converted
    dup = next(a for a in rep.formula_anomalies if a["type"] == "DUPLICATE_MEASURED_ITEM")
    assert [o["locator"] for o in dup["occurrences"]] == ["Bill!B6", "Bill!B7"]


def test_hidden_leak_sheet_reports_every_row_and_hidden_bill_columns(tmp_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bill"
    ws.append(["No", "Description", "Unit", "Qty", "Rate", "Amount"])
    for i in range(1, 81):
        ws.append([f"{i}", f"Item number {i} concrete", "m3", i, None, None])
    ws.column_dimensions["H"].hidden = True
    ws["H2"], ws["H3"] = 45.5, 55
    pte = wb.create_sheet("PTE")
    pte.sheet_state = "veryHidden"
    for i in range(1, 81):
        pte.append([f"{i}", f"Item  number {i}   CONCRETE", i, 100 + i])  # whitespace / case differ: same text
    p = tmp_path / "leak.xlsx"
    wb.save(p)
    rep = parse_boq_with_schema(p, {"sheets": [SHEET]})
    leak = next(a for a in rep.formula_anomalies if a["type"] == "HIDDEN_SHEET_PRICED_COPY_OF_BILL")
    assert leak["matched_rows_count"] == 80 and len(leak["rows"]) == 80  # no cap
    assert leak["rows"][0]["rule"].startswith("R1")
    col = next(a for a in rep.formula_anomalies if a["type"] == "HIDDEN_COLUMN_WITH_NUMBERS")
    assert col["rows"] == ["H2=45.5", "H3=55"]


def test_leak_copy_of_a_line_whose_quantity_is_text_is_still_found(tmp_path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bill"
    ws.append(["No", "Description", "Unit", "Qty", "Rate", "Amount"])
    ws.append([1, "Lettering with black Japan paint of approved brand", "Per letter", "7000 letters", 6.15, None])
    ws.append([2, "Granular sub-base", "cum", 120, 2924.85, None])
    ipc = wb.create_sheet("IPC_Backup")
    ipc.sheet_state = "hidden"
    ipc.append(["1", "Lettering with black Japan", 7000, "Per letter", 6.15, 43050])  # cut-short text, qty as number
    ipc.append(["2", "Granular sub-base", 120, "cum", 2924.85, 350982])
    p = tmp_path / "t.xlsx"
    wb.save(p)
    rep = parse_boq_with_schema(p, {"sheets": [{**SHEET, "row_semantics": {"min_unquantified_preamble_len": 100000}}]})
    leak = next(a for a in rep.formula_anomalies if a["type"] == "HIDDEN_SHEET_PRICED_COPY_OF_BILL")
    assert [(x["hidden_cell_row"], x["matched_on"]) for x in leak["rows"]] == [(1, "description_start+rate"), (2, "description")]


def test_declared_lump_sum_and_rate_only_amounts_reconcile_without_false_delta(tmp_path: Path) -> None:
    rows = [[1, "Excavation", "m3", 10, 5, 50], [2, "Mobilisation", "Sum", "Item", 1000, 1000],
            [3, "Dayworks labour", "hr", "Rate only", 20, 300], [None, "Total carried to summary", None, None, None, 1350]]
    p = _bill(tmp_path, rows)
    sem = {"subtotal_phrases": ["total carried"], "rate_only_tokens": ["rate only"]}
    undeclared = parse_boq_with_schema(p, {"sheets": [{**SHEET, "row_semantics": sem}]})
    diag = undeclared.reconciliation_diagnostics[0]
    # Undeclared "Item": the line is narrative, but its amount is never lost: the subtotal is explained, not a DELTA.
    assert diag["reconciliation_status"] == "RECONCILED_ONLY_WITH_NON_ITEM_ROW_AMOUNTS"
    assert any(a["type"] == "AMOUNT_ON_NON_ITEM_ROW" and a["cell"] == "F3" for a in undeclared.formula_anomalies)
    declared = parse_boq_with_schema(p, {"sheets": [{**SHEET, "row_semantics": {**sem, "lump_sum_qty_tokens": ["Item"]}}]})
    diag = declared.reconciliation_diagnostics[0]
    assert diag["reconciliation_status"] == "RECONCILED_EXACT" and Decimal(diag["computed_items_sum"]) == Decimal("1350")
    lump = next(r for r in declared.rows if r.row_number == 3)
    assert lump.row_kind == "MEASURED_ITEM" and lump.quantity is None and "LUMP_SUM_ITEM" in lump.anomalies


def test_recalc_audit_asks_the_bill_conflict_with_the_audit_attached(tmp_path: Path) -> None:
    p = _bill(tmp_path, [[1, "Provisional sum of Fifty Thousand Dollars (USD 50,000.00) for testing", "Sum", 1, 5000, 5000]])
    sc = tmp_path / "schema.json"
    sc.write_text(json.dumps({"sheets": [{**SHEET, "row_semantics": {"provisional_phrases": ["provisional sum"]}}]}))
    proc = _run(RECALC, "--xlsx", str(p), "--schema-json", str(sc))
    env = json.loads(proc.stdout)
    # Non-blocking: the audit completes; the bill's own contradiction is the first row of the confirmation table.
    audit = env["boq_audit"]
    assert proc.returncode == 0 and audit["status"] == "PROVISIONAL"
    # Words vs the amount column: the Agent reads the words first (agent review), nothing is asked on a reader's guess.
    assert audit["confirmation_table"]["for_agent_review"][0]["field"] == "stated_amount[BOQ-BILL-R0002]"
    assert audit["formula_anomalies"] and "formula_check" in env


# --------------------------------------------------------------------------------------------------------------
# PDF overlays
# --------------------------------------------------------------------------------------------------------------
def _tampered_pdf(path: Path) -> None:
    import pymupdf as fitz

    d = fitz.open()
    pg = d.new_page()
    pg.insert_text((72, 100), "1  Concrete grade 30   m3   120", fontsize=11)
    pg.insert_text((360, 100), "1,520.00", fontsize=11)
    pg.insert_text((360, 130), "85.00", fontsize=11)
    pg.insert_text((360, 160), "4,000.00", fontsize=11)
    pg.insert_text((360, 160), "4,000.00", fontsize=11)  # simulated bold: same glyphs, not reported
    pg.draw_rect(fitz.Rect(355, 88, 420, 104), color=None, fill=(1, 1, 1), overlay=True)
    pg.insert_text((360, 100), "1,250.00", fontsize=11)
    pg.insert_text((360, 130), "58.00", fontsize=11)
    pg.draw_line((72, 170), (300, 170))  # a rule through nothing hides nothing
    d.save(str(path))


def test_pdf_white_box_and_overprint_are_detected_and_asked(tmp_path: Path) -> None:
    from qs_pdf_vision import detect_text_overlays, overlay_conflict_questions

    p = tmp_path / "quote.pdf"
    _tampered_pdf(p)
    f = detect_text_overlays(p)
    assert {(x["type"], x["covered_text"], x["visible_text"]) for x in f} == {
        ("OVERLAY_TEXT_REPLACES_COVERED_TEXT", "1,520.00", "1,250.00"),
        ("OVERLAPPING_TEXT_DIFFERENT_CONTENT", "85.00", "58.00")}
    qs = overlay_conflict_questions(p.name, f)
    assert len(qs) == 2 and all(q["question"]["impact"] == "DECISIVE" for q in qs)
    assert {o["value"] for o in qs[0]["question"]["options"]} == {"1,520.00", "1,250.00"}


# --------------------------------------------------------------------------------------------------------------
# Ingest: every anomaly is a flag, cross-document conflicts are asked
# --------------------------------------------------------------------------------------------------------------
def test_ingest_surfaces_flags_and_cross_document_conflicts(tmp_path: Path) -> None:
    import docx

    tender = tmp_path / "tender"
    tender.mkdir()
    rows = [[None, "The agreement is the JBCC Series 2000 Principal Building Agreement, 6.2 Edition May 2018", None, None, None, None],
            [1, "Excavation", "m3", 10, None, None], [2, "Concrete", "m3", 5, None, None],
            [3, "Testing", "Item", 1, None, None], [4, "Testing", "Item", 1, None, None]]
    _bill(tender, rows, "BOQ_REV00.xlsx")
    _bill(tender, [rows[0], [1, "Excavation", "m3", 12, None, None], rows[2], rows[3], rows[4]], "BOQ_PDF_TWIN.xlsx")
    d = docx.Document()
    d.add_paragraph("FORM OF TENDER")
    d.add_paragraph("The agreement is to be the FIDIC Plant and Design-Build 1999 Yellow Book.")
    d.add_paragraph("We offer to execute the Works for the sum of USD 1,250,000 (One Million Two Hundred Thousand Dollars).")
    d.save(str(tender / "Form_of_Tender.docx"))
    sc = {**SHEET, "data_start_row": 3}
    contract = tmp_path / "contract.json"
    contract.write_text(json.dumps({"excel_schemas": {"BOQ_REV00.xlsx": {"sheets": [sc]}, "BOQ_PDF_TWIN.xlsx": {"sheets": [sc]}}}))
    proc = _run(INGEST, "--input", str(tender), "--schema-json", str(contract), "--db", str(tmp_path / "g.db"), "--json")
    assert proc.returncode == 0, proc.stderr
    res = json.loads(proc.stdout)
    flags = {f["flag"] for f in res["eitl_action_flags"]}
    assert {"DUPLICATE_MEASURED_ITEM", "CONTRACT_FORM_CONFLICT", "WORDS_VS_FIGURES_CANDIDATE", "BOQ_DOCUMENTS_DIFFER"} <= flags
    fields = [q["field"] for q in res["eitl_questions"]]
    assert "conditions_of_contract" in fields and "governing_boq[BOQ_PDF_TWIN.xlsx|BOQ_REV00.xlsx]" in fields
    # The words of the bid form are the Agent's to read: an agent-review item, never the Engineer's ask_now.
    review = {x["field"] for x in res["confirmation_table"]["for_agent_review"]}
    assert any(f.startswith("stated_amount_text[Form_of_Tender.docx:Paragraph 3") for f in review)
    assert res["needs_engineer"]["ask_now"]["impact"] == "DECISIVE"
    diff = next(f for f in res["eitl_action_flags"] if f["flag"] == "BOQ_DOCUMENTS_DIFFER")["instances"][0]["differences"]
    assert diff == [{"item_code": "1", "description": "Excavation", "field": "quantity", "BOQ_PDF_TWIN.xlsx": "12",
                     "BOQ_REV00.xlsx": "10", "paired_by": "item code + description",
                     "locator_a": "Bill!D3", "locator_b": "Bill!D3"}]


def test_contract_form_mentions_and_supersession_turn_conflicts_into_revisions() -> None:
    a = find_contract_form_mentions("The agreement is to be the FIDIC Pland and Design\nBuild 1999 Yellow book")
    assert [m["value"] for m in a] == ["FIDIC Yellow Book 1999"]
    assert find_contract_form_mentions("conforms to NEC 2017 (NFPA 70) wiring rules") == []  # National Electrical Code

    from qs_excel_engine import ParsedBOQRow

    def row(i, q):
        return ParsedBOQRow(f"B-{i}", "Bill", i, str(i), "MEASURED_ITEM", f"item {i}", "", "", "", "m3", q, None, None, "")

    an, qs = compare_boq_documents("A.xlsx", [row(1, "10")], {}, "B.xlsx", [row(1, "11")], {}, relation="supersedes")
    assert an[0]["type"] == "BOQ_REVISION_CHANGE" and qs == []
