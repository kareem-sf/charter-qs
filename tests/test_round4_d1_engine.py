"""Round 4 (D1): the bill engines verify exactly and propose; the Agent reads; the Engineer answers one table.

Each test locks one behaviour that an unseen real document proved (see evals/agentic/rounds/round-04/D1.md): leak
copies cut short / abbreviated / re-wrapped, unit siblings and quantity outliers on Engineer-stated thresholds, the
DECISIVE hidden-scope question first, content pairing of two bills, every priced sheet of a returned quote, suspect
lines in the dry-cost seed, markup first with client lines for information only, masked / invisible PDF text, grouped
RFI candidates for a bills-only pack, and amounts in words read by the Agent.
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
    ParsedBOQRow,
    compare_boq_documents,
    extract_stated_values,
    parse_boq_with_schema,
    words_vs_figures_pairs,
)

PARSE = REPO / "contractor/skills/boq-packager/scripts/parse_boq_hierarchy.py"
INGEST = REPO / "contractor/skills/tender-graph/scripts/ingest_tender.py"
EXTRACT = REPO / "contractor/skills/bid-leveler/scripts/extract_returned_rfq_quotes.py"
SEED = REPO / "contractor/skills/dry-cost-builder/scripts/export_dry_cost_seed.py"
CLOSER = REPO / "contractor/skills/commercial-closer/scripts/close_tender_and_writeback.py"
HUNT = REPO / "contractor/skills/tender-rfi-hunter/scripts/hunt_rfi_conflicts.py"

SHEET = {"sheet_name": "Bill", "sheet_role": "BOQ_BILL", "data_start_row": 2,
         "columns": {"code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6}}


def eng(v, q="Engineer confirmation"):
    return {"value": v, "source": {"type": "engineer", "question": q, "answer": str(v), "confirmed_at": "2026-12-07T10:00:00Z"}}


def doc(v, loc, f="bill.xlsx", quote=None):
    src = {"type": "document", "file": f, "locator": loc}
    if quote:
        src["quote"] = quote
    return {"value": v, "source": src}


def _run(script: Path, *args: str) -> subprocess.CompletedProcess:
    return subprocess.run([sys.executable, str(script), *args], capture_output=True, text=True, encoding="utf-8")


def _bill(tmp: Path, rows: list[list], name: str = "bill.xlsx") -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bill"
    ws.append(["No", "Description", "Unit", "Qty", "Rate", "Amount"])
    for r in rows:
        ws.append(r)
    p = tmp / name
    wb.save(p)
    return p


RULES = {"quantity_outlier_ratio": eng(10), "sibling_word_differences": eng(2)}


# ----------------------------------------------------------------------------------------------------------------
# Gap 1: leak copies whose descriptions were cut short, abbreviated or re-wrapped
# ----------------------------------------------------------------------------------------------------------------
def test_hidden_copy_with_abbreviated_truncated_and_rewrapped_text_is_matched_with_evidence(tmp_path: Path) -> None:
    p = _bill(tmp_path, [
        [1, "Excavation in ordinary soil not exceeding 1.5 m deep", "m3", 420, None, None],
        [2, "Reinforced concrete grade 25 in ground beams", "m3", 37, None, None],
        [3, "Formwork to sides of ground beams", "m2", 112, None, None],
        [4, "Mild steel reinforcement bars", "t", 6.5, None, None],
    ])
    wb = openpyxl.load_workbook(p)
    h = wb.create_sheet("Est")
    h.sheet_state = "hidden"
    h.append(["E1", "Exc. in ord. soil n.e. 1.5 m", 420, 85])         # abbreviated, quantity equal
    h.append(["E2", "Reinforced concrete grade 25", 37, 2100])        # cut short, quantity equal
    h.append([None, "Formwork to sides"])                              # re-wrapped over two rows
    h.append(["E3", "of ground beams", 112, 310])
    h.append(["E4", "Mild steel reinf.", 9, 18000])                    # abbreviated, unique, other quantity
    h.append(["D2", "Head office visit", 5, 57])                       # decoy: a reference is not a description
    wb.save(p)
    rep = parse_boq_with_schema(p, {"sheets": [SHEET]})
    leak = next(a for a in rep.formula_anomalies if a["type"] == "HIDDEN_SHEET_PRICED_COPY_OF_BILL")
    got = {r["hidden_cell_row"]: (r["bill_item"], r["matched_on"]) for r in leak["rows"]}
    assert got == {1: ("BOQ-BILL-R0002", "abbreviated_description+number"),
                   2: ("BOQ-BILL-R0003", "abbreviated_description+number"),
                   4: ("BOQ-BILL-R0004", "abbreviated_description+number"),
                   5: ("BOQ-BILL-R0005", "abbreviated_description_unique")}
    ev = next(r for r in leak["rows"] if r["hidden_cell_row"] == 4)["evidence"]["candidates"][0]
    assert ev["text_read_from"] == "row+rows_above" and ev["equal_numbers"] == {"quantity": "112"}
    assert "R5" in leak["match_rules"]["abbreviated_description+number"]
    assert any(a.startswith("MATCHED_IN_HIDDEN_SHEET:Est!R1") for a in next(r for r in rep.rows if r.row_number == 2).anomalies)
    assert any(q["field"] == "hidden_sheet[bill.xlsx:Est]" for q in rep.pending_confirmations)


# ----------------------------------------------------------------------------------------------------------------
# Gaps 2-4: units, outliers, hidden scope first, duplicate sums - non-blocking, one table
# ----------------------------------------------------------------------------------------------------------------
def test_scope_first_then_units_and_outliers_on_stated_thresholds(tmp_path: Path) -> None:
    p = _bill(tmp_path, [
        [None, "EXCAVATION", None, None, None, None],
        [1, "Labour intensive construction methods", "m3", 20, None, None],
        [2, "Conventional construction methods", "m2", 20, None, None],      # sibling in another unit
        [None, "SOFTBOARD", None, None, None, None],
        [3, "(i) 5500mm x 165mm", "m", 25, None, None],
        [4, "(ii) 5500mm x 1025mm", "m", 400, None, None],                    # x10 typo among its family
        [5, "(iii) 6100mm x 1800mm", "m", 15, None, None],
        [6, "(iv) 250mm x 250mm", "m", 10, None, None],
        [7, "Provisional sum for testing", "Prov sum", 1, None, 5000],
        [8, "Provisional sum for testing", "Prov sum", 1, None, 5000],
        [9, "Hidden extra line", "m2", 50, None, None],
    ])
    wb = openpyxl.load_workbook(p)
    wb["Bill"].row_dimensions[12].hidden = True
    wb.save(p)
    sem = {"provisional_unit_tokens": ["PROV SUM"]}
    # Without thresholds: everything else is reported, the two thresholds are pending rows, the checks are not run.
    rep = parse_boq_with_schema(p, {"sheets": [{**SHEET, "row_semantics": sem}]})
    assert rep.open_questions == [] and rep.to_dict()["status"] == "PROVISIONAL"
    fields = [m["field"] for m in rep.pending_confirmations]
    assert fields[0] == "include_hidden_rows" and rep.pending_confirmations[0]["question"]["impact"] == "DECISIVE"
    assert "plausibility_rules.quantity_outlier_ratio" in fields and "plausibility_rules.sibling_word_differences" in fields
    assert any(a["type"] == "PLAUSIBILITY_CHECKS_NOT_RUN" for a in rep.formula_anomalies)
    dup = next(m for m in rep.pending_confirmations if m["field"].startswith("duplicate_provisional_sum["))
    assert "adds 5000" in dup["question"]["question_en"]
    # With the Engineer's thresholds: sibling unit and the x10 quantity are flagged and asked, never changed.
    rep = parse_boq_with_schema(p, {"sheets": [{**SHEET, "row_semantics": sem}], "plausibility_rules": RULES})
    types = {a["type"]: a for a in rep.formula_anomalies}
    assert "BOQ-BILL-R0004" in types["UNIT_INCONSISTENT_WITH_SIBLINGS"]["rows"]
    assert types["QUANTITY_ORDER_OF_MAGNITUDE_OUTLIER"]["rows"] == ["BOQ-BILL-R0007"]
    order = [m["field"] for m in rep.pending_confirmations]
    assert order[0] == "include_hidden_rows" and "quantity_outlier[BOQ-BILL-R0007]" in order
    assert next(r for r in rep.rows if r.row_number == 7).quantity == "400"
    # The CLI completes (exit 0) with one consolidated table; DECISIVE scope is its first row.
    sc = tmp_path / "s.json"
    sc.write_text(json.dumps({"sheets": [{**SHEET, "row_semantics": sem}], "plausibility_rules": RULES}))
    proc = _run(PARSE, "--boq", str(p), "--schema-json", str(sc))
    out = json.loads(proc.stdout)
    assert proc.returncode == 0 and out["confirmation_table"]["rows"][0]["field"] == "include_hidden_rows"


def test_threshold_from_a_document_must_quote_the_rule_and_siblings_need_a_shared_word(tmp_path: Path) -> None:
    p = _bill(tmp_path, [[1, "50 mm dia.", "No", 10, None, None], [2, "Concrete casing", "m3", 10, None, None],
                         [3, "Concrete casing to valves", "m3", 4, None, None]])
    rules = {"quantity_outlier_ratio": doc(10, "Page 4 total 2,400"), "sibling_word_differences": eng(2)}
    rep = parse_boq_with_schema(p, {"sheets": [SHEET], "plausibility_rules": rules})
    assert any(m["field"] == "plausibility_rules.quantity_outlier_ratio" for m in rep.pending_confirmations)
    assert not any(a["type"] == "UNIT_INCONSISTENT_WITH_SIBLINGS" for a in rep.formula_anomalies)  # nothing in common
    rules["quantity_outlier_ratio"] = doc(10, "Preamble note 3", quote="quantities differing tenfold are to be queried")
    rep = parse_boq_with_schema(p, {"sheets": [SHEET], "plausibility_rules": rules})
    assert not any(m["field"].startswith("plausibility_rules") for m in rep.pending_confirmations)


def test_related_items_declared_by_the_agent_are_compared(tmp_path: Path) -> None:
    p = _bill(tmp_path, [[1, "Prime coat MC-30", "m2", 120000, None, None],
                         [2, "Asphalt wearing course 40mm", "m2", 12000, None, None]])
    rules = {**RULES, "related_item_groups": [{"items": ["Bill!R2", "Bill!R3"], "reason": "the prime coat covers the surfaced area"}]}
    rep = parse_boq_with_schema(p, {"sheets": [SHEET], "plausibility_rules": rules})
    out = next(a for a in rep.formula_anomalies if a["type"] == "QUANTITY_ORDER_OF_MAGNITUDE_OUTLIER")
    assert set(out["rows"]) == {"BOQ-BILL-R0002", "BOQ-BILL-R0003"} and "declared by the Agent" in out["detail"]


# ----------------------------------------------------------------------------------------------------------------
# Gap 5: pairing two bills by content, at the stored precision
# ----------------------------------------------------------------------------------------------------------------
def _row(rid: str, code: str, desc: str, unit: str, qty: str | None, heading: str = "H") -> ParsedBOQRow:
    return ParsedBOQRow(rid, "Bill", int(rid.split("R")[-1]), code, "MEASURED_ITEM", desc, desc, heading, "", unit, qty,
                        None, None, "")


def test_identical_repeated_lines_pair_by_content_and_doubles_compare_at_sheet_precision() -> None:
    a = [_row("A-R1", "", "(a) Asphalt layers", "m3", "100"), _row("A-R2", "", "(a) Asphalt layers", "m3", "100"),
         _row("A-R3", "1.2", "Steel", "t", "258.59999999999997"), _row("A-R4", "1.3", "Kerbs", "m", "0")]
    b = [_row("B-R1", "", "(a) Asphalt  layers", "m³", "100"), _row("B-R2", "", "(a) asphalt layers", "m3", "100"),
         _row("B-R3", "1.2", "Steel", "t", "258.6"), _row("B-R4", "1.3", "Kerbs", "m", None)]
    an, qs = compare_boq_documents("A.xlsx", a, {}, "B.pdf", b, {}, relation="same_tender")
    assert an[0]["paired_items"] == 4 and not an[0]["only_in_a"] and not an[0]["only_in_b"]
    assert [d["field"] for d in an[0]["differences"]] == ["quantity_zero_vs_blank"]
    assert qs == []  # nothing material: no governing-bill question


def test_unpaired_lines_get_proposals_and_a_confirmed_pair_is_compared() -> None:
    a = [_row("A-R1", "C1", "Excavation in hard rock", "m3", "50")]
    b = [_row("B-R1", "C1-x", "Hard rock excavation (re-worded across two lines)", "m3", "50")]
    an, qs = compare_boq_documents("A.xlsx", a, {}, "B.pdf", b, {}, relation="same_tender")
    assert an[0]["pairing_proposals"][0]["same_quantity"] and qs[0]["agent_review"]
    an, qs = compare_boq_documents("A.xlsx", a, {}, "B.pdf", b, {}, relation="same_tender", confirmed_pairs=[["A-R1", "B-R1"]])
    assert an[0]["paired_items"] == 1 and an[0]["paired_by_rule"] == {"confirmed by the Agent from the engine's proposal": 1}


# ----------------------------------------------------------------------------------------------------------------
# Gap 6: every priced sheet of a returned quote in one run
# ----------------------------------------------------------------------------------------------------------------
def test_extractor_reads_every_declared_priced_sheet_in_one_run(tmp_path: Path) -> None:
    def book(path: Path, rate: bool) -> None:
        wb = openpyxl.Workbook()
        for i, name in enumerate(["Earthworks", "Concrete"]):
            ws = wb.active if i == 0 else wb.create_sheet()
            ws.title = name
            ws.append(["Item", "Description", "Unit", "Qty", "Rate"])
            for k in (1, 2):
                ws.append([f"{k}", f"{name} line {k}", "m3", 10 * k, (100 + k) if rate else None])
        notes = wb.create_sheet("Notes")
        notes.append(["Discount", 5])
        wb.save(path)
    book(tmp_path / "issued.xlsx", False)
    book(tmp_path / "ret.xlsx", True)
    lay = {"sheets": [{"sheet": s, "first_data_row": 2, "columns": {"item_code": 1, "description": 2, "unit": 3,
                                                                    "quantity": 4, "combined_rate": 5}} for s in ("Earthworks", "Concrete")]}
    (tmp_path / "l.json").write_text(json.dumps({"issued.xlsx": lay, "ret.xlsx": lay}))
    out = tmp_path / "q.json"
    proc = _run(EXTRACT, "--baseline-rfq", str(tmp_path / "issued.xlsx"), "--vendor", f"B={tmp_path / 'ret.xlsx'}",
                "--package-code", "P", "--out-json", str(out), "--layout-json", str(tmp_path / "l.json"))
    res = json.loads(out.read_text(encoding="utf-8"))
    assert proc.returncode == 0 and len(res["bidders"][0]["quoted_items"]) == 4
    assert {x["sheet"] for x in res["bidders"][0]["sheets_read"]} == {"Earthworks", "Concrete"}
    assert any(a["type"] == "SHEET_WITH_NUMBERS_NOT_READ" and "Notes" in a["vendor_cell"] for a in res["stealth_rfq_tampering_alerts"])


# ----------------------------------------------------------------------------------------------------------------
# Gaps 7 and 10: suspect lines in the seed; a bills-only pack gives grouped RFI candidates
# ----------------------------------------------------------------------------------------------------------------
def test_seed_flags_suspect_lines_and_hunter_scales_to_a_bills_only_pack(tmp_path: Path) -> None:
    tender = tmp_path / "t"
    tender.mkdir()
    rows = [[i, f"Line {i} of works", "m2", 10 + i, None, None] for i in range(1, 30)]
    p = _bill(tender, rows)
    wb = openpyxl.load_workbook(p)
    h = wb.create_sheet("Old")
    h.sheet_state = "hidden"
    h.append(["Line 3 of works", 13, 99])
    wb.save(p)
    (tmp_path / "c.json").write_text(json.dumps({"excel_schemas": {"bill.xlsx": {"sheets": [SHEET]}}}))
    db = tmp_path / "g.db"
    assert _run(INGEST, "--input", str(tender), "--schema-json", str(tmp_path / "c.json"), "--db", str(db), "--json").returncode == 0
    seed = json.loads(_run(SEED, "--db", str(db), "--out", str(tmp_path / "s.json")).stdout)
    assert seed["suspect_lines_count"] == 1 and seed["suspect_lines"][0]["flags"][0].startswith("MATCHED_IN_HIDDEN_SHEET")
    item = next(i for i in json.loads((tmp_path / "s.json").read_text(encoding="utf-8"))["boq_cost_items"] if i.get("suspect_flags"))
    assert item["rfi_flag"].startswith("SUSPECT")
    hunt = json.loads(_run(HUNT, "--db", str(db)).stdout)
    kinds = [c["candidate_type"] for c in hunt["candidates"]]
    assert kinds.count("PACK_HOLDS_NO_SPECIFICATION_OR_DRAWINGS") == 1 and "UNLINKED_SPEC_OR_DRAWING_SCOPE" not in kinds
    assert hunt["total_rfi_candidates"] <= 3  # 29 lines: grouped findings, not one RFI per line


# ----------------------------------------------------------------------------------------------------------------
# Gap 8: markup first; the client's percentage / contingency lines for information only, each base asked
# ----------------------------------------------------------------------------------------------------------------
def test_closer_never_offers_the_clients_lines_as_the_contractors_figures(tmp_path: Path) -> None:
    boq = _bill(tmp_path, [[1, "Pump set, 70% efficiency at duty point", "No", 1, None, None],
                           [2, "Contractor's charges and profit on PC sum", "%", 200000, None, None],
                           [3, "Contingency equal to 10% of the total", "Item", 1, None, None]])
    wb = openpyxl.load_workbook(boq)
    wb["Bill"].append([None, "Add 20% Contingency", None, None, None, 41000])
    wb.save(boq)
    (tmp_path / "s.json").write_text(json.dumps({"sheets": [SHEET]}))
    (tmp_path / "c.json").write_text("{}")
    env = json.loads(_run(CLOSER, "--config-json", str(tmp_path / "c.json"), "--out-settlement", str(tmp_path / "o.xlsx"),
                          "--client-boq", str(boq), "--schema-json", str(tmp_path / "s.json"),
                          "--out-priced-boq", str(tmp_path / "p.xlsx")).stdout)
    assert env["ask_now"]["field"] == "ohp_markup_pct" and env["ask_now"]["options"] == []
    info = {i["source"]["locator"] for i in env["ask_now"]["for_information_not_an_option"]}
    assert {"Bill!R3", "Bill!R4", "Bill!R5"} <= info and "Bill!R2" not in info  # a specification % is not a line
    table = next(f for f in env["findings_so_far"] if f["type"] == "PENDING_CONFIRMATIONS")["confirmation_table"]
    assert "percentage_line_base[BOQ-BILL-R0003]" in {r["field"] for r in table["rows"]}


# ----------------------------------------------------------------------------------------------------------------
# Gap 9: masked and invisible PDF text
# ----------------------------------------------------------------------------------------------------------------
def test_pdf_white_text_curved_and_image_masks_are_found_and_a_frame_is_not(tmp_path: Path) -> None:
    import pymupdf as fitz

    sys.path.insert(0, str(REPO / "_shared"))
    from qs_pdf_vision import detect_text_overlays, overlay_conflict_questions

    d = fitz.open()
    pg = d.new_page()
    sh = pg.new_shape()                                   # a black frame: outer and inner outline, even-odd
    sh.draw_rect(fitz.Rect(20, 20, 575, 820))
    sh.draw_rect(fitz.Rect(24, 24, 571, 816))
    sh.finish(fill=(0, 0, 0), color=None, even_odd=True)
    sh.commit()
    pg.insert_text((72, 100), "Item 1 amount 4,500.00", fontsize=10)
    pg.insert_text((72, 140), "9,999,999.00", fontsize=10, color=(1, 1, 1))          # white on white
    pg.insert_text((72, 180), "Qty 75", fontsize=10)
    sh = pg.new_shape()
    sh.draw_oval(fitz.Rect(66, 168, 120, 186))
    sh.finish(fill=(1, 1, 1), color=None)
    sh.commit()                                                                         # curved white mask
    pg.insert_text((72, 220), "Rate 310.00", fontsize=10)
    pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 4, 4), False)
    pix.set_rect(pix.irect, (255, 255, 255))
    pg.insert_image(fitz.Rect(66, 208, 140, 226), pixmap=pix, keep_proportion=False)   # image mask
    path = tmp_path / "m.pdf"
    d.save(path)
    found = {(f["type"], f["covered_text"]) for f in detect_text_overlays(path)}
    assert ("INVISIBLE_TEXT", "9,999,999.00") in found
    assert ("TEXT_COVERED_BY_FILLED_BOX", "Qty75") in found and ("TEXT_COVERED_BY_IMAGE", "Rate310.00") in found
    assert not any(t == "INVISIBLE_TEXT" and "Item" in c for t, c in found)  # black text inside a black frame's hole
    qs = {q["field"] for q in overlay_conflict_questions("m.pdf", detect_text_overlays(path))}
    assert qs == {"pdf_masked_text[m.pdf]", "pdf_invisible_text[m.pdf]"}


# ----------------------------------------------------------------------------------------------------------------
# Words read by the Agent; one shared reader for scales and halves
# ----------------------------------------------------------------------------------------------------------------
def test_reader_scales_and_halves_and_the_agents_reading_is_compared_exactly(tmp_path: Path) -> None:
    assert [str(v["value"]) for v in extract_stated_values("USD 1.5 million")] == ["1500000.0"]
    assert words_vs_figures_pairs("مبلغ مليون ونصف ريال (1,500,000)")[0]["agree"]
    assert words_vs_figures_pairs("خمسون ألف ريال (٥٠٬٠٠٠)")[0]["agree"]
    p = _bill(tmp_path, [[1, "Provisional sum of Twenty Thousand Rand for signage", "Sum", 1, None, Decimal("20000")]])
    sem = {"provisional_phrases": ["provisional sum"]}
    rep = parse_boq_with_schema(p, {"sheets": [{**SHEET, "row_semantics": sem}],
                                    "stated_readings": {"BOQ-BILL-R0002": doc("20000", "Bill!B2", quote="Twenty Thousand Rand")}})
    assert rep.pending_confirmations == []
    rep = parse_boq_with_schema(p, {"sheets": [{**SHEET, "row_semantics": sem}],
                                    "stated_readings": {"BOQ-BILL-R0002": doc("2000", "Bill!B2", quote="Two Thousand Rand")}})
    q = rep.pending_confirmations[0]["question"]
    assert q["impact"] == "DECISIVE" and {o["value"] for o in q["options"]} == {"2000", "20000"}


def test_thresholds_and_rulings_accept_multi_statement_facts(tmp_path: Path) -> None:
    p = _bill(tmp_path, [[1, "(i) 5500mm x 165mm", "m", 25, None, None], [2, "(ii) 5500mm x 1025mm", "m", 400, None, None],
                         [3, "(iii) 250mm x 250mm", "m", 10, None, None]])
    two = {"statements": [doc(10, "Preamble note 3", quote="query any quantity ten times its neighbours"), eng(10)]}
    rep = parse_boq_with_schema(p, {"sheets": [SHEET], "plausibility_rules": {"quantity_outlier_ratio": two,
                                                                             "sibling_word_differences": eng(2)}})
    assert any(a["type"] == "QUANTITY_ORDER_OF_MAGNITUDE_OUTLIER" for a in rep.formula_anomalies)
    differ = {"statements": [doc(10, "Preamble note 3", quote="ten times"), eng(5)]}
    rep = parse_boq_with_schema(p, {"sheets": [SHEET], "plausibility_rules": {"quantity_outlier_ratio": differ,
                                                                             "sibling_word_differences": eng(2)}})
    q = next(m for m in rep.pending_confirmations if m["field"] == "plausibility_rules.quantity_outlier_ratio")
    assert {str(o["value"]) for o in q["question"]["options"]} >= {"10", "5"}  # a conflict: both cited values offered
    ruled = {"statements": [eng(True), {"value": False, "source": {"type": "document", "file": "b", "locator": "Note 1"}}],
             "ruling": eng(True)}
    rep = parse_boq_with_schema(p, {"sheets": [SHEET], "engineer_rulings": {"include_hidden_rows": ruled}})
    assert not any(m["field"] == "include_hidden_rows" for m in rep.pending_confirmations)
