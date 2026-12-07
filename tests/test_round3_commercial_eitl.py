"""Round 3 (C1): the commercial engines ask the question that applies and carry only traceable values.

Locks the behaviours proven on real-document cases (see evals/agentic/rounds/round-03/C1.md): schema-driven
returned-RFQ extraction with every change flagged, the plug question that applies, the dry-cost seed citing only
cells that hold the value, and the commercial closer asking the decisive questions first.
"""

from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

import openpyxl

REPO = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO / "_shared"))

INGEST = REPO / "contractor/skills/tender-graph/scripts/ingest_tender.py"
EXTRACT = REPO / "contractor/skills/bid-leveler/scripts/extract_returned_rfq_quotes.py"
LEVELER = REPO / "contractor/skills/bid-leveler/scripts/audit_and_level_bids.py"
SEED = REPO / "contractor/skills/dry-cost-builder/scripts/export_dry_cost_seed.py"
CLOSER = REPO / "contractor/skills/commercial-closer/scripts/close_tender_and_writeback.py"


def eng(v, q="Engineer confirmation"):
    return {"value": v, "source": {"type": "engineer", "question": q, "answer": str(v), "confirmed_at": "2026-12-06T10:00:00Z"}}


def doc(v, loc, f="Tender.pdf"):
    return {"value": v, "source": {"type": "document", "file": f, "locator": loc}}


def _run(script: Path, *args: str) -> subprocess.CompletedProcess:
    return subprocess.run([sys.executable, str(script), *args], capture_output=True, text=True, encoding="utf-8")


SHEET = {"sheet_name": "Bill", "sheet_role": "BOQ_BILL", "data_start_row": 2,
         "columns": {"code_col": 1, "description_col": 2, "unit_col": 3, "qty_col": 4, "rate_col": 5, "amount_col": 6}}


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


# --------------------------------------------------------------------------------------------------------------
# Returned RFQs: schema-driven layout and every change flagged
# --------------------------------------------------------------------------------------------------------------
def _issued_rfq(path: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.create_sheet("RFQ_BOQ_Pricing")
    ws.append(["Master_BOQ_ID", "Item Code", "Description", "Unit", "Quantity", "Supply", "Install", "Combined", "Total", "Brand"])
    for i, (d, u, q) in enumerate([("FCU 3.5 TR", "Nr", 8), ("GI Ductwork", "kg", 1500), ("Grilles", "Nr", 40)], start=2):
        ws.append([f"X{i - 1}", f"02.0{i - 1}", d, u, q, None, None, f"=F{i}+G{i}", f"=E{i}*H{i}", ""])
    wb.save(path)


def test_extractor_flags_every_change_and_asks_for_an_undeclared_layout(tmp_path: Path) -> None:
    base = tmp_path / "RFQ.xlsx"
    _issued_rfq(base)
    ret = openpyxl.load_workbook(base)
    ws = ret["RFQ_BOQ_Pricing"]
    ws["C3"] = "GI Ductwork (excluding insulation)"
    ws["E2"], ws["F2"], ws["G2"] = 6, 3000, 1100
    ws["D3"], ws["F3"], ws["G3"] = "m2", 20, 5
    ws.row_dimensions[4].hidden = True
    ws["F4"], ws["G4"] = 100, 20
    ws.append(["X9", "99", "Extra item", "Nr", 1, 5, 5, None, None, None])
    ret.save(tmp_path / "A.xlsx")
    out = tmp_path / "lvl.json"
    proc = _run(EXTRACT, "--baseline-rfq", str(base), "--vendor", f"Alpha={tmp_path / 'A.xlsx'}", "--package-code", "WP",
                "--out-json", str(out))
    assert proc.returncode == 0, proc.stdout + proc.stderr
    kinds = {(a["master_boq_id"], a["type"]) for a in json.loads(out.read_text(encoding="utf-8"))["stealth_rfq_tampering_alerts"]}
    assert kinds == {("X1", "QTY_TAMPERED"), ("X2", "DESCRIPTION_TAMPERED"), ("X2", "UNIT_TAMPERED"),
                     ("X3", "ROW_HIDDEN_IN_QUOTE"), ("X9", "ROW_ADDED")}

    # A bidder's own template: exit 3 naming the file, with its sheets as options; then the declared layout reads it.
    own = openpyxl.Workbook()
    own.active.title = "Cover"
    q = own.create_sheet("Our Prices")
    q.append(["Ref", "Scope", "UOM", "Qty", "Unit Price"])
    for code, d_, u, n, r in [("02.01", "FCU 3.5 TR", "Nr", 8, 4100), ("02.02", "GI Ductwork", "kg", 1500, 26)]:
        q.append([code, d_, u, n, r])
    own.save(tmp_path / "B.xlsx")
    proc = _run(EXTRACT, "--baseline-rfq", str(base), "--vendor", f"Beta={tmp_path / 'B.xlsx'}", "--package-code", "WP",
                "--out-json", str(out))
    env = json.loads(proc.stdout)
    assert proc.returncode == 3 and env["ask_now"]["field"] == "rfq_layout[B.xlsx]"
    assert {o["value"] for o in env["ask_now"]["options"]} == {"Cover", "Our Prices"}
    layout = tmp_path / "layout.json"
    layout.write_text(json.dumps({
        "RFQ.xlsx": {"sheet": "RFQ_BOQ_Pricing", "first_data_row": 2,
                     "columns": {"item_code": "B", "description": "C", "unit": "D", "quantity": "E"}},
        "B.xlsx": {"sheet": "Our Prices", "first_data_row": 2,
                   "columns": {"item_code": "A", "description": "B", "unit": "C", "quantity": "D", "combined_rate": "E"}}}))
    proc = _run(EXTRACT, "--baseline-rfq", str(base), "--vendor", f"Beta={tmp_path / 'B.xlsx'}", "--package-code", "WP",
                "--out-json", str(out), "--layout-json", str(layout))
    assert proc.returncode == 0, proc.stdout
    payload = json.loads(out.read_text(encoding="utf-8"))
    assert [(i["master_boq_id"], i["raw_rate"]) for i in payload["bidders"][0]["quoted_items"]] == [("02.01", "4100"), ("02.02", "26")]
    assert [(a["master_boq_id"], a["type"]) for a in payload["stealth_rfq_tampering_alerts"]] == [("02.03", "ROW_DELETED")]


def _lvl_cfg(quotes: dict[str, list]) -> dict:
    bidders = []
    for name, items in quotes.items():
        bidders.append({"name": name, "currency": doc("SAR", "cover", f"{name}.pdf"),
                        "prices_include_vat": doc(False, "basis", f"{name}.pdf"),
                        "confirmed_exclusions_loading": eng("0"), "confirmed_financing_loading": eng("0"),
                        "quoted_items": [{"master_boq_id": m, "raw_rate": r, "quoted_unit": u} for m, r, u in items]})
    return {"package_code": "WP", "base_currency": doc("SAR", "Form of Tender"),
            "boq_items": [{"master_boq_id": "X1", "description": "FCU", "unit": "Nr", "quantity": "8"},
                          {"master_boq_id": "X2", "description": "Duct", "unit": "kg", "quantity": "1500"}],
            "bidders": bidders}


def test_leveler_asks_the_plug_question_that_applies(tmp_path: Path) -> None:
    p = tmp_path / "in.json"
    # X2 priced by one peer only: no peer rule applies; the single peer's rate is shown, never taken.
    p.write_text(json.dumps(_lvl_cfg({"A": [("X1", "4100", "Nr")], "B": [("X1", "4300", "Nr"), ("X2", "27", "kg")]})))
    env = json.loads(_run(LEVELER, "--input-json", str(p), "--out", str(tmp_path / "l.xlsx")).stdout)
    assert env["ask_now"]["field"] == "custom_plug_rates.X2" and env["missing_count"] == 1
    assert env["ask_now"]["options"][0]["value"] == "27"
    # Two priced peers on the gap: now the peer strategy is the question.
    p.write_text(json.dumps(_lvl_cfg({"A": [("X1", "4100", "Nr")], "B": [("X1", "4300", "Nr"), ("X2", "27", "kg")],
                                      "C": [("X1", "4200", "Nr"), ("X2", "25", "kg")]})))
    env = json.loads(_run(LEVELER, "--input-json", str(p), "--out", str(tmp_path / "l.xlsx")).stdout)
    assert env["ask_now"]["field"] == "plug_rate_strategy"
    # No gap at all: the plug rule is never asked.
    p.write_text(json.dumps(_lvl_cfg({"A": [("X1", "4100", "Nr"), ("X2", "26", "kg")], "B": [("X1", "4300", "Nr"), ("X2", "27", "kg")]})))
    proc = _run(LEVELER, "--input-json", str(p), "--out", str(tmp_path / "l.xlsx"))
    assert proc.returncode == 0 and "plug_rate_strategy" not in {e["field"] for e in json.loads(proc.stdout)["fact_ledger"]}


# --------------------------------------------------------------------------------------------------------------
# Dry-cost seed: every carried value traces to a cell
# --------------------------------------------------------------------------------------------------------------
def test_seed_carries_only_values_that_exist_in_the_cited_cell(tmp_path: Path) -> None:
    tender = tmp_path / "t"
    tender.mkdir()
    _bill(tender, [[1, "FCU 3.5 TR", "Nr", 8, None, None], [2, "Provisional sum for landscaping", "Sum", None, None, 20000],
                   [3, "Provisional sum for signage", "Nr", 4, None, 8000]], "boq.xlsx")
    sc = {**SHEET, "row_semantics": {"provisional_phrases": ["provisional sum"]}}
    contract = tmp_path / "c.json"
    contract.write_text(json.dumps({"excel_schemas": {"boq.xlsx": {"sheets": [sc]}}}))
    db = tmp_path / "g.db"
    assert _run(INGEST, "--input", str(tender), "--schema-json", str(contract), "--db", str(db)).returncode == 0
    cfg = _lvl_cfg({"A": [("BOQ-BILL-R0002", "4100", "Nr")], "B": [("BOQ-BILL-R0002", "4300", "Nr")]})
    cfg["boq_items"] = [{"master_boq_id": "BOQ-BILL-R0002", "description": "FCU", "unit": "Nr", "quantity": "8"}]
    cfg["selected_winner"] = "A"
    lin = tmp_path / "lvl.json"
    lin.write_text(json.dumps(cfg))
    comp = tmp_path / "Bid_Comparison.xlsx"
    assert _run(LEVELER, "--input-json", str(lin), "--out", str(comp), "--db", str(db)).returncode == 0
    res = json.loads(_run(SEED, "--db", str(db), "--out", str(tmp_path / "seed.json")).stdout)
    items = {i["master_boq_id"]: i for i in json.loads((tmp_path / "seed.json").read_text(encoding="utf-8"))["boq_cost_items"]}
    sub = items["BOQ-BILL-R0002"]
    assert sub["cost_route"] == "SUBCONTRACT" and sub["rate_card_source"]["file"] == "Bid_Comparison.xlsx"
    assert sub["rate_card_source"]["locator"].startswith("Commercial_Leveling!F2")
    assert sub["quantity_source"]["locator"] == "Bill!D2"
    ps = items["BOQ-BILL-R0003"]
    assert ps["amount"] == "20000" and ps["rate_card_source"]["locator"] == "Bill!F3" and ps["unit_rate"] is None
    # 8000 for 4 Nr with no rate in the bill: the per-unit value is not in the document, so it is not carried.
    assert items["BOQ-BILL-R0004"]["cost_route"] is None and "NOT_CARRIED" in items["BOQ-BILL-R0004"]["rfi_flag"]
    # The comparison workbook no longer holds the rate: the seed refuses to cite it.
    wb = openpyxl.load_workbook(comp)
    wb["Commercial_Leveling"]["F2"] = 1
    wb.save(comp)
    res = json.loads(_run(SEED, "--db", str(db), "--out", str(tmp_path / "seed2.json")).stdout)
    assert any(u["master_boq_id"] == "BOQ-BILL-R0002" for u in res["values_not_carried_untraceable"])


# --------------------------------------------------------------------------------------------------------------
# Commercial closer: decisive questions first, the bill's percentage lines as cited candidates
# --------------------------------------------------------------------------------------------------------------
def test_closer_asks_markup_first_with_the_bills_percentage_lines(tmp_path: Path) -> None:
    boq = _bill(tmp_path, [[1, "Excavation", "m3", 250, None, None],
                           [2, "Contractor's overheads and profit on the above", "%", None, None, None],
                           [3, "Contingency equal to 10% of the total", "Item", 1, None, None]])
    sc = tmp_path / "s.json"
    sc.write_text(json.dumps({"sheets": [SHEET]}))
    cfg = tmp_path / "c.json"
    cfg.write_text(json.dumps({"rate_rounding_decimals": eng(2)}))
    proc = _run(CLOSER, "--config-json", str(cfg), "--out-settlement", str(tmp_path / "s.xlsx"),
                "--client-boq", str(boq), "--schema-json", str(sc), "--out-priced-boq", str(tmp_path / "p.xlsx"))
    env = json.loads(proc.stdout)
    # Round 4: markup is asked first; the client's own percentage / contingency lines are shown for information
    # only (never an option for the contractor's figure), and each line's base is a pending confirmation.
    assert proc.returncode == 3 and env["ask_now"]["field"] == "ohp_markup_pct"
    assert env["ask_now"]["impact"] == "DECISIVE" and env["ask_now"]["options"] == []
    info = {(o.get("source") or {}).get("locator") for o in env["ask_now"]["for_information_not_an_option"]}
    assert {"Bill!R3", "Bill!R4"} <= info
    risk = next(m["question"] for m in env["missing"] if m["field"] == "risk_contingency_pct")
    assert risk["options"] == [] and risk["for_information_not_an_option"]
    table = next(f for f in env["findings_so_far"] if f["type"] == "PENDING_CONFIRMATIONS")["confirmation_table"]
    assert {r["field"] for r in table["rows"]} >= {"percentage_line_base[BOQ-BILL-R0003]", "percentage_line_base[BOQ-BILL-R0004]"}
    order = [m["field"] for m in env["missing"]]
    assert order.index("ohp_markup_pct") < order.index("risk_contingency_pct") < order.index("duration_months") \
        < order.index("rate_rounding_mode")
    impacts = {m["field"]: m["question"]["impact"] for m in env["missing"]}
    assert impacts["rate_rounding_mode"] == "PRESENTATION" and impacts["dry_cost_items"] == "DECISIVE"


def test_extractor_refuses_a_repeating_line_key_and_flags_a_quantity_written_on_a_rate_only_line(tmp_path: Path) -> None:
    base = tmp_path / "RFQ.xlsx"
    _issued_rfq(base)
    wb = openpyxl.load_workbook(base)
    wb["RFQ_BOQ_Pricing"]["E4"] = None  # issued without a quantity (rate-only)
    wb.save(base)
    ret = openpyxl.load_workbook(base)
    ret["RFQ_BOQ_Pricing"]["E4"] = 12
    ret.save(tmp_path / "A.xlsx")
    out = tmp_path / "q.json"
    proc = _run(EXTRACT, "--baseline-rfq", str(base), "--vendor", f"A={tmp_path / 'A.xlsx'}", "--package-code", "WP",
                "--out-json", str(out))
    assert proc.returncode == 0
    assert [(a["master_boq_id"], a["type"], a["vendor"]) for a in json.loads(out.read_text(encoding="utf-8"))["stealth_rfq_tampering_alerts"]] == [
        ("X3", "QTY_TAMPERED", "12")]
    # Item numbers restart per bill: a key that repeats cannot pair lines, so it is asked, never paired by order.
    wb = openpyxl.load_workbook(base)
    wb["RFQ_BOQ_Pricing"]["B3"] = "02.01"
    wb.save(base)
    layout = tmp_path / "l.json"
    lay = {"sheet": "RFQ_BOQ_Pricing", "first_data_row": 2,
           "columns": {"item_code": "B", "description": "C", "unit": "D", "quantity": "E", "combined_rate": "H"}}
    layout.write_text(json.dumps({"RFQ.xlsx": lay, "A.xlsx": lay}))
    ret = openpyxl.load_workbook(tmp_path / "A.xlsx")
    ret["RFQ_BOQ_Pricing"]["B3"] = "02.01"  # the bidder's copy of the issued file carries the same repeated code
    ret.save(tmp_path / "A.xlsx")
    # Round 4 (non-blocking): a repeated key is completed by the line's own content (description + unit), so the
    # lines still pair; only lines repeating key AND content are left out, as a pending item - never paired by order.
    proc = _run(EXTRACT, "--baseline-rfq", str(base), "--vendor", f"A={tmp_path / 'A.xlsx'}", "--package-code",
                "WP", "--out-json", str(out), "--layout-json", str(layout))
    res = json.loads(out.read_text(encoding="utf-8"))
    assert proc.returncode == 0 and res["issued_lines_with_ambiguous_key_not_levelled"] == []
    assert len(res["bidders"][0]["quoted_items"]) == 3
    wb = openpyxl.load_workbook(base)
    wb["RFQ_BOQ_Pricing"]["C3"], wb["RFQ_BOQ_Pricing"]["D3"] = "FCU 3.5 TR", "Nr"  # same key and same content as row 2
    wb.save(base)
    wb.save(tmp_path / "A.xlsx")
    proc = _run(EXTRACT, "--baseline-rfq", str(base), "--vendor", f"A={tmp_path / 'A.xlsx'}", "--package-code",
                "WP", "--out-json", str(out), "--layout-json", str(layout))
    res = json.loads(out.read_text(encoding="utf-8"))
    assert proc.returncode == 0 and len(res["issued_lines_with_ambiguous_key_not_levelled"]) == 2
    assert res["result_status"] == "PROVISIONAL"
    assert res["pending_confirmations"][0]["field"] == "rfq_layout[RFQ.xlsx].key"
