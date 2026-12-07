"""Round 4 (D3): document conflicts as facts, findings before questions, generalised detection (Consultant, Client,
Subcontractor). Each test locks one behaviour first shown on unseen real documents (see evals/agentic/rounds/round-04/D3.md)."""

from __future__ import annotations

import json
import subprocess
import sys
from decimal import Decimal
from pathlib import Path

import openpyxl
import pytest

REPO = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO / "consultant/skills/interim-valuation-certifier/scripts"))

from qs_eitl import FactBook, Question  # noqa: E402
from qs_rule_facts import (  # noqa: E402
    AREA_TO_M2, extension_check, line_arithmetic, screen_engineer_sources, sum_check, transpositions, unit_statements,
)

IPC = REPO / "consultant/skills/interim-valuation-certifier/scripts/certify_interim_payment.py"
LEDGER = REPO / "client/skills/drawdown-and-retention-ledger/scripts/reconcile_payment_ledger.py"
CCB = REPO / "client/skills/change-control-board/scripts/run_change_control_board.py"
TER = REPO / "consultant/skills/tender-evaluation-report/scripts/evaluate_contractor_tenders.py"
PAYAPP = REPO / "subcontractor/skills/subcontract-payment-application/scripts/build_payment_application.py"
AUDIT = REPO / "subcontractor/skills/scope-and-attendance-auditor/scripts/audit_main_contractor_rfq.py"
FILL = REPO / "subcontractor/skills/trade-quotation-builder/scripts/fill_subcontractor_rfq.py"
TERMS = REPO / "subcontractor/skills/subcontract-terms-risk-review/scripts/review_subcontract_terms.py"


def doc(loc: str, quote: str | None = None) -> dict:
    d = {"type": "document", "file": "Pack.pdf", "locator": loc}
    if quote:
        d["quote"] = quote
    return d


ENG = {"type": "engineer", "question": "Confirm?", "answer": "confirmed", "confirmed_at": "2026-12-07T10:00:00Z"}


def run(script: Path, cfg: dict, tmp: Path, *extra: str) -> tuple[int, dict]:
    p = tmp / "cfg.json"
    p.write_text(json.dumps(cfg), encoding="utf-8")
    args = [sys.executable, str(script), "--config-json", str(p), "--out", str(tmp / "out.xlsx"), *extra]
    r = subprocess.run(args, capture_output=True, text=True, encoding="utf-8")
    return r.returncode, json.loads(r.stdout)


# --------------------------------------------------------------------------------------------- shared mechanisms
def test_printed_precision_separates_rounding_from_arithmetic_and_finds_transpositions() -> None:
    assert extension_check("4500.00", "29.00", "130500.00") is None
    assert extension_check("1.21", "16639.55", "20071.00")["kind"] == "QTY_PRECISION"  # hidden quantity precision: not a conflict
    res = extension_check("4050.00", "29.00", "130500.00")
    assert res["kind"] == "ARITHMETIC"
    assert any(r.get("qty") == "4500.00" for r in res["transposition_readings"])
    assert Decimal("4500.00") in transpositions("4050.00")
    assert sum_check("5652.1", ["1444.67", "821.39", "1414.10", "1202.18", "769.78"])["kind"] == "ROUNDING_LEVEL"
    assert sum_check("100.00", ["50.00", "40.00"])["kind"] == "ARITHMETIC"


def test_period_sum_conflict_shows_every_reading_and_never_picks() -> None:
    fb = FactBook({})
    line_arithmetic(fb, "L1", {"rate": "10", "previous_qty": "40", "current_qty": "5", "cumulative_qty": "54"}, doc("p2"))
    q = fb.missing[0]["question"]
    assert fb.missing[0]["field"] == "L1.arithmetic_rulings.period_qty_sum"
    assert {o["value"] for o in q["options"]} == {"54", "45"}
    assert "this period would read 14" in q["options"][0]["reading"] and "previous would read 49" in q["options"][0]["reading"]


def test_area_stated_in_two_units_agrees_by_definition_or_is_a_conflict() -> None:
    q = Question("gifa_m2", "w", "GIFA?", "المساحة؟")
    ok = FactBook({"gifa_m2": {"statements": [{"value": "1444.67", "unit": "m2", "source": doc("A")}, {"value": "15550.3", "unit": "ft2", "source": doc("B")}]}})
    assert unit_statements(ok, "gifa_m2", q, AREA_TO_M2, "m2") == Decimal("1444.67")
    assert len(ok.ledger()) == 2 and not ok.missing  # both cited statements are ledgered
    bad = FactBook({"gifa_m2": {"statements": [{"value": "1444.67", "unit": "m2", "source": doc("A")}, {"value": "15950.3", "unit": "ft2", "source": doc("B")}]}})
    assert unit_statements(bad, "gifa_m2", Question("gifa_m2", "w", "GIFA?", "؟"), AREA_TO_M2, "m2") is None
    assert len(bad.missing[0]["question"]["options"]) == 2


def test_engineer_source_that_is_the_task_request_is_refused() -> None:
    cfg = {"task_request": "Certify IPC 7 with retention at five percent of each valuation",
           "a": {"value": "5", "source": {"type": "engineer", "question": "Certify IPC 7 with retention at five percent of each valuation", "answer": "5"}},
           "b": {"value": "5", "source": {"type": "engineer", "question": "Retention?", "answer": "Retention?"}},
           "c": {"value": "5", "source": {"type": "engineer", "question": "Retention rate on this contract?", "answer": "5% per clause 14.3"}}}
    refused = screen_engineer_sources(cfg)
    assert {r["path"] for r in refused} == {"a.source", "b.source"}
    fb = FactBook(cfg)
    assert fb.get("a", Question("a", "", "", "")) is None and fb.get("c", Question("c", "", "", "")) == Decimal("5")


# --------------------------------------------------------------------------------------------- payment / ledger
def _ledger_cfg() -> dict:
    s = lambda v, loc: {"value": v, "source": doc(loc)}  # noqa: E731
    certs = []
    for no, seq, D_, E, G, H in (("1", 1, "1000.00", "50.00", "0", "950.00"), ("2", 2, "3000.00", "150.00", "950.00", "1900.00")):
        certs.append({"number": no, "sequence": seq, "source": doc(f"cert {no}"), "contract_sum_to_date": s("10000.00", f"c{no} C"),
                      "gross_to_date": s(D_, f"c{no} D"), "other_deductions_to_date": s("0", f"c{no}"),
                      "retention_to_date": {"statements": [{"value": E, "source": doc(f"c{no} line E")}, {"value": E, "source": doc(f"c{no} retention schedule")}]},
                      "previous_certified": s(G, f"c{no} G"), "amount_certified": s(H, f"c{no} H")})
    return {"contract": {"original_contract_sum": s("10000.00", "agreement")},
            "retention_policy": {"limit": {"type": {"value": "none", "source": doc("cl 14.3", "no limit of retention")}}},
            "certificates": certs, "payments": [{"id": "P1", "certificate_number": "1", "amount": "1000.00", "source": doc("bank")}]}


def test_ledger_flags_come_before_the_rounding_question_and_a_cent_conflict_is_asked_first(tmp_path: Path) -> None:
    cfg = _ledger_cfg()
    rc, env = run(LEDGER, cfg, tmp_path)
    assert rc == 3 and env["ask_now"]["impact"] == "PRESENTATION"
    assert any(f.get("type") == "OVERPAYMENT" for f in env["findings_so_far"])
    assert env["provisional"]["certificates"][1]["H_expected"] == "1900.00"
    cfg["certificates"][1]["retention_to_date"]["statements"][1]["value"] = "150.01"
    rc, env = run(LEDGER, cfg, tmp_path)
    assert env["ask_now"]["field"] == "certificates[2].retention_to_date"
    assert [o["value"] for o in env["ask_now"]["options"]] == ["150.00", "150.01"]
    assert [r["field"] for r in env["confirmation_table"]["deferred_presentation"]] == ["rounding.minor_unit_decimals", "rounding.mode"]


def _ipc_cfg() -> dict:
    return {"contract": {"original_contract_sum": {"value": "200000.00", "source": doc("A")}},
            "previous_certificates_total": {"value": "100000.00", "source": doc("G")},
            "overrun_alert_pct": {"value": "not_applied", "source": ENG},
            "retention": {"rate_pct": {"value": "0", "source": doc("cl 14.3", "no retention")}, "basis": {"value": "cumulative", "source": doc("cl 14.3")},
                          "limit": {"type": {"value": "none", "source": doc("cl 14.3")}}},
            "advance_payment": {"value": "not_applied", "source": doc("p1")}, "vat": {"value": "not_applied", "source": doc("p1")},
            "measured_items": [{"id": "1", "unit_rate": "29.00", "contract_qty": "5000.00", "previous_qty": "4291.00", "previous_amount": "124439.00",
                                "current_qty": "209.00", "current_amount": "6061.00", "cumulative_qty": "4050.00", "applied_cumulative_amount": "130500.00",
                                "source": doc("p2 item 1")}],
            "change_orders": [{"id": "CO-1", "status": "APPROVED", "amount": "5000.00", "source": doc("CO-1")},
                              {"id": "CO-1A", "status": "APPROVED", "amount": "5000.00", "source": doc("register row 2")}],
            "change_order_summary": {"previous_period": "0.00", "this_period": "5000.00", "net_change": "5000.00", "source": doc("p1 CO summary")}}


def test_ipc_transposed_quantity_and_double_counted_change_order_are_conflicts_before_rounding(tmp_path: Path) -> None:
    rc, env = run(IPC, _ipc_cfg(), tmp_path)
    assert rc == 3
    order = [m["field"] for m in env["missing"]]
    assert order.index("change_order_summary.net_change") < order.index("rounding.minor_unit_decimals")
    assert order.index("measured_items[1].arithmetic_rulings.cumulative_extension") < order.index("rounding.minor_unit_decimals")
    assert env["ask_now"]["impact"] == "DECISIVE"
    flags = {f.get("flag") for f in env["findings_so_far"]}
    assert {"LINE_TRANSPOSITION_SUSPECTED", "CHANGE_ORDER_DOUBLE_COUNTED"} <= flags
    ext = next(m for m in env["missing"] if m["field"].endswith("cumulative_extension"))
    assert any("quantity transposed: 4500.00" in o["reading"] for o in ext["question"]["options"])


# --------------------------------------------------------------------------------------------- CCB
def test_ccb_asks_a_band_gap_without_an_approver_and_finds_a_split_without_one(tmp_path: Path) -> None:
    q = lambda t: doc("s.2", t)  # noqa: E731
    cfg = {"contract": {"original_contract_sum": {"value": "1000000", "source": doc("A")}},
           "contingency": {"basis": {"value": "not_applied", "source": doc("s.3")}},
           "cumulative_growth_limit_pct": {"value": "not_applied", "source": doc("s.4")},
           "delegated_authority": [{"role": "Agency", "max_single_change": "50000", "max_inclusive": True, "source": q("($50,000 & under)")},
                                   {"role": "Agency+PAAR", "min_single_change": "50001", "min_inclusive": True, "max_single_change": "100000", "max_inclusive": True,
                                    "source": q("($50,001 - $100,000)")},
                                   {"role": "Board", "min_single_change": "100000", "min_inclusive": False, "unlimited": True, "source": q("(Over $100,000)")}],
           "escalation_rules": [],
           "change_requests": [{"id": "M7", "status": "APPROVED", "pqs_valued_amount": "50000.50", "source": doc("log 7")},
                               {"id": "M8", "status": "APPROVED", "pqs_valued_amount": "30000.00", "scope_ref": "S", "source": doc("log 8")},
                               {"id": "M9", "status": "APPROVED", "pqs_valued_amount": "45000.00", "scope_ref": "S", "source": doc("log 9")}]}
    rc, env = run(CCB, cfg, tmp_path)
    assert rc == 3 and env["ask_now"]["field"] == "change_requests[M7].required_authority_ruling"
    assert [o["value"] for o in env["ask_now"]["options"]] == ["Agency", "Agency+PAAR"]
    assert any(f.get("type") == "POSSIBLE_SPLIT_CHANGE" and f["item"] == "M8, M9" for f in env["findings_so_far"])


# --------------------------------------------------------------------------------------------- TER
def test_ter_asks_the_correction_and_words_rules_before_any_threshold(tmp_path: Path) -> None:
    cfg = {"pte_items": [{"master_boq_id": "1", "pricing_basis": "measured", "quantity": "150", "source": doc("item 1")},
                         {"master_boq_id": "2", "pricing_basis": "measured", "quantity": "10", "source": doc("item 2")}],
           "provisional_sum_total": {"value": "0", "source": doc("tab")},
           "unbalanced_reference": {"value": "median_of_bidders", "source": ENG},
           "contractors": [{"name": "A", "source": doc("A"), "discount_pct": "0", "submitted_rates": {"1": "35.00", "2": "10.00"},
                            "submitted_amounts": {"1": "5520.00", "2": "100.00"}},
                           {"name": "B", "source": doc("B"), "discount_pct": "0", "submitted_rates": {"1": "36.00", "2": "9.00"},
                            "submitted_amounts": {"1": "5400.00", "2": "90.00"}, "opening_readout_total": "5490.00",
                            "total_in_words": "Five Thousand Nine Hundred Forty Dollars"}]}
    rc, env = run(TER, cfg, tmp_path)
    assert rc == 3
    order = [m["field"] for m in env["missing"]]
    assert order[:2] == ["arithmetic_correction_rule", "words_figures_rule"]
    assert order.index("unbalanced_rate_ratio_limit") > 1
    assert {f["flag"] for f in env["findings_so_far"]} == {"BID_ARITHMETIC_DISCREPANCY", "WORDS_FIGURES_TOTAL_DISCREPANCY"}
    assert env["provisional"]["order_if_amounts_govern"] == ["B", "A"]


# --------------------------------------------------------------------------------------------- subcontractor
def test_subcontract_payment_never_asks_rounding_before_a_material_fact(tmp_path: Path) -> None:
    s = lambda v: {"value": v, "source": doc("x")}  # noqa: E731
    cfg = {"subcontract_sum": s("10000"), "measured_work": [{"line_key": "1", "rate": "10", "contract_qty": "100", "cum_qty": "120", "source": doc("l1")}],
           "retention": {"pct": s("5"), "applies_to": s(["MEASURED"]), "limit_basis": s("NO_LIMIT"), "release_pct": s("0")},
           "advance_payment": {"amount": s("0")}, "previously_certified_net": s("0"), "application_date": s("2026-01-31"),
           "payment_terms": {"due_date_days_after_application": s(30), "final_date_days_after_due_date": s(0),
                             "pay_less_notice_days_before_final_date": s("NOT_APPLICABLE")},
           "conditional_payment": {"applies": s(False)}}
    rc, env = run(PAYAPP, cfg, tmp_path)
    assert rc == 3 and env["ask_now"]["field"] == "vat_pct"
    assert any(f.get("flag") == "OVER_MEASURED_VS_CONTRACT_QTY" for f in env["findings_so_far"])


def _book(path: Path, rows: list[tuple], note: str) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bill"
    ws.append([note])
    ws.append(["Item", "Description", "Unit", "Qty", "Rate", "Amount"])
    for r in rows:
        ws.append(list(r))
    wb.save(path)


def test_rfq_numbering_on_priced_rows_and_comparison_with_its_source_boq(tmp_path: Path) -> None:
    boq_rows = [("1.1", "Excavate", "m3", 100, None, None), ("1.2", "Fill", "m3", 50, None, None), ("1.3", "Concrete", "m3", 20, None, None),
                ("1.4", "PS: testing", "item", 1, None, 5000)]
    rfq_rows = [("1.1", "Excavate", "m3", 100, None, None), ("1.3", "Concrete", "m3", 25, None, None), ("1.4", "PS: testing", "item", 1, None, 4000)]
    boq, rfq = tmp_path / "boq.xlsx", tmp_path / "rfq.xlsx"
    _book(boq, boq_rows, "Rates exclude VAT")
    _book(rfq, rfq_rows, "Rates include VAT")
    sheet = {"sheet_name": "Bill", "first_data_row": 3, "columns": {"id_col": "A", "description_col": "B", "unit_col": "C", "qty_col": "D", "rate_col": "E", "amount_col": "F"}}
    schema = {"pricing": {"sheets": [sheet]}, "source_boq": {"sheets": [sheet]},
              "tax_basis_statements": [{"workbook": "rfq", "cell": "Bill!A1", "basis": "INCLUSIVE"}, {"workbook": "source_boq", "cell": "Bill!A1", "basis": "EXCLUSIVE"}]}
    sp = tmp_path / "schema.json"
    sp.write_text(json.dumps(schema), encoding="utf-8")
    r = subprocess.run([sys.executable, str(AUDIT), "--rfq", str(rfq), "--schema-json", str(sp), "--source-boq", str(boq)], capture_output=True, text=True, encoding="utf-8")
    out = json.loads(r.stdout)
    assert any(a["type"] == "NUMBERING_GAP" and a["after_item"] == "1.1" for a in out["pricing"]["numbering_anomalies"])
    c = out["rfq_vs_source_boq"]
    assert c["counts"] == {"LINE_DROPPED_FROM_RFQ": 1, "QUANTITY_CHANGED": 1, "FIXED_AMOUNT_CHANGED": 1}
    assert c["tax_basis"]["conflict"] and c["tax_basis"]["statements"][0]["text_as_written"] == "Rates include VAT"
    assert out["eitl_next_question"].startswith("The RFQ differs from the client BOQ")


def test_quotation_builder_lists_every_missing_fact_not_the_first(tmp_path: Path) -> None:
    rfq = tmp_path / "rfq.xlsx"
    _book(rfq, [("1", "A", "m", 10, None, None), ("2", "B", "m", 5, None, None), ("3", "C", "m", 2, None, None)], "note")
    sheet = {"sheet_name": "Bill", "first_data_row": 3, "columns": {"id_col": "A", "description_col": "B", "unit_col": "C", "qty_col": "D", "rate_col": "E", "amount_col": "F"}}
    sp = tmp_path / "schema.json"
    sp.write_text(json.dumps({"pricing": {"sheets": [sheet]}}), encoding="utf-8")
    qp = tmp_path / "q.json"
    qp.write_text(json.dumps({"items": [{"line_key": "1", "supply_dry_cost": "5"}, {"line_key": "9", "supply_dry_cost": "1", "install_dry_cost": "1"}],
                              "markup_pct": {"value": "10", "source": doc("s.2")}, "gross_margin_pct": {"value": "12", "source": doc("s.3")}}), encoding="utf-8")
    r = subprocess.run([sys.executable, str(FILL), "--rfq-in", str(rfq), "--quote-json", str(qp), "--out", str(tmp_path / "o.xlsx"), "--schema-json", str(sp)],
                       capture_output=True, text=True, encoding="utf-8")
    env = json.loads(r.stdout)
    fields = [m["field"] for m in env["missing"]]
    for f in ("pricing_basis", "items[2]", "items[3]", "items[1].install_dry_cost", "items[9].line_key", "rates_tax_basis", "rounding.decimals"):
        assert f in fields, f
    assert fields.index("rounding.decimals") > fields.index("items[2]")


def test_terms_figure_after_a_page_break_stays_and_appendix_numbers_do_not_collide(tmp_path: Path) -> None:
    txt = tmp_path / "sc.txt"
    txt.write_text("\n".join([
        "1. Payment shall be made within seven", "Page 1 of 3", "(7) days of the Contractor's receipt of payment.",
        "2. Retention of five (5) percent applies.", "3. Disputes go to adjudication.", "Page 2 of 3",
        "Exhibit A", "1. Hard hats at all times.", "2. Harness above 6 ft.", "Page 3 of 3"]), encoding="utf-8")
    contract = {"clause_id_pattern": r"\(?\d+", "risk_topics": [{"topic": "pay when paid", "match_any": ["receipt of payment"]}]}
    cp = tmp_path / "c.json"
    cp.write_text(json.dumps(contract), encoding="utf-8")
    r = subprocess.run([sys.executable, str(TERMS), "--input", str(txt), "--schema-json", str(cp)], capture_output=True, text=True, encoding="utf-8")
    out = json.loads(r.stdout)
    reg = out.get("register") or out["result"]["register"]
    assert reg[0]["clause"] == "1" and "(7) days" in reg[0]["clause_text"]  # the running footer between them is not stripped unless declared
    r = subprocess.run([sys.executable, str(TERMS), "--input", str(txt), "--probe", "--clause-id-pattern", r"\(?\d+"], capture_output=True, text=True, encoding="utf-8")
    labels = [c["clause"] for c in json.loads(r.stdout)["clauses"]]
    assert labels == ["1", "2", "3", "B2/1", "B2/2"]


def test_terms_figures_first_wrapped_at_the_figure_is_not_a_label() -> None:
    sys.path.insert(0, str(TERMS.parent))
    import importlib
    mod = importlib.import_module("review_subcontract_terms")
    lines = [{"page": 1, "text": t, "x0": 0.0, "y0": 0} for t in ("1 Notice must be given within", "14 (fourteen) days of the event.", "2 Next clause.")]
    labels = [c["clause"] for c in mod.segment_clauses(lines, r"\d+", None, running=set())]
    assert labels == ["1", "2"]


# --------------------------------------------------------------------------------------------- generalisation-audit fixes
def test_number_words_mixed_numerals_halves_duals_and_per_unit_figures() -> None:
    sys.path.insert(0, str(TER.parent))
    from qs_number_words import amount_in_words, normalize
    assert amount_in_words("1.5 million", 2) == Decimal("1500000")
    assert amount_in_words("One Million and a Half", 2) == Decimal("1500000")
    assert amount_in_words("مليون ونصف", 2) == Decimal("1500000")
    assert amount_in_words("ألفا ريال", 2) == Decimal("2000")
    assert amount_in_words("Twelve Thousand Dollars at five dollars per metre", 2) is None  # a per-unit figure is not cents
    assert amount_in_words("One Thousand Two Hundred Dollars and Fifty Cents", 2) == Decimal("1200.50")
    assert normalize("۱۲۳") == "123"


def test_a_ruling_applies_only_to_the_values_it_decided(tmp_path: Path) -> None:
    fb = FactBook({})
    ruling = {"value": "130500.00", "source": ENG, "decided": {"readings": ["130500.00", "117450.0000"]}}
    line = {"rate": "29.00", "cumulative_qty": "4050.00", "cumulative_amount": "130500.00", "arithmetic_rulings": {"cumulative_extension": ruling}}
    line_arithmetic(fb, "L", line, doc("p2"))
    assert not fb.missing  # the ruling decided exactly these readings
    fb2 = FactBook({})
    line2 = dict(line, cumulative_qty="4005.00")  # the documents changed: the old ruling must not decide the new mismatch
    line_arithmetic(fb2, "L", line2, doc("p2"))
    assert fb2.missing and "does not apply" in fb2.missing[0]["reason"]
    cfg = {"x": {"statements": [{"value": "5", "source": doc("a")}, {"value": "2.5", "source": doc("b")}],
                 "ruling": {"value": "2.5", "source": ENG, "decided": {"statements": ["5", "3"]}}}}
    refused = screen_engineer_sources(cfg)
    assert refused[0]["flag"] == "RULING_NOT_APPLIED" and FactBook(cfg).get("x", Question("x", "", "", "")) is None


def test_formula_floats_are_read_at_spreadsheet_precision() -> None:
    from qs_rule_facts import _dec
    assert _dec(1234.5600000000002) == Decimal("1234.56")
    assert extension_check(0.1 + 0.2, "10", "3.00") is None
