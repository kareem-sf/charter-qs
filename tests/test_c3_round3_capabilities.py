"""Round-3 C3 capabilities (consultant / client / subcontractor): each test locks a behaviour first shown on a real
document (Minneapolis and Madison change-order policies, Madison IPCs 8766-03/05/06, the KESRA Kenyan standard tender
document, the Channel subcontract Part A) with a small synthetic case. Expected figures are hand-computed here."""

from __future__ import annotations

import copy
import json
import subprocess
import sys
from pathlib import Path
from typing import Any

import openpyxl
import pytest

from test_consultant_client_post_contract import CCB, ENG, IPC, MONEY_BASE, TER, F, L, NA, _ccb_cfg, _ipc_cfg, _run, _ter_cfg, _types
from test_subcontractor_pack_hardening import AUDIT, BILL_CONTRACT, FILL, PAY, TERMS, TERMS_TAX, _bill_wb, _cli, _json, _pay_cfg, _quote

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "consultant/skills/tender-evaluation-report/scripts"))
sys.path.insert(0, str(REPO_ROOT / "consultant/skills/interim-valuation-certifier/scripts"))

from qs_number_words import amount_in_words, word_figure_pairs, words_value  # noqa: E402
from qs_rule_facts import rule_source_problem  # noqa: E402

FIGURE_ONLY = {"type": "document", "file": "IPC_05.pdf", "locator": "Page 1, Line E RETENTION"}


def _eng(answer: str) -> dict[str, Any]:
    return {"type": "engineer", "question": "ruling?", "answer": answer, "confirmed_at": "2026-12-06T10:00:00Z"}


# ------------------------------------------------------------------ number words
@pytest.mark.parametrize("text,value", [
    ("Three Hundred and Thirty-Five", 335), ("one million two hundred thirty-four thousand five hundred sixty-seven", 1234567),
    ("ثلاثة وعشرون", 23), ("ثلاثة عشر", 13), ("خمسة آلاف وثلاثمائة", 5300), ("ألفان", 2000), ("five ten", None), ("twenty thirty", None),
])
def test_number_words_are_read_exactly_or_refused(text: str, value: int | None) -> None:
    assert words_value(text) == value


def test_amounts_in_words_and_word_figure_pairs() -> None:
    assert str(amount_in_words("Kenya Shillings One Million Two Hundred Thousand and Fifty Cents Only", 2, ["cents"])) == "1200000.50"
    assert str(amount_in_words("One Million Two Hundred Thousand Dollars and 89/100", 2)) == "1200000.89"
    assert str(amount_in_words("فقط خمسة آلاف دينار وخمسمائة فلس لا غير", 3)) == "5000.500"
    pairs = {(p["words"], p["figures"]): p["agree"] for p in word_figure_pairs(
        "within three (5) Business Days; lasts ten (14) Days; ninety (90) percent; within 28 (twenty-eight) days; Section 5 (d); ﬁve (3) Days")}
    assert pairs == {("three", "5"): False, ("ten", "14"): False, ("ninety", "90"): True, ("twenty-eight", "28"): True, ("five", "3"): False}


# ------------------------------------------------------------------ a rule inferred from printed figures is not a document fact
@pytest.mark.parametrize("src,ok", [
    ({"type": "document", "file": "GC.pdf", "locator": "Section 110.2 Partial Payments"}, True),
    ({"type": "document", "file": "Policy.pdf", "locator": "Item 3b", "quote": "exceeds the projects contingency"}, True),
    ({"type": "document", "file": "عقد.pdf", "locator": "البند 14.3"}, True),
    (FIGURE_ONLY, False),
    ({"type": "document", "file": "IPC.pdf", "locator": "Clause 14, rule inferred from the certificate"}, False),
    ({"type": "document", "file": "Tab.pdf", "locator": "Page 3", "quote": "7,026,254.75"}, False),
    (ENG, True),
])
def test_rule_source_must_point_at_words(src: dict[str, Any], ok: bool) -> None:
    assert (rule_source_problem(src) is None) is ok


def test_rule_type_facts_refuse_a_figure_locator_but_accept_the_engineer(tmp_path: Path) -> None:
    cfg = _ipc_cfg()
    cfg["retention"]["basis"] = F("incremental", FIGURE_ONLY)
    env = _run(IPC, cfg, tmp_path, "ipc_rule", expect=3)
    assert env["ask_now"]["field"] == "retention.basis" and "not at the clause" in env["missing"][0]["reason"]
    cfg["retention"]["basis"] = F("incremental", ENG)
    assert _run(IPC, cfg, tmp_path, "ipc_rule_ok")["retention"]["held_to_date"] == "5000.00"
    ter = _ter_cfg("line")
    ter["rounding"] = {**MONEY_BASE, "mode": F("half_up", {"type": "document", "file": "Tab.pdf", "locator": "Page 3, total row"})}
    assert _run(TER, ter, tmp_path, "ter_rule", expect=3)["ask_now"]["field"] == "rounding.mode"


# ------------------------------------------------------------------ change-control-board: bands, gaps, overlaps, scope, splits
def _bands(*bands: dict[str, Any]) -> dict[str, Any]:
    cfg = _ccb_cfg()
    cfg["delegated_authority"] = [L(**b) for b in bands]
    cfg["escalation_rules"] = []
    cfg["change_requests"] = []
    return cfg


GAP_BANDS = (dict(role="PM", max_single_change="20000", max_inclusive=True),
             dict(role="Director", min_single_change="25000", min_inclusive=True, max_single_change="100000", max_inclusive=True),
             dict(role="Board", min_single_change="100000", min_inclusive=False, unlimited=True))


def test_ccb_value_in_a_gap_between_bands_is_a_document_conflict_never_a_pick(tmp_path: Path) -> None:
    cfg = _bands(*GAP_BANDS)
    cfg["change_requests"] = [L(id="C1", status="APPROVED", pqs_valued_amount="22000", approved_by_role="Director", time_impact_days=0)]
    env = _run(CCB, cfg, tmp_path, "gap", expect=3)
    q = env["ask_now"]
    assert q["field"] == "change_requests[C1].required_authority_ruling" and q["impact"] == "DECISIVE"
    assert [o["value"] for o in q["options"]] == ["PM", "Director"] and all(o["source"]["type"] == "document" for o in q["options"])
    assert "GAP" in env["missing"][0]["reason"]
    cfg["change_requests"][0]["required_authority_ruling"] = {**F("Director", _eng("Director (policy owner's ruling)")), "decided": {"value": "22000"}}
    res = _run(CCB, cfg, tmp_path, "gap_ruled")
    assert res["required_authority"]["C1"] == "Director" and "AUTHORITY_EXCEEDED" not in _types(res)


def test_ccb_overlap_and_unstated_band_edge_are_asked(tmp_path: Path) -> None:
    cfg = _bands(dict(role="PM", max_single_change="50000", max_inclusive=True),
                 dict(role="Director", min_single_change="40000", min_inclusive=True, unlimited=True))
    cfg["change_requests"] = [L(id="C1", status="PENDING", pqs_valued_amount="45000", time_impact_days=0)]
    env = _run(CCB, cfg, tmp_path, "overlap", expect=3)
    assert "OVERLAP" in env["missing"][0]["reason"] and {o["value"] for o in env["ask_now"]["options"]} == {"PM", "Director"}
    # Minneapolis wording: "below $15,000" / "between $15,000 and $50,000": is 15,000 itself inside Level 2?
    cfg = _bands(dict(role="PM", max_single_change="15000", max_inclusive=False),
                 dict(role="Director", min_single_change="15000", max_single_change="50000"),
                 dict(role="Head", min_single_change="50000", min_inclusive=False, unlimited=True))
    cfg["change_requests"] = [L(id="C1", status="PENDING", pqs_valued_amount="15000", time_impact_days=0)]
    env = _run(CCB, cfg, tmp_path, "edge", expect=3)
    assert env["ask_now"]["field"] == "delegated_authority[Director].min_inclusive" and env["ask_now"]["impact"] == "DECISIVE"
    cfg["delegated_authority"][1]["min_inclusive"] = True
    assert _run(CCB, cfg, tmp_path, "edge_ok")["required_authority"]["C1"] == "Director"


def test_ccb_scope_classification_out_of_scope_and_near_limit_splits(tmp_path: Path) -> None:
    cfg = _ccb_cfg()
    cfg["escalation_rules"].append(L(condition="material_scope_change", role="Board"))
    env = _run(CCB, cfg, tmp_path, "scope_q", expect=3)
    assert env["ask_now"]["field"] == "change_requests[C1].scope_classification" and env["ask_now"]["impact"] == "DECISIVE"
    cfg = _ccb_cfg()
    cfg["escalation_rules"].append(L(condition="out_of_project_scope", action="separately_procured"))
    cfg["near_limit_band_pct"] = F("15", ENG)
    for cr in cfg["change_requests"]:
        if cr["status"] in ("APPROVED", "PENDING"):
            cr["scope_classification"] = F("within_scope", ENG)
    cfg["change_requests"][4]["scope_classification"] = F("out_of_project_scope", ENG)  # C5 pending
    cfg["change_requests"][0]["approved_on"] = cfg["change_requests"][1]["approved_on"] = "2026-03-02"
    res = _run(CCB, cfg, tmp_path, "scope_ok")
    t = _types(res)
    assert "OUT_OF_PROJECT_SCOPE_CHANGE_REQUESTED" in t
    near = {f["item"] for f in res["flags"] if f["type"] == "APPROVED_JUST_UNDER_LIMIT"}
    assert near == {"C1"}  # 9,000 is within 15% below the PM limit of 10,000; 8,000 is not
    # an escalation rule cited only to a log figure is refused
    bad = _ccb_cfg()
    bad["escalation_rules"][0]["source"] = {"type": "document", "file": "CO_log.xlsx", "locator": "Row 12"}
    assert _run(CCB, bad, tmp_path, "esc_rule", expect=3)["ask_now"]["field"] == "escalation_rules[0].source"


# ------------------------------------------------------------------ interim-valuation-certifier: previous certificate
def test_ipc_less_previous_is_cross_checked_against_the_previous_certificate(tmp_path: Path) -> None:
    prev_doc = {"type": "document", "file": "IPC_02.pdf", "locator": "Page 1, Line G3 NET CUMULATIVE"}
    ok = _run(IPC, _ipc_cfg(previous_certificate={"net_cumulative_certified": "36000.00", "retention_held": "4000", "source": prev_doc}),
              tmp_path, "prev_ok")
    assert [c["status"] for c in ok["previous_certificate_checks"]] == ["MATCH", "MATCH"]
    cfg = _ipc_cfg(previous_certificate={"net_cumulative_certified": "30000.00", "source": prev_doc})
    env = _run(IPC, cfg, tmp_path, "prev_bad", expect=3)
    q = env["ask_now"]
    assert q["field"] == "previous_certificates_total" and {o["value"] for o in q["options"]} == {"36000", "30000.00"}
    assert {o["source"]["file"] for o in q["options"]} == {"Contract.pdf", "IPC_02.pdf"}
    cfg["previous_certificates_total"] = {**F("36000", _eng("36,000 is right; a certificate was issued in between")),
                                          "decided": {"previous_document": "30000.00"}}
    ruled = _run(IPC, cfg, tmp_path, "prev_ruled")
    assert ruled["previous_certificate_checks"][0]["status"] == "MISMATCH_RULED_BY_ENGINEER" and ruled["amount_due"] == "19000.00"
    pays = _run(IPC, _ipc_cfg(previous_payments=[L(id="P1", amount="20000"), L(id="P2", amount="15000")]), tmp_path, "pays", expect=3)
    assert pays["ask_now"]["field"] == "previous_certificates_total"


def test_ipc_rounding_stages_are_cited_and_change_the_certificate(tmp_path: Path) -> None:
    items = [L(id="M1", contract_qty="10", unit_rate="10.005", previous_qty="0", cumulative_qty="1"),
             L(id="M2", contract_qty="10", unit_rate="10.005", previous_qty="0", cumulative_qty="1")]
    base = dict(measured_items=items, previous_certificates_total=F("0"),
                retention={"rate_pct": F("0"), "basis": F("cumulative"), "limit": {"type": F("none")}})
    each = _run(IPC, _ipc_cfg(**base), tmp_path, "st_round")
    assert each["measured_work_to_date"] == "20.02"  # 10.01 + 10.01
    carry_cfg = _ipc_cfg(**base, rounding={**MONEY_BASE, "line_amounts": F("carry_unrounded")})
    env = _run(IPC, carry_cfg, tmp_path, "st_carry_q", expect=3)
    assert env["ask_now"]["field"] == "rounding.subtotals" and env["ask_now"]["impact"] == "PRESENTATION"
    carry_cfg["rounding"]["subtotals"] = F("round")
    assert _run(IPC, carry_cfg, tmp_path, "st_carry")["measured_work_to_date"] == "20.01"  # round(20.01)


# ------------------------------------------------------------------ tender-evaluation-report: words vs figures, governing rules
def _ter_words(**over: Any) -> dict[str, Any]:
    cfg = _ter_cfg("line")
    del cfg["arithmetic_correction_rule"]
    cfg["contractors"] = [
        L(name="X", discount_pct="0", submitted_rates={"A": "1", "B": "2"}, opening_readout_total="1017.00",
          total_in_words={"text": "One Thousand and Eighteen Dollars and Seventy Cents", "minor_unit_words": ["cents"]}),
        L(name="Y", discount_pct="0", submitted_rates={"A": "1.10", "B": "2"}, opening_readout_total="1018.03"),
    ]
    cfg.update(over)
    return cfg


def test_ter_words_figures_conflict_asks_the_governing_rule_first(tmp_path: Path) -> None:
    env = _run(TER, _ter_words(), tmp_path, "wf", expect=3)
    q = env["ask_now"]
    assert q["field"] == "words_figures_rule" and q["impact"] == "DECISIVE" and "1018.70" in q["question_en"] and "1017.00" in q["question_en"]
    res = _run(TER, _ter_words(words_figures_rule=F("words_govern", {"type": "document", "file": "ITT.pdf", "locator": "ITT 33.2(c)"})),
               tmp_path, "wf_words")
    x = {r["contractor"]: r for r in res["rankings"]}["X"]
    assert x["opening_readout_total"] == "1018.70" and x["tender_sum_in_words"] == "1018.70"
    assert any(c["type"] == "WORDS_FIGURES_TOTAL_DISCREPANCY" for c in res["item_corrections"])
    bad = _ter_words()
    bad["contractors"][0]["total_in_words"] = {"text": "One Thousand Eighteen Dollars Seventy and Cents Ten"}
    env = _run(TER, {**bad, "words_figures_rule": F("words_govern")}, tmp_path, "wf_unread", expect=3)
    assert env["ask_now"]["field"] == "contractors[X].total_in_words.reading"


def test_ter_arithmetic_rule_is_asked_only_on_a_real_mismatch_and_can_make_a_bid_non_responsive(tmp_path: Path) -> None:
    assert _run(TER, _ter_words(words_figures_rule=F("figures_govern")), tmp_path, "no_mismatch")["arithmetic_correction_rule"] is None
    cfg = _ter_words(words_figures_rule=F("figures_govern"))
    cfg["contractors"][1]["submitted_amounts"] = {"A": "3.50"}
    env = _run(TER, cfg, tmp_path, "mm", expect=3)
    assert env["ask_now"]["field"] == "arithmetic_correction_rule" and env["ask_now"]["impact"] == "DECISIVE"
    cfg["arithmetic_correction_rule"] = F("error_is_major_deviation", {"type": "document", "file": "ITT.pdf", "locator": "ITT 33.2(b)"})
    res = _run(TER, cfg, tmp_path, "major")
    assert res["non_responsive_bidders"] == ["Y"] and res["lowest_corrected_bidder"] == "X"


def test_ter_rounding_stage_contradicting_the_shorthand_is_asked(tmp_path: Path) -> None:
    cfg = _ter_cfg("total_only")
    cfg["rounding"] = {**MONEY_BASE, "line_amounts": F("round")}
    env = _run(TER, cfg, tmp_path, "stage_conflict", expect=3)
    assert env["ask_now"]["field"] == "rounding.line_amounts"


# ------------------------------------------------------------------ subcontractor RFQ: column letters, hidden rows, envelopes
def _letters_contract() -> dict[str, Any]:
    c = copy.deepcopy(BILL_CONTRACT)
    c["pricing"]["sheets"][0]["columns"] = {"id_col": "A", "description_col": "B", "unit_col": "C", "qty_col": "D", "rate_col": "E",
                                            "amount_col": "F"}
    return c


def test_rfq_columns_accept_letters_and_refuse_garbage_clearly(tmp_path: Path) -> None:
    rfq = _bill_wb(tmp_path / "bill.xlsx")
    res = json.loads(_cli(AUDIT, ["--rfq", str(rfq), "--schema-json", str(_json(tmp_path, "c.json", _letters_contract()))]).stdout)
    assert res["pricing"]["line_items_count"] == 5
    bad = _letters_contract()
    bad["pricing"]["sheets"][0]["columns"]["qty_col"] = "Quantity"
    proc = _cli(AUDIT, ["--rfq", str(rfq), "--schema-json", str(_json(tmp_path, "b.json", bad))], 4)
    assert "qty_col" in proc.stderr and "Excel column letter" in proc.stderr


def test_hidden_rows_are_flagged_in_every_pass_and_priced_only_on_the_engineers_word(tmp_path: Path) -> None:
    rfq = _bill_wb(tmp_path / "bill.xlsx")
    wb = openpyxl.load_workbook(rfq)
    wb["Bill 3"].row_dimensions[3].hidden = True
    wb.save(rfq)
    probe = json.loads(_cli(AUDIT, ["--rfq", str(rfq), "--probe"]).stdout)
    assert probe["hidden_structure"]["hidden_rows"] == {"Bill 3": [3]}
    contract = _json(tmp_path, "c.json", BILL_CONTRACT)
    aud = json.loads(_cli(AUDIT, ["--rfq", str(rfq), "--schema-json", str(contract)]).stdout)
    assert [h["line_key"] for h in aud["pricing"]["hidden_pricing_rows"]] == ["3.02"] and "HIDDEN" in aud["eitl_next_question"]
    q = _quote()
    env = json.loads(_cli(FILL, ["--rfq-in", str(rfq), "--quote-json", str(_json(tmp_path, "q.json", q)), "--schema-json", str(contract),
                                 "--out", str(tmp_path / "o.xlsx")], 3).stdout)
    assert env["ask_now"]["field"] == "include_hidden_rows" and env["ask_now"]["impact"] == "DECISIVE"
    q["include_hidden_rows"] = {"value": True, "source": _eng("Main Contractor confirmed hidden row 3.02 is in scope")}
    res = json.loads(_cli(FILL, ["--rfq-in", str(rfq), "--quote-json", str(_json(tmp_path, "q2.json", q)), "--schema-json", str(contract),
                                 "--out", str(tmp_path / "o2.xlsx")]).stdout)
    assert res["include_hidden_rows"] is True and res["items_quoted"] == 3


@pytest.mark.parametrize("mutate,field", [
    (lambda q: q.update(items=[]), "items"),
    (lambda q: q["items"].pop(1), "items[3.02]"),
    (lambda q: q.update(gross_margin_pct={"value": "12", "source": _eng("12%")}), "pricing_basis"),
    (lambda q: q["items"].append({"line_key": "9.99", "supply_dry_cost": "1", "install_dry_cost": "1", "source": _eng("x")}), "items[9.99].line_key"),
])
def test_fill_every_human_decision_exit_is_an_envelope(tmp_path: Path, mutate: Any, field: str) -> None:
    rfq = _bill_wb(tmp_path / "bill.xlsx")
    q = _quote()
    mutate(q)
    proc = _cli(FILL, ["--rfq-in", str(rfq), "--quote-json", str(_json(tmp_path, "q.json", q)),
                       "--schema-json", str(_json(tmp_path, "c.json", BILL_CONTRACT)), "--out", str(tmp_path / "o.xlsx")], 3)
    env = json.loads(proc.stdout)
    assert env["status"] == "NEEDS_ENGINEER" and env["ask_now"]["field"] == field and env["ask_now"]["impact"] in ("DECISIVE", "MATERIAL")


# ------------------------------------------------------------------ subcontract terms: figures in brackets, conflicts, preamble
def test_terms_keep_bracketed_figures_detect_words_figures_conflicts_and_review_the_preamble(tmp_path: Path) -> None:
    doc = tmp_path / "sub.txt"
    doc.write_text("\n".join([
        "DRAFTING NOTE: the parent company guarantee is still to be agreed",
        "1 Payment",
        "1.1 The Contractor shall pay within five",
        "(10) business days of the payment notice.",
        "1.2 Retention of five (5) percent.",
    ]), encoding="utf-8")
    tax = {**TERMS_TAX, "clause_id_pattern": r"^\(?\d{1,3}(?:\.\d{1,3}){0,4}\)?$",
           "risk_topics": TERMS_TAX["risk_topics"] + [{"topic": "Guarantee", "severity": "MEDIUM", "match_any": ["parent company guarantee"]},
                                                      {"topic": "Payment period", "severity": "HIGH", "match_any": ["business days"]}]}
    env = json.loads(_cli(TERMS, ["--input", str(doc), "--schema-json", str(_json(tmp_path, "t.json", tax))], 3).stdout)
    q = env["ask_now"]
    assert q["field"] == "words_figures_rulings[1.1|five|10]" and q["impact"] == "DECISIVE"
    assert sorted(o["value"] for o in q["options"]) == ["10", "5"] and env["missing_count"] == 1  # "five (5)" agrees
    tax["words_figures_rule"] = {"value": "words_govern", "source": {"type": "document", "file": "sub.txt", "locator": "Clause 9.4"}}
    res = json.loads(_cli(TERMS, ["--input", str(doc), "--schema-json", str(_json(tmp_path, "t2.json", tax))]).stdout)
    by = {r["topic"]: r for r in res["register"]}
    assert "(10) business days" in by["Payment period"]["clause_text"] and by["Payment period"]["clause"] == "1.1"
    assert by["Guarantee"]["clause"] == "PREAMBLE" and res["preamble_reviewed"]
    assert res["words_figures"]["discrepancies"][0]["status"] == "RESOLVED_BY_CONTRACT_RULE" and res["words_figures"]["discrepancies"][0]["value"] == "5"


# ------------------------------------------------------------------ subcontract payment application: unmeasured line
def test_payment_line_not_yet_measured_is_asked_for_that_line_only(tmp_path: Path) -> None:
    cfg = _pay_cfg()
    del cfg["measured_work"][1]["cum_pct"]
    cfg["measured_work"][1]["measurement_status"] = "NOT_YET_MEASURED"
    env = json.loads(_cli(PAY, ["--config-json", str(_json(tmp_path, "p.json", cfg)), "--out", str(tmp_path / "p.xlsx")], 3).stdout)
    assert env["missing_count"] == 1 and env["ask_now"]["field"] == "measured_work[2].cum_qty"
    bad = _pay_cfg()
    bad["application_date"] = {"value": "31/03/2026", "source": _eng("31/03/2026")}
    env = json.loads(_cli(PAY, ["--config-json", str(_json(tmp_path, "b.json", bad)), "--out", str(tmp_path / "b.xlsx")], 3).stdout)
    assert env["status"] == "NEEDS_ENGINEER" and env["ask_now"]["field"] == "application_date"
