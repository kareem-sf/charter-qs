"""End-to-end CLI tests for the Consultant, Subcontractor and Client role packs, plus regression
tests for audit fixes in the shared engines.

Every expected figure below is hand-computed with explicit ROUND_HALF_UP cent rounding, so a
test failure means the arithmetic changed, not that a snapshot drifted.
"""

from __future__ import annotations

import json
import subprocess
import sys
from decimal import Decimal
from pathlib import Path

import openpyxl

from qs_schedule_engine import parse_msp_xml_file, parse_xer_file

REPO_ROOT = Path(__file__).resolve().parent.parent


def _cli(rel: str, args: list[str], expect_code: int = 0) -> subprocess.CompletedProcess[str]:
    proc = subprocess.run(
        [sys.executable, str(REPO_ROOT / rel), *args],
        capture_output=True, text=True, encoding="utf-8", errors="replace",
    )
    assert proc.returncode == expect_code, (
        f"{rel} exited {proc.returncode} (expected {expect_code})\nSTDOUT: {proc.stdout}\nSTDERR: {proc.stderr}"
    )
    return proc


def _json(tmp: Path, name: str, data: object) -> Path:
    p = tmp / name
    p.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    return p


# --------------------------------------------------------------------------------------------
# Client / Employer
# --------------------------------------------------------------------------------------------
GATE = "client/skills/award-governance-gate/scripts/verify_award_recommendation.py"
CAPEX = "client/skills/capex-feasibility-cashflow/scripts/build_employer_capex_cashflow.py"


DOC = {"type": "document", "file": "Tender_Docs.pdf", "locator": "Instructions to Tenderers, Section 4"}
ENG = {"type": "engineer", "question": "Confirm the Employer's policy figure?", "answer": "Confirmed", "confirmed_at": "2026-12-06T10:00:00Z"}


def F(value: object, source: dict = DOC) -> dict:
    """A Fact: every commercial parameter carries its citation or the Engineer's confirmation."""
    return {"value": value, "source": source}


MONEY = {"minor_unit_decimals": F(2), "mode": F("half_up")}


def test_award_gate_decisions_thresholds_and_fail_closed(tmp_path: Path) -> None:
    base = {
        "approved_package_budget": F("1,000,000.00"),
        "recommended_award_amount": F("950000"),
        "compliant_bidders_count": F(4),
        "min_compliant_bidders": F(3, ENG),
        "performance_security_pct": F("10"),
        "min_performance_security_pct": F("10"),
        "front_loading_flagged": F(False),
        "unbalanced_items_count": F(0),
        "lowest_compliant_bid_amount": F("950000"),
    }
    clean = json.loads(_cli(GATE, ["--config-json", str(_json(tmp_path, "a.json", base))]).stdout)
    assert clean["governance_decision"] == "APPROVED_UNCONDITIONAL"
    assert clean["budget_variance_amount"] == "-50000.00"
    assert Decimal(clean["budget_variance_pct"]) == Decimal("-5")  # exact, never display-rounded

    over = json.loads(_cli(GATE, ["--config-json", str(_json(tmp_path, "b.json", {
        **base, "recommended_award_amount": F("1000000.05"), "lowest_compliant_bid_amount": F("1000000.05")}))]).stdout)
    assert over["governance_decision"] == "REQUIRES_BUDGET_VIREMENT_OR_VE"
    assert over["budget_variance_amount"] == "0.05"  # a 5-cent overrun still forces a virement decision

    # Employer-specific policy: 5 bidders and 15% security required.
    strict = json.loads(_cli(GATE, ["--config-json", str(_json(tmp_path, "c.json", {
        **base, "min_compliant_bidders": F(5, ENG), "min_performance_security_pct": F("15")}))]).stdout)
    assert strict["governance_decision"] == "CONDITIONAL_BOARD_APPROVAL"
    assert len(strict["governance_conditions"]) == 2
    assert strict["thresholds_applied"] == {"min_compliant_bidders": 5, "min_performance_security_pct": "15"}

    _cli(GATE, ["--config-json", str(_json(tmp_path, "d.json", {**base, "approved_package_budget": F("0")}))], 3)
    # Policy thresholds have no default: removing either one stops and asks for exactly that Fact.
    for k in ("performance_security_pct", "min_compliant_bidders", "min_performance_security_pct"):
        env = json.loads(_cli(GATE, ["--config-json", str(_json(tmp_path, f"e_{k}.json",
                                                                {kk: v for kk, v in base.items() if kk != k}))], 3).stdout)
        assert env["ask_now"]["field"] == k


def test_capex_drawdown_reconciles_to_the_cent_and_rejects_bad_percentages(tmp_path: Path, recalc_status: str) -> None:
    cfg = {
        "rounding": MONEY,
        "construction_months": F(7),
        "monthly_progress_pct": F(["5", "10", "20", "25", "20", "15", "5"], {"type": "document", "file": "Programme.pdf",
                                                                            "locator": "Contractor cash-flow forecast, p.2"}),
        "advance_payment_pct": F("10"),
        "advance_recovery": {"rate_pct": F("10"), "start_after_cumulative_progress_pct": F("0")},
        "retention_pct": F("5"),
        "retention_limit_pct": F("not_applied", ENG),
        "retention_release_schedule": F([{"month_after_completion": 1, "pct": "100"}]),
        "employer_contingency_pct": F("5"),
        "contingency_drawdown_basis": F("not_drawn_in_forecast", ENG),
        "capex_packages": [
            {"code": "CAP-01", "name": "Main works", "amount": "1000000.005", "source": DOC},  # rounds half-up to .01
            {"code": "CAP-02", "name": "MEP", "amount": "250,000", "source": DOC},
        ],
    }
    out = tmp_path / "capex.xlsx"
    res = json.loads(_cli(CAPEX, ["--config-json", str(_json(tmp_path, "capex.json", cfg)), "--out", str(out)]).stdout)
    assert res["base_capex"] == "1250000.01"
    assert res["contingency_reserve"] == "62500.00"  # 62,500.0005 -> 62,500.00
    assert res["total_approved_capex"] == "1312500.01"
    assert res["formula_verification"]["status"] == recalc_status

    wb = openpyxl.load_workbook(out, data_only=False)
    assert Decimal(str(wb["Employer_CapEx_Summary"]["D2"].value)) == Decimal("1000000.01")
    draws = [Decimal(d["amount"]) for d in res["monthly_drawdowns"]]
    assert len(draws) == 7 + 2  # advance + 7 IPC months + one retention release
    # The contingency is a reserve the Engineer said is not drawn in this forecast: draws reconcile to base CapEx.
    assert sum(draws) == Decimal("1250000.01")

    _cli(CAPEX, ["--config-json", str(_json(tmp_path, "bad.json", {**cfg, "retention_pct": F("120")})),
                 "--out", str(tmp_path / "x.xlsx")], 3)
    _cli(CAPEX, ["--config-json", str(_json(tmp_path, "bad2.json", {**cfg, "capex_packages": [{"amount": "TBA", "source": DOC}]})),
                 "--out", str(tmp_path / "y.xlsx")], 3)


# --------------------------------------------------------------------------------------------
# Consultant / PQS
# --------------------------------------------------------------------------------------------
NRM = "consultant/skills/cost-plan-nrm/scripts/build_elemental_cost_plan.py"
EVAL = "consultant/skills/tender-evaluation-report/scripts/evaluate_contractor_tenders.py"


def test_nrm_cost_plan_cascading_markups(tmp_path: Path, recalc_status: str) -> None:
    cfg = {
        "rounding": MONEY,
        "gifa_m2": F("1000"),
        "markup_rounding_decimals": F(2),
        "elements": [
            {"code": "2.1", "nrm1_group": "2", "name": "Frame", "unit": "m2", "quantity": "1000", "unit_rate": "150.50", "source": DOC},
            {"code": "2.5", "nrm1_group": "2", "name": "External walls", "unit": "m2", "quantity": "250.5", "unit_rate": "80.25", "source": DOC},
        ],
        # The order and bases of the add-ons are the cost plan's own (cited), never a built-in prelims/OH&P/risk trio.
        "markups": [
            {"code": "9", "name": "Preliminaries", "pct": "10", "base": ["WORKS"], "source": DOC},
            {"code": "10", "name": "OH&P", "pct": "5", "base": ["WORKS", "9"], "source": DOC},
            {"code": "13", "name": "Risk", "pct": "3", "base": ["WORKS", "9", "10"], "source": DOC},
        ],
    }
    out = tmp_path / "nrm.xlsx"
    res = json.loads(_cli(NRM, ["--config-json", str(_json(tmp_path, "nrm.json", cfg)), "--out", str(out)]).stdout)
    # 150,500.00 + 20,102.63 = 170,602.63; prelims 17,060.26; OH&P 9,383.14; risk 5,911.38
    assert res["base_works_total"] == "170602.63"
    assert res["total_cost_limit"] == "202957.41"
    assert Decimal(res["cost_per_m2_gifa"]) == Decimal("202.95741")  # exact; the rate is not display-rounded
    assert res["formula_verification"]["status"] == recalc_status
    # Percentages are embedded in formulas as exact decimal text, not binary floats.
    formulas = [c.value for ws in openpyxl.load_workbook(out).worksheets for row in ws.iter_rows() for c in row
                if isinstance(c.value, str) and c.value.startswith("=")]
    assert any("*10/100" in f for f in formulas) and any("/1000" in f for f in formulas)

    _cli(NRM, ["--config-json", str(_json(tmp_path, "bad.json", {**cfg, "gifa_m2": F("0")})),
               "--out", str(tmp_path / "x.xlsx")], 3)


def test_tender_evaluation_never_ranks_an_incomplete_bid_as_lowest(tmp_path: Path, recalc_status: str) -> None:
    na = F("not_applied", ENG)
    cfg = {
        "rounding": MONEY,
        "extension_rounding": F("line"),
        "provisional_sum_total": F("2000"),
        "unbalanced_reference": F("pte"),
        "unbalanced_rate_ratio_limit": na,
        "unbalanced_low_ratio_limit": na,
        "frontload_share_delta_limit_pct": na,
        "abnormally_low_pct_of_pte": na,
        "pte_items": [
            {"master_boq_id": "I1", "pricing_basis": "measured", "quantity": "100", "pte_unit_rate": "50", "source": DOC},
            {"master_boq_id": "I2", "pricing_basis": "measured", "quantity": "10", "pte_unit_rate": "1000", "source": DOC},
        ],
        "contractors": [
            {"name": "Complete_Co", "discount_pct": "0", "submitted_rates": {"I1": "55", "I2": "1000"}, "source": DOC},
            # Omitting I2 makes this bid look 11,500 cheaper. It must not win.
            {"name": "Gap_Co", "discount_pct": "0", "submitted_rates": {"I1": "40"}, "source": DOC},
        ],
    }
    res = json.loads(_cli(EVAL, ["--config-json", str(_json(tmp_path, "eval.json", cfg)),
                                 "--out", str(tmp_path / "eval.xlsx")]).stdout)
    assert res["pte_grand_total"] == "17000.00"
    assert res["lowest_corrected_bidder"] == "Complete_Co"
    assert res["incomplete_bidders_not_rankable"] == ["Gap_Co"]
    by_name = {r["contractor"]: r for r in res["rankings"]}
    assert by_name["Complete_Co"]["corrected_net_total"] == "17500.00"
    assert by_name["Gap_Co"]["priced_completeness"] == "INCOMPLETE_UNPRICED_ITEMS"
    assert by_name["Gap_Co"]["missing_unpriced_items"] == ["I2"]
    assert res["rankings"][0]["contractor"] == "Complete_Co"
    assert res["formula_verification"]["status"] == recalc_status


# --------------------------------------------------------------------------------------------
# Subcontractor
# --------------------------------------------------------------------------------------------
SUB_AUDIT = "subcontractor/skills/scope-and-attendance-auditor/scripts/audit_main_contractor_rfq.py"
SUB_FILL = "subcontractor/skills/trade-quotation-builder/scripts/fill_subcontractor_rfq.py"


def _rfq_workbook(path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws_i = wb.active
    ws_i.title = "Instructions_&_Attendance"
    ws_i.append(["Package", "WP-07 Dry Lining"])
    ws_i.append(["Attendance Item", "Allocation"])
    ws_i.append(["Scaffolding above 3 m", "By Subcontractor"])
    ws_i.append(["Temporary power", "By Main Contractor"])
    ws_b = wb.create_sheet("RFQ_BOQ_Pricing")
    ws_b.append(["Master ID", "Code", "Description", "Unit", "Qty", "Supply Rate", "Install Rate",
                 "Unit Rate", "Amount", "Brand"])
    for r, (mid, qty) in enumerate([("M1", 10), ("M2", 0)], start=2):
        ws_b.append([mid, f"07.0{r}", "Partition", "m2", qty, None, None, f"=F{r}+G{r}", f"=E{r}*H{r}", None])
    wb.save(path)
    return path


SUB_SCHEMA = {
    "pricing": {"sheets": [{"sheet_name": "RFQ_BOQ_Pricing", "first_data_row": 2, "last_data_row": None,
                            "columns": {"id_col": 1, "code_col": 2, "description_col": 3, "unit_col": 4, "qty_col": 5,
                                        "supply_rate_col": 6, "install_rate_col": 7, "amount_col": 9,
                                        "brand_col": 10}}],
                "lump_sum_qty_tokens": [], "blank_qty_kind": "RATE_ONLY", "row_kind_overrides": {}},
    "attendance": {"kind": "xlsx_allocation_text", "sheet_name": "Instructions_&_Attendance", "first_data_row": 3,
                   "item_col": 1, "description_col": 1, "allocation_col": 2,
                   "our_party": {"value": "SUBCONTRACTOR", "source": {
                       "type": "engineer", "question": "Which party in the attendance schedule is us?",
                       "answer": "SUBCONTRACTOR", "confirmed_at": "2026-12-06T10:00:00Z"}},
                   "allocation_value_map": {"By Subcontractor": "SUBCONTRACTOR", "By Main Contractor": "MAIN_CONTRACTOR"}},
}


def test_subcontractor_audit_and_markup_vs_gross_margin(tmp_path: Path, recalc_status: str) -> None:
    rfq = _rfq_workbook(tmp_path / "RFQ_WP07.xlsx")
    # A non-native layout without an agent schema must stop (Two-Pass: probe, then contract).
    _cli(SUB_AUDIT, ["--rfq", str(rfq)], 4)
    schema = _json(tmp_path, "rfq_contract.json", SUB_SCHEMA)
    aud = json.loads(_cli(SUB_AUDIT, ["--rfq", str(rfq), "--schema-json", str(schema)]).stdout)
    assert aud["line_items_count"] == 2
    assert [o.split(":")[0] for o in aud["subcontractor_cost_obligations_in_attendance"]] == ["Scaffolding above 3 m"]
    assert aud["zero_or_rate_only_items"] == ["M2"]

    # Every pricing input is a sourced fact (round 2): dry costs from a cited build-up, the rest from the Engineer.
    bu = {"type": "document", "file": "Buildup_WP07.xlsx", "locator": "Sheet 'Rates'"}
    items = [
        {"master_boq_id": "M1", "supply_dry_cost": "80", "install_dry_cost": "20", "proposed_brand": "Gyproc", "source": bu},
        {"master_boq_id": "M2", "supply_dry_cost": "8", "install_dry_cost": "2", "source": bu},
    ]

    def eng(v: object, q: str) -> dict:
        return {"value": v, "source": {"type": "engineer", "question": q, "answer": str(v), "confirmed_at": "2026-12-06T10:00:00Z"}}

    base = {"items": items, "rates_tax_basis": eng("EXCLUSIVE", "Are the RFQ rates inclusive or exclusive of VAT?"),
            "rounding": {"decimals": eng(2, "Decimals for rates?"), "mode": eng("ROUND_HALF_UP", "Rounding mode?")}}

    def quote(name: str, extra: dict) -> dict:
        out = tmp_path / f"{name}.xlsx"
        return json.loads(_cli(SUB_FILL, ["--rfq-in", str(rfq), "--quote-json",
                                          str(_json(tmp_path, f"{name}.json", {**base, **extra})),
                                          "--schema-json", str(schema), "--out", str(out)]).stdout)

    gm20 = quote("gm20", {"gross_margin_pct": eng("20", "Gross margin on selling price?")})
    mu25 = quote("mu25", {"markup_pct": eng("25", "Markup on cost?")})
    mu20 = quote("mu20", {"markup_pct": eng("20", "Markup on cost?")})
    # A 20% gross margin on selling price is exactly a 25% markup on cost: 10 x 125.00 = 1,250.00.
    assert gm20["total_quotation_excl_tax"] == mu25["total_quotation_excl_tax"] == "1250.00"
    assert mu20["total_quotation_excl_tax"] == "1200.00"
    assert gm20["pricing_basis"].startswith("GROSS_MARGIN") and mu25["pricing_basis"].startswith("MARKUP")
    assert gm20["formula_verification"]["status"] == recalc_status
    ws = openpyxl.load_workbook(tmp_path / "gm20.xlsx")["RFQ_BOQ_Pricing"]
    assert (ws["F2"].value, ws["G2"].value, ws["J2"].value) == (100.0, 25.0, "Gyproc")

    rc3 = ["--rfq-in", str(rfq), "--schema-json", str(schema), "--out", str(tmp_path / "z.xlsx"), "--quote-json"]
    _cli(SUB_FILL, [*rc3, str(_json(tmp_path, "none.json", base))], 3)
    _cli(SUB_FILL, [*rc3, str(_json(tmp_path, "both.json", {**base, "markup_pct": eng("5", "Markup?"),
                                                            "gross_margin_pct": eng("5", "Margin?")}))], 3)
    _cli(SUB_FILL, [*rc3, str(_json(tmp_path, "gm100.json", {**base, "gross_margin_pct": eng("100", "Margin?")}))], 3)
    # a bare (unsourced) markup is not a fact
    _cli(SUB_FILL, [*rc3, str(_json(tmp_path, "bare.json", {**base, "markup_pct": "25"}))], 3)


# --------------------------------------------------------------------------------------------
# Shared engine regressions
# --------------------------------------------------------------------------------------------
LEVELER = "contractor/skills/bid-leveler/scripts/audit_and_level_bids.py"
RFI = "contractor/skills/tender-rfi-hunter/scripts/export_rfi_logs.py"


def test_bid_leveler_average_plug_rate_is_exact_and_never_rounded_by_default(tmp_path: Path) -> None:
    # Peers 2.67 and 2.68 average exactly 2.675. No rounding rule was stated, so none is applied (binary float
    # would give 2.67, a silent half-up 2.68: both are assumptions).
    def fact(v, loc):
        return {"value": v, "source": {"type": "document", "file": "quote.pdf", "locator": loc}}

    def bidder(name: str, quoted: list) -> dict:
        return {"name": name, "currency": fact("SAR", "cover"), "prices_include_vat": fact(False, "price basis"),
                "confirmed_exclusions_loading": fact("0", "scope"), "confirmed_financing_loading": fact("0", "terms"),
                "quote_units_match_boq": fact(True, "unit column"), "quoted_items": quoted}

    cfg = {
        "package_code": "WP-01",
        "base_currency": fact("SAR", "Form of Tender"),
        "plug_rate_strategy": fact("AVG_PEER", "Engineer instruction"),
        "boq_items": [{"master_boq_id": "X1", "item_code": "01", "description": "Bolt", "unit": "nr", "quantity": 1000}],
        "bidders": [
            bidder("A", [{"master_boq_id": "X1", "raw_rate": "2.67"}]),
            bidder("B", [{"master_boq_id": "X1", "raw_rate": "2.68"}]),
            bidder("C", []),
        ],
    }
    res = json.loads(_cli(LEVELER, ["--input-json", str(_json(tmp_path, "lvl.json", cfg)),
                                    "--out", str(tmp_path / "lvl.xlsx")]).stdout)
    assert res["plugged_items_log"] == [
        {"bidder": "C", "master_boq_id": "X1", "plugged_rate": "2.675", "basis": "AVG_PEER"}
    ]


def test_rfi_leak_guard_catches_reformatted_figures_and_rejects_text_exposure(tmp_path: Path) -> None:
    eng = {"type": "engineer", "question": "Disposition?", "answer": "Send", "confirmed_at": "2026-12-06T09:00:00Z"}

    def finding(query: str, exposure: object) -> dict:
        return {"findings": [{
            "id": "F-01", "eitl_disposition": {"value": "SEND_RFI", "source": eng}, "agent_zero_leak_certified": True,
            "discipline": "Civil", "neutral_consultant_query": query,
            "estimated_cost_exposure": {"value": exposure, "source": eng},
        }]}

    for i, q in enumerate([
        "Please confirm the 1.250.000 allowance for dewatering.",   # EU grouping
        "Please confirm the 1 250 000 allowance for dewatering.",   # space grouping
        "يرجى تأكيد مبلغ ١٬٢٥٠٬٠٠٠ لنزح المياه",                    # Arabic-Indic digits + separator
    ]):
        _cli(RFI, ["--input-json", str(_json(tmp_path, f"leak{i}.json", finding(q, "1,250,000"))),
                   "--out-dir", str(tmp_path / f"o{i}")], 4)

    ok = json.loads(_cli(RFI, ["--input-json", str(_json(tmp_path, "ok.json", finding(
        "Please confirm drawing 12500001 revision for the dewatering layout.", "1,250,000"))),
        "--out-dir", str(tmp_path / "ok")]).stdout)
    assert ok["consultant_rfi_count"] == 1
    _cli(RFI, ["--input-json", str(_json(tmp_path, "nan.json", finding("Confirm pump duty.", "about a million"))),
               "--out-dir", str(tmp_path / "nan")], 3)
    # No size threshold: a small exposure figure is guarded too.
    _cli(RFI, ["--input-json", str(_json(tmp_path, "small.json", finding("Is the 85 allowance for signage enough?", "85"))),
               "--out-dir", str(tmp_path / "small")], 4)
    # A bare exposure (no source) is refused like any other un-sourced Fact.
    bare = finding("Confirm pump duty.", "1,250,000")
    bare["findings"][0]["estimated_cost_exposure"] = "1,250,000"
    _cli(RFI, ["--input-json", str(_json(tmp_path, "bare.json", bare)), "--out-dir", str(tmp_path / "bare")], 3)


def _xer(path: Path, encoding: str, lag_calendar: str = "") -> Path:
    sched_opts = (
        ["%T\tSCHEDOPTIONS", "%F\tschedoptions_id\tproj_id\tsched_calendar_on_relationship_lag", f"%R\t1\tP1\t{lag_calendar}"]
        if lag_calendar else []
    )
    rows = [
        "ERMHDR\t19.12\t2026-01-01\tProject\tadmin\tadmin\tdbx\tProject Management\tUSD",
        "%T\tCALENDAR", "%F\tclndr_id\tclndr_name\tday_hr_cnt",
        "%R\tC8\tFive day\t8", "%R\tC10\tTen hour\t10",
        "%T\tPROJECT", "%F\tproj_id\tproj_short_name", "%R\tP1\tTWR-01",
        *sched_opts,
        "%T\tTASK",
        "%F\ttask_id\tproj_id\twbs_id\tclndr_id\ttask_code\ttask_name\ttask_type\ttarget_drtn_hr_cnt"
        "\ttotal_float_hr_cnt\tearly_start_date\tearly_end_date",
        "%R\tT1\tP1\t\tC8\tA100\tStart\tTT_Mile\t0\t0\t2026-01-05 08:00\t2026-01-05 08:00",
        "%R\tT2\tP1\t\tC10\tA200\tBéton coulé\tTT_Task\t50\t0\t2026-01-06 08:00\t2026-01-10 18:00",
        "%R\tT3\tP1\t\tC8\tA300\tFinish\tTT_FinMile\t0\t0\t2026-01-12 17:00\t2026-01-12 17:00",
        "%T\tTASKPRED", "%F\ttask_pred_id\ttask_id\tpred_task_id\tpred_type\tlag_hr_cnt",
        "%R\tL1\tT2\tT1\tPR_FS\t40", "%R\tL2\tT3\tT2\tPR_FS\t-16",
        "%E",
    ]
    path.write_bytes("\r\n".join(rows).encode(encoding))
    return path


def test_xer_lags_follow_p6_lag_calendar_option_and_windows_codepage_is_decoded(tmp_path: Path) -> None:
    res = parse_xer_file(_xer(tmp_path / "cp1252.xer", "cp1252"))
    assert res["source_encoding"] == "cp1252"
    acts = {a["activity_code"]: a for a in res["activities"]}
    assert acts["A200"]["activity_name"] == "Béton coulé"  # no silent U+FFFD replacement
    assert acts["A200"]["orig_duration_days"] == "5"  # 50 h on a 10 h/day calendar
    # No SCHEDOPTIONS row: the file does not state which calendar converts relationship lag. The P6 application
    # setting is not in the export, so lag stays in exact hours and no lag is converted to days on a guess.
    rels = {(r["pred_task_id"], r["task_id"]): r for r in res["relationships"]}
    assert rels[("T1", "T2")]["lag_hr_cnt"] == "40" and rels[("T1", "T2")]["lag_days"] is None
    assert rels[("T2", "T3")]["lag_hr_cnt"] == "-16" and rels[("T2", "T3")]["lag_days"] is None
    assert res["dcma_14_health"]["leads_negative_lag_count"] == 1
    assert res["dcma_14_health"]["lag_calendar_basis"] is None
    # Explicit project option: successor calendar / 24-hour calendar (exact decimals, no rounding).
    succ = parse_xer_file(_xer(tmp_path / "succ.xer", "cp1252", "rcal_Successor"))
    lags = {(r["pred_task_id"], r["task_id"]): r["lag_days"] for r in succ["relationships"]}
    assert lags[("T1", "T2")] == "4" and lags[("T2", "T3")] == "-2"
    h24 = parse_xer_file(_xer(tmp_path / "h24.xer", "cp1252", "rcal_24Hour"))
    lags = {(r["pred_task_id"], r["task_id"]): Decimal(r["lag_days"]) for r in h24["relationships"]}
    assert abs(lags[("T1", "T2")] * 24 - 40) < Decimal("1e-20") and abs(lags[("T2", "T3")] * 24 + 16) < Decimal("1e-20")
    assert parse_xer_file(_xer(tmp_path / "utf8.xer", "utf-8"))["source_encoding"] == "utf-8"


def test_msproject_durations_honour_minutes_per_day(tmp_path: Path) -> None:
    xml = tmp_path / "plan.xml"
    xml.write_text(
        '<?xml version="1.0" encoding="UTF-8"?><Project xmlns="http://schemas.microsoft.com/project">'
        "<MinutesPerDay>600</MinutesPerDay><Tasks>"
        "<Task><UID>1</UID><Name>Start</Name><Duration>PT0H0M0S</Duration><Milestone>1</Milestone></Task>"
        "<Task><UID>2</UID><Name>Pour</Name><Duration>PT25H0M0S</Duration>"
        "<PredecessorLink><PredecessorUID>1</PredecessorUID><Type>1</Type><LinkLag>12000</LinkLag></PredecessorLink></Task>"
        "<Task><UID>3</UID><Name>Cure</Name><Duration>PT7H30M0S</Duration>"
        "<PredecessorLink><PredecessorUID>2</PredecessorUID><Type>1</Type></PredecessorLink></Task>"
        "</Tasks></Project>",
        encoding="utf-8",
    )
    res = parse_msp_xml_file(xml)
    durs = {a["activity_name"]: a["orig_duration_days"] for a in res["activities"]}
    assert durs == {"Start": "0", "Pour": "2.5", "Cure": "0.75"}
    assert res["relationships"][0]["lag_days"] == "2"  # 12000 tenths-of-minute = 20 h / 10 h-day


# --------------------------------------------------------------------------------------------
# Repository hygiene
# --------------------------------------------------------------------------------------------
def test_llms_full_index_contains_every_skill_verbatim() -> None:
    full = (REPO_ROOT / "llms-full.txt").read_text(encoding="utf-8")
    stale = [
        str(p.relative_to(REPO_ROOT))
        for p in sorted(REPO_ROOT.glob("*/skills/*/SKILL.md"))
        if p.read_text(encoding="utf-8").split("---", 2)[2].strip() not in full
    ]
    assert not stale, f"llms-full.txt is out of date for: {stale}"
