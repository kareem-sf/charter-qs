#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "openpyxl>=3.1.2",
# ]
# ///
"""Apples-to-apples commercial and technical bid leveler -> live-formula Excel comparison matrix.

Every value that changes a leveled total is a Fact (document citation or Engineer confirmation, `qs_eitl.py`):
the base currency, each bidder's currency and FX rate, whether its prices include VAT and the VAT rate, the unit
each line was priced in (and the conversion divisor when it differs from the BOQ unit), how an unpriced line is
plugged, the meaning of a non-numeric rate ("Incl.", "N/A"), and every commercial loading. Rates are normalised
and compared exactly (no rounding, no tolerance). Quantity, unit, description and arithmetic checks are exact
comparisons that only flag. An outlier flag is raised only against an Engineer-confirmed threshold.
"""

from __future__ import annotations

import argparse
import json
import statistics
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_eitl import FactBook, NeedsEngineer, Question, emit_needs_engineer  # noqa: E402
from qs_excel_engine import (  # noqa: E402
    FILL_ALERT,
    FILL_BEST,
    FILL_INPUT,
    FILL_NAVY,
    FILL_SECTION,
    FONT_FORMULA,
    FONT_FORMULA_BOLD,
    FONT_HEADER,
    FONT_INPUT,
    GRID_BORDER,
    auto_fit_columns,
    recalculate_and_verify_xlsx,
    to_decimal,
    write_provenance_sheet,
)
from qs_graph_db import GraphEdge, GraphNode, TenderGraphDB  # noqa: E402

PLUG_STRATEGIES = ("MAX_PEER", "AVG_PEER", "CUSTOM")
LINE_STATUS = ("included_elsewhere", "excluded_plug")


def _q(field: str, why: str, en: str, ar: str, options: list[dict[str, Any]] | None = None,
       impact: str = "DECISIVE") -> Question:
    """Every leveler fact changes a leveled total and so can change which bid ranks lowest: DECISIVE by default."""
    return Question(field, why, en, ar, list(options or []), impact)


def _sub(main: FactBook, sub: FactBook) -> None:
    main.missing.extend(sub.missing)
    main.used.extend(sub.used)
    sub.missing, sub.used = [], []


def _is_fact(v: Any) -> bool:
    return isinstance(v, dict) and "value" in v


def _read_bidder(b: dict[str, Any], base_ccy: str | None, fb: FactBook) -> dict[str, Any]:
    name = str(b.get("name") or "").strip()
    sb = FactBook(b)
    pre = f"bidders[{name}]"
    out: dict[str, Any] = {"name": name}
    ccy = sb.get("currency", _q(f"{pre}.currency", "Rates in another currency must be converted.",
                                f"In which currency is {name}'s quotation priced (cite the quote)?",
                                f"ما عملة عرض سعر {name} (اذكر العرض)؟"), kind="text")
    out["fx"] = None
    if ccy is not None and base_ccy is not None:
        if str(ccy).strip() == str(base_ccy).strip():
            out["fx"] = Decimal("1")  # same currency: conversion is the identity, not a choice
        else:
            out["fx"] = sb.get("fx_to_base", _q(
                f"{pre}.fx_to_base", "Every rate is converted to the base currency with this rate.",
                f"What exchange rate converts {ccy} to {base_ccy} for {name} (1 {ccy} = ? {base_ccy})?",
                f"ما سعر الصرف لتحويل {ccy} إلى {base_ccy} لعرض {name} (1 {ccy} = ? {base_ccy})؟"),
                kind="decimal", minimum=Decimal("0.0000000001"))
    vat_inc = sb.get("prices_include_vat", _q(
        f"{pre}.prices_include_vat", "Gross and net prices cannot be compared.",
        f"Do {name}'s prices include VAT (cite the quote)?", f"هل تشمل أسعار {name} ضريبة القيمة المضافة (اذكر العرض)؟",
        [{"value": True}, {"value": False}]), kind="bool")
    out["vat_div"] = None
    if vat_inc is False:
        out["vat_div"] = Decimal("1")
    elif vat_inc is True:
        vat = sb.get("vat_rate_pct", _q(f"{pre}.vat_rate_pct", "VAT is removed to compare net prices.",
                                        f"What VAT % is included in {name}'s prices?",
                                        f"ما نسبة الضريبة المضمنة في أسعار {name}؟"), kind="percent")
        out["vat_div"] = None if vat is None else Decimal("1") + vat / Decimal("100")
    out["excl_loading"] = sb.get("confirmed_exclusions_loading", _q(
        f"{pre}.confirmed_exclusions_loading", "Scope a bidder excluded is priced back in to compare like with like.",
        f"What amount (base currency) is loaded onto {name} for excluded scope? (0 must be confirmed)",
        f"ما المبلغ (بالعملة الأساسية) المضاف إلى {name} مقابل النطاق المستثنى؟ (الصفر يحتاج تأكيداً)"),
        kind="decimal", minimum=Decimal("0"))
    out["fin_loading"] = sb.get("confirmed_financing_loading", _q(
        f"{pre}.confirmed_financing_loading", "Different payment terms cost different financing.",
        f"What amount (base currency) is loaded onto {name} for its payment terms? (0 must be confirmed)",
        f"ما المبلغ (بالعملة الأساسية) المضاف إلى {name} مقابل شروط الدفع؟ (الصفر يحتاج تأكيداً)"),
        kind="decimal")
    out["units_match"] = None
    if any("quoted_unit" not in (qi or {}) for qi in b.get("quoted_items") or []):
        out["units_match"] = sb.get("quote_units_match_boq", _q(
            f"{pre}.quote_units_match_boq", "A rate in another unit must be converted before comparison.",
            f"Does {name}'s quote price every line in the BOQ unit (cite the unit column of the quote)?",
            f"هل يسعّر عرض {name} كل بند بوحدة المقايسة (اذكر عمود الوحدة في العرض)؟",
            [{"value": True}, {"value": False}]), kind="bool")
    _sub(fb, sb)
    return out


def level_bids(input_json: Path, out_xlsx: Path, db_path: Path | None = None) -> dict[str, Any]:
    cfg = json.loads(input_json.read_text(encoding="utf-8-sig"))
    pkg_code = str(cfg.get("package_code") or "")
    fb = FactBook(cfg)
    boq_lines: list[dict[str, Any]] = cfg.get("boq_items") or []
    bidders: list[dict[str, Any]] = cfg.get("bidders") or []
    if not bidders or not boq_lines:
        raise ValueError("[DATA] Bid leveling requires at least 1 BOQ line and 1 bidder quote.")

    base_ccy = fb.get("base_currency", _q("base_currency", "Every quote is converted to this currency.",
                                          "Which currency are bids compared in (the tender currency, cite it)?",
                                          "ما العملة التي تقارن بها العروض (عملة العطاء، اذكر المصدر)؟"), kind="text")
    outlier_pct = None
    if cfg.get("outlier_flag_threshold_pct") is not None:
        outlier_pct = fb.get("outlier_flag_threshold_pct", _q(
            "outlier_flag_threshold_pct", "Sets when a rate is flagged against the peer median.",
            "Above what % deviation from the peer median should a rate be flagged?",
            "عند أي نسبة انحراف عن الوسيط يُعلَّم السعر؟", impact="MATERIAL"), kind="percent", maximum=Decimal("100000"))

    qty: dict[str, Decimal] = {}
    for line in boq_lines:
        mid = str(line.get("master_boq_id") or "")
        d = to_decimal(line.get("quantity"))
        if d is None:
            fb._miss(_q(f"boq_items[{mid}].quantity", "A blank quantity is never levelled as 0.",  # noqa: SLF001
                        f"What is the BOQ quantity of line {mid}?", f"ما كمية البند {mid} في المقايسة؟"), "is blank", None)
        else:
            qty[mid] = d

    bfacts = [_read_bidder(b, base_ccy, fb) for b in bidders]

    # Normalise each quoted rate: (raw / unit divisor) / VAT divisor * FX. Exact Decimal, never rounded.
    normalized: dict[str, dict[str, Decimal | None]] = {b["name"]: {} for b in bidders}
    qty_alerts: list[dict[str, Any]] = []
    unit_alerts: list[dict[str, Any]] = []
    # Every change a bidder made to the issued RFQ (from the extractor, plus the same checks on a hand-built config).
    rfq_changes: list[dict[str, Any]] = list(cfg.get("stealth_rfq_tampering_alerts") or [])
    seen_changes = {(a.get("bidder"), a.get("master_boq_id"), a.get("type")) for a in rfq_changes}
    line_by_id = {str(ln.get("master_boq_id")): ln for ln in boq_lines}
    for b in bidders:
        for qe in b.get("quoted_items") or []:
            mid = str(qe.get("master_boq_id"))
            ln = line_by_id.get(mid)
            if ln is None:
                if (b.get("name"), mid, "ROW_ADDED") not in seen_changes:
                    rfq_changes.append({"bidder": b.get("name"), "master_boq_id": mid, "type": "ROW_ADDED",
                                        "detail": "quoted line is not in the issued RFQ"})
                continue
            checks = (("quoted_description", "description", "DESCRIPTION_TAMPERED"),
                      ("quoted_item_code", "item_code", "ITEM_CODE_CHANGED"))
            for q_key, l_key, kind in checks:
                # Compared only when the quote carries the field (a bidder template without an item-code column
                # has changed nothing by leaving it out).
                if str(qe.get(q_key) or "").strip() and ln.get(l_key) is not None and str(qe[q_key]) != str(ln[l_key]) \
                        and (b.get("name"), mid, kind) not in seen_changes:
                    rfq_changes.append({"bidder": b.get("name"), "master_boq_id": mid, "type": kind,
                                        "baseline": ln[l_key], "vendor": qe[q_key]})
            if qe.get("hidden_row") and (b.get("name"), mid, "ROW_HIDDEN_IN_QUOTE") not in seen_changes:
                rfq_changes.append({"bidder": b.get("name"), "master_boq_id": mid, "type": "ROW_HIDDEN_IN_QUOTE",
                                    "vendor_cell": qe.get("source_cell")})
    arith: list[dict[str, Any]] = []
    arith_not_checked = 0
    for b, bf in zip(bidders, bfacts):
        name = bf["name"]
        quote_map = {str(q.get("master_boq_id")): q for q in (b.get("quoted_items") or [])}
        for line in boq_lines:
            mid = str(line["master_boq_id"])
            qe = quote_map.get(mid)
            raw = qe.get("raw_rate") if qe else None
            if qe is None or (raw is None and not qe.get("extraction_flags")):
                normalized[name][mid] = None  # not priced: plugged below
                continue
            pre = f"bidders[{name}].quoted_items[{mid}]"
            sb = FactBook(qe)
            if qe.get("extraction_flags") or _is_fact(raw):
                # The extractor could not read one clean rate (blank supply or install, zero): the rate is a Fact.
                rate = sb.get("raw_rate", _q(f"{pre}.raw_rate", f"Extraction flagged {qe.get('extraction_flags')}.",
                                             f"What rate did {name} quote for line {mid}?",
                                             f"ما السعر الذي قدمه {name} للبند {mid}؟"), kind="decimal")
                status = "priced"
            else:
                rate = to_decimal(raw)
                status = "priced"
                if rate is None:
                    st = sb.get("line_status", _q(
                        f"{pre}.line_status", f"{name} wrote {str(raw)!r} instead of a rate.",
                        f"{name} wrote {str(raw)!r} against line {mid}: is it included in another line, or excluded?",
                        f"كتب {name} {str(raw)!r} مقابل البند {mid}: هل هو مشمول في بند آخر أم مستثنى؟",
                        [{"value": "included_elsewhere"}, {"value": "excluded_plug"}]),
                        kind="enum", choices=LINE_STATUS)
                    status = st or "unknown"
                    rate = Decimal("0") if st == "included_elsewhere" else None
            unit_div = Decimal("1")
            q_unit = qe.get("quoted_unit")
            if q_unit is not None and str(q_unit) != str(line.get("unit")):
                unit_alerts.append({"bidder": name, "master_boq_id": mid, "boq_unit": line.get("unit"),
                                    "quoted_unit": q_unit})
            if (q_unit is not None and str(q_unit) != str(line.get("unit"))) or (q_unit is None and bf["units_match"] is False):
                unit_div = sb.get("unit_conversion_divisor", _q(
                    f"{pre}.unit_conversion_divisor", "A rate in another unit is converted to the BOQ unit.",
                    f"{name} priced line {mid} in '{q_unit or 'another unit'}', not '{line.get('unit')}': how many "
                    f"quoted units make one BOQ unit (including any waste the Engineer accepts)?",
                    f"سعّر {name} البند {mid} بوحدة '{q_unit or 'أخرى'}' وليس '{line.get('unit')}': كم وحدة من العرض تساوي وحدة مقايسة واحدة؟"),
                    kind="decimal", minimum=Decimal("0.0000000001"))
            _sub(fb, sb)
            if qe.get("quoted_qty") is not None and mid in qty:
                sub_q = to_decimal(qe["quoted_qty"])
                if sub_q is None or sub_q != qty[mid]:
                    qty_alerts.append({"bidder": name, "master_boq_id": mid, "master_qty": str(qty[mid]),
                                       "tampered_quoted_qty": str(qe["quoted_qty"])})
            q_qty = to_decimal(qe.get("quoted_qty"))
            q_amt = to_decimal(qe.get("printed_amount"))
            raw_num = to_decimal(raw) if not _is_fact(raw) else rate
            if q_qty is not None and q_amt is not None and raw_num is not None:
                exp = q_qty * raw_num
                if exp != q_amt:
                    places = max(0, -q_amt.as_tuple().exponent)
                    arith.append({"bidder": name, "master_boq_id": mid, "expected_amount": str(exp),
                                  "printed_amount": str(q_amt), "delta": str(q_amt - exp),
                                  "printed_decimals": places})
            elif qe.get("printed_amount") is not None:
                arith_not_checked += 1
            if rate is None or unit_div is None or bf["fx"] is None or bf["vat_div"] is None:
                normalized[name][mid] = None if status == "excluded_plug" else Decimal("NaN")
                continue
            normalized[name][mid] = rate / unit_div / bf["vat_div"] * bf["fx"]

    # Peers are only meaningful once every bidder's basis is settled; ask those first.
    fb.require_complete()
    # The plug rule applies only where a bidder left a line unpriced. A peer rule (max / average of the other
    # bidders' normalised rates) needs at least two priced peers to mean anything; with one or none, the plug for that
    # line is asked directly (the single peer's rate is shown, never taken silently).
    gaps = [(b["name"], str(line["master_boq_id"])) for line in boq_lines for b in bidders
            if normalized[b["name"]].get(str(line["master_boq_id"])) is None]
    peers_of = {str(line["master_boq_id"]): [(b["name"], v) for b in bidders
                                             if (v := normalized[b["name"]].get(str(line["master_boq_id"]))) is not None
                                             and not v.is_nan()] for line in boq_lines}
    strategy = None
    if any(len(peers_of[mid]) >= 2 for _n, mid in gaps):
        multi = sorted({mid for _n, mid in gaps if len(peers_of[mid]) >= 2})
        strategy = fb.get("plug_rate_strategy", _q(
            "plug_rate_strategy", "Decides what an unpriced line costs a bidder in the comparison.",
            f"How should a line a bidder did not price be filled for comparison (lines {', '.join(multi[:6])} have two "
            "or more priced peers)?",
            f"كيف يُملأ البند الذي لم يسعّره المورد لأغراض المقارنة (البنود {', '.join(multi[:6])} لها سعران أو أكثر)؟",
            [{"value": "MAX_PEER", "label": "highest normalised peer rate"},
             {"value": "AVG_PEER", "label": "average normalised peer rate"},
             {"value": "CUSTOM", "label": "Engineer rate per line"}]), kind="enum", choices=PLUG_STRATEGIES)
        fb.require_complete()
    # Plug unpriced lines by the confirmed strategy; CUSTOM rates (and lines no peer priced) are Facts per line.
    resolved: dict[str, dict[str, Decimal]] = {b["name"]: {} for b in bidders}
    plugged: list[dict[str, Any]] = []
    custom_cache: dict[str, Decimal | None] = {}
    for line in boq_lines:
        mid = str(line["master_boq_id"])
        peers = [v for b in bidders if (v := normalized[b["name"]].get(mid)) is not None and not v.is_nan()]
        for b in bidders:
            v = normalized[b["name"]].get(mid)
            if v is not None:
                resolved[b["name"]][mid] = v
                continue
            basis = strategy
            if len(peers) >= 2 and strategy == "MAX_PEER":
                v = max(peers)
            elif len(peers) >= 2 and strategy == "AVG_PEER":
                v = sum(peers) / Decimal(len(peers))
            else:
                basis = "CUSTOM" if len(peers) >= 2 else ("SINGLE_PEER_CONFIRMED" if peers else "NO_PEER_CONFIRMED")
                if mid not in custom_cache:
                    only = peers_of[mid]
                    why = ("the plug rule is CUSTOM" if len(peers) >= 2 else
                           f"only {only[0][0]} priced it, so no peer rule applies" if only else "no bidder priced it")
                    opts = [{"value": f"{only[0][1]:f}", "label": f"{only[0][0]}'s normalised rate (the only priced peer)"}] \
                        if len(only) == 1 else []
                    custom_cache[mid] = fb.get(f"custom_plug_rates.{mid}", _q(
                        f"custom_plug_rates.{mid}", f"Line {mid} is unpriced by a bidder and {why}.",
                        f"Line {mid} was not priced by every bidder and {why}. What plug rate (base currency, net of VAT) "
                        "applies to the unpriced quote(s)?",
                        f"البند {mid} لم يسعّره كل الموردين و"
                        + (f"سعّره {only[0][0]} فقط" if len(only) == 1 else "لا توجد أسعار مقارنة")
                        + ". ما سعر السد (بالعملة الأساسية، صافٍ من الضريبة) للعروض غير المسعّرة؟", opts),
                        kind="decimal", minimum=Decimal("0"))
                v = custom_cache[mid]
            if v is not None:
                resolved[b["name"]][mid] = v
                plugged.append({"bidder": b["name"], "master_boq_id": mid, "plugged_rate": str(v), "basis": basis})
    fb.require_complete()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Commercial_Leveling"
    headers = ["Master_BOQ_ID", "Item Code", "Description", "Unit", "Quantity"]
    for b in bidders:
        headers += [f"{b['name']} Net Rate", f"{b['name']} Net Amount"]
    ws.append(headers)
    for c in range(1, len(headers) + 1):
        cell = ws.cell(1, c)
        cell.font = FONT_HEADER
        cell.fill = FILL_NAVY
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.freeze_panes = "F2"

    outliers: list[dict[str, Any]] = []
    plugged_keys = {(p["bidder"], p["master_boq_id"]) for p in plugged}
    rate_cells: dict[tuple[str, str], str] = {}  # (bidder, line) -> cell of the net rate in this workbook
    for r, line in enumerate(boq_lines, start=2):
        mid = str(line["master_boq_id"])
        ws.append([mid, line.get("item_code", ""), line.get("description", ""), line.get("unit", ""), float(qty[mid])])
        ws.cell(r, 5).number_format = "#,##0.00##"
        vals = [resolved[b["name"]][mid] for b in bidders]
        lowest = min(vals)
        med = statistics.median(vals)
        col = 6
        for b in bidders:
            val = resolved[b["name"]][mid]
            rc = ws.cell(r, col, float(val))
            rate_cells[(b["name"], mid)] = f"Commercial_Leveling!{get_column_letter(col)}{r}"
            ac = ws.cell(r, col + 1, f"=E{r}*{get_column_letter(col)}{r}")
            rc.number_format = ac.number_format = "#,##0.00##"
            rc.font, ac.font = FONT_INPUT, FONT_FORMULA
            dev = None if med == 0 else abs(val - med) / med * Decimal("100")
            is_outlier = outlier_pct is not None and dev is not None and dev > outlier_pct
            if is_outlier:
                outliers.append({"bidder": b["name"], "master_boq_id": mid, "rate": str(val), "peer_median": str(med),
                                 "deviation_pct": str(dev)})
            if (b["name"], mid) in plugged_keys or is_outlier:
                rc.fill = FILL_ALERT
            elif val == lowest:
                rc.fill = FILL_BEST
            else:
                rc.fill = FILL_INPUT
            col += 2
        for c in range(1, ws.max_column + 1):
            ws.cell(r, c).border = GRID_BORDER

    last = 1 + len(boq_lines)
    sub_r, ex_r, fin_r, tot_r = last + 1, last + 2, last + 3, last + 4
    ws.cell(sub_r, 3, "Base Net Subtotal (Incl. Plugged Lines)").font = FONT_FORMULA_BOLD
    ws.cell(ex_r, 3, "Commercial Loading: Excluded Scope").font = FONT_FORMULA
    ws.cell(fin_r, 3, "Commercial Loading: Payment Terms / Financing").font = FONT_FORMULA
    ws.cell(tot_r, 3, "LEVELED TOTAL (Excl. VAT, base currency)").font = FONT_FORMULA_BOLD
    ws.cell(tot_r, 3).fill = FILL_SECTION
    ranking: list[dict[str, Any]] = []
    col = 6
    for b, bf in zip(bidders, bfacts):
        a = get_column_letter(col + 1)
        ws.cell(sub_r, col + 1, f"=SUM({a}2:{a}{last})").font = FONT_FORMULA_BOLD
        for row_i, v in ((ex_r, bf["excl_loading"]), (fin_r, bf["fin_loading"])):
            c = ws.cell(row_i, col + 1, float(v))
            c.font, c.fill = FONT_INPUT, FILL_INPUT
        c_tot = ws.cell(tot_r, col + 1, f"=SUM({a}{sub_r}:{a}{fin_r})")
        c_tot.font, c_tot.fill = FONT_FORMULA_BOLD, FILL_SECTION
        for row_i in (sub_r, ex_r, fin_r, tot_r):
            ws.cell(row_i, col + 1).number_format = "#,##0.00"
        base = sum((qty[str(ln["master_boq_id"])] * resolved[b["name"]][str(ln["master_boq_id"])] for ln in boq_lines),
                   Decimal("0"))
        loads = bf["excl_loading"] + bf["fin_loading"]
        ranking.append({
            "bidder": b["name"],
            "avl_status": b.get("avl_status", "NOT_STATED"),
            "base_with_plugs": str(base),
            "commercial_loadings": str(loads),
            "leveled_total_excl_vat": str(base + loads),
        })
        col += 2
    ranking.sort(key=lambda x: Decimal(x["leveled_total_excl_vat"]))

    ws_tech = wb.create_sheet("Technical_&_AVL_Compliance")
    ws_tech.append(["Bidder Name", "Proposed Brand / Origin", "AVL Compliance", "Payment Terms", "Validity", "Key Exclusions"])
    for c in range(1, 7):
        ws_tech.cell(1, c).font = FONT_HEADER
        ws_tech.cell(1, c).fill = FILL_NAVY
    for b in bidders:
        ws_tech.append([b["name"], b.get("proposed_brand", ""), b.get("avl_status", "NOT_STATED"),
                        b.get("payment_terms", ""), b.get("validity", ""), "; ".join(b.get("exclusions") or [])])
    ws_chg = wb.create_sheet("RFQ_Changes_Flagged")
    ws_chg.append(["Bidder", "Master_BOQ_ID", "Change", "Issued", "Returned", "Issued cell", "Returned cell"])
    for c in range(1, 8):
        ws_chg.cell(1, c).font = FONT_HEADER
        ws_chg.cell(1, c).fill = FILL_NAVY
    for a in rfq_changes:
        ws_chg.append([str(a.get("bidder") or ""), str(a.get("master_boq_id") or ""), str(a.get("type") or ""),
                       str(a.get("baseline") if a.get("baseline") is not None else ""),
                       str(a.get("vendor") if a.get("vendor") is not None else a.get("detail") or ""),
                       str(a.get("baseline_cell") or ""), str(a.get("vendor_cell") or "")])
    auto_fit_columns(ws)
    auto_fit_columns(ws_tech)
    auto_fit_columns(ws_chg)
    write_provenance_sheet(wb, fb.ledger())
    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_xlsx))
    recalc = recalculate_and_verify_xlsx(out_xlsx)

    selected = cfg.get("selected_winner")
    if selected and db_path and db_path.exists():
        _persist_winner(db_path, pkg_code, selected, bidders, boq_lines, normalized, out_xlsx, rate_cells)

    return {
        "status": "ok",
        "package_code": pkg_code,
        "comparison_workbook": str(out_xlsx),
        "leveled_ranking": ranking,
        "bidder_arithmetic_errors_caught": arith,
        "arithmetic_lines_not_checked": arith_not_checked,
        "quantity_tampering_caught": qty_alerts,
        "unit_differences_flagged": unit_alerts,
        "rfq_changes_flagged": rfq_changes,
        "plugged_items_log": plugged,
        "rate_outliers_flagged": outliers if outlier_pct is not None else "NOT_EVALUATED: no confirmed threshold",
        "formula_verification": recalc,
        "fact_ledger": fb.ledger(),
    }


def _persist_winner(db_path: Path, pkg_code: str, selected: str, bidders: list[dict[str, Any]],
                    boq_lines: list[dict[str, Any]], normalized: dict[str, dict[str, Decimal | None]], out_xlsx: Path,
                    rate_cells: dict[tuple[str, str], str]) -> None:
    """Write the selected bidder's normalised rates to the graph WITH the cell each one is written in, so a later
    step (the dry-cost seed) can cite and verify the exact cell instead of citing the client bill."""
    db = TenderGraphDB(db_path)
    win = next((b for b in bidders if b["name"] == selected), None)
    if win:
        vid = f"VENDOR:{selected.replace(' ', '_')}"
        db.upsert_nodes([GraphNode(
            node_id=vid, node_type="VENDOR", title=f"Selected Bidder: {selected} ({pkg_code})",
            body=f"AVL: {win.get('avl_status', 'NOT_STATED')} | Payment: {win.get('payment_terms', '')}",
            package_code=pkg_code, confidence_mode="ENGINEER_CONFIRMED", source_file=out_xlsx.name,
            source_locator="Commercial_Leveling")])
        edges: list[GraphEdge] = []
        for line in boq_lines:
            mid = str(line["master_boq_id"])
            rval = normalized[selected].get(mid)
            if rval is None:
                continue
            edges.append(GraphEdge(source_id=mid, target_id=vid, edge_type="QUOTED_BY",
                                   reason=f"Selected leveled unit rate {rval}", confidence_mode="ENGINEER_CONFIRMED"))
            row = db.conn.execute("SELECT metadata_json FROM nodes WHERE node_id = ?", (mid,)).fetchone()
            meta = json.loads((row["metadata_json"] if row else None) or "{}")
            meta["quoted_rate_source"] = {"file": out_xlsx.name, "path": str(out_xlsx.resolve()),
                                          "locator": rate_cells.get((selected, mid), ""), "bidder": selected,
                                          "value": str(rval)}
            with db.conn:
                db.conn.execute(
                    "UPDATE nodes SET unit_rate = ?, metadata_json = ?, tracking_stage = CASE WHEN tracking_stage != "
                    "'PRICED_DRY_COST' THEN 'QUOTED' ELSE tracking_stage END WHERE node_id = ?",
                    (str(rval), json.dumps(meta, ensure_ascii=False), mid))
        db.upsert_edges(edges)
    db.close()


def main() -> None:
    parser = argparse.ArgumentParser(description="Build an apples-to-apples bid comparison workbook.")
    parser.add_argument("--input-json", required=True, help="Leveling configuration (sourced Facts) and quotes")
    parser.add_argument("--out", required=True, help="Output .xlsx path")
    parser.add_argument("--db", help="Optional path to tender_graph.db")
    parser.add_argument("--language", choices=["en", "ar"], help="Engineer's language for the NEEDS_ENGINEER envelope")
    args = parser.parse_args()
    try:
        res = level_bids(Path(args.input_json), Path(args.out), Path(args.db) if args.db else None)
    except NeedsEngineer as err:
        emit_needs_engineer(err, language=args.language)
    except ValueError as err:
        # Not a decision: the input is not a leveling configuration (no lines or no quotes).
        print(f"[FAIL] {err}", file=sys.stderr)
        sys.exit(2)
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
