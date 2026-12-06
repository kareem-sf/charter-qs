#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""PQS Multi-Contractor Tender Evaluation: arithmetic correction, dependent and fixed items, non-PS discounts,
unbalanced-rate and front-loading detection, ranking, and a live-formula evaluation workbook.

Inputs are a schema-bound evaluation contract (`--config-json`). Every rule that changes money is explicit:
- `arithmetic_correction_rule` ("unit_rate_governs" | "amount_governs") is required whenever a bidder's stated
  extensions (`submitted_amounts`) are supplied; it comes from the Instructions to Bidders.
- `extension_rounding` ("line" | "total_only") reproduces the tender's own rounding convention.
- Items may be `measured` (qty x rate), `pct_of_measured_subtotal` (e.g. Mobilization = 10% of Sub Total) or
  `fixed_amount` (owner-fixed allowance / contingency every bidder must carry unchanged).
- `unbalanced_reference` ("pte" | "median_of_bidders") selects the benchmark for unbalanced rates when no PTE exists.
"""

from __future__ import annotations

import argparse
import json
import sys
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path
from statistics import median
from typing import Any

import openpyxl
from openpyxl.utils import get_column_letter

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_excel_engine import FILL_ALERT, FILL_BEST, FILL_NAVY, FONT_FORMULA, FONT_FORMULA_BOLD, FONT_HEADER, auto_fit_columns, recalculate_and_verify_xlsx, to_decimal  # noqa: E402

ZERO = Decimal("0")
CENT = Decimal("0.01")
HUNDRED = Decimal("100")


def _fail(msg: str, code: int = 3) -> None:
    print(f"[FAIL] {msg}", file=sys.stderr)
    sys.exit(code)


def _q(x: Decimal) -> Decimal:
    return x.quantize(CENT, rounding=ROUND_HALF_UP)


def evaluate_tenders(cfg_path: Path, out_xlsx: Path) -> dict[str, Any]:
    cfg = json.loads(cfg_path.read_text(encoding="utf-8-sig"))
    pte_items: list[dict[str, Any]] = cfg.get("pte_items") or []
    provisional_sum = to_decimal(cfg.get("provisional_sum_total", "0")) or ZERO
    unbalanced_ratio_limit = to_decimal(cfg.get("unbalanced_rate_ratio_limit", "1.60")) or Decimal("1.60")
    low_ratio_limit = to_decimal(cfg.get("unbalanced_low_ratio_limit"))
    frontload_delta_limit_pct = to_decimal(cfg.get("frontload_share_delta_limit_pct", "8.0")) or Decimal("8.0")
    abnormally_low_pct = to_decimal(cfg.get("abnormally_low_pct_of_pte"))
    rounding = str(cfg.get("extension_rounding") or "line")
    if rounding not in ("line", "total_only"):
        _fail("extension_rounding must be 'line' or 'total_only'.")
    rule = cfg.get("arithmetic_correction_rule")
    contractors: list[dict[str, Any]] = cfg.get("contractors") or []

    if not pte_items or not contractors:
        _fail("pte_items and contractors are required.", 2)
    if any(c.get("submitted_amounts") for c in contractors) and rule not in ("unit_rate_governs", "amount_governs"):
        _fail("Zero-Assumption Gate: submitted_amounts were supplied, so arithmetic_correction_rule ('unit_rate_governs' or 'amount_governs') must be cited from the Instructions to Bidders.")

    def ext(q: Decimal, r: Decimal) -> Decimal:
        return _q(q * r) if rounding == "line" else q * r

    seen_ids: dict[str, int] = {}
    for it in pte_items:
        seen_ids[str(it.get("master_boq_id"))] = seen_ids.get(str(it.get("master_boq_id")), 0) + 1
    dup_ids = sorted(k for k, v in seen_ids.items() if v > 1)
    if dup_ids:
        # A repeated item code would silently merge two different bid lines (real bid tabs do repeat codes).
        _fail(f"Zero-Assumption Gate: duplicate master_boq_id {dup_ids}; give every bid line a unique id (e.g. code plus line number) before evaluating.")

    measured: list[dict[str, Any]] = []
    pct_items: list[dict[str, Any]] = []
    fixed_items: list[dict[str, Any]] = []
    for it in pte_items:
        mid = str(it["master_boq_id"])
        basis = str(it.get("pricing_basis") or "measured")
        rec = {**it, "id": mid, "is_early": bool(it.get("is_early_cashflow_stage", False)), "max_amount": to_decimal(it.get("max_amount"))}
        if basis == "measured":
            q = to_decimal(it.get("quantity"))
            if q is None:
                _fail(f"Zero-Assumption Gate: measured item {mid} has no numeric quantity.")
            pr = to_decimal(it.get("pte_unit_rate"))
            rec.update({"qty_dec": q, "pte_rate_dec": pr, "pte_amt_dec": ext(q, pr) if pr is not None else None})
            measured.append(rec)
        elif basis == "pct_of_measured_subtotal":
            p = to_decimal(it.get("pct"))
            if p is None:
                _fail(f"Zero-Assumption Gate: percentage item {mid} has no pct.")
            rec["pct_dec"] = p
            pct_items.append(rec)
        elif basis == "fixed_amount":
            fa = to_decimal(it.get("fixed_amount"))
            if fa is None:
                _fail(f"Zero-Assumption Gate: fixed item {mid} has no fixed_amount.")
            rec["fixed_dec"] = fa
            fixed_items.append(rec)
        else:
            _fail(f"Unknown pricing_basis '{basis}' for item {mid}.")

    pte_available = all(m["pte_rate_dec"] is not None for m in measured)
    pte_measured_total = sum((m["pte_amt_dec"] for m in measured if m["pte_amt_dec"] is not None), ZERO)
    pte_early_total = sum((m["pte_amt_dec"] for m in measured if m["is_early"] and m["pte_amt_dec"] is not None), ZERO)
    pte_pct_total = sum((pi["pct_dec"] * pte_measured_total / HUNDRED for pi in pct_items), ZERO)
    pte_fixed_total = sum((f["fixed_dec"] for f in fixed_items), ZERO)
    pte_grand_total = _q(pte_measured_total + pte_pct_total + pte_fixed_total + provisional_sum) if pte_available else None
    pte_early_share_pct = (pte_early_total / pte_measured_total * HUNDRED) if (pte_available and pte_measured_total > 0) else None

    reference = str(cfg.get("unbalanced_reference") or ("pte" if pte_available else ""))
    if reference not in ("pte", "median_of_bidders"):
        _fail("Zero-Assumption Gate: no PTE rates supplied, so unbalanced_reference must be 'median_of_bidders' (or supply pte_unit_rate on every measured item).")
    if reference == "pte" and not pte_available:
        _fail("unbalanced_reference 'pte' needs pte_unit_rate on every measured item.")

    # Pre-pass: parse every bidder's rates so median-of-bidders references can be built
    parsed: list[dict[str, Any]] = []
    for c in contractors:
        cname = c["name"]
        if "discount_pct" in c:
            disc_pct = to_decimal(c["discount_pct"])
            if disc_pct is None or disc_pct < ZERO or disc_pct >= HUNDRED:
                _fail(f"Invalid discount_pct for contractor '{cname}': {c['discount_pct']!r} (must be >= 0 and < 100).")
        else:
            disc_pct = ZERO
        rates = {str(k): to_decimal(v) for k, v in (c.get("submitted_rates") or {}).items()}
        amounts = {str(k): to_decimal(v) for k, v in (c.get("submitted_amounts") or {}).items()}
        parsed.append({"cfg": c, "name": cname, "disc": disc_pct, "rates": rates, "amounts": amounts})

    evaluations: list[dict[str, Any]] = []
    corrections_all: list[dict[str, Any]] = []
    for pb in parsed:
        c, cname, disc_pct = pb["cfg"], pb["name"], pb["disc"]
        apply_disc_to_ps = bool(c.get("discount_applies_to_provisional_sum", False))
        stated_readout_total = to_decimal(c.get("opening_readout_total"))
        corrected_rates: dict[str, Decimal] = {}
        line_amounts: dict[str, Decimal] = {}
        missing_items: list[str] = []
        corrections: list[dict[str, Any]] = []
        for mi in measured:
            mid = mi["id"]
            sr = pb["rates"].get(mid)
            sa = pb["amounts"].get(mid)
            if sr is None and sa is None:
                missing_items.append(mid)
                continue
            if sr is None and sa is not None:
                # Only an amount was written: the rate is derived from it, whichever rule applies.
                sr = sa / mi["qty_dec"] if mi["qty_dec"] != 0 else ZERO
                corrections.append({"contractor": cname, "item": mid, "type": "RATE_DERIVED_FROM_AMOUNT", "stated_amount": str(sa), "derived_rate": str(sr)})
            amt = ext(mi["qty_dec"], sr)
            if sa is not None and _q(sa) != _q(mi["qty_dec"] * sr):
                if rule == "amount_governs":
                    new_rate = sa / mi["qty_dec"] if mi["qty_dec"] != 0 else sr
                    corrections.append({"contractor": cname, "item": mid, "type": "EXTENSION_ERROR_AMOUNT_GOVERNS", "stated_rate": str(sr), "stated_amount": str(sa), "corrected_rate": str(new_rate), "corrected_amount": str(_q(sa)), "delta": "0.00"})
                    sr, amt = new_rate, (_q(sa) if rounding == "line" else sa)
                else:
                    corrections.append({"contractor": cname, "item": mid, "type": "EXTENSION_ERROR_RATE_GOVERNS", "stated_rate": str(sr), "stated_amount": str(sa), "corrected_amount": str(_q(amt)), "delta": str(_q(amt) - _q(sa))})
            corrected_rates[mid] = sr
            line_amounts[mid] = amt
        raw_measured = sum(line_amounts.values(), ZERO)
        measured_sub = _q(raw_measured) if rounding == "line" else raw_measured
        pct_amounts: dict[str, Decimal] = {}
        for pi in pct_items:
            val = pi["pct_dec"] * measured_sub / HUNDRED
            val = _q(val) if rounding == "line" else val
            pct_amounts[pi["id"]] = val
            stated = pb["amounts"].get(pi["id"], pb["rates"].get(pi["id"]))
            if stated is not None and _q(stated) != _q(val):
                corrections.append({"contractor": cname, "item": pi["id"], "type": "PERCENTAGE_ITEM_RECOMPUTED", "stated_amount": str(stated), "corrected_amount": str(_q(val)), "delta": str(_q(val) - _q(stated))})
        fixed_amounts: dict[str, Decimal] = {}
        for fi in fixed_items:
            fixed_amounts[fi["id"]] = fi["fixed_dec"]
            stated = pb["amounts"].get(fi["id"], pb["rates"].get(fi["id"]))
            if stated is not None and _q(stated) != _q(fi["fixed_dec"]):
                corrections.append({"contractor": cname, "item": fi["id"], "type": "FIXED_ALLOWANCE_RESTORED", "stated_amount": str(stated), "corrected_amount": str(fi["fixed_dec"]), "delta": str(fi["fixed_dec"] - stated)})

        disc_factor = Decimal("1") - (disc_pct / HUNDRED)
        discountable = measured_sub + sum(pct_amounts.values(), ZERO)
        allowances = sum(fixed_amounts.values(), ZERO) + provisional_sum
        net_disc = discountable * disc_factor
        net_allow = allowances * disc_factor if apply_disc_to_ps else allowances
        if rounding == "line":
            net_disc = _q(net_disc)
            net_allow = _q(net_allow)
        corrected_net_total = _q(net_disc + net_allow)
        arith_correction = (corrected_net_total - stated_readout_total) if stated_readout_total is not None else ZERO

        # Unbalanced rates vs reference
        unbalanced_items: list[dict[str, Any]] = []
        low_items: list[dict[str, Any]] = []
        for mi in measured:
            mid = mi["id"]
            sr = corrected_rates.get(mid)
            if sr is None:
                continue
            if reference == "pte":
                ref = mi["pte_rate_dec"]
            else:
                others = [float(o["rates"][mid]) for o in parsed if o["name"] != cname and o["rates"].get(mid) is not None]
                ref = Decimal(str(median(others))) if others else None
            if ref is None or ref <= 0:
                continue
            ratio = sr / ref
            entry = {"master_boq_id": mid, "submitted_rate": str(sr), "reference_rate": str(ref), "pte_rate": str(mi["pte_rate_dec"]) if mi["pte_rate_dec"] is not None else None, "ratio_to_pte": str(_q(ratio)), "ratio_to_reference": str(_q(ratio))}
            if ratio > unbalanced_ratio_limit:
                unbalanced_items.append(entry)
            elif low_ratio_limit is not None and ratio < low_ratio_limit:
                low_items.append(entry)

        early_sum = sum((line_amounts[mi["id"]] for mi in measured if mi["is_early"] and mi["id"] in line_amounts), ZERO)
        early_share_pct = (early_sum / raw_measured * HUNDRED) if raw_measured > 0 else ZERO
        evaluations.append({
            "contractor": cname,
            "raw_measured_sum": str(_q(raw_measured)),
            "percentage_items_total": str(_q(sum(pct_amounts.values(), ZERO))),
            "fixed_allowances_total": str(_q(sum(fixed_amounts.values(), ZERO))),
            "discount_pct": str(disc_pct),
            "corrected_net_total": str(corrected_net_total),
            "opening_readout_total": str(stated_readout_total) if stated_readout_total is not None else None,
            "arithmetic_correction_delta": str(_q(arith_correction)),
            "item_corrections_count": len(corrections),
            "early_works_share_pct": str(_q(early_share_pct)),
            "unbalanced_items_count": len(unbalanced_items),
            "unbalanced_items": unbalanced_items,
            "abnormally_low_items": low_items,
            "exceeds_stated_maximum": [
                {"master_boq_id": mi["id"], "amount": str(_q(line_amounts[mi["id"]])), "max_amount": str(mi["max_amount"])}
                for mi in measured if mi["max_amount"] is not None and mi["id"] in line_amounts and line_amounts[mi["id"]] > mi["max_amount"]
            ],
            "missing_unpriced_items": missing_items,
            "priced_completeness": "COMPLETE" if not missing_items else "INCOMPLETE_UNPRICED_ITEMS",
            "_early": early_share_pct,
            "_line": line_amounts,
            "_pct": pct_amounts,
            "_fixed": fixed_amounts,
            "_rates": corrected_rates,
        })
        corrections_all.extend(corrections)

    # Front-loading reference share: PTE share, else the median early share of the other complete bidders
    for e in evaluations:
        if pte_early_share_pct is not None and reference == "pte":
            ref_share = pte_early_share_pct
        else:
            others = [float(o["_early"]) for o in evaluations if o["contractor"] != e["contractor"] and o["priced_completeness"] == "COMPLETE"]
            ref_share = Decimal(str(median(others))) if others else e["_early"]
        excess = e["_early"] - ref_share
        e["frontload_reference_share_pct"] = str(_q(ref_share))
        e["frontload_excess_pct"] = str(_q(excess))
        e["front_loading_flagged"] = excess > frontload_delta_limit_pct
        tot = Decimal(e["corrected_net_total"])
        e["variance_vs_pte_pct"] = str(_q((tot - pte_grand_total) / pte_grand_total * HUNDRED)) if pte_grand_total else None
        e["abnormally_low_tender"] = bool(abnormally_low_pct is not None and pte_grand_total and tot < pte_grand_total * abnormally_low_pct / HUNDRED)

    evaluations.sort(key=lambda x: (x["priced_completeness"] != "COMPLETE", Decimal(x["corrected_net_total"])))
    complete = [e for e in evaluations if e["priced_completeness"] == "COMPLETE"]
    lowest_total = Decimal(complete[0]["corrected_net_total"]) if complete else None
    ties = [e["contractor"] for e in complete if lowest_total is not None and Decimal(e["corrected_net_total"]) == lowest_total]
    rank = 0
    for e in evaluations:
        if e["priced_completeness"] == "COMPLETE":
            rank += 1
            e["rank"] = rank
            e["pct_over_lowest"] = str(_q((Decimal(e["corrected_net_total"]) - lowest_total) / lowest_total * HUNDRED)) if lowest_total else None
        else:
            e["rank"] = "UNRANKED"
            e["pct_over_lowest"] = None

    # ---------------- Workbook ----------------
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PQS_Tender_Evaluation"
    wi = wb.create_sheet("Priced_Items")
    hdr_i = ["Item", "Basis", "Qty / %", "PTE Rate", "PTE Amount"]
    for e in evaluations:
        hdr_i += [f"{e['contractor']} Rate", f"{e['contractor']} Amount"]
    wi.append(hdr_i)
    for cc in range(1, len(hdr_i) + 1):
        wi.cell(1, cc).font = FONT_HEADER
        wi.cell(1, cc).fill = FILL_NAVY

    def ext_formula(expr: str) -> str:
        return f"=ROUND({expr},2)" if rounding == "line" else f"={expr}"

    r0 = 2
    for k, mi in enumerate(measured):
        rr = r0 + k
        row: list[Any] = [mi["id"], "measured", float(mi["qty_dec"]), float(mi["pte_rate_dec"]) if mi["pte_rate_dec"] is not None else None,
                          ext_formula(f"C{rr}*D{rr}") if mi["pte_rate_dec"] is not None else None]
        for j, e in enumerate(evaluations):
            rc = get_column_letter(6 + 2 * j)
            r_ = e["_rates"].get(mi["id"])
            row += [float(r_) if r_ is not None else None, ext_formula(f"C{rr}*{rc}{rr}") if r_ is not None else None]
        wi.append(row)
    m_last = r0 + len(measured) - 1
    sub_r = m_last + 1
    row = ["MEASURED SUBTOTAL", "", "", "", f"=ROUND(SUM(E{r0}:E{max(m_last, r0)}),2)" if rounding == "line" else f"=SUM(E{r0}:E{max(m_last, r0)})"]
    for j in range(len(evaluations)):
        ac = get_column_letter(7 + 2 * j)
        row += ["", f"=ROUND(SUM({ac}{r0}:{ac}{max(m_last, r0)}),2)" if rounding == "line" else f"=SUM({ac}{r0}:{ac}{max(m_last, r0)})"]
    wi.append(row)
    for cc in range(5, len(hdr_i) + 1):
        wi.cell(sub_r, cc).font = FONT_FORMULA_BOLD
    rr = sub_r
    pct_rows = []
    for pi in pct_items:
        rr += 1
        pct_rows.append(rr)
        row = [pi["id"], "pct_of_measured_subtotal", float(pi["pct_dec"]), "", ext_formula(f"E{sub_r}*C{rr}/100")]
        for j in range(len(evaluations)):
            ac = get_column_letter(7 + 2 * j)
            row += ["", ext_formula(f"{ac}{sub_r}*C{rr}/100")]
        wi.append(row)
    fixed_rows = []
    for fi in fixed_items:
        rr += 1
        fixed_rows.append(rr)
        row = [fi["id"], "fixed_amount", "", "", float(fi["fixed_dec"])]
        for _ in evaluations:
            row += ["", float(fi["fixed_dec"])]
        wi.append(row)
    for row_c in wi.iter_rows(min_row=2, max_row=rr):
        for cell in row_c[3:]:
            cell.number_format = "#,##0.00"
    auto_fit_columns(wi)

    headers = [
        "Rank", "Contractor", "Corrected Measured Works", "Percentage Items", "Fixed Allowances", "Discount %",
        "Provisional Sums", "Corrected Net Tender Total", "Read-Out Total", "Arithmetic Correction", "Variance vs PTE %",
        "Early-Stage Share %", "Front-Loading Flag", "Unbalanced Rates Count", "Priced Completeness",
    ]
    ws.append(headers)
    for cc in range(1, len(headers) + 1):
        ws.cell(1, cc).font = FONT_HEADER
        ws.cell(1, cc).fill = FILL_NAVY
    expected_cells: dict[str, Decimal] = {}
    for idx, ev in enumerate(evaluations):
        r = idx + 2
        ac = get_column_letter(7 + 2 * idx)
        pct_ref = "+".join(f"Priced_Items!{ac}{x}" for x in pct_rows) or "0"
        fix_ref = "+".join(f"Priced_Items!{ac}{x}" for x in fixed_rows) or "0"
        disc_net = f"C{r}+D{r}"
        if rounding == "line":
            total_f = f"=ROUND(ROUND(({disc_net})*(1-F{r}/100),2)+ROUND((E{r}+G{r})*{'(1-F' + str(r) + '/100)' if parsed[[p['name'] for p in parsed].index(ev['contractor'])]['cfg'].get('discount_applies_to_provisional_sum') else '1'},2),2)"
        else:
            total_f = f"=ROUND(({disc_net})*(1-F{r}/100)+(E{r}+G{r})*{'(1-F' + str(r) + '/100)' if parsed[[p['name'] for p in parsed].index(ev['contractor'])]['cfg'].get('discount_applies_to_provisional_sum') else '1'},2)"
        ws.append([
            ev["rank"], ev["contractor"], f"=Priced_Items!{ac}{sub_r}", f"={pct_ref}", f"={fix_ref}", float(Decimal(ev["discount_pct"])),
            float(provisional_sum), total_f,
            float(Decimal(ev["opening_readout_total"])) if ev["opening_readout_total"] else None,
            f"=IF(ISBLANK(I{r}),0,H{r}-I{r})",
            (float(Decimal(ev["variance_vs_pte_pct"])) / 100.0) if ev["variance_vs_pte_pct"] is not None else None,
            float(Decimal(ev["early_works_share_pct"])) / 100.0,
            "FRONT_LOADED_RISK" if ev["front_loading_flagged"] else "BALANCED",
            ev["unbalanced_items_count"],
            ev["priced_completeness"],
        ])
        for cc in (3, 4, 5, 7, 8, 9, 10):
            ws.cell(r, cc).number_format = "#,##0.00"
        for cc in (11, 12):
            ws.cell(r, cc).number_format = "0.0%"
        ws.cell(r, 8).font = FONT_FORMULA_BOLD
        ws.cell(r, 3).font = FONT_FORMULA
        ws.cell(r, 13).fill = FILL_ALERT if ev["front_loading_flagged"] else FILL_BEST
        ws.cell(r, 15).fill = FILL_BEST if ev["priced_completeness"] == "COMPLETE" else FILL_ALERT
        expected_cells[f"H{r}"] = Decimal(ev["corrected_net_total"])
    auto_fit_columns(ws)

    wc = wb.create_sheet("Item_Correction_Log")
    wc.append(["Contractor", "Item", "Correction Type", "Stated", "Corrected", "Delta"])
    for cc in range(1, 7):
        wc.cell(1, cc).font = FONT_HEADER
        wc.cell(1, cc).fill = FILL_NAVY
    for co in corrections_all:
        wc.append([co["contractor"], co["item"], co["type"], co.get("stated_amount"), co.get("corrected_amount", co.get("derived_rate")), co.get("delta")])
    auto_fit_columns(wc)

    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_xlsx))
    recalc = recalculate_and_verify_xlsx(out_xlsx)
    recon = _reconcile(out_xlsx, expected_cells)

    for e in evaluations:
        for k in ("_early", "_line", "_pct", "_fixed", "_rates"):
            e.pop(k, None)

    return {
        "status": "ok",
        "evaluation_workbook": str(out_xlsx),
        "extension_rounding": rounding,
        "arithmetic_correction_rule": rule,
        "unbalanced_reference": reference,
        "pte_grand_total": str(pte_grand_total) if pte_grand_total is not None else None,
        "pte_early_works_share_pct": str(_q(pte_early_share_pct)) if pte_early_share_pct is not None else None,
        "lowest_corrected_bidder": complete[0]["contractor"] if complete else None,
        "tie_for_lowest": ties if len(ties) > 1 else [],
        "incomplete_bidders_not_rankable": [e["contractor"] for e in evaluations if e["priced_completeness"] != "COMPLETE"],
        "rankings": evaluations,
        "item_corrections": corrections_all,
        "formula_verification": recalc,
        "formula_reconciliation": recon,
    }


def _reconcile(xlsx: Path, expected: dict[str, Decimal]) -> dict[str, Any]:
    """Recalculate in LibreOffice and prove each bidder's live total formula equals the Decimal engine."""
    import shutil
    import subprocess
    import tempfile

    from qs_excel_engine import find_soffice

    soffice = find_soffice()
    if not soffice:
        return {"status": "not_verified", "engine": "unavailable", "checked": 0, "mismatches": []}
    with tempfile.TemporaryDirectory() as td:
        tdp = Path(td)
        src = tdp / xlsx.name
        shutil.copy2(xlsx, src)
        (tdp / "out").mkdir()
        p = subprocess.run([soffice, f"-env:UserInstallation={(tdp / 'prof').resolve().as_uri()}", "--headless", "--convert-to", "xlsx", "--outdir", str(tdp / "out"), str(src)],
                           capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=180)
        outp = tdp / "out" / xlsx.name
        if p.returncode != 0 or not outp.exists():
            return {"status": "not_verified", "engine": "libreoffice_failed", "checked": 0, "mismatches": []}
        wsv = openpyxl.load_workbook(str(outp), data_only=True)["PQS_Tender_Evaluation"]
        mism = []
        for ref, exp in expected.items():
            got = to_decimal(wsv[ref].value)
            if got is None or _q(got) != exp:
                mism.append({"cell": ref, "excel": str(wsv[ref].value), "decimal_engine": str(exp)})
        return {"status": "ok" if not mism else "mismatch", "engine": "libreoffice_headless", "checked": len(expected), "mismatches": mism}


def main() -> None:
    parser = argparse.ArgumentParser(description="Evaluate multi-contractor tenders against PTE & detect front-loading.")
    parser.add_argument("--config-json", required=True)
    parser.add_argument("--out", required=True)
    args = parser.parse_args()
    print(json.dumps(evaluate_tenders(Path(args.config_json), Path(args.out)), ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
