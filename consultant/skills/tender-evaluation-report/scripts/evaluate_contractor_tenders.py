#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""PQS Multi-Contractor Tender Evaluation, Non-PS Discount Math & Front-Loading Unbalanced Bid Detector."""

from __future__ import annotations

import argparse
import json
import sys
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any

import openpyxl

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_excel_engine import FILL_ALERT, FILL_BEST, FILL_NAVY, FONT_FORMULA, FONT_FORMULA_BOLD, FONT_HEADER, auto_fit_columns, recalculate_and_verify_xlsx, to_decimal  # noqa: E402


def evaluate_tenders(cfg_path: Path, out_xlsx: Path) -> dict[str, Any]:
    cfg = json.loads(cfg_path.read_text(encoding="utf-8-sig"))
    pte_items: list[dict[str, Any]] = cfg.get("pte_items") or []
    provisional_sum = to_decimal(cfg.get("provisional_sum_total", "0")) or Decimal("0.00")
    unbalanced_ratio_limit = to_decimal(cfg.get("unbalanced_rate_ratio_limit", "1.60")) or Decimal("1.60")
    frontload_delta_limit_pct = to_decimal(cfg.get("frontload_share_delta_limit_pct", "8.0")) or Decimal("8.0")
    contractors: list[dict[str, Any]] = cfg.get("contractors") or []

    if not pte_items or not contractors:
        print("[FAIL] pte_items and contractors are required.", file=sys.stderr)
        sys.exit(2)

    pte_measured_total = Decimal("0.00")
    pte_early_total = Decimal("0.00")
    pte_by_id: dict[str, dict[str, Any]] = {}
    for it in pte_items:
        mid = str(it["master_boq_id"])
        q = to_decimal(it["quantity"]) or Decimal("0")
        pr = to_decimal(it["pte_unit_rate"]) or Decimal("0")
        amt = (q * pr).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        is_early = bool(it.get("is_early_cashflow_stage", False))
        pte_measured_total += amt
        if is_early:
            pte_early_total += amt
        pte_by_id[mid] = {**it, "qty_dec": q, "pte_rate_dec": pr, "pte_amt_dec": amt, "is_early": is_early}

    pte_grand_total = pte_measured_total + provisional_sum
    pte_early_share_pct = (pte_early_total / pte_measured_total * Decimal("100")) if pte_measured_total > Decimal("0") else Decimal("0")

    evaluations: list[dict[str, Any]] = []
    for c in contractors:
        cname = c["name"]
        if "discount_pct" in c:
            disc_pct = to_decimal(c["discount_pct"])
            if disc_pct is None or disc_pct < Decimal("0") or disc_pct >= Decimal("100"):
                print(
                    f"[FAIL] Invalid discount_pct for contractor '{cname}': {c['discount_pct']!r} "
                    f"(must be >= 0 and < 100).",
                    file=sys.stderr,
                )
                sys.exit(3)
        else:
            disc_pct = Decimal("0")
        apply_disc_to_ps = bool(c.get("discount_applies_to_provisional_sum", False))
        rates_map = {str(k): to_decimal(v) for k, v in (c.get("submitted_rates") or {}).items()}
        stated_readout_total = to_decimal(c.get("opening_readout_total"))

        raw_measured_sum = Decimal("0.00")
        early_sum = Decimal("0.00")
        unbalanced_items: list[dict[str, Any]] = []
        missing_items: list[str] = []

        for mid, pinfo in pte_by_id.items():
            sr = rates_map.get(mid)
            if sr is None:
                missing_items.append(mid)
                continue
            ext = (pinfo["qty_dec"] * sr).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            raw_measured_sum += ext
            if pinfo["is_early"]:
                early_sum += ext
            if pinfo["pte_rate_dec"] > Decimal("0"):
                ratio = sr / pinfo["pte_rate_dec"]
                if ratio > unbalanced_ratio_limit:
                    unbalanced_items.append({
                        "master_boq_id": mid,
                        "submitted_rate": str(sr),
                        "pte_rate": str(pinfo["pte_rate_dec"]),
                        "ratio_to_pte": str(ratio.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)),
                    })

        disc_factor = Decimal("1") - (disc_pct / Decimal("100"))
        net_measured = (raw_measured_sum * disc_factor).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        net_ps = (provisional_sum * disc_factor).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP) if apply_disc_to_ps else provisional_sum
        corrected_net_total = net_measured + net_ps

        arith_correction = (corrected_net_total - stated_readout_total) if stated_readout_total is not None else Decimal("0.00")
        early_share_pct = (early_sum / raw_measured_sum * Decimal("100")) if raw_measured_sum > Decimal("0") else Decimal("0")
        frontload_excess_pct = early_share_pct - pte_early_share_pct
        is_frontloaded = frontload_excess_pct > frontload_delta_limit_pct

        variance_vs_pte_pct = ((corrected_net_total - pte_grand_total) / pte_grand_total * Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP) if pte_grand_total > Decimal("0") else Decimal("0")
        # An unpriced item silently lowers the total; such a bid is not comparable and must never rank as lowest.
        is_complete = not missing_items

        evaluations.append({
            "contractor": cname,
            "raw_measured_sum": str(raw_measured_sum),
            "discount_pct": str(disc_pct),
            "corrected_net_total": str(corrected_net_total),
            "arithmetic_correction_delta": str(arith_correction),
            "variance_vs_pte_pct": str(variance_vs_pte_pct),
            "early_works_share_pct": str(early_share_pct.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)),
            "frontload_excess_pct": str(frontload_excess_pct.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)),
            "front_loading_flagged": is_frontloaded,
            "unbalanced_items_count": len(unbalanced_items),
            "unbalanced_items": unbalanced_items,
            "missing_unpriced_items": missing_items,
            "priced_completeness": "COMPLETE" if is_complete else "INCOMPLETE_UNPRICED_ITEMS",
            "_sort_key": (not is_complete, corrected_net_total),
        })

    evaluations.sort(key=lambda x: x["_sort_key"])
    for e in evaluations:
        del e["_sort_key"]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PQS_Tender_Evaluation"
    headers = [
        "Rank", "Contractor", "Corrected Measured Works", "Discount %",
        "Provisional Sums", "Corrected Net Tender Total", "Variance vs PTE %",
        "Early-Stage Share %", "Front-Loading Flag", "Unbalanced Rates Count", "Priced Completeness",
    ]
    ws.append(headers)
    for cc in range(1, len(headers) + 1):
        ws.cell(1, cc).font = FONT_HEADER
        ws.cell(1, cc).fill = FILL_NAVY

    complete_rank = 0
    for rr, ev in enumerate(evaluations, start=2):
        if ev["priced_completeness"] == "COMPLETE":
            complete_rank += 1
            rank_val: int | str = complete_rank
        else:
            rank_val = "UNRANKED"
        ws.append([
            rank_val, ev["contractor"], float(Decimal(ev["raw_measured_sum"])), float(Decimal(ev["discount_pct"])),
            float(provisional_sum), float(Decimal(ev["corrected_net_total"])),
            float(Decimal(ev["variance_vs_pte_pct"])) / 100.0,
            float(Decimal(ev["early_works_share_pct"])) / 100.0,
            "FRONT_LOADED_RISK" if ev["front_loading_flagged"] else "BALANCED",
            ev["unbalanced_items_count"],
            ev["priced_completeness"],
        ])
        for cc in (3, 5, 6):
            ws.cell(rr, cc).number_format = "#,##0.00"
        for cc in (7, 8):
            ws.cell(rr, cc).number_format = "0.0%"
        ws.cell(rr, 9).fill = FILL_ALERT if ev["front_loading_flagged"] else FILL_BEST
        ws.cell(rr, 11).fill = FILL_BEST if ev["priced_completeness"] == "COMPLETE" else FILL_ALERT

    auto_fit_columns(ws)
    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_xlsx))
    recalc = recalculate_and_verify_xlsx(out_xlsx)

    return {
        "status": "ok",
        "evaluation_workbook": str(out_xlsx),
        "pte_grand_total": str(pte_grand_total),
        "pte_early_works_share_pct": str(pte_early_share_pct.quantize(Decimal("0.01"))),
        "lowest_corrected_bidder": next(
            (e["contractor"] for e in evaluations if e["priced_completeness"] == "COMPLETE"), None
        ),
        "incomplete_bidders_not_rankable": [
            e["contractor"] for e in evaluations if e["priced_completeness"] != "COMPLETE"
        ],
        "rankings": evaluations,
        "formula_verification": recalc,
    }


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
