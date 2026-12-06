#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""PQS Multi-Contractor Tender Evaluation: arithmetic correction, dependent and fixed items, non-PS discounts,
unbalanced-rate and front-loading detection, ranking, and a live-formula evaluation workbook.

Strict EITL: every rule that changes money or a decision is a Fact read through qs_eitl.FactBook, cited from the
Instructions to Bidders / tender documents or confirmed by the Engineer:
- money rounding (`rounding.minor_unit_decimals`, `rounding.mode`) and `extension_rounding` ("line" | "total_only");
- `arithmetic_correction_rule` ("unit_rate_governs" | "amount_governs") whenever stated extensions are supplied;
- `provisional_sum_total` (0 is a Fact too) and `unbalanced_reference` ("pte" | "median_of_bidders");
- every detection threshold (`unbalanced_rate_ratio_limit`, `unbalanced_low_ratio_limit`, `frontload_share_delta_limit_pct`,
  `abnormally_low_pct_of_pte`) is a sourced value or a sourced "not_applied" decision - there is no conventional default;
- `early_stage_item_ids` (which lines are early-stage cash-flow items) is a sourced list when front-loading is tested.
Every PTE line and every bidder record carries its own citation. A missing Fact exits 3 with NEEDS_ENGINEER.
"""

from __future__ import annotations

import argparse
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import get_column_letter

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_contract_ledger import (  # noqa: E402
    NOT_APPLIED, FactBook, Money, add_provenance_sheet, ask, check_source, gap, load_config, money_from_facts, recalc_cell_values,
    rule_or_not_applied, run_engine,
)
from qs_excel_engine import FILL_ALERT, FILL_BEST, FILL_NAVY, FONT_FORMULA, FONT_FORMULA_BOLD, FONT_HEADER, auto_fit_columns, recalculate_and_verify_xlsx, to_decimal  # noqa: E402

ZERO = Decimal("0")
HUNDRED = Decimal("100")
BASES = ("fixed_amount", "measured", "pct_of_measured_subtotal")


def _median(vals: list[Decimal]) -> Decimal | None:
    """Exact Decimal median (mean of the two middle values for an even count)."""
    if not vals:
        return None
    s = sorted(vals)
    n = len(s)
    return s[n // 2] if n % 2 else (s[n // 2 - 1] + s[n // 2]) / 2


def _ids_fact(fb: FactBook, path: str, en: str, ar: str) -> set[str] | None:
    raw = fb.cfg.get(path)
    if not isinstance(raw, dict) or not isinstance(raw.get("value"), list):
        fb.missing.append(gap(path, "is not given as a sourced list of item ids", en, ar).missing[0])
        return None
    if not check_source(fb, path, raw.get("source"), en, ar):
        return None
    fb.used.append({"field": path, "value": str(raw["value"]), "source": raw["source"]})
    return {str(x) for x in raw["value"]}


def read_facts(cfg: dict[str, Any]) -> tuple[FactBook, dict[str, Any]]:
    fb = FactBook(cfg)
    f: dict[str, Any] = {"money": money_from_facts(fb)}
    f["rounding"] = fb.get("extension_rounding", ask(
        "extension_rounding", "Does the tender round each line extension to the currency minor unit (line), or only the totals (total_only)?",
        "هل تقرب المناقصة كل حاصل ضرب بند على حدة (line) أم الإجماليات فقط (total_only)؟", "rounding convention of the bid tab"),
        kind="enum", choices=["line", "total_only"])
    f["ps"] = fb.get("provisional_sum_total", ask(
        "provisional_sum_total", "What total of Provisional Sums / owner allowances outside the measured items does every bidder carry (0 if none)?",
        "ما إجمالي المبالغ الاحتياطية / مخصصات المالك خارج البنود المقاسة التي يحملها كل عطاء (0 إن لم توجد)؟", "added to every corrected total"), minimum=ZERO)
    contractors = cfg.get("contractors") or []
    if any(c.get("submitted_amounts") for c in contractors):
        f["rule"] = fb.get("arithmetic_correction_rule", ask(
            "arithmetic_correction_rule", "When a bidder's rate x quantity differs from its stated amount, what do the Instructions to Bidders say governs: the unit rate or the amount?",
            "عند اختلاف حاصل ضرب السعر في الكمية عن المبلغ المكتوب، ماذا تنص تعليمات المناقصين: السعر هو المعتمد أم المبلغ؟", "arithmetic correction"),
            kind="enum", choices=["amount_governs", "unit_rate_governs"])
    else:
        f["rule"] = None
    f["reference"] = fb.get("unbalanced_reference", ask(
        "unbalanced_reference", "Against what are unbalanced rates judged: the Pre-Tender Estimate rates, or the median of the other bidders' rates?",
        "بماذا تقارن الأسعار غير المتوازنة: بأسعار التقدير الاسترشادي، أم بوسيط أسعار المتقدمين الآخرين؟", "unbalanced-rate benchmark"),
        kind="enum", choices=["median_of_bidders", "pte"])
    f["hi"] = rule_or_not_applied(fb, "unbalanced_rate_ratio_limit", ask(
        "unbalanced_rate_ratio_limit", "Above what ratio to the reference rate is a bid rate treated as unbalanced (high) for this evaluation, or is the check not applied?",
        "فوق أي نسبة من السعر المرجعي يعتبر سعر العطاء غير متوازن (مرتفع) في هذا التقييم، أم لا يطبق الفحص؟", "decides unbalanced flags"), minimum=ZERO)
    f["lo"] = rule_or_not_applied(fb, "unbalanced_low_ratio_limit", ask(
        "unbalanced_low_ratio_limit", "Below what ratio to the reference rate is a bid rate treated as abnormally low, or is the check not applied?",
        "تحت أي نسبة من السعر المرجعي يعتبر سعر العطاء منخفضا بشكل غير طبيعي، أم لا يطبق الفحص؟", "decides low-rate flags"), minimum=ZERO)
    f["fl"] = rule_or_not_applied(fb, "frontload_share_delta_limit_pct", ask(
        "frontload_share_delta_limit_pct", "By how many percentage points may a bidder's early-stage share exceed the reference share before it is flagged as front-loaded, or is the check not applied?",
        "بكم نقطة مئوية يمكن أن تزيد حصة الأعمال المبكرة في العطاء عن الحصة المرجعية قبل اعتباره تحميلا أماميا، أم لا يطبق الفحص؟", "decides front-loading flags"),
        minimum=ZERO)
    if f["fl"] not in (None, NOT_APPLIED):
        f["early"] = _ids_fact(fb, "early_stage_item_ids", "Which bill items are early-stage cash-flow items (for example mobilisation, earthworks, substructure)?",
                               "ما بنود المقايسة التي تعد أعمالا مبكرة في التدفق النقدي (مثل التجهيز والحفر والأساسات)؟")
    else:
        f["early"] = set()
    f["al"] = rule_or_not_applied(fb, "abnormally_low_pct_of_pte", ask(
        "abnormally_low_pct_of_pte", "Below what percentage of the Pre-Tender Estimate is a whole tender abnormally low, or is the check not applied?",
        "تحت أي نسبة من التقدير الاسترشادي يعتبر العطاء كله منخفضا بشكل غير طبيعي، أم لا يطبق الفحص؟", "decides the abnormally-low flag"), kind="percent")
    for i, it in enumerate(cfg.get("pte_items") or []):
        iid = it.get("master_boq_id", i)
        check_source(fb, f"pte_items[{iid}].source", it.get("source"), f"Where is bill item {iid} written (file and page / row)?", f"أين ورد البند {iid} (الملف والصفحة / السطر)؟")
        if it.get("pricing_basis") not in BASES:
            fb.missing.append(gap(f"pte_items[{iid}].pricing_basis", f"must be one of {list(BASES)} ({it.get('pricing_basis')!r})",
                                  f"Is bill item {iid} measured (qty x rate), a percentage of the measured subtotal, or a fixed amount every bidder must carry?",
                                  f"هل البند {iid} مقاس (كمية في سعر)، أم نسبة من إجمالي البنود المقاسة، أم مبلغ ثابت يحمله كل متقدم؟").missing[0])
    for i, c in enumerate(contractors):
        name = c.get("name", i)
        check_source(fb, f"contractors[{name}].source", c.get("source"), f"Where is the priced bid of {name} (file and page)?", f"أين العطاء المسعر للمتقدم {name} (الملف والصفحة)؟")
        if "discount_pct" not in c:
            fb.missing.append(gap(f"contractors[{name}].discount_pct", "is not stated (0 only when the form of bid offers none)",
                                  f"Does the form of bid of {name} offer a discount? Give the percentage, or 0.", f"هل يتضمن نموذج عطاء {name} خصما؟ اذكر النسبة أو 0.").missing[0])
        elif to_decimal(c.get("discount_pct")) not in (None, ZERO) and not isinstance(c.get("discount_applies_to_provisional_sum"), bool):
            fb.missing.append(gap(f"contractors[{name}].discount_applies_to_provisional_sum", "is not stated",
                                  f"Does the discount of {name} apply to Provisional Sums and fixed allowances too?", f"هل يسري خصم {name} على المبالغ الاحتياطية والمخصصات الثابتة أيضا؟").missing[0])
    return fb, f


def evaluate_tenders(cfg: dict[str, Any], out_xlsx: Path) -> dict[str, Any]:
    pte_items: list[dict[str, Any]] = cfg.get("pte_items") or []
    contractors: list[dict[str, Any]] = cfg.get("contractors") or []
    if not pte_items or not contractors:
        raise gap("pte_items", "or contractors is empty", "Which bill items and which bidders' priced bills are to be evaluated?", "ما بنود المقايسة وما العطاءات المسعرة المطلوب تقييمها؟")
    fb, f = read_facts(cfg)
    fb.require_complete()
    m: Money = f["money"]
    rounding, rule, reference = f["rounding"], f["rule"], f["reference"]
    provisional_sum = m.q(f["ps"])
    hi_limit = None if f["hi"] == NOT_APPLIED else f["hi"]
    lo_limit = None if f["lo"] == NOT_APPLIED else f["lo"]
    fl_limit = None if f["fl"] == NOT_APPLIED else f["fl"]
    al_pct = None if f["al"] == NOT_APPLIED else f["al"]
    early_ids: set[str] = f["early"]

    def ext(q: Decimal, r: Decimal) -> Decimal:
        return m.q(q * r) if rounding == "line" else q * r

    seen_ids: dict[str, int] = {}
    for it in pte_items:
        seen_ids[str(it.get("master_boq_id"))] = seen_ids.get(str(it.get("master_boq_id")), 0) + 1
    dup_ids = sorted(k for k, v in seen_ids.items() if v > 1)
    if dup_ids:
        # A repeated item code would silently merge two different bid lines (real bid tabs do repeat codes).
        raise gap("pte_items.master_boq_id", f"is duplicated {dup_ids}", f"Bill item codes {dup_ids} repeat. Give every bid line a unique id (for example code plus line number).",
                  f"أكواد البنود {dup_ids} مكررة. أعط كل سطر رقما فريدا (مثلا الكود مع رقم السطر).")
    unknown_early = sorted(early_ids - set(seen_ids))
    if unknown_early:
        raise gap("early_stage_item_ids", f"names items not in the bill {unknown_early}", f"Early-stage ids {unknown_early} are not bill items. Which items are early-stage?",
                  f"البنود المبكرة {unknown_early} ليست في المقايسة. ما البنود المبكرة؟")

    measured: list[dict[str, Any]] = []
    pct_items: list[dict[str, Any]] = []
    fixed_items: list[dict[str, Any]] = []
    for it in pte_items:
        mid = str(it["master_boq_id"])
        basis = it["pricing_basis"]
        rec = {**it, "id": mid, "is_early": mid in early_ids, "max_amount": to_decimal(it.get("max_amount"))}
        if basis == "measured":
            q = to_decimal(it.get("quantity"))
            if q is None:
                raise gap(f"pte_items[{mid}].quantity", "is not numeric", f"What quantity does the bill give for measured item {mid}?", f"ما الكمية الواردة في المقايسة للبند المقاس {mid}؟")
            pr = to_decimal(it.get("pte_unit_rate"))
            rec.update({"qty_dec": q, "pte_rate_dec": pr, "pte_amt_dec": ext(q, pr) if pr is not None else None})
            measured.append(rec)
        elif basis == "pct_of_measured_subtotal":
            p = to_decimal(it.get("pct"))
            if p is None:
                raise gap(f"pte_items[{mid}].pct", "is not numeric", f"What percentage of the measured subtotal is item {mid}?", f"ما نسبة البند {mid} من إجمالي البنود المقاسة؟")
            rec["pct_dec"] = p
            pct_items.append(rec)
        else:
            fa = to_decimal(it.get("fixed_amount"))
            if fa is None:
                raise gap(f"pte_items[{mid}].fixed_amount", "is not numeric", f"What fixed amount must every bidder carry for item {mid}?", f"ما المبلغ الثابت الذي يجب أن يحمله كل متقدم للبند {mid}؟")
            rec["fixed_dec"] = fa
            fixed_items.append(rec)

    pte_available = bool(measured) and all(mi["pte_rate_dec"] is not None for mi in measured)
    if reference == "pte" and not pte_available:
        raise gap("unbalanced_reference", "is 'pte' but some measured items have no pte_unit_rate",
                  "Some measured items have no PTE rate. Should unbalanced rates be judged against the median of the other bidders instead, or which PTE rates are missing?",
                  "بعض البنود المقاسة بدون سعر تقديري. هل نقارن الأسعار بوسيط المتقدمين الآخرين بدلا من ذلك، أم ما الأسعار التقديرية الناقصة؟")
    pte_measured_total = sum((mi["pte_amt_dec"] for mi in measured if mi["pte_amt_dec"] is not None), ZERO)
    pte_early_total = sum((mi["pte_amt_dec"] for mi in measured if mi["is_early"] and mi["pte_amt_dec"] is not None), ZERO)
    pte_pct_total = sum((pi["pct_dec"] * pte_measured_total / HUNDRED for pi in pct_items), ZERO)
    pte_fixed_total = sum((fi["fixed_dec"] for fi in fixed_items), ZERO)
    pte_grand_total = m.q(pte_measured_total + pte_pct_total + pte_fixed_total + provisional_sum) if pte_available else None
    pte_early_share_pct = (pte_early_total / pte_measured_total * HUNDRED) if (pte_available and pte_measured_total > 0) else None

    parsed: list[dict[str, Any]] = []
    for c in contractors:
        cname = str(c.get("name"))
        disc_pct = to_decimal(c.get("discount_pct"))
        if disc_pct is None or disc_pct < ZERO or disc_pct >= HUNDRED:
            raise gap(f"contractors[{cname}].discount_pct", f"must be >= 0 and < 100 ({c.get('discount_pct')!r})",
                      f"The discount of {cname} reads as {c.get('discount_pct')!r}. What percentage does the form of bid state?",
                      f"خصم {cname} يقرأ {c.get('discount_pct')!r}. ما النسبة المذكورة في نموذج العطاء؟")
        rates = {str(k): to_decimal(v) for k, v in (c.get("submitted_rates") or {}).items()}
        amounts = {str(k): to_decimal(v) for k, v in (c.get("submitted_amounts") or {}).items()}
        parsed.append({"cfg": c, "name": cname, "disc": disc_pct, "rates": rates, "amounts": amounts,
                       "disc_ps": bool(c.get("discount_applies_to_provisional_sum")) if disc_pct != ZERO else False})

    evaluations: list[dict[str, Any]] = []
    corrections_all: list[dict[str, Any]] = []
    for pb in parsed:
        c, cname, disc_pct = pb["cfg"], pb["name"], pb["disc"]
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
            if sa is not None and m.q(sa) != m.q(mi["qty_dec"] * sr):
                if rule == "amount_governs":
                    new_rate = sa / mi["qty_dec"] if mi["qty_dec"] != 0 else sr
                    corrections.append({"contractor": cname, "item": mid, "type": "EXTENSION_ERROR_AMOUNT_GOVERNS", "stated_rate": str(sr), "stated_amount": str(sa),
                                        "corrected_rate": str(new_rate), "corrected_amount": str(m.q(sa)), "delta": "0"})
                    sr, amt = new_rate, (m.q(sa) if rounding == "line" else sa)
                else:
                    corrections.append({"contractor": cname, "item": mid, "type": "EXTENSION_ERROR_RATE_GOVERNS", "stated_rate": str(sr), "stated_amount": str(sa),
                                        "corrected_amount": str(m.q(amt)), "delta": str(m.q(amt) - m.q(sa))})
            corrected_rates[mid] = sr
            line_amounts[mid] = amt
        raw_measured = sum(line_amounts.values(), ZERO)
        measured_sub = m.q(raw_measured) if rounding == "line" else raw_measured
        pct_amounts: dict[str, Decimal] = {}
        for pi in pct_items:
            val = pi["pct_dec"] * measured_sub / HUNDRED
            val = m.q(val) if rounding == "line" else val
            pct_amounts[pi["id"]] = val
            stated = pb["amounts"].get(pi["id"], pb["rates"].get(pi["id"]))
            if stated is not None and m.q(stated) != m.q(val):
                corrections.append({"contractor": cname, "item": pi["id"], "type": "PERCENTAGE_ITEM_RECOMPUTED", "stated_amount": str(stated),
                                    "corrected_amount": str(m.q(val)), "delta": str(m.q(val) - m.q(stated))})
        fixed_amounts: dict[str, Decimal] = {}
        for fi in fixed_items:
            fixed_amounts[fi["id"]] = fi["fixed_dec"]
            stated = pb["amounts"].get(fi["id"], pb["rates"].get(fi["id"]))
            if stated is not None and m.q(stated) != m.q(fi["fixed_dec"]):
                corrections.append({"contractor": cname, "item": fi["id"], "type": "FIXED_ALLOWANCE_RESTORED", "stated_amount": str(stated),
                                    "corrected_amount": str(fi["fixed_dec"]), "delta": str(fi["fixed_dec"] - stated)})

        disc_factor = Decimal("1") - (disc_pct / HUNDRED)
        discountable = measured_sub + sum(pct_amounts.values(), ZERO)
        allowances = sum(fixed_amounts.values(), ZERO) + provisional_sum
        net_disc = discountable * disc_factor
        net_allow = allowances * disc_factor if pb["disc_ps"] else allowances
        if rounding == "line":
            net_disc = m.q(net_disc)
            net_allow = m.q(net_allow)
        corrected_net_total = m.q(net_disc + net_allow)
        arith_correction = (corrected_net_total - stated_readout_total) if stated_readout_total is not None else ZERO

        # Unbalanced rates vs reference (thresholds are sourced Facts; an unsourced check is simply not run)
        unbalanced_items: list[dict[str, Any]] = []
        low_items: list[dict[str, Any]] = []
        for mi in measured:
            mid = mi["id"]
            sr = corrected_rates.get(mid)
            if sr is None or (hi_limit is None and lo_limit is None):
                continue
            if reference == "pte":
                ref = mi["pte_rate_dec"]
            else:
                ref = _median([o["rates"][mid] for o in parsed if o["name"] != cname and o["rates"].get(mid) is not None])
            if ref is None or ref <= 0:
                continue
            ratio = sr / ref
            entry = {"master_boq_id": mid, "submitted_rate": str(sr), "reference_rate": str(ref), "pte_rate": str(mi["pte_rate_dec"]) if mi["pte_rate_dec"] is not None else None,
                     "ratio_to_reference": str(ratio.normalize())}
            if hi_limit is not None and ratio > hi_limit:
                unbalanced_items.append(entry)
            elif lo_limit is not None and ratio < lo_limit:
                low_items.append(entry)

        early_sum = sum((line_amounts[mi["id"]] for mi in measured if mi["is_early"] and mi["id"] in line_amounts), ZERO)
        early_share_pct = (early_sum / raw_measured * HUNDRED) if raw_measured > 0 else ZERO
        evaluations.append({
            "contractor": cname,
            "raw_measured_sum": str(m.q(raw_measured)),
            "percentage_items_total": str(m.q(sum(pct_amounts.values(), ZERO))),
            "fixed_allowances_total": str(m.q(sum(fixed_amounts.values(), ZERO))),
            "discount_pct": str(disc_pct),
            "corrected_net_total": str(corrected_net_total),
            "opening_readout_total": str(stated_readout_total) if stated_readout_total is not None else None,
            "arithmetic_correction_delta": str(m.q(arith_correction)),
            "item_corrections_count": len(corrections),
            "early_works_share_pct": str(early_share_pct.normalize()),
            "unbalanced_check_applied": hi_limit is not None,
            "unbalanced_items_count": len(unbalanced_items),
            "unbalanced_items": unbalanced_items,
            "abnormally_low_items": low_items,
            "exceeds_stated_maximum": [
                {"master_boq_id": mi["id"], "amount": str(m.q(line_amounts[mi["id"]])), "max_amount": str(mi["max_amount"])}
                for mi in measured if mi["max_amount"] is not None and mi["id"] in line_amounts and line_amounts[mi["id"]] > mi["max_amount"]
            ],
            "missing_unpriced_items": missing_items,
            "priced_completeness": "COMPLETE" if not missing_items else "INCOMPLETE_UNPRICED_ITEMS",
            "_early": early_share_pct,
            "_line": line_amounts,
            "_rates": corrected_rates,
            "_disc_ps": pb["disc_ps"],
        })
        corrections_all.extend(corrections)

    # Front-loading reference share: PTE share, else the median early share of the other complete bidders.
    for e in evaluations:
        if fl_limit is None:
            ref_share = None
        elif reference == "pte" and pte_early_share_pct is not None:
            ref_share = pte_early_share_pct
        else:
            ref_share = _median([o["_early"] for o in evaluations if o["contractor"] != e["contractor"] and o["priced_completeness"] == "COMPLETE"])
        if ref_share is None:
            e["frontload_reference_share_pct"] = None
            e["frontload_excess_pct"] = None
            e["front_loading_flagged"] = None  # not tested (not applied, or no reference exists): never reported as balanced
        else:
            excess = e["_early"] - ref_share
            e["frontload_reference_share_pct"] = str(ref_share.normalize())
            e["frontload_excess_pct"] = str(excess.normalize())
            e["front_loading_flagged"] = excess > fl_limit
        tot = Decimal(e["corrected_net_total"])
        e["variance_vs_pte_pct"] = str(((tot - pte_grand_total) / pte_grand_total * HUNDRED).normalize()) if pte_grand_total else None
        e["abnormally_low_tender"] = None if (al_pct is None or not pte_grand_total) else bool(tot < pte_grand_total * al_pct / HUNDRED)

    evaluations.sort(key=lambda x: (x["priced_completeness"] != "COMPLETE", Decimal(x["corrected_net_total"])))
    complete = [e for e in evaluations if e["priced_completeness"] == "COMPLETE"]
    lowest_total = Decimal(complete[0]["corrected_net_total"]) if complete else None
    ties = [e["contractor"] for e in complete if lowest_total is not None and Decimal(e["corrected_net_total"]) == lowest_total]
    rank = 0
    for e in evaluations:
        if e["priced_completeness"] == "COMPLETE":
            rank += 1
            e["rank"] = rank
            e["pct_over_lowest"] = str(((Decimal(e["corrected_net_total"]) - lowest_total) / lowest_total * HUNDRED).normalize()) if lowest_total else None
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
        return "=" + m.excel_round(expr) if rounding == "line" else f"={expr}"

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
    row = ["MEASURED SUBTOTAL", "", "", "", ext_formula(f"SUM(E{r0}:E{max(m_last, r0)})")]
    for j in range(len(evaluations)):
        ac = get_column_letter(7 + 2 * j)
        row += ["", ext_formula(f"SUM({ac}{r0}:{ac}{max(m_last, r0)})")]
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
            cell.number_format = m.number_format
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
        allow_factor = f"(1-F{r}/100)" if ev["_disc_ps"] else "1"
        disc_part = f"(C{r}+D{r})*(1-F{r}/100)"
        allow_part = f"(E{r}+G{r})*{allow_factor}"
        if rounding == "line":
            total_f = "=" + m.excel_round(m.excel_round(disc_part) + "+" + m.excel_round(allow_part))
        else:
            total_f = "=" + m.excel_round(f"{disc_part}+{allow_part}")
        flag_txt = "NOT_TESTED" if ev["front_loading_flagged"] is None else ("FRONT_LOADED_RISK" if ev["front_loading_flagged"] else "BALANCED")
        ws.append([
            ev["rank"], ev["contractor"], f"=Priced_Items!{ac}{sub_r}", f"={pct_ref}", f"={fix_ref}", float(Decimal(ev["discount_pct"])),
            float(provisional_sum), total_f,
            float(Decimal(ev["opening_readout_total"])) if ev["opening_readout_total"] else None,
            f"=IF(ISBLANK(I{r}),0,H{r}-I{r})",
            (float(Decimal(ev["variance_vs_pte_pct"])) / 100.0) if ev["variance_vs_pte_pct"] is not None else None,
            float(Decimal(ev["early_works_share_pct"])) / 100.0,
            flag_txt,
            ev["unbalanced_items_count"] if ev["unbalanced_check_applied"] else "NOT_TESTED",
            ev["priced_completeness"],
        ])
        for cc in (3, 4, 5, 7, 8, 9, 10):
            ws.cell(r, cc).number_format = m.number_format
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
    add_provenance_sheet(wb, fb.ledger())

    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_xlsx))
    recalc = recalculate_and_verify_xlsx(out_xlsx)
    res_lo = recalc_cell_values(out_xlsx, {k: ("PQS_Tender_Evaluation", k) for k in expected_cells})
    if res_lo["engine"] != "libreoffice_headless":
        recon = {"status": "NOT_VERIFIED", "engine": res_lo["engine"], "checked": 0, "mismatches": []}
    else:
        mism = []
        for ref, exp in expected_cells.items():
            got = to_decimal(res_lo["values"].get(ref))
            if got is None or m.q(got) != exp:
                mism.append({"cell": ref, "excel": str(res_lo["values"].get(ref)), "decimal_engine": str(exp)})
        recon = {"status": "ok" if not mism else "mismatch", "engine": "libreoffice_headless", "checked": len(expected_cells), "mismatches": mism}

    for e in evaluations:
        for k in ("_early", "_line", "_rates", "_disc_ps"):
            e.pop(k, None)

    return {
        "status": "ok",
        "evaluation_workbook": str(out_xlsx),
        "extension_rounding": rounding,
        "arithmetic_correction_rule": rule,
        "unbalanced_reference": reference,
        "pte_grand_total": str(pte_grand_total) if pte_grand_total is not None else None,
        "pte_early_works_share_pct": str(pte_early_share_pct.normalize()) if pte_early_share_pct is not None else None,
        "lowest_corrected_bidder": complete[0]["contractor"] if complete else None,
        "tie_for_lowest": ties if len(ties) > 1 else [],
        "incomplete_bidders_not_rankable": [e["contractor"] for e in evaluations if e["priced_completeness"] != "COMPLETE"],
        "rankings": evaluations,
        "item_corrections": corrections_all,
        "provenance": fb.ledger(),
        "formula_verification": recalc,
        "formula_reconciliation": recon,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Evaluate multi-contractor tenders against PTE & detect front-loading.")
    parser.add_argument("--config-json", required=True)
    parser.add_argument("--out", required=True)
    args = parser.parse_args()
    run_engine(evaluate_tenders, load_config(args.config_json), Path(args.out))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
