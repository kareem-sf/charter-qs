#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""Populate a Main Contractor RFQ workbook non-destructively from confirmed Supply + Install build-ups.

Zero-hardcode: the target sheets/columns come from the agent's `RfqWorkbookContract` (`--schema-json`),
except for CharterQS's own boq-packager RFQ layout which is recognised structurally.

Every value is a Fact (`qs_eitl`): `{"value", "source"}` cited from a document or confirmed by the Engineer; a quote
line may carry one `source` (its build-up or supplier quote) for its plain values. A missing Fact exits 3 with one
NEEDS_ENGINEER question:
- exactly one of `markup_pct` (on cost) or `gross_margin_pct` (on selling price);
- `rates_tax_basis` EXCLUSIVE | INCLUSIVE, always a Fact: the RFQ layout is never taken as the answer (its header
  cells are shown as evidence to cite), and `vat_pct` when INCLUSIVE;
- `rounding` (decimals and mode) for every rate and extension;
- both `supply_dry_cost` and `install_dry_cost` of every priced line (0 only when stated, e.g. free-issue);
- a provisional sum's amount comes from the RFQ (prefilled amount, or prefilled quantity and rate) or is a cited
  `provisional_sums[].amount` Fact when the RFQ computes it by formula; never 1 x 0;
- every PERCENTAGE_ADJUSTMENT line's percentage and the lines it applies to;
- rows whose quantity the RFQ contract cannot classify (blank or unmapped token) are asked, never priced as rate-only.
Every human-decision stop (no quote lines, both markup and margin given, an unpriced RFQ line, a quote line the RFQ
does not hold, a rate cell holding a Main Contractor formula, a percentage line with unknown targets, a priced line
with no quantity, an RFQ row the Main Contractor has HIDDEN) prints the NEEDS_ENGINEER envelope and exits 3 with one
`ask_now` question; a hidden priced row is quoted only after the Engineer's `include_hidden_rows` Fact.
Never overwrites a Main Contractor formula or a prefilled provisional sum. After writing, LibreOffice
recalculates the workbook and every formula-driven amount is reconciled against the Decimal engine at half a
unit of the stated decimals.
"""

from __future__ import annotations

import argparse
import json
import shutil
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import get_column_letter

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_commercial_xlsx import ROUNDING_MODES, Rounding, reconcile_cells  # noqa: E402
from qs_eitl import FactBook, NeedsEngineer, Question, emit_needs_engineer  # noqa: E402
from qs_excel_engine import to_decimal  # noqa: E402
from qs_rfq_contract import AgentSchemaRequired, load_contract, read_pricing_rows  # noqa: E402
from qs_rule_facts import emit_provisional, screen_engineer_sources, stop_with  # noqa: E402

PRICED_KINDS = ("MEASURED", "LUMP_SUM", "RATE_ONLY")


def _need(field: str, reason: str, en: str, ar: str, options: list[dict[str, Any]] | None = None, impact: str = "MATERIAL") -> dict[str, Any]:
    return {"field": field, "reason": f"'{field}' {reason}", "question": Question(field, reason, en, ar, list(options or []), impact).as_dict()}


def _stop(field: str, reason: str, en: str, ar: str, options: list[dict[str, Any]] | None = None, impact: str = "MATERIAL") -> None:
    """A human decision is needed: raise the shared NEEDS_ENGINEER envelope (exit 3), never a bare [FAIL] line."""
    raise NeedsEngineer([_need(field, reason, en, ar, options, impact)])


def _item_fact(fb: FactBook, obj: dict[str, Any], key: str, field: str, en: str, ar: str, **kw: Any) -> Any:
    raw = obj.get(key)
    src = obj.get("source")
    if raw is not None and not (isinstance(raw, dict) and "value" in raw) and isinstance(src, dict):
        raw = {"value": raw, "source": src}
    sub = FactBook({key: raw} if raw is not None else {})
    v = sub.get(key, Question(field, "the quoted rate depends on it", en, ar), **kw)
    fb.used.extend(sub.used)
    fb.missing.extend(sub.missing)
    return v


def _pricing_multiplier(fb: FactBook, cfg: dict[str, Any]) -> tuple[Decimal | None, str]:
    # Markup is on cost (sell = cost x (1 + m)); gross margin is on selling price (sell = cost / (1 - m)).
    has_mk, has_gm = cfg.get("markup_pct") is not None, cfg.get("gross_margin_pct") is not None
    if has_mk and has_gm:
        opts = [{"value": f"markup_pct {cfg['markup_pct'].get('value') if isinstance(cfg['markup_pct'], dict) else cfg['markup_pct']}",
                 "source": cfg["markup_pct"].get("source") if isinstance(cfg["markup_pct"], dict) else None},
                {"value": f"gross_margin_pct {cfg['gross_margin_pct'].get('value') if isinstance(cfg['gross_margin_pct'], dict) else cfg['gross_margin_pct']}",
                 "source": cfg["gross_margin_pct"].get("source") if isinstance(cfg["gross_margin_pct"], dict) else None}]
        fb.missing.append(_need("pricing_basis", "both a markup on cost and a gross margin on selling price are given; they price differently",
                                "Both a markup on cost and a gross margin on selling price are given. Which one prices this quotation?",
                                "تم إعطاء نسبة إضافة على التكلفة وهامش ربح على سعر البيع معا. أيهما يسعر هذا العرض؟", opts, "DECISIVE"))
        return None, ""
    if has_gm:
        gm = fb.get("gross_margin_pct", Question("gross_margin_pct", "the selling rates depend on it",
                                                 "What gross margin on selling price applies to this quotation?",
                                                 "ما هامش الربح الإجمالي على سعر البيع لهذا العرض؟"),
                    kind="decimal", minimum=Decimal(0), maximum=Decimal("99.99"))
        if gm is None:
            return None, ""
        return Decimal("1") / (Decimal("1") - gm / Decimal("100")), f"GROSS_MARGIN_ON_SELLING_PRICE {gm}%"
    mk = fb.get("markup_pct", Question("markup_pct", "the selling rates depend on it (state a gross margin instead if "
                                       "that is how the firm prices)",
                                       "What markup on cost applies to this quotation (or give the gross margin on selling price)?",
                                       "ما نسبة الإضافة على التكلفة لهذا العرض (أو هامش الربح على سعر البيع)؟"),
                kind="decimal", minimum=Decimal(0))
    if mk is None:
        return None, ""
    return Decimal("1") + mk / Decimal("100"), f"MARKUP_ON_COST {mk}%"


def populate_rfq_quote(rfq_in: Path, quote_cfg_json: Path, rfq_out: Path, schema_json: Path | None = None) -> dict[str, Any]:
    cfg = json.loads(quote_cfg_json.read_text(encoding="utf-8-sig"))
    refusals = screen_engineer_sources(cfg)
    quotes_list: list[dict[str, Any]] = cfg.get("items") or []
    fb = FactBook(cfg)
    # Every missing fact is collected and listed (ordered by impact); the run never stops at the first one.
    if not quotes_list:
        fb.missing.append(_need("items", "is empty: no quote line (supply and install dry cost per RFQ line) was given",
                                "No quote lines were given. Which RFQ lines are we quoting, and what are the supply and install dry costs of each "
                                "(from our build-ups or supplier quotes)?",
                                "لم تُعطَ بنود العرض. ما بنود طلب العرض التي نسعرها، وما تكلفة التوريد والتركيب الصافية لكل منها (من التحليلات أو عروض الموردين)؟",
                                impact="DECISIVE"))
    mult, pricing_basis = _pricing_multiplier(fb, cfg)

    wb_probe = openpyxl.load_workbook(str(rfq_in), data_only=False)
    contract, source = load_contract(schema_json, wb_probe)

    evidence = []
    for ref in (contract.get("pricing") or {}).get("rates_tax_basis_evidence_cells") or []:
        sh, _, cell = str(ref).partition("!")
        if sh in wb_probe.sheetnames:
            evidence.append(f"{ref} = {wb_probe[sh][cell].value!r}")
    wb_probe.close()
    basis = fb.get("rates_tax_basis", Question(
        "rates_tax_basis", "rates must be entered on the basis the RFQ asks for"
        + (f"; RFQ header evidence: {'; '.join(evidence)}" if evidence else ""),
        "Are the RFQ rates to be entered exclusive or inclusive of VAT (cite the RFQ pricing note)?",
        "هل تُدخل أسعار طلب العرض شاملة أم غير شاملة لضريبة القيمة المضافة (مع ذكر ملاحظة التسعير)؟"),
        kind="enum", choices=("EXCLUSIVE", "INCLUSIVE"))
    vat_pct = None
    if basis == "INCLUSIVE":
        vat_pct = fb.get("vat_pct", Question("vat_pct", "inclusive rates carry VAT",
                                             "What VAT rate is included in the rates?", "ما نسبة الضريبة المشمولة في الأسعار؟"),
                         kind="percent")
    dec = fb.get("rounding.decimals", Question("rounding.decimals", "rates and extensions are stated to it",
                                               "To how many decimal places are rates and amounts entered in this RFQ?",
                                               "إلى كم منزلة عشرية تُدخل الأسعار والمبالغ في طلب العرض؟"),
                 kind="int", minimum=Decimal(0), maximum=Decimal(4), impact="PRESENTATION")
    mode = fb.get("rounding.mode", Question("rounding.mode", "rates and extensions are rounded by it",
                                            "How are rates and extensions rounded?", "كيف تُقرَّب الأسعار والمبالغ؟"),
                  kind="enum", choices=sorted(ROUNDING_MODES), impact="PRESENTATION")

    wb_v = openpyxl.load_workbook(str(rfq_in), data_only=True)
    wb_f0 = openpyxl.load_workbook(str(rfq_in), data_only=False)
    rows, diag = read_pricing_rows(wb_f0, wb_v, contract)
    wb_v.close()
    wb_f0.close()

    hidden_priced = [rw for rw in rows if "HIDDEN_ROW" in rw.flags and rw.row_kind not in ("EXCLUDED",)]
    include_hidden = None
    if hidden_priced:
        include_hidden = fb.get("include_hidden_rows", Question(
            "include_hidden_rows", f"{len(hidden_priced)} RFQ rows are hidden by the Main Contractor (first {hidden_priced[0].line_key} at "
            f"{hidden_priced[0].sheet}!{hidden_priced[0].row}); hidden rows are never priced or skipped silently",
            f"{len(hidden_priced)} RFQ rows are hidden in the Main Contractor's workbook (first: line {hidden_priced[0].line_key}, "
            f"{hidden_priced[0].sheet} row {hidden_priced[0].row}). Are hidden rows part of our quotation (true) or excluded (false)? "
            "Confirm with the Main Contractor's answer or the RFQ instructions.",
            f"يوجد {len(hidden_priced)} بند مخفي في ملف المقاول الرئيسي (أولها {hidden_priced[0].line_key}). هل البنود المخفية ضمن عرضنا (نعم) أم مستبعدة (لا)؟"),
            kind="bool", impact="DECISIVE")
        if include_hidden is False:
            rows = [rw for rw in rows if "HIDDEN_ROW" not in rw.flags]
    q_by_key: dict[str, dict[str, Any]] = {}
    for x in quotes_list:
        key = str(x.get("line_key") or x.get("master_boq_id") or "").strip()
        if key:
            q_by_key[key] = x
    pct_cfg = {str(p.get("line_key")): p for p in (cfg.get("percentage_adjustments") or [])}

    sheet_cols = {str(s["sheet_name"]): s.get("columns") or {} for s in contract["pricing"]["sheets"]}
    unquoted: list[str] = []
    formula_conflicts: list[str] = []
    for rw in rows:
        if rw.row_kind in PRICED_KINDS and rw.line_key not in q_by_key:
            unquoted.append(rw.line_key)
        if rw.row_kind in PRICED_KINDS and rw.rate_cells_with_formulas:
            formula_conflicts.extend(f"{rw.sheet}!{c}" for c in rw.rate_cells_with_formulas)
    dry: dict[str, tuple[Decimal, Decimal]] = {}
    for rw in rows:
        if rw.row_kind in PRICED_KINDS and rw.line_key in q_by_key:
            qi = q_by_key[rw.line_key]
            sd = _item_fact(fb, qi, "supply_dry_cost", f"items[{rw.line_key}].supply_dry_cost",
                            f"What is the supply dry cost of line {rw.line_key} (0 only if supply is by others)?",
                            f"ما تكلفة التوريد الصافية للبند {rw.line_key}؟", kind="decimal", minimum=Decimal(0))
            idc = _item_fact(fb, qi, "install_dry_cost", f"items[{rw.line_key}].install_dry_cost",
                             f"What is the install dry cost of line {rw.line_key} (0 only if supply-only)?",
                             f"ما تكلفة التركيب الصافية للبند {rw.line_key}؟", kind="decimal", minimum=Decimal(0))
            if sd is not None and idc is not None:
                dry[rw.line_key] = (sd, idc)
    ps_cfg = {str(x.get("line_key")): x for x in (cfg.get("provisional_sums") or [])}
    ps_amount: dict[str, Decimal] = {}
    for rw in rows:
        if rw.row_kind != "PROVISIONAL_SUM":
            continue
        amt = to_decimal(rw.prefilled_amount)
        qty, rate = to_decimal(rw.quantity), to_decimal(rw.prefilled_rate)
        if amt is None and qty is not None and rate is not None:
            amt = qty * rate
        if amt is None:  # the RFQ computes it by formula or leaves it to be read: the agent cites the sum
            amt = _item_fact(fb, ps_cfg.get(rw.line_key) or {}, "amount", f"provisional_sums[{rw.line_key}].amount",
                             f"What sum does the RFQ state for provisional sum {rw.line_key} ({rw.description[:60]})?",
                             f"ما المبلغ الذي يذكره طلب العرض للمبلغ الاحتياطي {rw.line_key}؟", kind="decimal")
        if amt is not None:
            ps_amount[rw.line_key] = amt
    pct_facts: dict[str, tuple[Decimal, list[str]]] = {}
    for rw in rows:
        if rw.row_kind != "PERCENTAGE_ADJUSTMENT":
            continue
        pc = pct_cfg.get(rw.line_key) or {}
        pct = _item_fact(fb, pc, "pct", f"percentage_adjustments[{rw.line_key}].pct",
                         f"What percentage does line {rw.line_key} ({rw.description[:60]}) carry?",
                         f"ما النسبة المئوية للبند {rw.line_key}؟", kind="percent")
        tg = _item_fact(fb, pc, "applies_to", f"percentage_adjustments[{rw.line_key}].applies_to",
                        f"Which lines does the percentage on line {rw.line_key} apply to?",
                        f"على أي بنود تُطبَّق نسبة البند {rw.line_key}؟", kind="text")
        if pct is not None and tg is not None:
            if not isinstance(tg, list) or not tg:
                fb.missing.append({"field": f"percentage_adjustments[{rw.line_key}].applies_to",
                                   "reason": f"'percentage_adjustments[{rw.line_key}].applies_to' must be a non-empty list of RFQ line keys ({tg!r})",
                                   "question": Question(f"percentage_adjustments[{rw.line_key}].applies_to", "the percentage base",
                                                        f"Which RFQ lines does the percentage on line {rw.line_key} apply to (list them)?",
                                                        f"على أي بنود تُطبَّق نسبة البند {rw.line_key} (اذكرها)؟").as_dict()})
            else:
                pct_facts[rw.line_key] = (pct, [str(t) for t in tg])
    unclassified = [rw for rw in rows if rw.row_kind == "UNCLASSIFIED"]
    for rw0 in unclassified:  # every row, not only the first
        fb.missing.append({"field": f"pricing.row_kind_overrides.{rw0.line_key}",
                           "reason": f"RFQ row {rw0.line_key} has a blank or unmapped quantity ({rw0.qty_raw!r} "
                                     f"at {rw0.sheet}!{rw0.row}); its kind is not guessed ({len(unclassified)} such rows)",
                           "question": Question(f"pricing.row_kind_overrides.{rw0.line_key}",
                                                "a row priced as rate-only is not extended into the total",
                                                f"RFQ line {rw0.line_key} ({rw0.description[:60]}) has quantity {rw0.qty_raw!r}. "
                                                "How is it to be priced?",
                                                f"البند {rw0.line_key} كميته {rw0.qty_raw!r}. كيف يُسعَّر؟",
                                                [{"value": k} for k in ("RATE_ONLY", "LUMP_SUM", "EXCLUDED",
                                                                        "PROVISIONAL_SUM")]).as_dict()})
    for key in unquoted:
        fb.missing.append(_need(f"items[{key}]", f"is not quoted ({len(unquoted)} priced RFQ line(s) have no quote line)",
                                f"RFQ line {key} is not priced. Give its supply and install dry cost, or confirm with the Main Contractor that it is "
                                "excluded from our scope.", f"البند {key} في طلب العرض غير مسعر. أعط تكلفة التوريد والتركيب أو أكد استبعاده من نطاقنا.",
                                impact="DECISIVE"))
    for cell in formula_conflicts:
        fb.missing.append(_need(f"pricing.rate_cells[{cell}]", "holds a Main Contractor formula that writing a rate would overwrite",
                                f"Rate cell {cell} holds a Main Contractor formula. Writing our rate would overwrite it. Should we ask the Main "
                                "Contractor for a clean rate column, or quote that line in a separate schedule?",
                                f"خلية السعر {cell} تحتوي معادلة للمقاول الرئيسي وسيتم استبدالها. هل نطلب عمود أسعار نظيفا أم نسعر البند في جدول منفصل؟"))
    for key in sorted(set(q_by_key) - {r.line_key for r in rows}):
        fb.missing.append(_need(f"items[{key}].line_key", "names an RFQ line that does not exist",
                                f"Quote line {key} does not match any RFQ line. Which RFQ line is it (or is it an alternative to offer separately)?",
                                f"بند العرض {key} لا يطابق أي بند في طلب العرض. ما البند المقابل (أم هو بديل يقدم منفصلا)؟"))
    stop_with(fb, refusals + [{"flag": "UNQUOTED_RFQ_LINES", "count": len(unquoted), "lines": unquoted}] if unquoted else refusals)
    rnd = Rounding(dec, mode)
    q2 = rnd.q
    vat_mult = Decimal("1") + vat_pct / Decimal("100") if basis == "INCLUSIVE" else Decimal("1")
    rfq_out.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(rfq_in, rfq_out)
    wb = openpyxl.load_workbook(str(rfq_out), data_only=False)

    amount_by_key: dict[str, Decimal] = {}
    net_amount_by_key: dict[str, Decimal] = {}
    expected_cells: list[tuple[str, str, Decimal]] = []
    filled = 0
    rate_only_priced: list[str] = []
    for rw in rows:
        ws = wb[rw.sheet]
        cols = sheet_cols[rw.sheet]
        sup_c, ins_c, rate_c = (int(cols.get(k) or 0) for k in ("supply_rate_col", "install_rate_col", "rate_col"))
        amt_c, brand_c = int(cols.get("amount_col") or 0), int(cols.get("brand_col") or 0)
        if rw.row_kind == "PROVISIONAL_SUM":
            amt = q2(ps_amount[rw.line_key])
            amount_by_key[rw.line_key] = amt
            net_amount_by_key[rw.line_key] = amt
            continue
        if rw.row_kind in ("EXCLUDED", "PERCENTAGE_ADJUSTMENT", "DAYWORK"):
            continue
        q_item = q_by_key[rw.line_key]
        sup_dry, ins_dry = dry[rw.line_key]
        sup_net, ins_net = q2(sup_dry * mult), q2(ins_dry * mult)
        sup_out, ins_out = q2(sup_net * vat_mult), q2(ins_net * vat_mult)
        if sup_c and ins_c:
            ws.cell(rw.row, sup_c).value = float(sup_out)
            ws.cell(rw.row, ins_c).value = float(ins_out)
        elif rate_c:
            ws.cell(rw.row, rate_c).value = float(sup_out + ins_out)
        else:
            raise AgentSchemaRequired(f"[AGENT_SCHEMA_REQUIRED] Sheet '{rw.sheet}' has no writable rate column in the contract.")
        if brand_c and q_item.get("proposed_brand") is not None:
            ws.cell(rw.row, brand_c).value = str(q_item.get("proposed_brand") or "")
        filled += 1
        if rw.row_kind == "RATE_ONLY":
            rate_only_priced.append(rw.line_key)
            qty = Decimal("0")  # a rate-only row is priced, not extended (its kind is cited in the contract)
        else:
            qty = to_decimal(rw.quantity)
            if qty is None:
                _stop(f"items[{rw.line_key}].quantity", f"is missing although the line is {rw.row_kind}",
                      f"RFQ line {rw.line_key} is {rw.row_kind} but shows no quantity. What quantity applies (from the Main Contractor)?",
                      f"البند {rw.line_key} بلا كمية. ما الكمية المعتمدة (من المقاول الرئيسي)؟")
        ext = q2(qty * (sup_out + ins_out))
        amount_by_key[rw.line_key] = ext
        net_amount_by_key[rw.line_key] = q2(qty * (sup_net + ins_net))
        if amt_c and rw.amount_formula:
            expected_cells.append((rw.sheet, f"{get_column_letter(amt_c)}{rw.row}", ext))

    # Percentage adjustments (e.g. "allow for profit and attendance on the provisional sum above")
    pct_lines: list[dict[str, str]] = []
    for rw in rows:
        if rw.row_kind != "PERCENTAGE_ADJUSTMENT":
            continue
        pct, targets = pct_facts[rw.line_key]
        missing_t = [t for t in targets if t not in amount_by_key]
        if missing_t:
            _stop(f"percentage_adjustments[{rw.line_key}].applies_to", f"names lines that are not priced {missing_t}",
                  f"The percentage on line {rw.line_key} applies to {missing_t}, which are not priced RFQ lines. Which lines does it apply to?",
                  f"نسبة البند {rw.line_key} تطبق على {missing_t} وهي غير مسعرة. على أي بنود تطبق؟")
        base = sum((amount_by_key[t] for t in targets), Decimal("0"))
        amt = q2(base * pct / Decimal("100"))
        amount_by_key[rw.line_key] = amt
        net_amount_by_key[rw.line_key] = amt
        cols = sheet_cols[rw.sheet]
        ws = wb[rw.sheet]
        rate_c = int(cols.get("rate_col") or cols.get("supply_rate_col") or 0)
        amt_c = int(cols.get("amount_col") or 0)
        if rate_c:
            ws.cell(rw.row, rate_c).value = float(amt)
        if amt_c and not rw.amount_formula:
            ws.cell(rw.row, amt_c).value = float(amt)
        elif amt_c:
            expected_cells.append((rw.sheet, f"{get_column_letter(amt_c)}{rw.row}", amt))
        pct_lines.append({"line_key": rw.line_key, "pct": str(pct), "base": str(base), "amount": str(amt)})

    # Optional agent-declared total cells (e.g. bill collection) reconcile against the engine per sheet
    for tc in (contract.get("pricing") or {}).get("total_cells") or []:
        s_name = str(tc["sheet_name"])
        expected_cells.append((s_name, str(tc["cell"]),
                               sum((v for k, v in amount_by_key.items() if any(r.line_key == k and r.sheet == s_name for r in rows)), Decimal("0"))))

    wb.save(str(rfq_out))
    wb.close()
    grand = sum(amount_by_key.values(), Decimal("0"))
    grand_net = sum(net_amount_by_key.values(), Decimal("0"))
    reconciliation = reconcile_cells(rfq_out, expected_cells, rnd.decimals)
    res: dict[str, Any] = {
        "status": "ok" if reconciliation["status"] in ("ok", "NOT_VERIFIED") else "RECONCILIATION_MISMATCH",
        "contract_source": source,
        "priced_rfq_workbook": str(rfq_out),
        "items_quoted": filled,
        "pricing_basis": pricing_basis,
        "rates_tax_basis": basis,
        "vat_pct": str(vat_pct) if basis == "INCLUSIVE" else None,
        "rate_only_items_priced_not_extended": rate_only_priced,
        "percentage_adjustments": pct_lines,
        "provisional_sums_carried_unchanged": {r.line_key: str(amount_by_key[r.line_key]) for r in rows if r.row_kind == "PROVISIONAL_SUM"},
        "formula_verification": reconciliation,
        "diagnostics": diag,
        "include_hidden_rows": include_hidden,
        "rounding": rnd.as_dict(),
        "provenance": fb.ledger(),
    }
    if basis == "EXCLUSIVE":
        res["total_quotation_excl_tax"] = str(grand)
    else:
        res["total_quotation_incl_tax"] = str(grand)
        res["total_quotation_excl_tax_equivalent"] = str(grand_net)
    return res


def main() -> None:
    parser = argparse.ArgumentParser(description="Fill Main Contractor RFQ workbook non-destructively.")
    parser.add_argument("--rfq-in", required=True)
    parser.add_argument("--quote-json", required=True)
    parser.add_argument("--out", required=True)
    parser.add_argument("--schema-json", help="Agent-synthesized RfqWorkbookContract JSON (see scope-and-attendance-auditor --probe)")
    args = parser.parse_args()
    try:
        res = populate_rfq_quote(Path(args.rfq_in), Path(args.quote_json), Path(args.out),
                                 Path(args.schema_json) if args.schema_json else None)
    except NeedsEngineer as err:
        emit_provisional(err, language=json.loads(Path(args.quote_json).read_text(encoding="utf-8-sig")).get("language"),
                         findings=getattr(err, "findings", None), provisional=getattr(err, "provisional", None))
        return
    except AgentSchemaRequired as exc:  # the agent (not the Engineer) must write or fix the RfqWorkbookContract
        print(json.dumps({"status": "AGENT_SCHEMA_REQUIRED", "exit_code": 4, "detail": str(exc)}, ensure_ascii=False))
        sys.exit(4)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    if res["status"] != "ok":
        sys.exit(5)


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
