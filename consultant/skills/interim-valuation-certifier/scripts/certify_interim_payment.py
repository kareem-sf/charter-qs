#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""PQS Interim Payment Certificate (IPC) valuation engine.

Values measured work, change-order / variation work, materials on site and other certified additions; applies the
contract's own retention rule (rate, incremental or cumulative basis, limit, releases), advance-payment recovery,
deductions and previous certificates; and emits a penny-exact certificate workbook whose live Excel formulas are
re-calculated in LibreOffice and reconciled against the Decimal engine.

Strict EITL: every commercial rule is a Fact (cited from the contract or confirmed by the Engineer) read through
qs_eitl.FactBook, and every valued line carries its own citation. Nothing is defaulted; a missing Fact exits 3 with the
NEEDS_ENGINEER envelope. The output carries a provenance ledger and a `Provenance` sheet.
"""

from __future__ import annotations

import argparse
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_contract_ledger import (  # noqa: E402
    CARRY, NOT_APPLIED, FactBook, Money, add_provenance_sheet, ask, begin, check_source, conflict, dec, gap, get_rule, line_arithmetic,
    load_config, money_from_facts, parts_vs_total, pct, reconcile_formulas, rule_or_not_applied, run_engine, source_text, stated,
    statement_values, stop_with,
)
from qs_rule_facts import arithmetic_conflict, is_engineer_ruled, read_stage, ruling_decides, sum_check  # noqa: E402
from qs_excel_engine import FILL_ALERT, FILL_NAVY, FILL_SECTION, FONT_FORMULA, FONT_FORMULA_BOLD, FONT_HEADER, auto_fit_columns, recalculate_and_verify_xlsx  # noqa: E402

ZERO = Decimal("0")
HUNDRED = Decimal("100")
RETENTION_LIMIT_TYPES = ["fixed_amount", "none", "pct_of_contract_sum_to_date", "pct_of_original_contract_sum"]
ADVANCE_MODES = ["rate_on_each_certificate_after_threshold", "rate_on_excess_over_threshold"]
RECORD_LISTS = ("measured_items", "variation_items", "change_orders", "materials_on_site", "other_additions", "deductions")
CO_STATUSES = {"APPROVED", "PENDING", "REJECTED", "WITHDRAWN"}


def section(fb: FactBook, path: str, en: str, ar: str) -> str | None:
    """A contract feature that either applies (its own Facts follow) or is a sourced decision that it does not apply."""
    raw = fb.cfg.get(path)
    if isinstance(raw, dict) and "value" not in raw:
        return "applies"
    return fb.get(path, ask(path, en, ar, "the contract either provides it (cite it) or it does not apply"), kind="enum", choices=[NOT_APPLIED])


def _missing(fb: FactBook, field: str, reason: str, en: str, ar: str) -> None:
    fb.missing.append(gap(field, reason, en, ar).missing[0])


def _measured_value(it: dict[str, Any], key_prefix: str, m: Money) -> tuple[Decimal | None, Decimal | None, str]:
    """Return (quantity, amount, basis) for the cumulative ('cumulative') or previous ('previous') measurement."""
    iid = it.get("id")
    rate = dec(it.get("unit_rate"), f"{iid}.unit_rate", required=False)
    qty = dec(it.get(f"{key_prefix}_qty"), f"{iid}.{key_prefix}_qty", required=False)
    pct_done = pct(it.get(f"{key_prefix}_pct"), f"{iid}.{key_prefix}_pct", required=False)
    amt = dec(it.get(f"{key_prefix}_amount"), f"{iid}.{key_prefix}_amount", required=False)
    if qty is not None:
        if rate is None:
            raise gap(f"{iid}.unit_rate", "is missing although a quantity is measured",
                      f"Item {iid} has a {key_prefix} quantity but no unit rate. What is its contract rate and where is it written?",
                      f"البند {iid} له كمية ({key_prefix}) بدون سعر وحدة. ما سعره التعاقدي وأين ورد؟")
        return qty, m.at("line_amounts", qty * rate), "qty_x_rate"
    if pct_done is not None:
        cq = dec(it.get("contract_qty"), f"{iid}.contract_qty")
        if rate is None:
            raise gap(f"{iid}.unit_rate", "is missing although a percentage complete is given",
                      f"Item {iid} has a percentage complete but no unit rate. What is its contract rate?",
                      f"البند {iid} له نسبة إنجاز بدون سعر وحدة. ما سعره التعاقدي؟")
        return None, m.at("line_amounts", cq * rate * pct_done / HUNDRED), "pct_of_item"
    if amt is not None:
        return None, m.q(amt), "stated_amount"
    return None, None, "none"


def read_facts(cfg: dict[str, Any]) -> tuple[FactBook, dict[str, Any]]:
    """Read every commercial Fact and validate every record's citation first, so all questions are known at once."""
    begin(cfg)
    fb = FactBook(cfg)
    ret_cfg = cfg.get("retention") or {}
    f: dict[str, Any] = {"money": money_from_facts(fb)}
    f["original"] = fb.get("contract.original_contract_sum", ask(
        "contract.original_contract_sum", "What is the Original Contract Sum / Accepted Contract Amount, and where is it stated?",
        "ما قيمة العقد الأصلية / المبلغ المقبول للعقد، وأين وردت؟", "line A of the certificate"), minimum=ZERO)
    f["previous_certified"] = fb.get("previous_certificates_total", ask(
        "previous_certificates_total", "What total was certified on previous certificates (the 'less previous certificates' line)?",
        "ما إجمالي المعتمد في الشهادات السابقة (سطر خصم الشهادات السابقة)؟", "line H of the certificate"))
    f["overrun_pct"] = rule_or_not_applied(fb, "overrun_alert_pct", ask(
        "overrun_alert_pct", "Above what percentage over the contract quantity must an item be flagged as an overrun, or is no overrun check required?",
        "ما نسبة الزيادة عن الكمية التعاقدية التي يجب عندها التنبيه بتجاوز الكمية، أم لا يلزم هذا الفحص؟",
        "the overrun threshold decides which items are flagged"), minimum=ZERO)
    # ---- Retention
    f["ret_rate"] = get_rule(fb, "retention.rate_pct", ask(
        "retention.rate_pct", "What retention percentage does the contract deduct from interim payments (cite the clause; 0 if none)?",
        "ما نسبة المحتجزات (ضمان الأعمال) التي يخصمها العقد من الدفعات المرحلية (اذكر البند؛ 0 إن لم توجد)؟", "retention line E"), kind="percent")
    f["ret_basis"] = get_rule(fb, "retention.basis", ask(
        "retention.basis", "Is retention deducted on each certificate's own increase in value (incremental) or recomputed on the value to date (cumulative)?",
        "هل تخصم المحتجزات من زيادة قيمة كل شهادة على حدة (incremental) أم يعاد حسابها على القيمة حتى تاريخه (cumulative)؟", "retention method"),
        kind="enum", choices=["cumulative", "incremental"])
    f["lim_type"] = get_rule(fb, "retention.limit.type", ask(
        "retention.limit.type", "What limit of retention does the contract set: a percentage of the contract sum to date, of the original contract sum, a fixed amount, or none?",
        "ما الحد الأقصى للمحتجزات في العقد: نسبة من قيمة العقد حتى تاريخه، أم من قيمة العقد الأصلية، أم مبلغ ثابت، أم لا يوجد حد؟",
        "the limit caps retention held"), kind="enum", choices=RETENTION_LIMIT_TYPES)
    if f["lim_type"] in ("pct_of_contract_sum_to_date", "pct_of_original_contract_sum"):
        f["lim_val"] = get_rule(fb, "retention.limit.value", ask(
            "retention.limit.value", "What percentage is the limit of retention?", "ما نسبة الحد الأقصى للمحتجزات؟", "limit of retention"), kind="percent")
    elif f["lim_type"] == "fixed_amount":
        f["lim_val"] = get_rule(fb, "retention.limit.value", ask(
            "retention.limit.value", "What fixed amount is the limit of retention?", "ما المبلغ الثابت للحد الأقصى للمحتجزات؟", "limit of retention"), minimum=ZERO)
    f["prev_retainable"] = None
    if f["ret_basis"] == "incremental":
        f["prev_ret"] = fb.get("retention.previous_retention_held", ask(
            "retention.previous_retention_held", "What retention was held on the last issued certificate?",
            "ما قيمة المحتجزات في آخر شهادة صادرة؟", "incremental retention adds to the previous retention held"), minimum=ZERO)
        if ret_cfg.get("previous_retainable_value") is not None:
            f["prev_retainable"] = fb.get("retention.previous_retainable_value", ask(
                "retention.previous_retainable_value", "What retainable value was certified on the last certificate?",
                "ما القيمة الخاضعة للمحتجزات في آخر شهادة؟", "base of the previous retention"), minimum=ZERO)
    f["mos_rate"] = None
    f["prev_mos"] = ZERO
    if cfg.get("materials_on_site"):
        f["mos_rate"] = get_rule(fb, "retention.materials_rate_pct", ask(
            "retention.materials_rate_pct", "What retention percentage applies to materials on site (it may differ from the rate on work)?",
            "ما نسبة المحتجزات على المواد الموردة للموقع (قد تختلف عن نسبة الأعمال)؟", "retention on stored materials"), kind="percent")
        if f["ret_basis"] == "incremental":
            f["prev_mos"] = fb.get("retention.previous_materials_value", ask(
                "retention.previous_materials_value", "What value of materials on site was on the last certificate?",
                "ما قيمة المواد بالموقع في آخر شهادة؟", "incremental retention on materials"), minimum=ZERO)
    # ---- Advance payment and VAT: each either applies with its Facts or is a sourced 'not_applied'
    f["adv"] = section(fb, "advance_payment", "Does the contract provide an advance payment? If yes, give the amount and its recovery clause; if not, confirm it does not apply.",
                       "هل ينص العقد على دفعة مقدمة؟ إن نعم فاذكر قيمتها وبند استردادها، وإن لا فأكد عدم انطباقها.")
    if f["adv"] == "applies":
        f["adv_amount"] = fb.get("advance_payment.amount", ask("advance_payment.amount", "What is the advance payment amount?", "ما قيمة الدفعة المقدمة؟"), minimum=ZERO)
        f["adv_mode"] = get_rule(fb, "advance_payment.recovery_rule.mode", ask(
            "advance_payment.recovery_rule.mode", "How is the advance recovered: a rate on the value above a threshold, or a rate on each certificate once a threshold is passed?",
            "كيف تسترد الدفعة المقدمة: نسبة من القيمة الزائدة عن حد معين، أم نسبة من كل شهادة بعد تجاوز الحد؟"), kind="enum", choices=ADVANCE_MODES)
        f["thr_base"] = fb.get("advance_payment.recovery_rule.threshold_base_amount", ask(
            "advance_payment.recovery_rule.threshold_base_amount", "On what base amount is the recovery threshold measured (for FIDIC, the Accepted Contract Amount less Provisional Sums)?",
            "ما المبلغ الأساسي الذي يقاس عليه حد بدء الاسترداد (في فيديك: المبلغ المقبول للعقد ناقص المبالغ الاحتياطية)؟"), minimum=ZERO)
        f["thr_pct"] = get_rule(fb, "advance_payment.recovery_rule.threshold_pct", ask(
            "advance_payment.recovery_rule.threshold_pct", "At what percentage of that base does recovery start?", "عند أي نسبة من هذا الأساس يبدأ الاسترداد؟"), kind="percent")
        f["adv_rate"] = get_rule(fb, "advance_payment.recovery_rule.rate_pct", ask(
            "advance_payment.recovery_rule.rate_pct", "What amortisation rate recovers the advance?", "ما نسبة الاستهلاك التي تسترد بها الدفعة المقدمة؟"), kind="percent")
        f["full_by"] = rule_or_not_applied(fb, "advance_payment.recovery_rule.full_recovery_by_pct", ask(
            "advance_payment.recovery_rule.full_recovery_by_pct", "Must the advance be fully recovered by a stated percentage of the base, or is there no such rule?",
            "هل يجب استرداد الدفعة المقدمة بالكامل عند نسبة محددة من الأساس، أم لا توجد هذه القاعدة؟"), kind="percent")
        if f["adv_mode"] == "rate_on_each_certificate_after_threshold":
            f["prev_rec"] = fb.get("advance_payment.previously_recovered", ask(
                "advance_payment.previously_recovered", "How much of the advance was recovered up to the last certificate?", "ما المسترد من الدفعة المقدمة حتى آخر شهادة؟"), minimum=ZERO)
            f["prev_adds"] = fb.get("advance_payment.previous_additions_value", ask(
                "advance_payment.previous_additions_value", "What value of other additions was on the last certificate?", "ما قيمة الإضافات الأخرى في آخر شهادة؟"), minimum=ZERO)
    f["vat"] = section(fb, "vat", "Is VAT added to the amount due under this contract? If yes, at what rate (cite it); if not, confirm it does not apply.",
                       "هل تضاف ضريبة القيمة المضافة على المبلغ المستحق؟ إن نعم فبأي نسبة (اذكر المرجع)، وإن لا فأكد عدم انطباقها.")
    if f["vat"] == "applies":
        f["vat_rate"] = fb.get("vat.rate_pct", ask("vat.rate_pct", "What VAT rate applies?", "ما نسبة ضريبة القيمة المضافة؟"), kind="percent")
    # ---- Every line record carries its own citation
    for key in RECORD_LISTS:
        for i, rec in enumerate(cfg.get(key) or []):
            rid = rec.get("id", i)
            check_source(fb, f"{key}[{rid}].source", rec.get("source"), f"Where is {key} line {rid} written (file and page / sheet / row)?",
                         f"أين ورد السطر {rid} من {key} (الملف والصفحة / الورقة / السطر)؟")
    for i, co in enumerate(cfg.get("change_orders") or []):
        if str(co.get("status", "")).upper() not in CO_STATUSES:
            _missing(fb, f"change_orders[{co.get('id', i)}].status", f"must be one of {sorted(CO_STATUSES)} ({co.get('status')!r})",
                     f"What is the status of change order {co.get('id', i)} in the change-order log?", f"ما حالة الأمر التغييري {co.get('id', i)} في سجل الأوامر التغييرية؟")
    for i, rel in enumerate(ret_cfg.get("releases") or []):
        check_source(fb, f"retention.releases[{i}].source", rel.get("source"), "Which clause or certificate triggers this retention release?",
                     "ما البند أو الشهادة التي يستحق بها هذا الإفراج عن المحتجزات؟")
    if cfg.get("contractor_application"):
        check_source(fb, "contractor_application.source", cfg["contractor_application"].get("source"),
                     "Which application (file and page) holds the Contractor's applied figures?", "ما طلب الدفع (الملف والصفحة) الذي يحوي أرقام المقاول؟")
    for i, a in enumerate(cfg.get("other_additions") or []):
        if not isinstance(a.get("retainable"), bool):
            _missing(fb, f"other_additions[{a.get('id', i)}].retainable", "must be stated as true or false",
                     f"Is retention deducted from addition {a.get('id', i)} under the contract?", f"هل تخصم المحتجزات من الإضافة {a.get('id', i)} وفق العقد؟")
    for i, mo in enumerate(cfg.get("materials_on_site") or []):
        if mo.get("eligible_pct") is None:
            _missing(fb, f"materials_on_site[{mo.get('id', i)}].eligible_pct", "is not stated",
                     f"What percentage of material {mo.get('id', i)} is eligible for payment under the contract?",
                     f"ما النسبة المستحقة الدفع من المادة {mo.get('id', i)} وفق العقد؟")
    # ---- Rounding stages (rule-type Facts, read only where the calculation reaches them)
    stages: dict[str, str | None] = {}
    lines = list(cfg.get("measured_items") or []) + list(cfg.get("variation_items") or [])
    if any(any(it.get(k) is not None for k in ("cumulative_qty", "previous_qty", "cumulative_pct", "previous_pct")) for it in lines):
        stages["line_amounts"] = read_stage(fb, "rounding", "line_amounts")
    if (f.get("ret_rate") not in (None, ZERO)) or cfg.get("materials_on_site") or f.get("adv") == "applies" or \
            any("pct_of_retention" in r for r in (ret_cfg.get("releases") or [])):
        stages["percentage_amounts"] = read_stage(fb, "rounding", "percentage_amounts")
    if CARRY in stages.values():
        stages["subtotals"] = read_stage(fb, "rounding", "subtotals")
    f["stages"] = stages
    f["checks"] = check_previous_certificate(fb, cfg)
    return fb, f


PREV_CHECKS = (
    # (field in previous_certificate, this certificate's fact path, what the previous certificate's figure is)
    ("net_cumulative_certified", "previous_certificates_total", "net cumulative certified (total earned less retention, advance and deductions)"),
    ("retention_held", "retention.previous_retention_held", "retention held"),
    ("retainable_value", "retention.previous_retainable_value", "retainable value"),
    ("advance_recovered_to_date", "advance_payment.previously_recovered", "advance recovered to date"),
)


def check_previous_certificate(fb: FactBook, cfg: dict[str, Any]) -> list[dict[str, Any]]:
    """Cross-check this certificate's 'less previous' figures against the previous certificate (and the list of
    previous payments) when they are supplied. A mismatch is a DOCUMENT_CONFLICT that shows both cited values; once the
    Engineer has ruled (an engineer-sourced fact on this certificate) the mismatch is reported, not asked again."""
    checks: list[dict[str, Any]] = []
    prev = cfg.get("previous_certificate")
    cands: list[tuple[str, str, Any, Any, str]] = []
    if isinstance(prev, dict):
        if check_source(fb, "previous_certificate.source", prev.get("source"), "Which previous certificate (file and page) is cross-checked?",
                        "ما الشهادة السابقة (الملف والصفحة) المطلوب مطابقتها؟"):
            for key, path, what in PREV_CHECKS:
                if prev.get(key) is not None:
                    cands.append((key, path, prev.get(key), prev.get("source"), f"the previous certificate's {what}"))
    pays = cfg.get("previous_payments")
    if isinstance(pays, list) and pays:
        total = ZERO
        ok = True
        for i, pmt in enumerate(pays):
            ok = check_source(fb, f"previous_payments[{pmt.get('id', i)}].source", pmt.get("source"), "Where is this payment recorded?",
                              "أين سجلت هذه الدفعة؟") and ok
            total += dec(pmt.get("amount"), f"previous_payments[{pmt.get('id', i)}].amount")
        if ok:
            srcs = "; ".join(source_text(p.get("source")) for p in pays)
            cands.append(("sum_of_previous_payments", "previous_certificates_total", str(total),
                          {"type": "document", "file": "previous payments", "locator": srcs}, f"the sum of {len(pays)} previous payments"))
    for key, path, other, other_src, what in cands:
        raw: Any = fb.cfg
        for part in path.split("."):
            raw = raw.get(part) if isinstance(raw, dict) else None
        if not isinstance(raw, dict) or ("value" not in raw and "statements" not in raw):
            continue  # the fact itself is missing: FactBook asks for it
        vals = statement_values(raw)
        if "statements" in raw and isinstance(raw.get("ruling"), dict):
            vals = statement_values(raw["ruling"])
        elif len({v for v, _ in vals}) != 1:
            continue  # this certificate states it twice with different figures: FactBook asks that conflict
        if not vals:
            continue
        mine = vals[0][0]
        theirs = dec(other, f"previous_certificate.{key}")
        src = (raw.get("ruling") or {}).get("source") if "statements" in raw and isinstance(raw.get("ruling"), dict) else (raw.get("source") or vals[0][1] or {})
        if mine == theirs:
            checks.append({"check": f"{path} vs {what}", "status": "MATCH", "value": str(mine), "previous_source": source_text(other_src)})
        elif src.get("type") == "engineer" and ruling_decides(raw.get("ruling") if "statements" in raw else raw,
                                                              {"previous_document": theirs}) is None:
            # The Engineer's figure applies only to the mismatch it decided (`decided.previous_document`).
            checks.append({"check": f"{path} vs {what}", "status": "MISMATCH_RULED_BY_ENGINEER", "this_certificate": str(mine),
                           "previous_document": str(theirs), "previous_source": source_text(other_src)})
        else:
            if src.get("type") == "engineer":
                checks.append({"check": f"{path} vs {what}", "status": "RULING_NOT_APPLIED", "this_certificate": str(mine),
                               "previous_document": str(theirs), "reason": ruling_decides(raw.get("ruling") if "statements" in raw else raw,
                                                                                         {"previous_document": theirs})})
            fb.missing.append(conflict(
                path, f"is {mine} on this certificate but {what} is {theirs}",
                f"'Less previous' does not agree with the previous certificate: this certificate uses {mine} ({source_text(src)}) but {what} is "
                f"{theirs} ({source_text(other_src)}). Which figure is correct (a certificate may be missing between them, or one figure is wrong)?",
                f"خصم الشهادات السابقة لا يطابق الشهادة السابقة: هذه الشهادة تستخدم {mine} ({source_text(src)}) بينما {theirs} ({source_text(other_src)}). أي الرقمين صحيح؟",
                [{"value": str(mine), "source": src}, {"value": str(theirs), "source": other_src}],
                why="the amount due depends on it"))
    return checks



def _cited_decimals(cfg: dict[str, Any]) -> int | None:
    raw = (cfg.get("rounding") or {}).get("minor_unit_decimals") if isinstance(cfg.get("rounding"), dict) else None
    v = raw.get("value") if isinstance(raw, dict) else None
    return int(v) if v is not None and str(v).isdigit() else None


def precheck(cfg: dict[str, Any], fb: FactBook) -> list[dict[str, Any]]:
    """Everything the documents already show without a rounding rule, computed before any question is asked:
    each line's own arithmetic (qty x rate = amount; previous + this period = to date), the change-order summary
    against the change-order register (double counting), the certificate's printed summary against its schedule and its
    own arithmetic. A difference larger than the printed precision is a DOCUMENT_CONFLICT (a transposed figure is never a
    rounding question); a smaller one is reported as PRESENTATION and never blocks."""
    findings: list[dict[str, Any]] = []
    decimals = _cited_decimals(cfg)
    for key in ("measured_items", "variation_items"):
        for it in cfg.get(key) or []:
            iid = str(it.get("id") or "")
            ruled_qty = is_engineer_ruled(it.get("cumulative_qty"))
            for k in ("unit_rate", "contract_qty", "previous_qty", "cumulative_qty", "previous_amount", "cumulative_amount",
                      "current_qty", "current_amount", "applied_cumulative_amount", "cumulative_pct", "previous_pct"):
                if isinstance(it.get(k), dict):  # a value the documents state twice (e.g. schedule and measurement sheet)
                    v = stated(fb, it[k], f"{key}[{iid}].{k}", f"What is the {k.replace('_', ' ')} of item {iid}?",
                               f"ما قيمة {k} للبند {iid}؟", impact="DECISIVE")
                    it[k] = None if v is None else str(v)
                    if k == "cumulative_qty" and ruled_qty:
                        it["_qty_ruled"] = True
            ln = {"rate": it.get("unit_rate"), "arithmetic_rulings": it.get("arithmetic_rulings")}
            for stage, alias in (("contract", None), ("previous", None), ("current", None), ("cumulative", "applied_cumulative_amount")):
                ln[f"{stage}_qty"] = it.get(f"{stage}_qty")
                ln[f"{stage}_amount"] = it.get(f"{stage}_amount") if it.get(f"{stage}_amount") is not None else (it.get(alias) if alias else None)
            if it.get("_qty_ruled"):
                ln["cumulative_qty"] = None  # the Engineer has already decided the quantity
            findings += line_arithmetic(fb, f"{key}[{iid}]", ln, it.get("source"), decimals=decimals, impact="DECISIVE")
    # Change orders: the summary line against the register.
    cos = cfg.get("change_orders") or []
    approved = [c for c in cos if str(c.get("status", "")).upper() == "APPROVED"]
    ids = [str(c.get("id")) for c in cos]
    for dup in sorted({i for i in ids if ids.count(i) > 1}):
        findings.append({"flag": "CHANGE_ORDER_LISTED_TWICE", "item": dup, "detail": f"change order {dup} appears {ids.count(dup)} times in the register"})
    seen: dict[tuple[str, str], str] = {}
    for c in approved:
        k = (str(statement_values(c.get("amount"))[0][0]) if statement_values(c.get("amount")) else "", " ".join(str(c.get("description") or "").lower().split()))
        if k[1] and k in seen and seen[k] != str(c.get("id")):
            findings.append({"flag": "POSSIBLE_DUPLICATE_CHANGE_ORDER", "item": f"{seen[k]}, {c.get('id')}", "detail": f"same amount {k[0]} and description"})
        seen.setdefault(k, str(c.get("id")))
    summ = cfg.get("change_order_summary")
    if isinstance(summ, dict):
        ssrc = summ.get("source")
        net_raw = summ.get("net_change")
        parts = [(summ.get(k), ssrc) for k in ("previous_period", "this_period") if summ.get(k) is not None]
        if net_raw is not None and len(parts) == 2:
            fnd = parts_vs_total(fb, "change_order_summary.net_change", "change-order summary: previous period + this period vs net change",
                                 {"value": net_raw, "source": ssrc}, parts, impact="DECISIVE", decimals=decimals, rounded_terms=1)
            if fnd:
                findings.append(fnd)
        reg_vals = [(statement_values(c.get("amount"))[0][0], c.get("source")) for c in approved if statement_values(c.get("amount"))]
        if net_raw is not None and len(reg_vals) == len(approved):
            res = sum_check(net_raw, [str(v) for v, _ in reg_vals], decimals=decimals, rounded_terms=1)
            if res is not None:
                diff = Decimal(res["difference"])
                doubled = [str(c.get("id")) for c, (v, _) in zip(approved, reg_vals) if v == abs(diff)]
                f = {"flag": "CHANGE_ORDER_DOUBLE_COUNTED" if doubled else "CHANGE_ORDER_SUMMARY_VS_REGISTER", "item": "change_order_summary",
                     "detail": f"summary net change {res['stated_total']} vs approved register {res['sum_of_parts']} (difference {diff})"
                               + (f"; the difference equals change order {doubled} counted twice" if doubled else ""), "difference": str(diff)}
                readings = [{"value": res["stated_total"], "reading": "net change by change orders as printed on the certificate summary"},
                            {"value": res["sum_of_parts"], "reading": f"sum of the {len(reg_vals)} approved change orders in the register"}]
                f["open"] = arithmetic_conflict(fb, "change_order_summary.net_change", f"Net change by change orders {res['stated_total']} differs from the "
                                                f"approved change-order register {res['sum_of_parts']}" + (f" (change order {doubled} appears counted twice)" if doubled else ""),
                                                ssrc, readings, impact="DECISIVE", at_stake=diff, ruling=summ.get("ruling"))
                if f["open"]:
                    fb.missing[-1]["question"]["options"][1]["source"] = {"type": "document", "file": "change-order register",
                                                                          "locator": "; ".join(source_text(s2) for _, s2 in reg_vals)[:400] or "register"}
                findings.append(f)
    # The certificate's own printed summary (Contractor's application): its arithmetic and its schedule.
    app = cfg.get("contractor_application")
    if isinstance(app, dict):
        asrc = app.get("source")
        v = {k: (statement_values(app.get(k))[0][0] if len(statement_values(app.get(k))) == 1 else None) for k in app if k != "source"}
        idents = (("contract_sum_to_date", ["original_contract_sum", "net_change_orders"], "+"),
                  ("earned_less_retention", ["gross_to_date", "retention_held"], "-"),
                  ("amount_due", ["earned_less_retention", "previous_certificates"], "-"),
                  ("balance_to_finish_incl_retention", ["contract_sum_to_date", "earned_less_retention"], "-"))
        for tot, (a, b), op in ((t, ps, o) for t, ps, o in idents):
            if v.get(tot) is None or v.get(a) is None or v.get(b) is None:
                continue
            calc = v[a] + v[b] if op == "+" else v[a] - v[b]
            if calc != v[tot]:
                findings.append({"flag": "APPLICATION_ARITHMETIC", "item": tot, "detail": f"{tot} printed {v[tot]} but {a} {op} {b} = {calc} (difference {v[tot] - calc})",
                                 "difference": str(v[tot] - calc), "source": source_text(asrc)})
        sched = [(it.get("cumulative_amount", it.get("applied_cumulative_amount")), it.get("source"))
                 for key in ("measured_items", "variation_items") for it in cfg.get(key) or []]
        mos_adds = any(cfg.get(k) for k in ("materials_on_site", "other_additions"))
        if app.get("gross_to_date") is not None and sched and all(a is not None for a, _ in sched) and not mos_adds:
            fnd = parts_vs_total(fb, "contractor_application.gross_to_date", "gross to date on the certificate summary vs the sum of its schedule lines",
                                 app.get("gross_to_date") if isinstance(app.get("gross_to_date"), dict) else {"value": app.get("gross_to_date"), "source": asrc},
                                 sched, impact="DECISIVE", decimals=decimals, rounded_terms=len(sched) + 1)
            if fnd:
                findings.append(fnd)
    return findings


def provisional_valuation(cfg: dict[str, Any], fb: FactBook) -> dict[str, Any]:
    """What can be valued before the open questions are answered: each line's exact quantity x rate (no rounding), with
    every line that carries an open question left blank. It is not a certificate."""
    pending = {str(m.get("field", "")).split(".arithmetic_rulings")[0] for m in fb.missing}
    rows, total, blank = [], ZERO, []
    for key in ("measured_items", "variation_items"):
        for it in cfg.get(key) or []:
            tag = f"{key}[{it.get('id')}]"
            q, r = statement_values(it.get("cumulative_qty")), statement_values(it.get("unit_rate"))
            if tag in pending or any(str(m.get("field", "")).startswith(tag) for m in fb.missing) or len(q) != 1 or len(r) != 1:
                rows.append({"item": str(it.get("id")), "cumulative_value": None, "pending": True})
                blank.append(str(it.get("id")))
                continue
            v = q[0][0] * r[0][0]
            total += v
            rows.append({"item": str(it.get("id")), "cumulative_value": str(v), "pending": False})
    return {"status": "PROVISIONAL", "note": "quantity x rate per line, unrounded; blank lines wait for an answer; not a certificate",
            "lines": rows, "valued_lines_total": str(total), "pending_lines": blank}


def certify(cfg: dict[str, Any], out_xlsx: Path) -> dict[str, Any]:
    fb, f = read_facts(cfg)
    findings = precheck(cfg, fb)
    if fb.missing:
        stop_with(fb, findings, provisional=provisional_valuation(cfg, fb))
    m: Money = f["money"]
    m.stages.update({k: v for k, v in f["stages"].items() if v is not None})
    cert = cfg.get("certificate") or {}
    original = m.q(f["original"])
    change_orders = cfg.get("change_orders") or []
    approved_cos = [co for co in change_orders if str(co.get("status", "")).upper() == "APPROVED"]
    unapproved_cos = [co for co in change_orders if str(co.get("status", "")).upper() != "APPROVED"]
    co_net = sum((m.q(dec(co.get("amount"), f"change_order {co.get('id')}.amount")) for co in approved_cos), ZERO)
    contract_to_date = original + co_net

    items: list[dict[str, Any]] = cfg.get("measured_items") or []
    var_items: list[dict[str, Any]] = cfg.get("variation_items") or []
    if not items and not var_items:
        raise gap("measured_items", "is empty", "Which measured or variation items does this application value (from the continuation sheet)?",
                  "ما البنود المقاسة أو التغييرية التي يقيّمها هذا المستخلص (من جدول التفاصيل)؟")
    overrun_pct = None if f["overrun_pct"] == NOT_APPLIED else f["overrun_pct"]

    rows: list[dict[str, Any]] = []
    flags: list[dict[str, Any]] = []
    item_discrepancies: list[dict[str, Any]] = []
    seen_ids: set[str] = set()
    co_ids_all = {str(c.get("id")) for c in change_orders}
    co_ids_ok = {str(c.get("id")) for c in approved_cos}
    for kind, src in (("MEASURED", items), ("VARIATION", var_items)):
        for it in src:
            iid = str(it.get("id") or "").strip()
            if not iid:
                raise gap(f"{kind.lower()}_items.id", "is missing on a line", "Every valued line needs its item number from the continuation sheet. Which item is this?",
                          "كل سطر مقيّم يحتاج رقم البند من جدول التفاصيل. ما رقم هذا البند؟")
            if iid in seen_ids:
                raise gap(f"{iid}.id", "is duplicated", f"Item id {iid} appears twice. Give each line a unique id (for example code plus line number).",
                          f"رقم البند {iid} مكرر. أعط كل سطر رقما فريدا (مثلا الكود مع رقم السطر).")
            seen_ids.add(iid)
            cum_q, cum_a, basis = _measured_value(it, "cumulative", m)
            if cum_a is None:
                raise gap(f"{iid}.cumulative_qty", "has no cumulative quantity, percentage or amount",
                          f"What cumulative quantity (or percentage / amount) is certified for item {iid}?",
                          f"ما الكمية التراكمية (أو النسبة / المبلغ) المعتمدة للبند {iid}؟")
            prev_q, prev_a, _ = _measured_value(it, "previous", m)
            if kind == "VARIATION" and it.get("change_order_id"):
                if str(it["change_order_id"]) not in co_ids_all:
                    flags.append({"type": "VARIATION_WITHOUT_CHANGE_ORDER", "item": iid, "detail": f"change_order_id {it['change_order_id']} not in change_orders"})
                elif str(it["change_order_id"]) not in co_ids_ok:
                    flags.append({"type": "VALUED_WORK_ON_UNAPPROVED_CHANGE", "item": iid, "detail": f"{it['change_order_id']} is not APPROVED; valued but must be confirmed before certifying"})
            cq = dec(it.get("contract_qty"), f"{iid}.contract_qty", required=False)
            rate = dec(it.get("unit_rate"), f"{iid}.unit_rate", required=False)
            if cum_q is not None and cq is not None and cq > 0 and overrun_pct is not None:
                ratio = cum_q / cq * HUNDRED
                if ratio > HUNDRED + overrun_pct:
                    flags.append({"type": "QUANTITY_OVERRUN", "item": iid, "detail": f"cumulative {cum_q} vs contract {cq} ({ratio.quantize(Decimal('0.01'))}% > {HUNDRED + overrun_pct}%)"})
            if prev_a is not None and cum_a < prev_a:
                flags.append({"type": "NEGATIVE_PERIOD_VALUE", "item": iid, "detail": f"cumulative {cum_a} below previous {prev_a} (remeasurement down or correction)"})
            applied = dec(it.get("applied_cumulative_amount"), f"{iid}.applied_cumulative_amount", required=False)
            if applied is not None and m.q(applied) != cum_a:
                hint = ""
                if cum_q is not None and rate:
                    implied_q = applied / rate
                    hint = f"; applied amount implies quantity {implied_q.normalize()} vs recorded {cum_q} (unrounded or mis-keyed quantity)"
                item_discrepancies.append({"item": iid, "applied": str(m.q(applied)), "certified": str(cum_a), "difference": str(cum_a - m.q(applied)), "detail": f"certified on {basis}{hint}"})
            rows.append({
                "kind": kind, "id": iid, "group": str(it.get("group") or ""), "description": str(it.get("description") or ""),
                "unit": str(it.get("unit") or ""), "contract_qty": cq, "unit_rate": rate, "basis": basis,
                "cum_qty": cum_q, "cum_amount": cum_a, "prev_qty": prev_q, "prev_amount": prev_a,
                "cum_pct": pct(it.get("cumulative_pct"), f"{iid}.cumulative_pct", required=False),
                "source": source_text(it.get("source")),
            })

    def pa(x: Decimal) -> Decimal:
        """A percentage amount per the cited stage (the stage is read whenever a non-zero percentage applies)."""
        return m.at("percentage_amounts", x) if "percentage_amounts" in m.stages else x

    def xpa(expr: str) -> str:
        return m.xl_at("percentage_amounts", expr) if "percentage_amounts" in m.stages else f"({expr})"

    def subx(expr: str) -> str:
        return m.xl_at("subtotals", expr) if "subtotals" in m.stages else f"({expr})"

    def sub(x: Decimal) -> Decimal:
        """A certificate subtotal (D1..D4): rounded or carried per the cited 'subtotals' stage, when that stage applies."""
        return m.at("subtotals", x) if "subtotals" in m.stages else x

    measured_to_date = sub(sum((r["cum_amount"] for r in rows if r["kind"] == "MEASURED"), ZERO))
    variations_to_date = sub(sum((r["cum_amount"] for r in rows if r["kind"] == "VARIATION"), ZERO))
    have_prev = all(r["prev_amount"] is not None for r in rows)
    work_prev = sum((r["prev_amount"] or ZERO for r in rows), ZERO) if have_prev else None

    mos_rows = []
    for mo in cfg.get("materials_on_site") or []:
        val = dec(mo.get("value"), f"materials_on_site {mo.get('id')}.value", allow_negative=False)
        elig = pct(mo.get("eligible_pct"), f"materials_on_site {mo.get('id')}.eligible_pct")
        mos_rows.append({"id": str(mo.get("id")), "description": str(mo.get("description") or ""), "value": m.q(val), "eligible_pct": elig,
                         "certified": pa(val * elig / HUNDRED), "source": source_text(mo.get("source"))})
    mos_to_date = sub(sum((x["certified"] for x in mos_rows), ZERO))
    adds = [{"id": str(a.get("id")), "description": str(a.get("description") or ""), "amount": m.q(dec(a.get("amount"), f"other_additions {a.get('id')}.amount")),
             "retainable": a["retainable"], "source": source_text(a.get("source"))} for a in (cfg.get("other_additions") or [])]
    adds_to_date = sum((a["amount"] for a in adds), ZERO)

    gross_to_date = m.q(measured_to_date + variations_to_date + mos_to_date + adds_to_date)  # line D is a certified amount

    # ---------------- Retention (contract rule is a Fact) ----------------
    ret_cfg = cfg.get("retention") or {}
    ret_rate: Decimal = f["ret_rate"]
    ret_basis: str = f["ret_basis"]
    mos_ret_rate: Decimal = f["mos_rate"] if f["mos_rate"] is not None else ZERO  # only used when materials_on_site is non-empty
    lim_type: str = f["lim_type"]
    if lim_type == "none":
        lim_amount = None
    elif lim_type == "fixed_amount":
        lim_amount = m.q(f["lim_val"])
    else:
        base = contract_to_date if lim_type == "pct_of_contract_sum_to_date" else original
        lim_amount = m.q(base * f["lim_val"] / HUNDRED)
    retainable_work = measured_to_date + variations_to_date + sum((a["amount"] for a in adds if a["retainable"]), ZERO)
    prev_mos = f["prev_mos"]
    if ret_basis == "cumulative":
        ret_raw = pa(retainable_work * ret_rate / HUNDRED) + (pa(mos_to_date * mos_ret_rate / HUNDRED) if mos_rows else ZERO)
        prev_ret = None
        prev_retainable = ZERO
    else:
        prev_ret = m.q(f["prev_ret"])
        prev_retainable = f["prev_retainable"]
        if prev_retainable is None:
            if work_prev is None:
                raise gap("retention.previous_retainable_value", "cannot be derived because some items have no previous quantity or amount",
                          "What retainable value was certified on the last certificate (needed because not every item shows its previous quantity)?",
                          "ما القيمة الخاضعة للمحتجزات في آخر شهادة (لأن بعض البنود لا تظهر كميتها السابقة)؟")
            prev_retainable = work_prev
        ret_raw = prev_ret + pa((retainable_work - prev_retainable) * ret_rate / HUNDRED) + (
            pa((mos_to_date - prev_mos) * mos_ret_rate / HUNDRED) if mos_rows else ZERO)
    ret_capped = ret_raw if lim_amount is None else min(ret_raw, lim_amount)
    ret_capped = max(ret_capped, ZERO)
    released = ZERO
    for rel in ret_cfg.get("releases") or []:
        if "pct_of_retention" in rel:
            released += pa(ret_capped * pct(rel.get("pct_of_retention"), "retention.releases.pct_of_retention") / HUNDRED)
        else:
            released += m.q(dec(rel.get("amount"), "retention.releases.amount", allow_negative=False))
    released = min(released, ret_capped)
    retention_held = m.q(ret_capped - released)  # line E is a certified amount
    if lim_amount is not None and ret_raw > lim_amount:
        flags.append({"type": "RETENTION_LIMIT_REACHED", "item": "retention", "detail": f"raw {ret_raw} capped at limit {lim_amount}"})

    # ---------------- Advance payment recovery ----------------
    adv_amount = ZERO
    adv_recovered = ZERO
    adv_detail: dict[str, Any] = {"applies": False}
    if f["adv"] == "applies":
        adv_amount = m.q(f["adv_amount"])
        mode = f["adv_mode"]
        thr_base = m.q(f["thr_base"])
        threshold = m.q(thr_base * f["thr_pct"] / HUNDRED)
        rate = f["adv_rate"]
        basis_val = measured_to_date + variations_to_date + adds_to_date  # advance itself, retention and MOS are excluded
        if mode == "rate_on_excess_over_threshold":
            adv_recovered = pa(max(ZERO, basis_val - threshold) * rate / HUNDRED)
        else:
            if work_prev is None:
                raise gap("measured_items.previous_qty", "is missing on some items although the advance is recovered on each certificate's own value",
                          "The advance is recovered on each certificate's own value. What previous quantity or amount applies to every item?",
                          "تسترد الدفعة المقدمة من قيمة كل شهادة. ما الكمية أو القيمة السابقة لكل بند؟")
            this_period = (measured_to_date + variations_to_date - work_prev) + (adds_to_date - f["prev_adds"])
            adv_recovered = m.q(f["prev_rec"]) + (pa(this_period * rate / HUNDRED) if basis_val > threshold else ZERO)
        full_by = None if f["full_by"] == NOT_APPLIED else f["full_by"]
        if full_by is not None and thr_base > 0 and basis_val >= m.q(thr_base * full_by / HUNDRED):
            adv_recovered = adv_amount
        adv_recovered = m.q(min(max(adv_recovered, ZERO), adv_amount))
        adv_detail = {"applies": True, "amount": str(adv_amount), "threshold": str(threshold), "recovered_to_date": str(adv_recovered),
                      "outstanding": str(adv_amount - adv_recovered), "mode": mode}

    deductions = [{"id": str(d.get("id")), "description": str(d.get("description") or ""), "amount": m.q(dec(d.get("amount"), f"deductions {d.get('id')}.amount", allow_negative=False)),
                   "source": source_text(d.get("source"))} for d in (cfg.get("deductions") or [])]
    deductions_to_date = sum((d["amount"] for d in deductions), ZERO)

    previous_certified = m.q(f["previous_certified"])
    earned_less_ret = gross_to_date - retention_held
    net_to_date = earned_less_ret - adv_recovered - deductions_to_date
    due = net_to_date - previous_certified
    balance_to_finish = contract_to_date - earned_less_ret
    vat_rate = f["vat_rate"] if f["vat"] == "applies" else None
    vat_amt = m.q(due * vat_rate / HUNDRED) if vat_rate is not None else ZERO
    if due < 0:
        flags.append({"type": "NEGATIVE_CERTIFICATE", "item": "amount_due", "detail": f"amount due {due}: Employer recovers from the Contractor (FIDIC 14.6 allows a negative or nil IPC)."})
    for co in unapproved_cos:
        flags.append({"type": "UNAPPROVED_CHANGE_EXCLUDED_FROM_CONTRACT_SUM", "item": str(co.get("id")), "detail": f"status {co.get('status')!r}"})

    # Contractor's application vs certified (discrepancy register)
    app = cfg.get("contractor_application") or {}
    lines_cert = {
        "gross_to_date": gross_to_date, "retention_held": retention_held, "earned_less_retention": earned_less_ret,
        "previous_certificates": previous_certified, "amount_due": due, "contract_sum_to_date": contract_to_date,
        "balance_to_finish_incl_retention": balance_to_finish,
    }
    discrepancies = []
    for k, v in app.items():
        if k == "source":
            continue
        claimed = dec(v, f"contractor_application.{k}", required=False)
        if k in lines_cert and claimed is not None and m.q(claimed) != lines_cert[k]:
            discrepancies.append({"line": k, "applied": str(m.q(claimed)), "certified": str(lines_cert[k]), "difference": str(lines_cert[k] - m.q(claimed))})

    # ---------------- Workbook with live formulas ----------------
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Valuation_Items"
    hdr = ["Kind", "Group", "Item", "Description", "Unit", "Contract Qty", "Unit Rate", "Previous Qty", "Previous Amount",
           "Cumulative Qty", "Cumulative Amount", "This Period Amount", "Basis", "Source"]
    ws.append(hdr)
    for c in range(1, len(hdr) + 1):
        ws.cell(1, c).font = FONT_HEADER
        ws.cell(1, c).fill = FILL_NAVY
    for i, r in enumerate(rows, start=2):
        prev_amt_cell: Any
        if r["basis"] == "qty_x_rate":
            cum_formula = "=" + m.xl_at("line_amounts", f"J{i}*G{i}")
        elif r["basis"] == "pct_of_item":
            cum_formula = "=" + m.xl_at("line_amounts", f"F{i}*G{i}*{r['cum_pct']}/100")
        else:
            cum_formula = float(r["cum_amount"])
        if r["prev_qty"] is not None:
            prev_amt_cell = "=" + m.xl_at("line_amounts", f"H{i}*G{i}")
        else:
            prev_amt_cell = float(r["prev_amount"]) if r["prev_amount"] is not None else None
        ws.append([
            r["kind"], r["group"], r["id"], r["description"], r["unit"],
            float(r["contract_qty"]) if r["contract_qty"] is not None else None,
            float(r["unit_rate"]) if r["unit_rate"] is not None else None,
            float(r["prev_qty"]) if r["prev_qty"] is not None else None,
            prev_amt_cell,
            float(r["cum_qty"]) if r["cum_qty"] is not None else None,
            cum_formula,
            f"=K{i}-I{i}" if r["prev_amount"] is not None else None,
            r["basis"], r["source"],
        ])
        for cc in (7, 9, 11, 12):
            ws.cell(i, cc).number_format = m.number_format
        ws.cell(i, 11).font = FONT_FORMULA
    last = len(rows) + 1
    auto_fit_columns(ws)

    wm = wb.create_sheet("Materials_On_Site")
    wm.append(["Ref", "Description", "Invoice / Assessed Value", "Eligible %", "Certified Value", "Source"])
    for c in range(1, 7):
        wm.cell(1, c).font = FONT_HEADER
        wm.cell(1, c).fill = FILL_NAVY
    for j, x in enumerate(mos_rows, start=2):
        wm.append([x["id"], x["description"], float(x["value"]), float(x["eligible_pct"]), "=" + xpa(f"C{j}*D{j}/100"), x["source"]])
    mos_last = len(mos_rows) + 1

    # Retention workings as live formulas (inputs in blue cells, rule from the contract)
    wrt = wb.create_sheet("Retention_Workings")
    retainable_adds = sum((a["amount"] for a in adds if a["retainable"]), ZERO)
    rw_rows: list[tuple[str, Any]] = [
        ("Retainable work to date (D1+D2+retainable additions)", f"=IPC_Summary!C5+IPC_Summary!C6+{retainable_adds}"),
        ("Previous retainable value", float(prev_retainable) if ret_basis == "incremental" else 0),
        ("Retention rate % on work", float(ret_rate)),
        ("Previous retention held", float(prev_ret) if prev_ret is not None else 0),
        ("Materials on site to date", "=IPC_Summary!C7"),
        ("Previous materials on site value", float(prev_mos) if ret_basis == "incremental" else 0),
        ("Retention rate % on materials", float(mos_ret_rate)),
    ]
    if ret_basis == "incremental":
        rw_rows.append(("Retention before limit", "=B5+" + xpa("(B2-B3)*B4/100") + "+" + (xpa("(B6-B7)*B8/100") if mos_rows else "0")))
    else:
        rw_rows.append(("Retention before limit", "=" + xpa("B2*B4/100") + "+" + (xpa("B6*B8/100") if mos_rows else "0")))
    rw_rows.append(("Retention limit", float(lim_amount) if lim_amount is not None else None))
    rw_rows.append(("Retention after limit", "=MAX(0,IF(ISBLANK(B10),B9,MIN(B9,B10)))"))
    rw_rows.append(("Released this certificate", float(released)))
    rw_rows.append(("RETENTION HELD", "=" + m.excel_round("B11-B12")))
    wrt.append(["Retention step", "Amount"])
    for c in (1, 2):
        wrt.cell(1, c).font = FONT_HEADER
        wrt.cell(1, c).fill = FILL_NAVY
    for label, val in rw_rows:
        wrt.append([label, val])
    auto_fit_columns(wrt)

    wsu = wb.create_sheet("IPC_Summary", 0)
    wsu.append(["Line", "Interim Payment Certificate", "Amount", "Rule / Source"])
    for c in range(1, 5):
        wsu.cell(1, c).font = FONT_HEADER
        wsu.cell(1, c).fill = FILL_NAVY
    lim_txt = "no limit" if lim_amount is None else f"limit {lim_type} = {lim_amount}"

    src_of = {row["field"]: source_text(row["source"]) for row in fb.ledger()}
    summary: list[tuple[str, str, Any, str]] = [
        ("A", "Original Contract Sum", float(original), src_of.get("contract.original_contract_sum", "")),
        ("B", "Net Change by Approved Change Orders", float(co_net), "; ".join(f"{c.get('id')}" for c in approved_cos)),
        ("C", "Contract Sum to Date (A+B)", "=C2+C3", ""),
        ("D1", "Measured Work to Date", "=" + subx(f"SUMIF(Valuation_Items!A2:A{max(last, 2)},\"MEASURED\",Valuation_Items!K2:K{max(last, 2)})"), "Valuation_Items"),
        ("D2", "Variation / Change-Order Work to Date", "=" + subx(f"SUMIF(Valuation_Items!A2:A{max(last, 2)},\"VARIATION\",Valuation_Items!K2:K{max(last, 2)})"), "Valuation_Items"),
        ("D3", "Materials on Site (eligible)", "=" + subx(f"SUM(Materials_On_Site!E2:E{max(mos_last, 2)})"), "Materials_On_Site"),
        ("D4", "Other Certified Additions", float(adds_to_date), "; ".join(a["id"] for a in adds)),
        ("D", "Gross Valuation to Date (D1..D4)", "=" + m.excel_round("SUM(C5:C8)"), ""),
        ("E", "Retention Held", "=Retention_Workings!B13", f"{ret_rate}% {ret_basis}; {lim_txt}; released {released}; {src_of.get('retention.rate_pct', '')}"),
        ("F", "Total Earned Less Retention (D-E)", "=C9-C10", ""),
        ("G1", "Advance Payment Recovered to Date", float(adv_recovered), adv_detail.get("mode", "no advance (sourced)")),
        ("G2", "Other Deductions to Date", float(deductions_to_date), "; ".join(d["id"] for d in deductions)),
        ("G3", "Net Cumulative Certified (F-G1-G2)", "=C11-C12-C13", ""),
        ("H", "Less Previous Certificates", float(previous_certified), src_of.get("previous_certificates_total", "")),
        ("I", "AMOUNT DUE THIS CERTIFICATE (G3-H)", "=C14-C15", "negative = recoverable from Contractor"),
        ("J", "VAT on Amount Due", "=" + m.excel_round(f"C16*{vat_rate}/100") if vat_rate is not None else 0, "VAT not applied (sourced)" if vat_rate is None else f"{vat_rate}%"),
        ("K", "Amount Due incl. VAT", "=C16+C17", ""),
        ("L", "Balance to Finish incl. Retention (C-F)", "=C4-C11", ""),
    ]
    for rr, (line, label, val, note) in enumerate(summary, start=2):
        wsu.append([line, label, val, note])
        wsu.cell(rr, 3).number_format = m.number_format
        wsu.cell(rr, 3).font = FONT_FORMULA_BOLD if line in ("C", "D", "F", "I", "K") else FONT_FORMULA
        if line in ("D", "F", "I"):
            for c in range(1, 5):
                wsu.cell(rr, c).fill = FILL_SECTION
    if due < 0:
        wsu.cell(16, 3).fill = FILL_ALERT
    auto_fit_columns(wsu)

    wr = wb.create_sheet("Flags_and_Discrepancies")
    wr.append(["Type", "Item", "Detail"])
    for c in range(1, 4):
        wr.cell(1, c).font = FONT_HEADER
        wr.cell(1, c).fill = FILL_NAVY
    for fl in flags:
        wr.append([fl["type"], fl["item"], fl["detail"]])
    for d in item_discrepancies:
        wr.append(["ITEM_APPLIED_VS_CERTIFIED", d["item"], f"applied {d['applied']} certified {d['certified']} difference {d['difference']} {d['detail']}"])
    for d in discrepancies:
        wr.append(["APPLIED_VS_CERTIFIED", d["line"], f"applied {d['applied']} certified {d['certified']} difference {d['difference']}"])
    auto_fit_columns(wr)
    add_provenance_sheet(wb, fb.ledger())

    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_xlsx))
    recalc = recalculate_and_verify_xlsx(out_xlsx)
    expected = {
        "C": contract_to_date, "D1": measured_to_date, "D2": variations_to_date, "D3": mos_to_date, "D": gross_to_date,
        "E": retention_held, "F": earned_less_ret, "G3": net_to_date, "I": due, "K": due + vat_amt, "L": balance_to_finish,
    }
    cells = {"C": ("IPC_Summary", "C4"), "D1": ("IPC_Summary", "C5"), "D2": ("IPC_Summary", "C6"), "D3": ("IPC_Summary", "C7"),
             "D": ("IPC_Summary", "C9"), "E": ("IPC_Summary", "C10"), "F": ("IPC_Summary", "C11"), "G3": ("IPC_Summary", "C14"), "I": ("IPC_Summary", "C16"),
             "K": ("IPC_Summary", "C18"), "L": ("IPC_Summary", "C19")}
    recon = reconcile_formulas(out_xlsx, expected, cells, m)

    return {
        "status": "ok",
        "certificate_number": str(cert.get("number") or ""),
        "currency": str(cert.get("currency") or ""),
        "certificate_workbook": str(out_xlsx),
        "original_contract_sum": str(original),
        "net_change_orders": str(co_net),
        "contract_sum_to_date": str(contract_to_date),
        "measured_work_to_date": str(measured_to_date),
        "variation_work_to_date": str(variations_to_date),
        "materials_on_site_to_date": str(mos_to_date),
        "other_additions_to_date": str(adds_to_date),
        "gross_valuation_to_date": str(gross_to_date),
        "retention": {
            "rate_pct": str(ret_rate), "basis": ret_basis, "limit_type": lim_type,
            "limit_amount": None if lim_amount is None else str(lim_amount),
            "previous_held": None if prev_ret is None else str(prev_ret), "computed_before_limit": str(ret_raw),
            "released_this_certificate": str(released), "held_to_date": str(retention_held),
        },
        "earned_less_retention": str(earned_less_ret),
        "advance_payment": adv_detail,
        "deductions_to_date": str(deductions_to_date),
        "net_cumulative_certified": str(net_to_date),
        "previous_certificates_total": str(previous_certified),
        "amount_due": str(due),
        "vat_on_amount_due": str(vat_amt),
        "amount_due_incl_vat": str(due + vat_amt),
        "balance_to_finish_incl_retention": str(balance_to_finish),
        "negative_certificate": due < 0,
        "rounding_stages": dict(m.stages),
        "previous_certificate_checks": f["checks"],
        "document_checks": findings,
        "flags": flags,
        "application_discrepancies": discrepancies,
        "item_discrepancies": item_discrepancies,
        "provenance": fb.ledger(),
        "formula_verification": recalc,
        "formula_reconciliation": recon,
    }


def main() -> None:
    ap = argparse.ArgumentParser(description="Certify an Interim Payment Certificate from a sourced valuation contract JSON.")
    ap.add_argument("--config-json", required=True)
    ap.add_argument("--out", required=True)
    args = ap.parse_args()
    run_engine(certify, load_config(args.config_json), Path(args.out))


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
