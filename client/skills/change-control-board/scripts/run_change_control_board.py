#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""Employer Change Control Board: contingency drawdown, delegated-authority and contract-growth governance.

Processes the change-request register in decision order, draws approved changes against the employer's contingency,
tests every approval against the cited delegation-of-authority matrix, flags split approvals, pending exposure and
cumulative growth limits, and writes a live-formula register reconciled in LibreOffice against the Decimal engine.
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
    NOT_APPLIED, FactBook, add_provenance_sheet, ask, check_source, dec, gap, load_config, money_from_facts, reconcile_formulas,
    rule_or_not_applied, run_engine, source_text,
)
from qs_excel_engine import FILL_ALERT, FILL_NAVY, FONT_FORMULA, FONT_FORMULA_BOLD, FONT_HEADER, auto_fit_columns, recalculate_and_verify_xlsx  # noqa: E402

ZERO = Decimal("0")
HUNDRED = Decimal("100")
STATUSES = {"APPROVED", "PENDING", "REJECTED", "WITHDRAWN"}
BOARD = "ABOVE_DELEGATED_LIMITS"


def _hdr(ws: Any, headers: list[str]) -> None:
    ws.append(headers)
    for c in range(1, len(headers) + 1):
        ws.cell(1, c).font = FONT_HEADER
        ws.cell(1, c).fill = FILL_NAVY


def read_facts(cfg: dict[str, Any]) -> tuple[FactBook, dict[str, Any]]:
    """Read the employer's governance Facts and validate every record's citation before any decision."""
    fb = FactBook(cfg)
    f: dict[str, Any] = {"money": money_from_facts(fb)}
    f["original"] = fb.get("contract.original_contract_sum", ask(
        "contract.original_contract_sum", "What is the original contract sum at award?", "ما قيمة العقد الأصلية عند الترسية؟", "base of contingency and growth"),
        minimum=Decimal("0.01"))
    f["cont_basis"] = fb.get("contingency.basis", ask(
        "contingency.basis", "How was the employer's change contingency approved at award: a fixed amount, a percentage of the original contract sum, or no contingency?",
        "كيف اعتمد احتياطي التغييرات عند الترسية: مبلغ ثابت، أم نسبة من قيمة العقد الأصلية، أم لا يوجد احتياطي؟", "contingency drawdown and escalation"),
        kind="enum", choices=["amount", NOT_APPLIED, "pct_of_original_contract_sum"])
    if f["cont_basis"] == "amount":
        f["cont_value"] = fb.get("contingency.value", ask("contingency.value", "What contingency amount was approved?", "ما مبلغ الاحتياطي المعتمد؟"), minimum=ZERO)
    elif f["cont_basis"] == "pct_of_original_contract_sum":
        f["cont_value"] = fb.get("contingency.value", ask(
            "contingency.value", "What contingency percentage of the original contract sum was approved for this project (a policy's 'generally' figure must be confirmed)?",
            "ما نسبة الاحتياطي المعتمدة من قيمة العقد الأصلية لهذا المشروع (النسبة 'العامة' في السياسة يجب تأكيدها)؟"), kind="percent")
    f["growth_limit"] = rule_or_not_applied(fb, "cumulative_growth_limit_pct", ask(
        "cumulative_growth_limit_pct", "Is there a statutory or policy cap on cumulative change orders as a percentage of the original contract sum? Give it, or confirm there is none.",
        "هل يوجد سقف قانوني أو تنظيمي لمجموع الأوامر التغييرية كنسبة من قيمة العقد الأصلية؟ اذكره أو أكد عدم وجوده.", "growth cap decides breach flags"), kind="percent")
    doa = cfg.get("delegated_authority")
    if not doa:
        fb.missing.append(gap("delegated_authority", "is empty", "Which roles may approve change orders, and up to what single-change limit (from the delegation-of-authority policy)?",
                              "ما الأدوار المخولة باعتماد الأوامر التغييرية وما الحد الأقصى لكل أمر (من سياسة تفويض الصلاحيات)؟").missing[0])
    for i, d in enumerate(doa or []):
        check_source(fb, f"delegated_authority[{d.get('role', i)}].source", d.get("source"), f"Where is the approval limit of role {d.get('role', i)} written?",
                     f"أين ورد حد اعتماد الدور {d.get('role', i)}؟")
        if not d.get("unlimited") and d.get("max_single_change") is None:
            fb.missing.append(gap(f"delegated_authority[{d.get('role', i)}].max_single_change", "is not stated",
                                  f"What is the maximum single change role {d.get('role', i)} may approve (or is it unlimited)?",
                                  f"ما أقصى قيمة لأمر تغييري واحد يعتمده الدور {d.get('role', i)} (أم صلاحيته مفتوحة)؟").missing[0])
    if "escalation_rules" not in cfg:
        fb.missing.append(gap("escalation_rules", "is not stated (use an empty list only when the policy has none)",
                              "Does the policy escalate a change to a higher authority, for example when cumulative changes exceed the contingency or when the completion date changes?",
                              "هل تنص السياسة على رفع الاعتماد لسلطة أعلى، مثلا عند تجاوز مجموع التغييرات للاحتياطي أو عند تغيير تاريخ الإنجاز؟").missing[0])
    for i, e in enumerate(cfg.get("escalation_rules") or []):
        check_source(fb, f"escalation_rules[{i}].source", e.get("source"), "Where is this escalation rule written?", "أين وردت قاعدة رفع الاعتماد هذه؟")
    time_rule = any(str(e.get("condition")) == "changes_completion_date" for e in cfg.get("escalation_rules") or [])
    for i, cr in enumerate(cfg.get("change_requests") or []):
        cid = cr.get("id", i)
        check_source(fb, f"change_requests[{cid}].source", cr.get("source"), f"Where is change request {cid} recorded (log, pay application, minutes)?",
                     f"أين ورد طلب التغيير {cid} (السجل، طلب الدفع، المحضر)؟")
        if time_rule and cr.get("time_impact_days") is None:
            fb.missing.append(gap(f"change_requests[{cid}].time_impact_days", "is not stated although completion-date changes escalate approval",
                                  f"Does change request {cid} change the completion date? Give the days (0 if none).",
                                  f"هل يغير طلب التغيير {cid} تاريخ الإنجاز؟ اذكر عدد الأيام (0 إن لم يغير).").missing[0])
    return fb, f


def run(cfg: dict[str, Any], out_xlsx: Path) -> dict[str, Any]:
    fb, facts = read_facts(cfg)
    fb.require_complete()
    m = facts["money"]
    original = facts["original"]
    cont_amt = None
    if facts["cont_basis"] == "amount":
        cont_amt = m.q(facts["cont_value"])
    elif facts["cont_basis"] == "pct_of_original_contract_sum":
        cont_amt = m.q(original * facts["cont_value"] / HUNDRED)
    src_of = {row["field"]: source_text(row["source"]) for row in fb.ledger()}

    doa = []
    for d in cfg.get("delegated_authority") or []:
        unlimited = bool(d.get("unlimited"))
        lim = None if unlimited else dec(d.get("max_single_change"), f"delegated_authority.{d.get('role')}.max_single_change", allow_negative=False)
        doa.append({"role": str(d.get("role")), "limit": lim, "source": source_text(d.get("source"))})
    doa.sort(key=lambda r: (r["limit"] is None, r["limit"] or ZERO))
    rank = {d["role"]: i for i, d in enumerate(doa)}
    doa_by_role = {d["role"]: d for d in doa}
    growth_limit = None if facts["growth_limit"] == NOT_APPLIED else facts["growth_limit"]
    escalations = []
    for e in cfg.get("escalation_rules") or []:
        cond = str(e.get("condition") or "")
        if cond not in ("cumulative_exceeds_contingency", "changes_completion_date"):
            raise gap("escalation_rules[].condition", f"is not a supported condition ({cond!r})",
                      "Which escalation does the policy state: cumulative changes above the contingency, or a change to the completion date?",
                      "ما قاعدة رفع الاعتماد في السياسة: تجاوز مجموع التغييرات للاحتياطي، أم تغيير تاريخ الإنجاز؟")
        if str(e.get("role")) not in rank:
            raise gap(f"escalation_rules[{cond}].role", f"'{e.get('role')}' is not in delegated_authority",
                      f"Which delegated-authority role receives the '{cond}' escalation?", f"ما الدور المفوض الذي يرفع إليه الاعتماد في حالة '{cond}'؟")
        if cond == "cumulative_exceeds_contingency" and cont_amt is None:
            raise gap("contingency.basis", "is 'not_applied' but an escalation rule depends on the contingency",
                      "The policy escalates when changes exceed the contingency, but no contingency is recorded. What contingency was approved?",
                      "تنص السياسة على رفع الاعتماد عند تجاوز الاحتياطي، لكن لا يوجد احتياطي مسجل. ما الاحتياطي المعتمد؟")
        escalations.append({"condition": cond, "role": str(e.get("role")), "source": source_text(e.get("source"))})

    def required_role(amount: Decimal) -> str:
        for d in doa:
            if d["limit"] is None or abs(amount) <= d["limit"]:
                return d["role"]
        return BOARD

    def higher(a: str, b: str) -> str:
        if a == BOARD or b == BOARD:
            return BOARD
        return a if rank.get(a, -1) >= rank.get(b, -1) else b

    flags: list[dict[str, Any]] = []
    rows = []
    seen: set[str] = set()
    running = ZERO
    for cr in cfg.get("change_requests") or []:
        cid = str(cr.get("id"))
        if cid in seen:
            raise gap(f"{cid}.id", "is duplicated", f"Change request id {cid} appears twice. Give each change a unique id.", f"رقم طلب التغيير {cid} مكرر. أعط كل تغيير رقما فريدا.")
        seen.add(cid)
        status = str(cr.get("status") or "").upper()
        if status not in STATUSES:
            raise gap(f"{cid}.status", f"must be one of {sorted(STATUSES)}", f"Is change request {cid} approved, pending, rejected or withdrawn?",
                      f"هل طلب التغيير {cid} معتمد، أم معلق، أم مرفوض، أم مسحوب؟")
        val = dec(cr.get("pqs_valued_amount"), f"{cid}.pqs_valued_amount", required=status in ("APPROVED", "PENDING"))
        val = ZERO if val is None else m.q(val)
        quote = dec(cr.get("contractor_quoted_amount"), f"{cid}.contractor_quoted_amount", required=False)
        if quote is not None and m.q(quote) > val and status in ("APPROVED", "PENDING"):
            flags.append({"type": "QUOTE_ABOVE_VALUATION", "item": cid, "detail": f"contractor {m.q(quote)} vs PQS {val} (gap {m.q(quote) - val})"})
        if status in ("APPROVED", "PENDING"):
            running += val
        approver = str(cr.get("approved_by_role") or "")
        need = required_role(val) if doa else ""
        reasons = [] if not need else [f"value {abs(val)}"]
        for e in escalations:
            hit = (e["condition"] == "cumulative_exceeds_contingency" and cont_amt is not None and status in ("APPROVED", "PENDING") and running > cont_amt) or (
                e["condition"] == "changes_completion_date" and dec(cr.get("time_impact_days"), f"{cid}.time_impact_days") != 0)
            if hit:
                need = higher(need, e["role"])
                reasons.append(f"{e['condition']} ({e['source']})")
        if status == "APPROVED" and doa:
            if not approver:
                flags.append({"type": "APPROVER_NOT_RECORDED", "item": cid, "detail": f"required authority {need} ({'; '.join(reasons)})"})
            elif approver not in doa_by_role:
                flags.append({"type": "UNKNOWN_APPROVER", "item": cid, "detail": f"approved by '{approver}', not in the delegation matrix; required {need}"})
            elif need == BOARD or rank[approver] < rank[need]:
                flags.append({"type": "AUTHORITY_EXCEEDED", "item": cid, "detail": f"approved by {approver}; required {need} ({'; '.join(reasons)})"})
        rows.append({"id": cid, "title": cr.get("title", ""), "status": status, "value": val, "quote": quote, "approver": approver, "required": need,
                     "cause": str(cr.get("cause") or "UNSPECIFIED"), "scope_ref": str(cr.get("scope_ref") or ""),
                     "days": cr.get("time_impact_days"), "source": source_text(cr.get("source"))})

    # Split approvals: same scope reference, same approver, each within the approver's limit but together above it.
    groups: dict[tuple[str, str], list[dict[str, Any]]] = {}
    for r in rows:
        if r["status"] == "APPROVED" and r["scope_ref"]:
            groups.setdefault((r["scope_ref"], r["approver"]), []).append(r)
    for (scope, approver), grp in groups.items():
        if len(grp) > 1 and approver in doa_by_role and doa_by_role[approver]["limit"] is not None:
            tot = sum((abs(g["value"]) for g in grp), ZERO)
            lim = doa_by_role[approver]["limit"]
            if all(abs(g["value"]) <= lim for g in grp) and tot > lim:
                flags.append({"type": "POSSIBLE_SPLIT_CHANGE", "item": ", ".join(g["id"] for g in grp),
                              "detail": f"scope {scope}: {len(grp)} approvals by {approver} total {tot} above its limit {lim}; required {required_role(tot)}"})

    approved = m.q(sum((r["value"] for r in rows if r["status"] == "APPROVED"), ZERO))
    pending = m.q(sum((r["value"] for r in rows if r["status"] == "PENDING"), ZERO))
    revised = original + approved
    # Compared with the cap unrounded: rounding a percentage before a limit test would decide a breach by display precision.
    growth_exact = approved / original * HUNDRED
    growth_with_pending_exact = (approved + pending) / original * HUNDRED
    growth = growth_exact.quantize(Decimal("0.01"))
    growth_with_pending = growth_with_pending_exact.quantize(Decimal("0.01"))
    cont_remaining = None if cont_amt is None else cont_amt - approved
    if cont_remaining is not None:
        if cont_remaining < 0:
            flags.append({"type": "CONTINGENCY_EXHAUSTED", "item": "CONTINGENCY", "detail": f"approved changes {approved} exceed contingency {cont_amt} by {-cont_remaining}"})
        elif pending > cont_remaining:
            flags.append({"type": "PENDING_EXCEEDS_CONTINGENCY", "item": "CONTINGENCY", "detail": f"pending {pending} vs remaining contingency {cont_remaining}"})
    if growth_limit is not None:
        if growth_exact > growth_limit:
            flags.append({"type": "CUMULATIVE_GROWTH_LIMIT_BREACH", "item": "CONTRACT", "detail": f"approved growth {growth_exact.normalize()}% above limit {growth_limit}% ({src_of.get('cumulative_growth_limit_pct', '')})"})
        elif growth_with_pending_exact > growth_limit:
            flags.append({"type": "PENDING_WOULD_BREACH_GROWTH_LIMIT", "item": "CONTRACT", "detail": f"growth incl. pending {growth_with_pending}% above limit {growth_limit}%"})
    by_cause: dict[str, Decimal] = {}
    for r in rows:
        if r["status"] == "APPROVED":
            by_cause[r["cause"]] = by_cause.get(r["cause"], ZERO) + r["value"]

    # ---------------- Workbook ----------------
    wb = openpyxl.Workbook()
    wr = wb.active
    wr.title = "Change_Register"
    _hdr(wr, ["Change", "Title", "Status", "Cause", "Scope Ref", "PQS Value", "Contractor Quote", "Approved By", "Required Authority",
              "Approved Value", "Cumulative Approved", "Contingency Remaining", "Time Impact (days)", "Source"])
    for j, r in enumerate(rows, start=2):
        wr.append([r["id"], r["title"], r["status"], r["cause"], r["scope_ref"], float(r["value"]), None if r["quote"] is None else float(r["quote"]),
                   r["approver"], r["required"], f"=IF(C{j}=\"APPROVED\",F{j},0)", f"=SUM($J$2:J{j})",
                   None if cont_amt is None else f"=Summary!$B$3-K{j}", r["days"], r["source"]])
        for c in (6, 7, 10, 11, 12):
            wr.cell(j, c).number_format = m.number_format
        wr.cell(j, 11).font = FONT_FORMULA
    last = max(len(rows) + 1, 2)
    auto_fit_columns(wr)

    wd = wb.create_sheet("Delegated_Authority")
    _hdr(wd, ["Role", "Max Single Change", "Source"])
    for d in doa:
        wd.append([d["role"], "unlimited" if d["limit"] is None else float(d["limit"]), d["source"]])
    auto_fit_columns(wd)

    ws = wb.create_sheet("Summary", 0)
    _hdr(ws, ["Measure", "Amount", "Note"])
    summary = [
        ("Original contract sum", float(original), src_of.get("contract.original_contract_sum", "")),
        ("Employer contingency", None if cont_amt is None else float(cont_amt), src_of.get("contingency.value", src_of.get("contingency.basis", ""))),
        ("Approved changes", f"=SUMIF(Change_Register!C2:C{last},\"APPROVED\",Change_Register!F2:F{last})", ""),
        ("Revised contract sum", "=B2+B4", ""),
        ("Contingency remaining", None if cont_amt is None else "=B3-B4", ""),
        ("Pending changes (exposure)", f"=SUMIF(Change_Register!C2:C{last},\"PENDING\",Change_Register!F2:F{last})", ""),
        ("Contingency after pending", None if cont_amt is None else "=B6-B7", "negative = budget virement needed"),
        ("Contract growth % (approved)", "=ROUND(B4/B2*100,2)", ""),
        ("Contract growth % incl. pending", "=ROUND((B4+B7)/B2*100,2)", "" if growth_limit is None else f"limit {growth_limit}%"),
    ]
    for rr, (lbl, val, note) in enumerate(summary, start=2):
        ws.append([lbl, val, note])
        ws.cell(rr, 2).number_format = m.number_format if rr < 9 else "0.00"
        ws.cell(rr, 2).font = FONT_FORMULA_BOLD if rr in (5, 6) else FONT_FORMULA
    if cont_amt is not None:
        for j in range(2, len(rows) + 2):
            if cont_amt - sum((r["value"] for r in rows[: j - 1] if r["status"] == "APPROVED"), ZERO) < 0:
                wr.cell(j, 12).fill = FILL_ALERT
    auto_fit_columns(ws)

    wf = wb.create_sheet("Flags")
    _hdr(wf, ["Type", "Item", "Detail"])
    for f in flags:
        wf.append([f["type"], f["item"], f["detail"]])
    auto_fit_columns(wf)
    add_provenance_sheet(wb, fb.ledger())

    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_xlsx))
    recalc = recalculate_and_verify_xlsx(out_xlsx)
    expected = {"APPROVED": approved, "REVISED": revised, "PENDING": pending, "GROWTH": growth, "GROWTH_P": growth_with_pending}
    cells = {"APPROVED": ("Summary", "B4"), "REVISED": ("Summary", "B5"), "PENDING": ("Summary", "B7"), "GROWTH": ("Summary", "B9"), "GROWTH_P": ("Summary", "B10")}
    if cont_amt is not None:
        expected.update({"CONT_REM": cont_remaining, "CONT_AFTER_P": cont_remaining - pending})
        cells.update({"CONT_REM": ("Summary", "B6"), "CONT_AFTER_P": ("Summary", "B8")})
    recon = reconcile_formulas(out_xlsx, expected, cells, m)

    return {
        "status": "ok",
        "change_register_workbook": str(out_xlsx),
        "original_contract_sum": str(original),
        "contingency": None if cont_amt is None else str(cont_amt),
        "approved_changes": str(approved),
        "pending_changes": str(pending),
        "revised_contract_sum": str(revised),
        "contingency_remaining": None if cont_remaining is None else str(cont_remaining),
        "contingency_after_pending": None if cont_remaining is None else str(cont_remaining - pending),
        "contract_growth_pct": str(growth),
        "contract_growth_incl_pending_pct": str(growth_with_pending),
        "growth_limit_pct": None if growth_limit is None else str(growth_limit),
        "growth_limit_headroom": None if growth_limit is None else str(m.q(original * growth_limit / HUNDRED) - approved),
        "required_authority": {r["id"]: r["required"] for r in rows if doa},
        "approved_by_cause": {k: str(m.q(v)) for k, v in sorted(by_cause.items())},
        "pending_required_authority": {r["id"]: r["required"] for r in rows if r["status"] == "PENDING" and doa},
        "flags": flags,
        "provenance": fb.ledger(),
        "formula_verification": recalc,
        "formula_reconciliation": recon,
    }


def main() -> None:
    ap = argparse.ArgumentParser(description="Employer change control board: contingency, authority and growth governance.")
    ap.add_argument("--config-json", required=True)
    ap.add_argument("--out", required=True)
    args = ap.parse_args()
    run_engine(run, load_config(args.config_json), Path(args.out))


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
