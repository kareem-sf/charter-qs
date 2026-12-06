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
import json
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_contract_ledger import ZeroAssumptionError, cite, dec, fail_closed, money_from_cfg, pct, reconcile_formulas  # noqa: E402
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


def run(cfg: dict[str, Any], out_xlsx: Path) -> dict[str, Any]:
    m = money_from_cfg(cfg)
    contract = cfg.get("contract") or {}
    original = dec(contract.get("original_contract_sum"), "contract.original_contract_sum", allow_negative=False)
    if original == 0:
        raise ZeroAssumptionError("contract.original_contract_sum must be greater than zero.")

    cont = cfg.get("contingency")
    cont_amt = None
    if cont is not None:
        if cont.get("amount") is not None:
            cont_amt = m.q(dec(cont.get("amount"), "contingency.amount", allow_negative=False))
        else:
            cont_amt = m.q(original * pct(cont.get("pct_of_contract"), "contingency.pct_of_contract") / HUNDRED)

    doa = []
    for d in cfg.get("delegated_authority") or []:
        unlimited = bool(d.get("unlimited"))
        lim = None if unlimited else dec(d.get("max_single_change"), f"delegated_authority.{d.get('role')}.max_single_change", allow_negative=False)
        doa.append({"role": str(d.get("role")), "limit": lim, "source": cite(d)})
    doa.sort(key=lambda r: (r["limit"] is None, r["limit"] or ZERO))
    rank = {d["role"]: i for i, d in enumerate(doa)}
    doa_by_role = {d["role"]: d for d in doa}
    growth_cfg = cfg.get("cumulative_growth_limit_pct")
    growth_limit = None if growth_cfg is None else pct(growth_cfg.get("value"), "cumulative_growth_limit_pct.value")
    escalations = []
    for e in cfg.get("escalation_rules") or []:
        cond = str(e.get("condition") or "")
        if cond not in ("cumulative_exceeds_contingency", "changes_completion_date"):
            raise ZeroAssumptionError("escalation_rules[].condition must be 'cumulative_exceeds_contingency' or 'changes_completion_date'.")
        if str(e.get("role")) not in rank:
            raise ZeroAssumptionError(f"escalation role '{e.get('role')}' is not in delegated_authority.")
        escalations.append({"condition": cond, "role": str(e.get("role")), "source": cite(e)})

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
            raise ZeroAssumptionError(f"change request id '{cid}' is duplicated.")
        seen.add(cid)
        status = str(cr.get("status") or "").upper()
        if status not in STATUSES:
            raise ZeroAssumptionError(f"change request {cid}: status must be one of {sorted(STATUSES)}.")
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
                e["condition"] == "changes_completion_date" and (cr.get("time_impact_days") or 0) != 0)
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
                     "days": cr.get("time_impact_days"), "source": cite(cr)})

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
    growth = ((approved / original) * HUNDRED).quantize(Decimal("0.01"))
    growth_with_pending = (((approved + pending) / original) * HUNDRED).quantize(Decimal("0.01"))
    cont_remaining = None if cont_amt is None else cont_amt - approved
    if cont_remaining is not None:
        if cont_remaining < 0:
            flags.append({"type": "CONTINGENCY_EXHAUSTED", "item": "CONTINGENCY", "detail": f"approved changes {approved} exceed contingency {cont_amt} by {-cont_remaining}"})
        elif pending > cont_remaining:
            flags.append({"type": "PENDING_EXCEEDS_CONTINGENCY", "item": "CONTINGENCY", "detail": f"pending {pending} vs remaining contingency {cont_remaining}"})
    if growth_limit is not None:
        if growth > growth_limit:
            flags.append({"type": "CUMULATIVE_GROWTH_LIMIT_BREACH", "item": "CONTRACT", "detail": f"approved growth {growth}% above limit {growth_limit}% ({cite(growth_cfg)})"})
        elif growth_with_pending > growth_limit:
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
        ("Original contract sum", float(original), cite(contract)),
        ("Employer contingency", None if cont_amt is None else float(cont_amt), "" if cont is None else cite(cont)),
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
        "formula_verification": recalc,
        "formula_reconciliation": recon,
    }


def main() -> None:
    ap = argparse.ArgumentParser(description="Employer change control board: contingency, authority and growth governance.")
    ap.add_argument("--config-json", required=True)
    ap.add_argument("--out", required=True)
    args = ap.parse_args()
    cfg = json.loads(Path(args.config_json).read_text(encoding="utf-8-sig"))
    try:
        res = run(cfg, Path(args.out))
    except ZeroAssumptionError as exc:
        fail_closed(str(exc))
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
