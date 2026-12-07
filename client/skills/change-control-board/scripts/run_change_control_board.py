#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""Employer Change Control Board: contingency drawdown, delegated-authority and contract-growth governance.

Processes the change-request register in decision order, draws approved changes against the employer's contingency,
tests every approval against the cited delegation-of-authority matrix, flags split approvals, pending exposure and
cumulative growth limits, and writes a live-formula register reconciled in LibreOffice against the Decimal engine.

Delegation of authority is read as cited facts, two ways:
- authority ceilings (each role's `max_single_change`, "X or less shall be approved by ..."): the lowest role whose
  ceiling covers the value is required, a higher role may approve;
- value bands (any role states `min_single_change`, "between 15,000 and 50,000"): a change must fall in exactly one
  band. A value in a GAP between bands, or in an OVERLAP of bands held by different roles, is a DOCUMENT_CONFLICT
  question that shows the cited bands; the engine never picks. A value exactly on a band edge needs the band's
  `min_inclusive` / `max_inclusive` (the words "or less", "exceeding", "between") and is asked when not stated.
  The Engineer's ruling is recorded on the change as `required_authority_ruling` {"value": role, "source": ...}.
Every band and escalation rule is a rule-type record: it must cite the words of the policy (clause locator or
`quote`), never a figure on a log. Scope escalations (`material_scope_change`, `out_of_project_scope`) need a cited
`scope_classification` on every live change; out-of-project-scope work is flagged even when approved. A sourced
`near_limit_band_pct` (or a sourced `not_applied`) flags approvals just under the approver's limit and groups of
them sharing a scope reference or approval date as possible split changes.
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
    NOT_APPLIED, FactBook, NeedsEngineer, add_provenance_sheet, ask, begin, check_rule_record, check_source, conflict, dec, gap, get_rule,
    load_config, money_from_facts, reconcile_formulas, rule_or_not_applied, run_engine, source_text, stated, stop_with,
)
from qs_rule_facts import ruling_decides  # noqa: E402
from qs_excel_engine import FILL_ALERT, FILL_NAVY, FONT_FORMULA, FONT_FORMULA_BOLD, FONT_HEADER, auto_fit_columns, recalculate_and_verify_xlsx  # noqa: E402

ZERO = Decimal("0")
HUNDRED = Decimal("100")
STATUSES = {"APPROVED", "PENDING", "REJECTED", "WITHDRAWN"}
BOARD = "ABOVE_DELEGATED_LIMITS"
CONDITIONS = ("changes_completion_date", "cumulative_exceeds_contingency", "material_scope_change", "out_of_project_scope")
SCOPE_CLASSES = ["material_scope_change", "out_of_project_scope", "within_scope"]
SCOPE_ACTIONS = ("separately_procured",)


def _hdr(ws: Any, headers: list[str]) -> None:
    ws.append(headers)
    for c in range(1, len(headers) + 1):
        ws.cell(1, c).font = FONT_HEADER
        ws.cell(1, c).fill = FILL_NAVY


def read_facts(cfg: dict[str, Any]) -> tuple[FactBook, dict[str, Any]]:
    """Read the employer's governance Facts and validate every record's citation before any decision."""
    begin(cfg)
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
        role = d.get("role", i)
        if check_source(fb, f"delegated_authority[{role}].source", d.get("source"), f"Where is the approval limit of role {role} written?",
                        f"أين ورد حد اعتماد الدور {role}؟"):
            check_rule_record(fb, f"delegated_authority[{role}].source", d.get("source"), ask(
                f"delegated_authority[{role}].source", f"Which clause of the delegation policy states the approval band of role {role} (quote its words)?",
                f"ما بند سياسة التفويض الذي ينص على حدود اعتماد الدور {role} (اقتبس نصه)؟", "an approval band is a rule", impact="DECISIVE"))
        for k in ("min_inclusive", "max_inclusive"):
            if k in d and not isinstance(d[k], bool):
                fb.missing.append(gap(f"delegated_authority[{role}].{k}", "must be true or false",
                                      f"Does the policy's band for {role} include its {'lower' if k.startswith('min') else 'upper'} limit itself ('or less' / 'not less than' = yes; 'below' / 'exceeding' = no)?",
                                      f"هل يشمل نطاق الدور {role} الحد {'الأدنى' if k.startswith('min') else 'الأعلى'} نفسه؟", impact="DECISIVE").missing[0])
        if not d.get("unlimited") and d.get("max_single_change") is None:
            fb.missing.append(gap(f"delegated_authority[{d.get('role', i)}].max_single_change", "is not stated",
                                  f"What is the maximum single change role {d.get('role', i)} may approve (or is it unlimited)?",
                                  f"ما أقصى قيمة لأمر تغييري واحد يعتمده الدور {d.get('role', i)} (أم صلاحيته مفتوحة)؟").missing[0])
    if "escalation_rules" not in cfg:
        fb.missing.append(gap("escalation_rules", "is not stated (use an empty list only when the policy has none)",
                              "Does the policy escalate a change to a higher authority, for example when cumulative changes exceed the contingency or when the completion date changes?",
                              "هل تنص السياسة على رفع الاعتماد لسلطة أعلى، مثلا عند تجاوز مجموع التغييرات للاحتياطي أو عند تغيير تاريخ الإنجاز؟").missing[0])
    for i, e in enumerate(cfg.get("escalation_rules") or []):
        if check_source(fb, f"escalation_rules[{i}].source", e.get("source"), "Where is this escalation rule written?", "أين وردت قاعدة رفع الاعتماد هذه؟"):
            check_rule_record(fb, f"escalation_rules[{i}].source", e.get("source"), ask(
                f"escalation_rules[{i}].source", "Which clause of the policy states this escalation rule (quote its words)?",
                "ما بند السياسة الذي ينص على قاعدة رفع الاعتماد هذه (اقتبس نصه)؟", "an escalation is a rule", impact="DECISIVE"))
    conds = {str(e.get("condition")) for e in cfg.get("escalation_rules") or []}
    time_rule = "changes_completion_date" in conds
    scope_rule = bool(conds & {"material_scope_change", "out_of_project_scope"})
    f["near_limit"] = rule_or_not_applied(fb, "near_limit_band_pct", ask(
        "near_limit_band_pct", "Within what percentage below an approver's limit should an approval be reviewed as possibly split to avoid a "
        "higher approval (the policy's anti-splitting rule gives no figure, so cite a figure or confirm none applies)?",
        "ضمن أي نسبة أقل من حد صلاحية المعتمد تراجع الموافقة كاحتمال تجزئة لتجنب اعتماد أعلى (اذكر النسبة أو أكد عدم تطبيقها)؟",
        "decides near-limit split flags"), kind="percent")
    for i, cr in enumerate(cfg.get("change_requests") or []):
        cid = cr.get("id", i)
        check_source(fb, f"change_requests[{cid}].source", cr.get("source"), f"Where is change request {cid} recorded (log, pay application, minutes)?",
                     f"أين ورد طلب التغيير {cid} (السجل، طلب الدفع، المحضر)؟")
        live = str(cr.get("status") or "").upper() in ("APPROVED", "PENDING")
        if (scope_rule and live) or cr.get("scope_classification") is not None:
            sub = FactBook({"s": cr.get("scope_classification")})
            sub.get("s", ask(f"change_requests[{cid}].scope_classification",
                             f"Does change request {cid} materially change the project scope, or acquire work / fixtures outside the original "
                             "contract (out of project scope), or is it within scope? Cite the change justification or confirm.",
                             f"هل يغير طلب التغيير {cid} نطاق المشروع جوهريا، أم يضيف أعمالا خارج نطاق العقد الأصلي، أم هو ضمن النطاق؟ اذكر المرجع أو أكد.",
                             "a scope escalation decides who must approve", impact="DECISIVE"), kind="enum", choices=SCOPE_CLASSES)
            for m in sub.missing:
                fb.missing.append(m)
            fb.used.extend({**u, "field": f"change_requests[{cid}].scope_classification"} for u in sub.used)
        if cr.get("required_authority_ruling") is not None:
            sub = FactBook({"r": cr.get("required_authority_ruling")})
            sub.get("r", ask(f"change_requests[{cid}].required_authority_ruling", f"Which role must approve change request {cid}?",
                             f"من الدور الذي يجب أن يعتمد طلب التغيير {cid}؟", impact="DECISIVE"), kind="text")
            fb.missing.extend(sub.missing)
            fb.used.extend({**u, "field": f"change_requests[{cid}].required_authority_ruling"} for u in sub.used)
        if time_rule and cr.get("time_impact_days") is None:
            fb.missing.append(gap(f"change_requests[{cid}].time_impact_days", "is not stated although completion-date changes escalate approval",
                                  f"Does change request {cid} change the completion date? Give the days (0 if none).",
                                  f"هل يغير طلب التغيير {cid} تاريخ الإنجاز؟ اذكر عدد الأيام (0 إن لم يغير).").missing[0])
    # Who must approve each change is DECISIVE and needs no rounding rule: a value in a GAP or an OVERLAP of the cited
    # bands, or on an edge whose inclusiveness is unstated, is asked now, whatever the change's status and whether or
    # not an approver is recorded, so it is never hidden behind a threshold or rounding question.
    f["values"] = {}
    try:
        doa_recs = read_doa(cfg) if doa else []
    except NeedsEngineer as err:
        fb.missing.extend(err.missing)
        doa_recs = []
    bands = Bands(doa_recs) if doa_recs else None
    for i, cr in enumerate(cfg.get("change_requests") or []):
        cid = str(cr.get("id", i))
        status = str(cr.get("status") or "").upper()
        v = stated(fb, cr.get("pqs_valued_amount"), f"change_requests[{cid}].pqs_valued_amount",
                   f"What value did the PQS put on change request {cid}, and where is it written?", f"ما القيمة التي قدرها مسؤول الكميات لطلب التغيير {cid} وأين وردت؟",
                   impact="DECISIVE", required=status in ("APPROVED", "PENDING"))
        f["values"][cid] = v
        has_ruling = isinstance(cr.get("required_authority_ruling"), dict)
        if has_ruling and v is not None:
            why = ruling_decides(cr["required_authority_ruling"], {"value": v})
            if why:  # a ruling for another value (the change was revalued) never decides this one
                f.setdefault("stale_rulings", []).append({"flag": "RULING_NOT_APPLIED", "item": cid, "reason": why})
                cr["_stale_required_authority_ruling"] = cr.pop("required_authority_ruling")
                has_ruling = False
        if bands is not None and v is not None and status != "WITHDRAWN" and not has_ruling:
            bands.required_role(v, cid, None)
    if bands is not None:
        fb.missing.extend(q for q in bands.questions if q["field"] not in {m["field"] for m in fb.missing})
    return fb, f


class Bands:
    """The cited delegation matrix as bands or ceilings. `required_role` returns the role a value needs, or None with a
    question recorded (a gap, an overlap or an unstated edge); it never depends on who approved or on the status."""

    def __init__(self, doa: list[dict[str, Any]]) -> None:
        self.doa = doa
        self.band_mode = any(d["min"] is not None for d in doa)
        self.rank = {d["role"]: i for i, d in enumerate(doa)}
        self.questions: list[dict[str, Any]] = []
        self._asked: set[str] = set()

    def _opt(self, d: dict[str, Any]) -> dict[str, Any]:
        return {"value": d["role"], "source": d["raw_source"], "band": _band_txt(d)}

    def _edge(self, d: dict[str, Any], key: str, cid: str, amount: Decimal) -> None:
        side = "lower" if key == "min_inc" else "upper"
        self._q({"field": f"delegated_authority[{d['role']}].{'min_inclusive' if key == 'min_inc' else 'max_inclusive'}",
                          "reason": f"change {cid} ({amount}) sits exactly on the {side} edge of the band of {d['role']} {_band_txt(d)} and the policy "
                                    "wording recorded does not say whether the edge is included",
                          "question": ask(f"delegated_authority[{d['role']}].{'min_inclusive' if key == 'min_inc' else 'max_inclusive'}",
                                         f"Change {cid} is exactly {amount}, the {side} limit of the band of {d['role']} {_band_txt(d)}. Does that band "
                                         f"include {amount} itself (for example 'or less', 'not less than', 'between ... and ... inclusive') or not "
                                         "('below', 'exceeding')? Cite the policy words.",
                                         f"طلب التغيير {cid} قيمته {amount} وهي الحد {'الأدنى' if side == 'lower' else 'الأعلى'} لنطاق {d['role']}. هل يشمل النطاق "
                                         "هذه القيمة نفسها؟ اذكر نص السياسة.", "the band edge decides who must approve",
                                         [self._opt(d)], impact="DECISIVE").as_dict()})

    def _covers(self, d: dict[str, Any], v: Decimal, cid: str) -> bool | None:
        if d["min"] is not None:
            if v < d["min"]:
                return False
            if v == d["min"]:
                if not isinstance(d["min_inc"], bool):
                    self._edge(d, "min_inc", cid, v)
                    return None
                if not d["min_inc"]:
                    return False
        if d["limit"] is not None:
            if v > d["limit"]:
                return False
            if v == d["limit"]:
                if not isinstance(d["max_inc"], bool):
                    self._edge(d, "max_inc", cid, v)
                    return None
                if not d["max_inc"]:
                    return False
        return True

    def required_role(self, amount: Decimal, cid: str, ruling: str | None) -> str | None:
        v = abs(amount)
        if ruling:
            if ruling not in self.rank and ruling != BOARD:
                raise gap(f"change_requests[{cid}].required_authority_ruling", f"names '{ruling}', not a delegated-authority role",
                          f"Which delegated-authority role must approve change {cid}?", f"ما الدور المفوض الذي يجب أن يعتمد التغيير {cid}؟", impact="DECISIVE")
            return ruling
        cover = [(d, self._covers(d, v, cid)) for d in self.doa]
        if any(c is None for _, c in cover):
            return None
        hits = [d for d, c in cover if c]
        if not self.band_mode:
            return hits[0]["role"] if hits else BOARD
        roles = sorted({d["role"] for d in hits})
        if len(roles) == 1:
            return roles[0]
        if roles:
            opts = [self._opt(d) for d in hits]
            what = "an OVERLAP of the bands of " + ", ".join(roles)
        else:
            below = [d for d in self.doa if d["limit"] is not None and d["limit"] <= v]
            above = [d for d in self.doa if d["min"] is not None and d["min"] >= v]
            opts = [self._opt(d) for d in (below[-1:] + sorted(above, key=lambda d: d["min"])[:1])] or [self._opt(d) for d in self.doa]
            what = "a GAP between the delegated bands"
        self._q(conflict(
            f"change_requests[{cid}].required_authority_ruling", f"value {v} falls in {what}; the engine does not pick an approver",
            f"Change {cid} is valued {v}, which falls in {what} of the delegation policy. Which authority must approve it? The cited bands "
            f"are shown as options; record the policy owner's or Engineer's ruling.",
            f"قيمة طلب التغيير {cid} هي {v} وتقع في {'تداخل' if roles else 'فجوة'} بين نطاقات التفويض. من السلطة التي يجب أن تعتمده؟ النطاقات الموثقة معروضة كخيارات.",
            opts, why="who must approve depends on it"))
        return None

    def _q(self, entry: dict[str, Any]) -> None:
        if entry["field"] not in self._asked:
            self._asked.add(entry["field"])
            self.questions.append(entry)


def read_doa(cfg: dict[str, Any]) -> list[dict[str, Any]]:
    doa = []
    for d in cfg.get("delegated_authority") or []:
        unlimited = bool(d.get("unlimited"))
        lim = None if unlimited else dec(d.get("max_single_change"), f"delegated_authority.{d.get('role')}.max_single_change", allow_negative=False)
        lo = dec(d.get("min_single_change"), f"delegated_authority.{d.get('role')}.min_single_change", allow_negative=False, required=False)
        doa.append({"role": str(d.get("role")), "limit": lim, "min": lo, "min_inc": d.get("min_inclusive"), "max_inc": d.get("max_inclusive"),
                    "source": source_text(d.get("source")), "raw_source": d.get("source")})
    doa.sort(key=lambda r: (r["limit"] is None, r["limit"] or ZERO))
    return doa


def split_findings(cfg: dict[str, Any], facts: dict[str, Any], rows: list[dict[str, Any]] | None = None) -> list[dict[str, Any]]:
    """Possible split orders, with or without a recorded approver: changes sharing a scope reference (or, for live changes,
    the same approval date) whose values each need a lower authority than their total needs. Uses only cited values and
    the cited bands; no threshold is assumed. Band questions raised here are not asked again (they are already open)."""
    try:
        doa = read_doa(cfg)
    except NeedsEngineer:
        return []
    if not doa:
        return []
    probe = Bands(doa)
    out: list[dict[str, Any]] = []
    recs = rows if rows is not None else [
        {"id": str(cr.get("id", i)), "status": str(cr.get("status") or "").upper(), "value": facts.get("values", {}).get(str(cr.get("id", i))),
         "scope_ref": str(cr.get("scope_ref") or ""), "approved_on": str(cr.get("approved_on") or ""), "approver": str(cr.get("approved_by_role") or "")}
        for i, cr in enumerate(cfg.get("change_requests") or [])]
    live = [r for r in recs if r["status"] in ("APPROVED", "PENDING") and r.get("value") is not None]
    for key in ("scope_ref", "approved_on"):
        groups: dict[str, list[dict[str, Any]]] = {}
        for r in live:
            if r.get(key):
                groups.setdefault(r[key], []).append(r)
        for kv, grp in groups.items():
            if len(grp) < 2:
                continue
            total = sum((abs(r["value"]) for r in grp), ZERO)
            each = [probe.required_role(abs(r["value"]), r["id"], None) for r in grp]
            whole = probe.required_role(total, "+".join(r["id"] for r in grp), None)
            if whole is None or any(e is None for e in each):
                continue
            rank = {d["role"]: i for i, d in enumerate(doa)}
            rk = lambda role: len(doa) if role == BOARD else rank.get(role, -1)  # noqa: E731
            if rk(whole) > max(rk(e) for e in each):
                approvers = sorted({r.get("approver") or "not recorded" for r in grp})
                out.append({"type": "POSSIBLE_SPLIT_CHANGE", "item": ", ".join(r["id"] for r in grp),
                            "detail": f"{len(grp)} changes sharing {key} {kv} each need {sorted(set(each))} but together ({total}) need {whole}; "
                                      f"approvers recorded: {approvers}"})
    return out


def _band_txt(d: dict[str, Any]) -> str:
    lo = "" if d["min"] is None else f"{'>=' if d['min_inc'] is True else '>' if d['min_inc'] is False else 'from'} {d['min']}"
    hi = "unlimited" if d["limit"] is None else f"{'<=' if d['max_inc'] is True else '<' if d['max_inc'] is False else 'to'} {d['limit']}"
    return f"[{(lo + ' ' if lo else '') + hi}] {d['source']}"


def run(cfg: dict[str, Any], out_xlsx: Path) -> dict[str, Any]:
    fb, facts = read_facts(cfg)
    if fb.missing:
        stop_with(fb, split_findings(cfg, facts) + facts.get("stale_rulings", []), provisional={
            "status": "PROVISIONAL", "note": "exact values; required authority blank where a band question is open",
            "changes": [{"id": k, "value": None if v is None else str(v)} for k, v in facts["values"].items()]})
    m = facts["money"]
    original = facts["original"]
    cont_amt = None
    if facts["cont_basis"] == "amount":
        cont_amt = m.q(facts["cont_value"])
    elif facts["cont_basis"] == "pct_of_original_contract_sum":
        cont_amt = m.q(original * facts["cont_value"] / HUNDRED)
    src_of = {row["field"]: source_text(row["source"]) for row in fb.ledger()}

    doa = read_doa(cfg)
    band_mode = any(d["min"] is not None for d in doa)
    rank = {d["role"]: i for i, d in enumerate(doa)}
    doa_by_role = {d["role"]: d for d in doa}
    growth_limit = None if facts["growth_limit"] == NOT_APPLIED else facts["growth_limit"]
    near_pct = None if facts["near_limit"] == NOT_APPLIED else facts["near_limit"]
    escalations = []
    for e in cfg.get("escalation_rules") or []:
        cond = str(e.get("condition") or "")
        if cond not in CONDITIONS:
            raise gap("escalation_rules[].condition", f"is not a supported condition ({cond!r}; supported {list(CONDITIONS)})",
                      "Which escalation does the policy state: cumulative changes above the contingency, a change to the completion date, a material "
                      "change of scope, or work outside the project scope?",
                      "ما قاعدة رفع الاعتماد في السياسة: تجاوز مجموع التغييرات للاحتياطي، أم تغيير تاريخ الإنجاز، أم تغيير جوهري في النطاق، أم أعمال خارج نطاق المشروع؟")
        action = str(e.get("action") or "")
        if action and action not in SCOPE_ACTIONS:
            raise gap(f"escalation_rules[{cond}].action", f"is not a supported action ({action!r})",
                      f"What does the policy require for '{cond}': approval by a named role, or separate procurement?",
                      f"ماذا تشترط السياسة في حالة '{cond}': اعتماد دور محدد، أم طرح منفصل؟")
        if not action and str(e.get("role")) not in rank:
            raise gap(f"escalation_rules[{cond}].role", f"'{e.get('role')}' is not in delegated_authority",
                      f"Which delegated-authority role receives the '{cond}' escalation?", f"ما الدور المفوض الذي يرفع إليه الاعتماد في حالة '{cond}'؟")
        if cond == "cumulative_exceeds_contingency" and cont_amt is None:
            raise gap("contingency.basis", "is 'not_applied' but an escalation rule depends on the contingency",
                      "The policy escalates when changes exceed the contingency, but no contingency is recorded. What contingency was approved?",
                      "تنص السياسة على رفع الاعتماد عند تجاوز الاحتياطي، لكن لا يوجد احتياطي مسجل. ما الاحتياطي المعتمد؟")
        escalations.append({"condition": cond, "role": None if action else str(e.get("role")), "action": action or None,
                            "source": source_text(e.get("source"))})

    bands = Bands(doa)
    questions = bands.questions
    required_role = bands.required_role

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
        val = facts["values"].get(cid) if isinstance(cr.get("pqs_valued_amount"), dict) else dec(
            cr.get("pqs_valued_amount"), f"{cid}.pqs_valued_amount", required=status in ("APPROVED", "PENDING"))
        val = ZERO if val is None else m.q(val)
        quote = dec(cr.get("contractor_quoted_amount"), f"{cid}.contractor_quoted_amount", required=False)
        if quote is not None and m.q(quote) > val and status in ("APPROVED", "PENDING"):
            flags.append({"type": "QUOTE_ABOVE_VALUATION", "item": cid, "detail": f"contractor {m.q(quote)} vs PQS {val} (gap {m.q(quote) - val})"})
        if status in ("APPROVED", "PENDING"):
            running += val
        approver = str(cr.get("approved_by_role") or "")
        scope_cls = (cr.get("scope_classification") or {}).get("value") if isinstance(cr.get("scope_classification"), dict) else None
        ruling = (cr.get("required_authority_ruling") or {}).get("value") if isinstance(cr.get("required_authority_ruling"), dict) else None
        live = status in ("APPROVED", "PENDING")
        need = (required_role(val, cid, str(ruling) if ruling else None) if doa and live else ("" if not doa else None))
        reasons = [] if not need else [f"value {abs(val)}" + (" (ruling recorded)" if ruling else "")]
        for e in escalations:
            hit = (e["condition"] == "cumulative_exceeds_contingency" and cont_amt is not None and live and running > cont_amt) or (
                e["condition"] == "changes_completion_date" and dec(cr.get("time_impact_days"), f"{cid}.time_impact_days") != 0) or (
                e["condition"] in ("material_scope_change", "out_of_project_scope") and scope_cls == e["condition"] and live)
            if not hit:
                continue
            if e["action"]:
                flags.append({"type": "OUT_OF_PROJECT_SCOPE_APPROVED_AS_CHANGE" if status == "APPROVED" else "OUT_OF_PROJECT_SCOPE_CHANGE_REQUESTED",
                              "item": cid, "detail": f"{e['condition']}: the policy requires {e['action']} ({e['source']})"})
                continue
            if need is not None:
                need = higher(need, e["role"]) if need else e["role"]
                reasons.append(f"{e['condition']} ({e['source']})")
        if scope_cls == "out_of_project_scope" and live and not any(e["condition"] == "out_of_project_scope" for e in escalations):
            flags.append({"type": "OUT_OF_PROJECT_SCOPE_CHANGE", "item": cid, "detail": "classified out of project scope (cited); the policy recorded has no rule for it"})
        if status == "APPROVED" and doa and need is not None:
            if not approver:
                flags.append({"type": "APPROVER_NOT_RECORDED", "item": cid, "detail": f"required authority {need} ({'; '.join(reasons)})"})
            elif approver not in doa_by_role:
                flags.append({"type": "UNKNOWN_APPROVER", "item": cid, "detail": f"approved by '{approver}', not in the delegation matrix; required {need}"})
            elif need == BOARD or rank[approver] < rank[need]:
                flags.append({"type": "AUTHORITY_EXCEEDED", "item": cid, "detail": f"approved by {approver}; required {need} ({'; '.join(reasons)})"})
            elif band_mode and approver != need and not ruling:
                flags.append({"type": "APPROVED_OUTSIDE_OWN_BAND", "item": cid, "detail": f"approved by {approver}; the band of the value belongs to {need}"})
        rows.append({"id": cid, "title": cr.get("title", ""), "status": status, "value": val, "quote": quote, "approver": approver, "required": need or "",
                     "cause": str(cr.get("cause") or "UNSPECIFIED"), "scope_ref": str(cr.get("scope_ref") or ""), "approved_on": str(cr.get("approved_on") or ""),
                     "scope_classification": scope_cls, "days": cr.get("time_impact_days"), "source": source_text(cr.get("source"))})
    if questions:
        fb.missing.extend(questions)
        stop_with(fb, flags + split_findings(cfg, facts))

    # Approvals just under the approver's own limit (sourced window): each is listed; two or more sharing a scope reference
    # or an approval date are a possible split (policy anti-splitting rules state the intent, not a figure).
    near: list[dict[str, Any]] = []
    if near_pct is not None:
        for r in rows:
            d = doa_by_role.get(r["approver"])
            if r["status"] == "APPROVED" and d and d["limit"] is not None and abs(r["value"]) <= d["limit"]:
                if abs(r["value"]) >= d["limit"] * (HUNDRED - near_pct) / HUNDRED:
                    near.append(r)
                    flags.append({"type": "APPROVED_JUST_UNDER_LIMIT", "item": r["id"],
                                  "detail": f"{abs(r['value'])} approved by {r['approver']} within {near_pct}% below its limit {d['limit']}"})
        for key in ("scope_ref", "approved_on"):
            grp: dict[tuple[str, str], list[dict[str, Any]]] = {}
            for r in near:
                if r[key]:
                    grp.setdefault((r[key], r["approver"]), []).append(r)
            for (kv, appr), g in grp.items():
                if len(g) > 1:
                    flags.append({"type": "POSSIBLE_SPLIT_CHANGE_NEAR_LIMIT", "item": ", ".join(x["id"] for x in g),
                                  "detail": f"{len(g)} approvals by {appr} just under its limit share {key} {kv}"})

    # Split approvals: same scope reference, same approver, each within the approver's limit but together above it.
    groups: dict[tuple[str, str], list[dict[str, Any]]] = {}
    for r in rows:
        if r["status"] == "APPROVED" and r["scope_ref"]:
            groups.setdefault((r["scope_ref"], r["approver"]), []).append(r)
    for f_ in split_findings(cfg, facts, rows=rows):
        if f_ not in flags:
            flags.append(f_)
    for (scope, approver), grp in groups.items():
        if len(grp) > 1 and approver in doa_by_role and doa_by_role[approver]["limit"] is not None:
            tot = sum((abs(g["value"]) for g in grp), ZERO)
            lim = doa_by_role[approver]["limit"]
            if all(abs(g["value"]) <= lim for g in grp) and tot > lim:
                above = [d["role"] for d in doa if d["limit"] is None or d["limit"] >= tot]
                flags.append({"type": "POSSIBLE_SPLIT_CHANGE", "item": ", ".join(g["id"] for g in grp),
                              "detail": f"scope {scope}: {len(grp)} approvals by {approver} total {tot} above its limit {lim}; "
                                        f"together they need {above[0] if above else BOARD}"})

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
        "authority_model": "bands" if band_mode else "ceilings",
        "required_authority": {r["id"]: r["required"] for r in rows if doa},
        "scope_classification": {r["id"]: r["scope_classification"] for r in rows if r["scope_classification"]},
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
