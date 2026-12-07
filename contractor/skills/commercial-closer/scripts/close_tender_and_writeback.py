#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2"]
# ///
"""CharterQS v0.0.1 Commercial Closer: preliminaries, cash-flow financing, markup spreading and non-destructive
Client BOQ write-back.

Every number and modelling choice the tender sum depends on is a Fact (a document citation or an Engineer
confirmation, see `qs_eitl.py`): duration, preliminaries, risk and OH&P percentages and their bases, the monthly
progress profile, cost payment lag, advance payment and its recovery, retention, its limit and release schedule,
payment lag, cost of capital and how interest is charged, rate and amount rounding, how rounding drift is handled,
and how the markup is spread. Nothing has a default. A missing Fact stops the run with exit 3 and one question.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from collections import defaultdict
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_eitl import FactBook, NeedsEngineer, Question, _source_problem, emit_needs_engineer  # noqa: E402
from qs_excel_engine import (  # noqa: E402
    FILL_NAVY,
    FONT_FORMULA,
    FONT_FORMULA_BOLD,
    FONT_HEADER,
    ROUNDING_MODE_CHOICES,
    auto_fit_columns,
    canonical_unit,
    confirmation_table,
    parse_boq_with_schema,
    recalculate_and_verify_xlsx,
    round_money,
    to_decimal,
    write_provenance_sheet,
    writeback_rates_to_client_boq,
)
from qs_graph_db import TenderGraphDB  # noqa: E402

ROW_KINDS = ("MEASURED_ITEM", "RATE_ONLY", "PROVISIONAL_SUM")
AMOUNT_ROUNDING_CHOICES = (*ROUNDING_MODE_CHOICES, "NONE")
RISK_BASES = ("dry_plus_preliminaries", "dry_only")
OHP_BASES = ("cost_excl_financing", "cost_incl_financing", "dry_plus_preliminaries")
SPREAD_METHODS = ("uniform", "discipline_weights")
DRIFT_POLICIES = ("report_variance", "absorb_by_rate_adjustment")
INTEREST_METHODS = ("nominal_annual_div_12_simple", "nominal_annual_div_12_compounded")
PRELIM_PROFILES = ("progress_profile", "uniform_over_duration")
PS_CASHFLOW = ("excluded", "included_on_progress_profile")
ADVANCE_BASES = ("tender_sum_incl_ps", "tender_sum_excl_ps")
PCT_RULES = ("qty_x_rate", "qty_x_rate_div_100")
_SHEET_FUNC = {"ROUND_HALF_UP": "ROUND", "ROUND_UP": "ROUNDUP", "ROUND_DOWN": "ROUNDDOWN"}
HUNDRED = Decimal("100")

# Definitions the model uses (stated, not chosen): they are reported in the output JSON so a reviewer can see them.
MODEL_DEFINITION = [
    "Interim certificate m (1..duration) certifies progress_profile_pct[m] % of the certification base; the final "
    "certificate certifies the balance so the certificates add up exactly to the base.",
    "Every certificate (interim and retention release) is received payment_lag_months after the month it is certified.",
    "Costs are incurred on their stated profile and paid cost_payment_lag_months later.",
    "Financing is charged monthly on the negative cumulative cash balance at the stated annual rate / 12.",
    "The tender sum is solved so that it recovers its own financing cost (fixed-point iteration, exact Decimal). "
    "Where rounded certificates make the iteration alternate between neighbouring sums, the tender sum is the "
    "smallest sum at the stated amount precision that covers cost, risk, financing and OH&P "
    "(target_cover_surplus reports the excess).",
]


# Impact of each fact on the tender sum (qs_eitl orders ask_now by it): the markup and contingency percentages and
# their bases decide the price; cash-flow terms and durations change a figure; rounding is presentation.
_IMPACT = {
    "ohp_markup_pct": "DECISIVE", "ohp_base": "DECISIVE", "risk_contingency_pct": "DECISIVE", "risk_base": "DECISIVE",
    "dry_cost_items": "DECISIVE", "percentage_extension_rule": "DECISIVE",
    "rate_rounding_decimals": "PRESENTATION", "rate_rounding_mode": "PRESENTATION",
    "amount_rounding_mode": "PRESENTATION", "amount_rounding_decimals": "PRESENTATION",
    "rounding_drift_policy": "PRESENTATION",
}


def _q(field: str, why: str, en: str, ar: str, options: list[dict[str, Any]] | None = None) -> Question:
    return Question(field, why, en, ar, list(options or []), _IMPACT.get(field, "MATERIAL"))


class _InfoQuestion(Question):
    """A question shown with cited lines of the documents FOR INFORMATION only: they are never offered as an answer
    (the client's own contingency or percentage line is a line the contractor prices, not its risk allowance)."""

    def __init__(self, *a: Any, info: list[dict[str, Any]] | None = None, **kw: Any) -> None:
        super().__init__(*a, **kw)
        self.info = list(info or [])

    def as_dict(self) -> dict[str, Any]:
        d = super().as_dict()
        if self.info:
            d["for_information_not_an_option"] = self.info
        return d


def percentage_line_base_items(pct_lines: list[dict[str, Any]], rulings: dict[str, Any] | None = None
                               ) -> list[dict[str, Any]]:
    """Every percentage line of the client bill needs its base (what the % applies to) confirmed: the line's own
    words are cited as the option; the engine never assumes the base. Non-blocking: returned as pending items."""
    out: list[dict[str, Any]] = []
    for ln in pct_lines:
        mid = ln.get("percentage_line")
        src = ln.get("source")
        if not mid or not src:
            continue
        fld = f"percentage_line_base[{mid}]"
        ruled = (rulings or {}).get(fld)
        if isinstance(ruled, dict) and "value" in ruled and _source_problem(ruled.get("source")) is None:
            continue
        q = Question(fld, "A percentage line is priced as a % of a base; the wrong base gives the wrong amount.",
                     f"Bill line {src.get('locator')} ('{ln.get('label')}') is a percentage line. What does its "
                     "percentage apply to (which items or sums form its base), as the bill states?",
                     f"البند {src.get('locator')} ('{ln.get('label')}') بند نسبة مئوية. على ماذا تُطبَّق النسبة (ما البنود "
                     "أو المبالغ التي تشكل أساسها) كما تنص المقايسة؟",
                     [{"value": ln.get("label"), "label": "as the line itself words it", "source": src}], "DECISIVE")
        out.append({"field": fld, "reason": f"'{fld}' base is not confirmed", "question": q.as_dict()})
    return out


_PCT_TEXT_RE = re.compile(r"(\d+(?:[.,]\d+)?)\s*%")


def bill_percentage_lines(client_boq: Path | None, schema_json: Path | None,
                          items: list[dict[str, Any]] | None = None) -> list[dict[str, Any]]:
    """Lines of the client documents that price something as a percentage, as CANDIDATES for the Agent to judge:
      - bill items in a percentage unit or read as percentage-of-base lines, and provisional sums stating a %;
      - rows outside the measured items (summary sheets, collection / narrative rows of a bill) whose text states a %
        and that hold a number (e.g. "Add 20% Contingency", "5% FOR CONTINGENCIES").
    A % in a measured item's own description is a specification ("70% efficiency", "98% compaction"), never a
    candidate. Each candidate cites its cells; nothing is applied, and none is offered as the contractor's figure."""
    out: list[dict[str, Any]] = []
    seen: set[str] = set()
    if client_boq and schema_json and client_boq.exists() and schema_json.exists():
        sc = None
        try:
            raw = json.loads(schema_json.read_text(encoding="utf-8-sig"))
            sc = (raw.get("excel_schemas") or {}).get(client_boq.name) or raw
            rep = parse_boq_with_schema(client_boq, sc)
        except Exception:  # noqa: BLE001 - candidates are optional; the write-back reports a bad schema itself
            rep = None
        item_rows: set[tuple[str, int]] = set()
        for r in (rep.rows if rep else []):
            if r.row_kind not in ("MEASURED_ITEM", "RATE_ONLY", "PROVISIONAL_SUM"):
                continue
            item_rows.add((r.sheet_name, r.row_number))
            m = _PCT_TEXT_RE.search(r.raw_description or "")
            lump = canonical_unit(r.unit) in ("sum", "%")
            # A % stated by a provisional sum or a lump-sum line ("Contingency equal to 10% of the total", Item 1) is
            # a candidate; a % in a measured line of a counted / measured unit ("pump, 70% efficiency", No) is not.
            if "PERCENTAGE_OF_BASE_ITEM" in r.anomalies or str(r.unit).strip() == "%" or (
                    m and (r.row_kind == "PROVISIONAL_SUM" or lump)):
                seen.add(r.master_boq_id)
                out.append({"value": None, "percentage_line": r.master_boq_id, "kind": "bill_line",
                            "stated_pct": m.group(1) if m else None,
                            "label": f"{r.raw_description[:90]} [{r.unit}]",
                            "source": {"type": "document", "file": client_boq.name,
                                       "locator": f"{r.sheet_name}!R{r.row_number}"}})
        # Rows that are not measured items (summary / collection / narrative rows): a stated % with a number beside it.
        try:
            from qs_excel_engine import materialize_openxml_workbook
            wb = openpyxl.load_workbook(str(materialize_openxml_workbook(client_boq)), data_only=True, read_only=True)
        except Exception:  # noqa: BLE001
            wb = None
        for ws in (wb.worksheets if wb else []):
            for row in ws.iter_rows():
                cells = [c for c in row if getattr(c, "value", None) is not None]
                if not cells:
                    continue
                rno = getattr(cells[0], "row", None)
                if rno is None or (ws.title, rno) in item_rows:
                    continue
                texts = [str(c.value) for c in cells if isinstance(c.value, str)]
                hit = next((t for t in texts if _PCT_TEXT_RE.search(t)), None)
                nums = [c for c in cells if isinstance(c.value, (int, float)) and not isinstance(c.value, bool)]
                if not hit or not nums:
                    continue
                mid = f"{ws.title}!R{rno}"
                out.append({"value": None, "percentage_line": mid, "kind": "non_item_row",
                            "stated_pct": _PCT_TEXT_RE.search(hit).group(1),
                            "label": " | ".join(t.strip() for t in texts)[:90],
                            "numbers": [f"{c.coordinate}={c.value}" for c in nums[:4]],
                            "source": {"type": "document", "file": client_boq.name, "locator": mid}})
        if wb is not None:
            wb.close()
    for it in items or []:
        if not isinstance(it, dict) or str(it.get("master_boq_id")) in seen:
            continue
        if it.get("percentage_of_base") is True or "PERCENTAGE_OF_BASE_ITEM" in (it.get("anomalies") or []):
            out.append({"value": None, "percentage_line": str(it.get("master_boq_id")), "stated_pct": None,
                        "kind": "dry_cost_line", "label": f"{str(it.get('description') or '')[:90]} (dry-cost table)"})
    return out


def _opts(values: tuple[str, ...] | list[str]) -> list[dict[str, Any]]:
    return [{"value": v} for v in values]


def _miss(fb: FactBook, q: Question, reason: str) -> None:
    fb._miss(q, reason, None)  # noqa: SLF001 - record a validation failure on a Fact the FactBook already accepted


def _table_fact(fb: FactBook, path: str, q: Question) -> list[Any] | None:
    """A Fact whose value is a table (list). Provenance is checked like any Fact; the ledger records its size."""
    cur: Any = fb.cfg
    for part in path.split("."):
        cur = cur.get(part) if isinstance(cur, dict) else None
    if cur is None:
        _miss(fb, q, "is not in the documents read so far and was not confirmed by the Engineer")
        return None
    if not isinstance(cur, dict) or "value" not in cur:
        _miss(fb, q, "was given as a bare value without provenance")
        return None
    problem = _source_problem(cur.get("source"))
    if problem:
        _miss(fb, q, problem)
        return None
    if not isinstance(cur["value"], list):
        _miss(fb, q, "must be a list")
        return None
    fb.used.append({"field": q.field, "value": f"{len(cur['value'])} rows", "source": cur["source"]})
    return cur["value"]


def _num(v: Any) -> Decimal | None:
    return to_decimal(v)


def _rnd(v: Decimal, decimals: int, mode: str) -> Decimal:
    return v if mode == "NONE" else round_money(v, decimals, mode)


def _sheet_round(expr: str, decimals: int, mode: str) -> str | None:
    """Spreadsheet formula with the same rounding as the Fact, or None when no sheet function matches it."""
    if mode == "NONE":
        return f"={expr}"
    func = _SHEET_FUNC.get(mode)
    return f"={func}({expr},{decimals})" if func else None


def _read_facts(cfg: dict[str, Any], pct_lines: list[dict[str, Any]] | None = None) -> tuple[dict[str, Any], FactBook]:
    """Read every Fact; `ask_now` is the decisive one first (markup and contingency and their bases), with the bill's
    own percentage lines listed as cited candidates beside them."""
    fb = FactBook(cfg)
    f: dict[str, Any] = {}
    cf = "cashflow_terms"
    pct_opts = list(pct_lines or [])
    pct_note = (" For information, the client's bill has its own percentage lines: " + "; ".join(
        f"{o['label']} ({(o.get('source') or {}).get('locator', o['percentage_line'])})" for o in pct_opts[:6]) + "."
        if pct_opts else "")

    info = [{"line": o.get("percentage_line"), "label": o.get("label"), "stated_pct": o.get("stated_pct"),
             "source": o.get("source"),
             "note": "the client's own line: you price it (asked as percentage_line_base); not your markup or risk"}
            for o in pct_opts]
    # Markup first (the Engineer's commercial decision), then the risk allowance. The bill's percentage / contingency
    # lines are shown for information only: they are lines of the client's bill, never the contractor's own figure.
    f["ohp_pct"] = fb.get("ohp_markup_pct", _InfoQuestion(
        "ohp_markup_pct", "Head-office overhead and profit added to cost.",
        "What head-office overhead and profit % applies?" + pct_note, "ما نسبة المصاريف الإدارية والربح؟",
        [], _IMPACT["ohp_markup_pct"], info=info), kind="percent")
    if f["ohp_pct"] is not None and f["ohp_pct"] > 0:
        f["ohp_base"] = fb.get("ohp_base", _q(
            "ohp_base", "OH&P on cost with or without financing and risk gives different sums.",
            "On which cost base is OH&P calculated?", "على أي أساس تكلفة تُحسب المصاريف الإدارية والربح؟",
            _opts(OHP_BASES)), kind="enum", choices=OHP_BASES)
    f["risk_pct"] = fb.get("risk_contingency_pct", _InfoQuestion(
        "risk_contingency_pct", "The contractor's own risk allowance added to cost.",
        "What risk / escalation contingency % do you add to your cost (your own allowance; a contingency line in the "
        "client's bill is a line you price, not this figure)?" + pct_note,
        "ما نسبة احتياطي المخاطر / التصعيد التي تضيفها إلى تكلفتك (احتياطيك أنت؛ بند الاحتياطي في مقايسة المالك بند تسعّره "
        "وليس هذه النسبة)؟", [], _IMPACT["risk_contingency_pct"], info=info), kind="percent")
    if f["risk_pct"] is not None and f["risk_pct"] > 0:
        f["risk_base"] = fb.get("risk_base", _q(
            "risk_base", "The same % on a different base gives a different sum.",
            "On which base is the risk contingency calculated?", "على أي أساس تُحسب نسبة احتياطي المخاطر؟",
            _opts(RISK_BASES)), kind="enum", choices=RISK_BASES)

    items = _table_fact(fb, "dry_cost_items", _q(
        "dry_cost_items",
        "The dry cost of every bill item is the base everything else is built on.",
        "Which dry-cost build-up should be closed (cite the Master Dry Cost Workbook sheet)?",
        "ما هو جدول التكلفة المباشرة المعتمد الذي سيتم إغلاقه (اذكر ورقة ملف التكلفة المباشرة)؟",
    ))
    f["items"] = items or []
    f["duration"] = fb.get("duration_months", _q(
        "duration_months", "Sets the length of the progress profile, preliminaries and cash flow.",
        "What is the contract duration in months (cite the tender clause)?",
        "ما هي مدة العقد بالأشهر (اذكر بند العطاء)؟"), kind="int", minimum=Decimal("1"))
    prelims = _table_fact(fb, "preliminaries", _q(
        "preliminaries", "Site preliminaries are added to the cost and spread in the cash flow.",
        "Which itemised site preliminaries build-up applies (an empty list must be confirmed too)?",
        "ما هي بنود المصاريف العمومية للموقع المعتمدة (القائمة الفارغة تحتاج تأكيداً أيضاً)؟"))
    f["prelims"] = prelims

    if f["risk_pct"] is not None and f["risk_pct"] > 0:
        f["risk_spent"] = fb.get(f"{cf}.risk_contingency_in_cost_outflow", _q(
            f"{cf}.risk_contingency_in_cost_outflow", "Changes the cash out and so the financing cost.",
            "Is the risk contingency modelled as cost actually spent in the cash flow?",
            "هل يُعامل احتياطي المخاطر كتكلفة مصروفة فعلاً في التدفق النقدي؟",
            [{"value": True}, {"value": False}]), kind="bool")
    f["spread"] = fb.get("markup_spread_method", _q(
        "markup_spread_method", "Decides how indirects and markup are spread over the bill rates.",
        "How should indirects and markup be spread over the bill rates?",
        "كيف توزع المصاريف غير المباشرة والهامش على أسعار البنود؟", _opts(SPREAD_METHODS)),
        kind="enum", choices=SPREAD_METHODS)

    t = f"{cf}"
    profile_q = _q(f"{t}.progress_profile_pct", "Monthly certified progress drives cash in, cost out and financing.",
                   "What monthly progress profile (% of value certified each month, one value per month, total 100) "
                   "does the tender programme give?",
                   "ما هو منحنى الإنجاز الشهري (نسبة القيمة المعتمدة كل شهر، قيمة لكل شهر، المجموع 100) حسب برنامج العطاء؟")
    raw_profile = fb.get(f"{t}.progress_profile_pct", profile_q, kind="text")
    f["profile"] = None
    if raw_profile is not None and f["duration"] is not None:
        vals = [_num(x) for x in raw_profile] if isinstance(raw_profile, list) else [None]
        if any(v is None or v < 0 for v in vals) or len(vals) != f["duration"] or sum(vals) != HUNDRED:
            fb.used.pop()
            _miss(fb, profile_q, f"must list {f['duration']} non-negative monthly % values adding up to exactly 100")
        else:
            f["profile"] = vals
    f["cost_lag"] = fb.get(f"{t}.cost_payment_lag_months", _q(
        f"{t}.cost_payment_lag_months", "When costs are paid changes the cash position and financing.",
        "How many months after a cost is incurred is it paid (0 = same month)?",
        "بعد كم شهر من تكبد التكلفة يتم دفعها (0 = نفس الشهر)؟"), kind="int", minimum=Decimal("0"))
    f["adv_pct"] = fb.get(f"{t}.advance_payment_pct", _q(
        f"{t}.advance_payment_pct", "The advance is cash in early and is recovered from certificates.",
        "What advance payment % does the contract give (0 if none)?", "ما نسبة الدفعة المقدمة في العقد (0 إن لم توجد)؟"),
        kind="percent")
    if f["adv_pct"] is not None and f["adv_pct"] > 0:
        f["adv_base"] = fb.get(f"{t}.advance_payment_base", _q(
            f"{t}.advance_payment_base", "The advance % applies to a stated contract amount.",
            "On which amount is the advance payment %?", "على أي مبلغ تُحسب نسبة الدفعة المقدمة؟", _opts(ADVANCE_BASES)),
            kind="enum", choices=ADVANCE_BASES)
        f["adv_month"] = fb.get(f"{t}.advance_payment_month", _q(
            f"{t}.advance_payment_month", "When the advance is received changes the financing.",
            "In which month is the advance received (0 = before the first month of work)?",
            "في أي شهر تُستلم الدفعة المقدمة (0 = قبل أول شهر عمل)؟"), kind="int", minimum=Decimal("0"))
        f["adv_rec_pct"] = fb.get(f"{t}.advance_recovery_pct_of_certificate", _q(
            f"{t}.advance_recovery_pct_of_certificate", "Recovery reduces each certificate's cash.",
            "What % of each interim certificate is deducted to recover the advance?",
            "ما النسبة المستقطعة من كل مستخلص لاسترداد الدفعة المقدمة؟"), kind="percent", minimum=Decimal("0.0001"))
        f["adv_rec_start"] = fb.get(f"{t}.advance_recovery_starts_after_certified_pct", _q(
            f"{t}.advance_recovery_starts_after_certified_pct", "Recovery starts once a stated share is certified.",
            "Recovery starts once cumulative certified value exceeds what % of the advance base (0 = from the first "
            "certificate)?", "يبدأ الاسترداد عند تجاوز القيمة المعتمدة التراكمية أي نسبة من أساس الدفعة المقدمة (0 = من أول مستخلص)؟"),
            kind="percent")
    f["ret_pct"] = fb.get(f"{t}.retention_pct", _q(
        f"{t}.retention_pct", "Retention is held from each certificate.",
        "What retention % is deducted from each certificate (0 if none)?", "ما نسبة المحتجزات من كل مستخلص (0 إن لم توجد)؟"),
        kind="percent")
    if f["ret_pct"] is not None and f["ret_pct"] > 0:
        lim_q = _q(f"{t}.retention_limit_pct_of_tender_sum", "A limit stops retention once reached.",
                   "What is the retention limit as % of the tender sum, or 'no_limit'?",
                   "ما الحد الأقصى للمحتجزات كنسبة من قيمة العطاء، أو 'no_limit'؟")
        raw_lim = fb.get(f"{t}.retention_limit_pct_of_tender_sum", lim_q, kind="text")
        f["ret_limit"] = None
        f["ret_limit_ok"] = False
        if raw_lim is not None:
            if str(raw_lim).strip().lower() == "no_limit":
                f["ret_limit_ok"] = True
            else:
                d = _num(raw_lim)
                if d is None or d <= 0 or d > HUNDRED:
                    fb.used.pop()
                    _miss(fb, lim_q, f"must be a % in (0, 100] or 'no_limit' ({raw_lim!r})")
                else:
                    f["ret_limit"], f["ret_limit_ok"] = d, True
        rel_q = _q(f"{t}.retention_release_schedule", "When retention comes back changes the financing.",
                   "When is retention released? List each release as months after completion and % of retention "
                   "held (total 100).",
                   "متى تُفرج المحتجزات؟ اذكر كل دفعة بعدد الأشهر بعد الإنجاز ونسبتها من المحتجزات (المجموع 100).")
        raw_rel = fb.get(f"{t}.retention_release_schedule", rel_q, kind="text")
        f["ret_release"] = None
        if raw_rel is not None:
            rel: list[tuple[int, Decimal]] = []
            ok = isinstance(raw_rel, list) and bool(raw_rel)
            for r in raw_rel if ok else []:
                k = _num(r.get("months_after_completion")) if isinstance(r, dict) else None
                p = _num(r.get("pct_of_retention")) if isinstance(r, dict) else None
                if k is None or k < 0 or k != k.to_integral_value() or p is None or p <= 0:
                    ok = False
                    break
                rel.append((int(k), p))
            if not ok or sum(p for _, p in rel) != HUNDRED:
                fb.used.pop()
                _miss(fb, rel_q, "must list releases {months_after_completion, pct_of_retention} adding up to 100")
            else:
                f["ret_release"] = rel
    f["pay_lag"] = fb.get(f"{t}.payment_lag_months", _q(
        f"{t}.payment_lag_months", "Delay between certification and payment drives financing.",
        "How many months after certification is a certificate paid?", "بعد كم شهر من الاعتماد يُصرف المستخلص؟"),
        kind="int", minimum=Decimal("0"))
    f["coc"] = fb.get(f"{t}.annual_cost_of_capital_pct", _q(
        f"{t}.annual_cost_of_capital_pct", "Rate charged on negative cash.",
        "What annual cost of capital % applies to negative cash?", "ما نسبة تكلفة رأس المال السنوية على الرصيد السالب؟"),
        kind="percent")
    if f["coc"] is not None and f["coc"] > 0:
        f["interest"] = fb.get(f"{t}.interest_method", _q(
            f"{t}.interest_method", "Simple or compounded interest gives a different financing cost.",
            "Is the financing interest simple or compounded monthly?", "هل فائدة التمويل بسيطة أم مركبة شهرياً؟",
            _opts(INTEREST_METHODS)), kind="enum", choices=INTEREST_METHODS)

    f["rate_dec"] = fb.get("rate_rounding_decimals", _q(
        "rate_rounding_decimals", "Selling rates are written to the client's bill with this many decimals.",
        "To how many decimals are unit rates written in the priced bill (cite the form of tender or bill)?",
        "كم عدد الخانات العشرية لأسعار الوحدة في المقايسة المسعرة (اذكر نموذج العطاء أو المقايسة)؟"),
        kind="int", minimum=Decimal("0"), maximum=Decimal("10"))
    f["rate_mode"] = fb.get("rate_rounding_mode", _q(
        "rate_rounding_mode", "How a rate is rounded changes every extension.",
        "How are unit rates rounded?", "كيف تُقرب أسعار الوحدة؟", _opts(ROUNDING_MODE_CHOICES)),
        kind="enum", choices=ROUNDING_MODE_CHOICES)
    f["amt_mode"] = fb.get("amount_rounding_mode", _q(
        "amount_rounding_mode", "How qty x rate and certificate amounts are rounded changes the totals.",
        "How are amounts (qty x rate, certificate amounts) rounded? 'NONE' if not rounded.",
        "كيف تُقرب المبالغ (الكمية × السعر ومبالغ المستخلصات)؟ 'NONE' إن لم تُقرب.", _opts(AMOUNT_ROUNDING_CHOICES)),
        kind="enum", choices=AMOUNT_ROUNDING_CHOICES)
    f["amt_dec"] = 0
    if f["amt_mode"] not in (None, "NONE"):
        f["amt_dec"] = fb.get("amount_rounding_decimals", _q(
            "amount_rounding_decimals", "Decimals of every money amount.",
            "To how many decimals are amounts rounded?", "كم عدد الخانات العشرية للمبالغ؟"),
            kind="int", minimum=Decimal("0"), maximum=Decimal("10"))
    f["drift"] = fb.get("rounding_drift_policy", _q(
        "rounding_drift_policy", "Rounded rates rarely add up exactly to the target sum.",
        "When rounded rates do not add up exactly to the target, should the difference be reported, or absorbed "
        "by adjusting rates by the smallest rate step?",
        "عندما لا تطابق الأسعار المقربة المجموع المستهدف، هل يُعرض الفرق أم يُمتص بتعديل الأسعار بأصغر خطوة؟",
        _opts(DRIFT_POLICIES)), kind="enum", choices=DRIFT_POLICIES)
    return f, fb


def _validate_items(f: dict[str, Any], fb: FactBook) -> None:
    """Each bill line needs its kind and its numbers; a blank is asked about, never carried as 0."""
    seen_disc: set[str] = set()
    pct_lines: list[str] = []
    ps_nonzero = False
    for it in f["items"]:
        mid = str(it.get("master_boq_id") or "").strip() if isinstance(it, dict) else ""
        if not mid:
            _miss(fb, _q("dry_cost_items[?].master_boq_id", "Every rate is written back by its Master BOQ ID.",
                         "A dry-cost row has no master_boq_id; which bill row is it?",
                         "يوجد سطر تكلفة بدون master_boq_id؛ ما هو بند المقايسة الخاص به؟"), "is empty")
            continue
        kind = str(it.get("row_kind") or "").upper()
        if kind not in ROW_KINDS:
            _miss(fb, _q(f"dry_cost_items[{mid}].row_kind", "Measured, rate-only and provisional sums are priced differently.",
                         f"Is bill row {mid} a measured item, a rate-only item or a provisional sum?",
                         f"هل البند {mid} بند مقاس أم سعر فقط أم مبلغ احتياطي؟", _opts(ROW_KINDS)),
                  f"must be one of {list(ROW_KINDS)} ({it.get('row_kind')!r})")
            continue
        need = {"MEASURED_ITEM": ("quantity", "dry_unit_rate"), "RATE_ONLY": ("dry_unit_rate",),
                "PROVISIONAL_SUM": ("dry_amount",)}[kind]
        for attr in need:
            if _num(it.get(attr)) is None:
                label = "provisional sum" if kind == "PROVISIONAL_SUM" else "item"
                _miss(fb, _q(f"dry_cost_items[{mid}].{attr}", "A blank is never priced as 0.",
                             f"What is the {attr} of {label} {mid}? (an explicit 0 must be confirmed)",
                             f"ما قيمة {attr} للبند {mid}؟ (الصفر يحتاج تأكيداً صريحاً)"),
                      f"{label} {mid} has no {attr}")
        if kind == "PROVISIONAL_SUM" and (_num(it.get("dry_amount")) or 0) != 0:
            ps_nonzero = True
        if kind != "PROVISIONAL_SUM" and f["spread"] == "discipline_weights":
            disc = str(it.get("discipline") or "").strip()
            if not disc:
                _miss(fb, _q(f"dry_cost_items[{mid}].discipline", "Discipline weights need every line's discipline.",
                             f"Which discipline does item {mid} belong to?", f"إلى أي تخصص ينتمي البند {mid}؟"), "is empty")
            seen_disc.add(disc)
        anomalies = it.get("anomalies") or []
        if it.get("percentage_of_base") is True or "PERCENTAGE_OF_BASE_ITEM" in anomalies:
            pct_lines.append(mid)
    f["pct_rule"] = None
    if pct_lines:
        f["pct_rule"] = fb.get("percentage_extension_rule", _q(
            "percentage_extension_rule", "A percentage line's quantity is a money base.",
            f"How are percentage lines ({', '.join(pct_lines[:5])}) extended, as the bill states?",
            f"كيف تُحسب بنود النسبة المئوية ({', '.join(pct_lines[:5])}) كما في المقايسة؟", _opts(PCT_RULES)),
            kind="enum", choices=PCT_RULES)
    f["pct_lines"] = set(pct_lines)
    f["weights"] = {}
    if f["spread"] == "discipline_weights":
        w_q = _q("discipline_markup_weights", "Weights decide which trades carry more markup.",
                 f"What markup weight applies to each discipline ({', '.join(sorted(d for d in seen_disc if d))})?",
                 f"ما وزن الهامش لكل تخصص ({', '.join(sorted(d for d in seen_disc if d))})؟")
        raw_w = fb.get("discipline_markup_weights", w_q, kind="text")
        if raw_w is not None:
            weights = {str(k): _num(v) for k, v in raw_w.items()} if isinstance(raw_w, dict) else {}
            missing = sorted(d for d in seen_disc if d and d not in weights)
            bad = sorted(k for k, v in weights.items() if v is None or v <= 0)
            if missing or bad or not weights:
                fb.used.pop()
                _miss(fb, w_q, f"needs a positive weight for every discipline (missing {missing}, invalid {bad})")
            else:
                f["weights"] = weights
    f["ps_in_cf"] = "excluded"
    if ps_nonzero:
        f["ps_in_cf"] = fb.get("cashflow_terms.provisional_sums_in_cashflow", _q(
            "cashflow_terms.provisional_sums_in_cashflow", "Provisional sums spent and certified change the cash flow.",
            "Are provisional sums modelled in the cash flow (spent and certified on the progress profile)?",
            "هل تُدرج المبالغ الاحتياطية في التدفق النقدي (تُصرف وتُعتمد حسب منحنى الإنجاز)؟", _opts(PS_CASHFLOW)),
            kind="enum", choices=PS_CASHFLOW)
    prelims = f["prelims"] or []
    for n, p in enumerate(prelims, start=1):
        ok = isinstance(p, dict) and _num(p.get("quantity")) is not None and _num(p.get("unit_rate")) is not None \
            and str(p.get("unit") or "").strip() and str(p.get("description") or "").strip()
        if not ok:
            code = (p.get("code") if isinstance(p, dict) else None) or f"#{n}"
            _miss(fb, _q(f"preliminaries[{code}]", "Every preliminary needs description, unit, quantity and rate.",
                         f"Preliminary {code} is incomplete: what are its description, unit, quantity and rate?",
                         f"بند المصاريف العمومية {code} غير مكتمل: ما وصفه ووحدته وكميته وسعره؟"),
                  "needs description, unit, quantity and unit_rate")
    f["prelim_profile"] = None
    if prelims:
        f["prelim_profile"] = fb.get("cashflow_terms.preliminaries_outflow_profile", _q(
            "cashflow_terms.preliminaries_outflow_profile", "Time-related and progress-related costs flow differently.",
            "Are preliminaries spent on the progress profile or evenly over the duration?",
            "هل تُصرف المصاريف العمومية حسب منحنى الإنجاز أم بالتساوي على المدة؟", _opts(PRELIM_PROFILES)),
            kind="enum", choices=PRELIM_PROFILES)


def _ext(f: dict[str, Any], mid: str, q: Decimal, r: Decimal) -> Decimal:
    e = q * r
    return e / HUNDRED if mid in f["pct_lines"] and f["pct_rule"] == "qty_x_rate_div_100" else e


def _cashflow(f: dict[str, Any], fb: FactBook, target: Decimal, ps_total: Decimal, dry: Decimal,
              prelims_total: Decimal, risk: Decimal) -> tuple[list[dict[str, Any]], Decimal, Decimal]:
    dur, prof = f["duration"], f["profile"]
    amt = lambda v: _rnd(v, f["amt_dec"], f["amt_mode"])  # noqa: E731
    out: dict[int, Decimal] = defaultdict(Decimal)
    inn: dict[int, Decimal] = defaultdict(Decimal)
    ps_in = f["ps_in_cf"] == "included_on_progress_profile"
    cert_base = target + (ps_total if ps_in else Decimal("0"))

    progress_cost = dry + (ps_total if ps_in else 0) + (risk if f.get("risk_spent") else 0)
    if f["prelim_profile"] == "uniform_over_duration":
        prelim_split = [prelims_total / dur] * dur
    else:
        prelim_split = [prelims_total * p / HUNDRED for p in prof]
    for m in range(1, dur + 1):
        out[m + f["cost_lag"]] += progress_cost * prof[m - 1] / HUNDRED + prelim_split[m - 1]

    adv_total = Decimal("0")
    if (f["adv_pct"] or 0) > 0:
        adv_base = target + (ps_total if f["adv_base"] == "tender_sum_incl_ps" else Decimal("0"))
        adv_total = amt(adv_base * f["adv_pct"] / HUNDRED)
        inn[f["adv_month"]] += adv_total
        start_at = adv_base * f["adv_rec_start"] / HUNDRED
    held = Decimal("0")
    ret_cap = None
    if (f["ret_pct"] or 0) > 0 and f["ret_limit"] is not None:
        ret_cap = amt((target + ps_total) * f["ret_limit"] / HUNDRED)
    certified = Decimal("0")
    recovered = Decimal("0")
    for m in range(1, dur + 1):
        gross = cert_base - certified if m == dur else amt(cert_base * prof[m - 1] / HUNDRED)
        certified += gross
        rec = Decimal("0")
        if adv_total > 0 and certified > start_at:
            rec = min(amt(gross * f["adv_rec_pct"] / HUNDRED), adv_total - recovered)
        ret = Decimal("0")
        if (f["ret_pct"] or 0) > 0:
            ret = amt(gross * f["ret_pct"] / HUNDRED)
            if ret_cap is not None:
                ret = min(ret, ret_cap - held)
        if adv_total > 0 and m == dur and adv_total - recovered - rec > 0:
            if "adv_treat" not in f:
                f["adv_treat"] = fb.get("cashflow_terms.advance_unrecovered_balance_treatment", _q(
                "cashflow_terms.advance_unrecovered_balance_treatment",
                "The stated recovery terms leave part of the advance unrecovered at completion.",
                "The recovery terms do not repay the whole advance by the final certificate. How is the balance "
                "repaid?", "شروط الاسترداد لا تسترد كامل الدفعة المقدمة حتى آخر مستخلص. كيف يُسدد الرصيد؟",
                _opts(["deduct_from_final_interim_certificate"])),
                kind="enum", choices=["deduct_from_final_interim_certificate"])
            if f["adv_treat"] is None:
                fb.require_complete()
            rec = adv_total - recovered
        recovered += rec
        held += ret
        inn[m + f["pay_lag"]] += gross - rec - ret
    if held > 0:
        rel = f["ret_release"]
        paid = Decimal("0")
        for i, (k, p) in enumerate(rel):
            part = held - paid if i == len(rel) - 1 else amt(held * p / HUNDRED)
            paid += part
            inn[dur + k + f["pay_lag"]] += part

    horizon = max([0, *out.keys(), *inn.keys()])
    rate = (f["coc"] or Decimal("0")) / HUNDRED / Decimal("12")
    compounded = f.get("interest") == "nominal_annual_div_12_compounded"
    cum = Decimal("0")
    peak = Decimal("0")
    fin = Decimal("0")
    rows: list[dict[str, Any]] = []
    for m in range(0, horizon + 1):
        net = inn[m] - out[m]
        cum += net
        interest = amt(-cum * rate) if cum < 0 and rate > 0 else Decimal("0")
        fin += interest
        if compounded:
            cum -= interest
        peak = min(peak, cum)
        rows.append({"month": m, "outflow": out[m], "inflow": inn[m], "net_cash": net, "cumulative_cash": cum,
                     "monthly_financing_cost": interest})
    return rows, fin, peak


def close_commercial_bid(
    config_path: Path,
    settlement_xlsx: Path,
    client_boq_orig: Path | None = None,
    schema_json_path: Path | None = None,
    client_boq_out: Path | None = None,
    db_path: Path | None = None,
) -> dict[str, Any]:
    cfg = json.loads(config_path.read_text(encoding="utf-8-sig"))
    raw_items = ((cfg.get("dry_cost_items") or {}).get("value") if isinstance(cfg.get("dry_cost_items"), dict) else None)
    pct_lines = bill_percentage_lines(client_boq_orig, schema_json_path, raw_items if isinstance(raw_items, list) else None)
    f, fb = _read_facts(cfg, pct_lines)
    pending = percentage_line_base_items(pct_lines, cfg.get("engineer_rulings") or {})
    findings = [{"type": "CLIENT_PERCENTAGE_LINES", "lines": [{k: o.get(k) for k in ("percentage_line", "label",
                 "stated_pct", "source")} for o in pct_lines]}] if pct_lines else []
    findings.append({"type": "PENDING_CONFIRMATIONS", "confirmation_table": confirmation_table(pending)})

    def _require() -> None:
        try:
            fb.require_complete()
        except NeedsEngineer as err:
            err.findings = findings  # type: ignore[attr-defined]
            raise
    if f["items"] and f["spread"] is not None:
        _validate_items(f, fb)
    _require()

    amt = lambda v: _rnd(v, f["amt_dec"], f["amt_mode"])  # noqa: E731
    rate_r = lambda v: round_money(v, f["rate_dec"], f["rate_mode"])  # noqa: E731
    items: list[dict[str, Any]] = f["items"]
    prelims: list[dict[str, Any]] = f["prelims"]
    weights: dict[str, Decimal] = f["weights"]

    measured_dry = Decimal("0")
    ps_total = Decimal("0")
    for it in items:
        kind = str(it["row_kind"]).upper()
        if kind == "PROVISIONAL_SUM":
            ps_total += _num(it["dry_amount"])
        elif kind == "MEASURED_ITEM":
            measured_dry += _ext(f, str(it["master_boq_id"]), _num(it["quantity"]), _num(it["dry_unit_rate"]))
    if measured_dry <= 0:
        # Not a crash: the markup has no measured cost to sit on, which is the Engineer's decision to resolve.
        fb._miss(_q("dry_cost_items", "Indirects and markup are spread over the measured dry cost, which is zero.",  # noqa: SLF001
                    f"The dry-cost table has no measured cost (measured total {measured_dry}); which measured items "
                    "and dry rates should be closed?",
                    f"جدول التكلفة المباشرة لا يحتوي تكلفة بنود مقاسة (المجموع {measured_dry})؛ ما البنود المقاسة "
                    "وأسعارها المباشرة؟"), "has no measured dry cost to carry the markup", None)
        _require()
    prelims_total = sum((_num(p["quantity"]) * _num(p["unit_rate"]) for p in prelims), Decimal("0"))
    c0 = measured_dry + prelims_total
    risk_base = c0 if f.get("risk_base") == "dry_plus_preliminaries" else measured_dry
    risk = amt(risk_base * f["risk_pct"] / HUNDRED) if f["risk_pct"] > 0 else Decimal("0")

    def _target(fin: Decimal) -> tuple[Decimal, Decimal]:
        ohp = Decimal("0")
        if f["ohp_pct"] > 0:
            base = {"cost_excl_financing": c0 + risk, "cost_incl_financing": c0 + risk + fin,
                    "dry_plus_preliminaries": c0}[f["ohp_base"]]
            ohp = amt(base * f["ohp_pct"] / HUNDRED)
        return amt(c0 + risk + fin + ohp), ohp

    def _g(t: Decimal) -> tuple[Decimal, Decimal, list[dict[str, Any]], Decimal, Decimal]:
        rows, fin, peak = _cashflow(f, fb, t, ps_total, measured_dry, prelims_total, risk)
        need, ohp = _target(fin)
        return need, ohp, rows, fin, peak

    target, _ = _target(Decimal("0"))
    seen: list[Decimal] = [target]
    for _ in range(200):
        need, ohp_amount, cashflow_rows, financing, peak_neg = _g(target)
        if need == target:
            break
        if need in seen:
            # Rounded certificates make the required sum a step function of the sum itself, so it can alternate
            # between neighbours. The defined answer is then the smallest sum at the stated amount precision that
            # covers its own cost, risk, financing and OH&P (searched upward one precision step at a time).
            if f["amt_mode"] == "NONE":
                raise RuntimeError(f"[MODEL] The tender sum does not settle (cycle at {need}).")
            unit = Decimal(1).scaleb(-int(f["amt_dec"]))
            target = min(seen[seen.index(need):])
            for _ in range(100000):
                need, ohp_amount, cashflow_rows, financing, peak_neg = _g(target)
                if target >= need:
                    break
                target += unit
            else:
                raise RuntimeError("[MODEL] No tender sum covers its own financing within the search range.")
            break
        seen.append(need)
        target = need
    else:
        raise RuntimeError("[MODEL] The tender sum did not settle within 200 iterations.")
    financing_surplus = target - need

    # Spread the target over the measured dry cost (uniformly, or by the Engineer's discipline weights).
    def _w(it: dict[str, Any]) -> Decimal:
        return weights[str(it["discipline"]).strip()] if weights else Decimal("1")

    denom = sum(
        (_ext(f, str(it["master_boq_id"]), _num(it["quantity"]), _num(it["dry_unit_rate"])) * _w(it)
         for it in items if str(it["row_kind"]).upper() == "MEASURED_ITEM"),
        Decimal("0"),
    )
    factor = target / denom
    rates_for_writeback: dict[str, Decimal] = {}
    schedule: list[dict[str, Any]] = []
    for it in items:
        mid = str(it["master_boq_id"])
        kind = str(it["row_kind"]).upper()
        if kind == "PROVISIONAL_SUM":
            schedule.append({**it, "selling_unit_rate": None, "selling_amount": _num(it["dry_amount"])})
            continue
        sell = rate_r(_num(it["dry_unit_rate"]) * _w(it) * factor)
        rates_for_writeback[mid] = sell
        if kind == "RATE_ONLY":
            schedule.append({**it, "selling_unit_rate": sell, "selling_amount": None})
            continue
        q = _num(it["quantity"])
        schedule.append({
            **it,
            "dry_amount": _ext(f, mid, q, _num(it["dry_unit_rate"])),
            "uplift_multiplier": _w(it) * factor,
            "selling_unit_rate": sell,
            "selling_amount": amt(_ext(f, mid, q, sell)),
        })

    measured = [(i, s) for i, s in enumerate(schedule) if str(s["row_kind"]).upper() == "MEASURED_ITEM"]
    adjusted: dict[str, int] = {}
    if f["drift"] == "absorb_by_rate_adjustment":
        adjusted = _absorb_drift(f, schedule, measured, rates_for_writeback, target, amt)
    rounded_sum = sum((s["selling_amount"] for _, s in measured), Decimal("0"))
    rounding_variance = rounded_sum - target
    final_sum = rounded_sum + ps_total

    wb = _build_settlement_workbook(f, prelims, cashflow_rows, schedule, risk, ohp_amount, ps_total, peak_neg, fb)
    settlement_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(settlement_xlsx))
    settlement_recalc = recalculate_and_verify_xlsx(settlement_xlsx)

    writeback_report = None
    if client_boq_orig and schema_json_path and client_boq_out:
        raw_sc = json.loads(schema_json_path.read_text(encoding="utf-8-sig"))
        wb_sc = (raw_sc.get("excel_schemas") or {}).get(client_boq_orig.name) or raw_sc
        amount_rounding = None if f["amt_mode"] == "NONE" else (int(f["amt_dec"]), f["amt_mode"])
        try:
            writeback_report = writeback_rates_to_client_boq(
                client_boq_orig, client_boq_out, wb_sc, rates_for_writeback, amount_rounding=amount_rounding
            )
        except ValueError as err:
            if "ZERO_BLANK_WRITEBACK_GATE" not in str(err):
                raise
            # Measured bill rows with no closed rate: which rows to add is the Engineer's decision, never a 0 rate.
            fb._miss(_q("dry_cost_items", "Every measured bill row needs a selling rate before the bill is returned.",  # noqa: SLF001
                        f"The client bill has measured rows with no dry-cost line ({str(err)[-300:]}). Add them to the "
                        "dry-cost build-up (cite the rate source) or confirm how each is priced.",
                        "توجد بنود مقاسة في مقايسة المالك بدون سطر تكلفة مباشرة. أضفها إلى جدول التكلفة (مع المصدر) أو "
                        "أكّد طريقة تسعير كل منها."), "misses measured rows of the client bill", None)
            _require()

    if db_path and db_path.exists():
        amounts = {str(s["master_boq_id"]): s["selling_amount"] for s in schedule if s.get("selling_amount") is not None}
        db = TenderGraphDB(db_path)
        with db.conn:
            for mid, sr in rates_for_writeback.items():
                db.conn.execute(
                    "UPDATE nodes SET unit_rate = ?, total_amount = ?, tracking_stage = 'SUBMITTED_SELLING_RATE' "
                    "WHERE node_id = ?",
                    (str(sr), None if amounts.get(mid) is None else str(amounts[mid]), mid),
                )
        db.close()

    return {
        "status": "ok",
        "result_status": "PROVISIONAL" if pending else "COMPLETE",
        "pending_confirmations": confirmation_table(pending),
        "settlement_workbook": str(settlement_xlsx),
        "measured_dry_cost": str(measured_dry),
        "preliminaries_total": str(prelims_total),
        "risk_contingency": str(risk),
        "peak_negative_cashflow": str(peak_neg),
        "net_financing_cost": str(financing),
        "ohp_amount": str(ohp_amount),
        "target_measured_selling_sum": str(target),
        "target_cover_surplus": str(financing_surplus),
        "rounded_measured_selling_sum": str(rounded_sum),
        "rounding_variance": str(rounding_variance),
        "rates_adjusted_to_absorb_drift": len(adjusted),
        "provisional_sums": str(ps_total),
        "final_tender_sum_excl_vat": str(final_sum),
        "settlement_formula_verification": settlement_recalc,
        "client_boq_writeback": writeback_report,
        "model_definition": MODEL_DEFINITION,
        "fact_ledger": fb.ledger(),
    }


def _absorb_drift(f: dict[str, Any], schedule: list[dict[str, Any]], measured: list[tuple[int, dict[str, Any]]],
                  rates: dict[str, Decimal], target: Decimal, amt: Any) -> dict[str, int]:
    """Engineer-confirmed policy: close the rounding drift by moving rates in steps of the stated rate precision.

    Deterministic order (largest quantity first, then largest dry amount, then ID); a rate never goes below 0 and
    each extension always equals the stated amount rounding of qty x rate.
    """
    step = Decimal(1).scaleb(-int(f["rate_dec"]))
    zero = Decimal("0")
    cands = sorted(
        ((i, str(s["master_boq_id"]), _num(s["quantity"]), s["dry_amount"]) for i, s in measured
         if _num(s["quantity"]) > 0 and _num(s["dry_unit_rate"]) > 0),
        key=lambda t: (-t[2], -t[3], t[1]),
    )
    adj: dict[str, int] = {}

    def ext_of(i: int, mid: str, q: Decimal, r: Decimal) -> Decimal:
        return amt(_ext(f, mid, q, r))

    def apply(i: int, mid: str, q: Decimal, d: Decimal) -> Decimal:
        old = schedule[i]["selling_amount"]
        schedule[i]["selling_unit_rate"] += d
        schedule[i]["selling_amount"] = ext_of(i, mid, q, schedule[i]["selling_unit_rate"])
        rates[mid] = schedule[i]["selling_unit_rate"]
        adj[mid] = adj.get(mid, 0) + 1
        return schedule[i]["selling_amount"] - old

    delta = target - sum((s["selling_amount"] for _, s in measured), zero)
    # Pass 1: single steps that never overshoot.
    for _ in range(200):
        if delta == zero:
            break
        moved = False
        for i, mid, q, _d in cands:
            if delta == zero:
                break
            st = step if delta > zero else -step
            new_r = schedule[i]["selling_unit_rate"] + st
            if new_r < zero:
                continue
            ch = ext_of(i, mid, q, new_r) - schedule[i]["selling_amount"]
            if (delta > zero and zero < ch <= delta) or (delta < zero and delta <= ch < zero):
                delta -= apply(i, mid, q, st)
                moved = True
        if not moved:
            break
    # Pass 2: small multi-step moves on fractional quantities whose single step does not move the extension.
    for _ in range(50):
        if delta == zero:
            break
        best = None
        sign = 1 if delta > zero else -1
        for i, mid, q, _d in cands:
            for k in range(1, 101):
                new_r = schedule[i]["selling_unit_rate"] + step * sign * k
                if new_r < zero:
                    break
                ch = ext_of(i, mid, q, new_r) - schedule[i]["selling_amount"]
                if ch == zero:
                    continue
                if (delta > zero and zero < ch <= delta) or (delta < zero and delta <= ch < zero):
                    key = (adj.get(mid, 0), k)
                    if best is None or key < best[0]:
                        best = (key, i, mid, q, step * sign * k)
                break
        if best is None:
            break
        _, i, mid, q, d = best
        delta -= apply(i, mid, q, d)
    # Pass 3: one up-step and one down-step pair that strictly reduces the remaining drift.
    for _ in range(20):
        if delta == zero or len(cands) < 2:
            break
        best_pair = None
        ups, downs = [], []
        for i, mid, q, _d in sorted(cands, key=lambda t: (adj.get(t[1], 0), -t[3], t[1])):
            cur = schedule[i]["selling_amount"]
            up = ext_of(i, mid, q, schedule[i]["selling_unit_rate"] + step) - cur
            if up > zero and len(ups) < 40:
                ups.append((up, i, mid, q))
            if schedule[i]["selling_unit_rate"] >= step:
                dn = ext_of(i, mid, q, schedule[i]["selling_unit_rate"] - step) - cur
                if dn < zero and len(downs) < 40:
                    downs.append((dn, i, mid, q))
        for up, ui, umid, uq in ups:
            for dn, di, dmid, dq in downs:
                if ui == di:
                    continue
                score = (abs(delta - up - dn), up - dn)
                if score[0] < abs(delta) and (best_pair is None or score < best_pair[0]):
                    best_pair = (score, (ui, umid, uq), (di, dmid, dq))
        if best_pair is None:
            break
        _, (ui, umid, uq), (di, dmid, dq) = best_pair
        delta -= apply(ui, umid, uq, step)
        delta -= apply(di, dmid, dq, -step)
    return adj


def _build_settlement_workbook(f: dict[str, Any], prelims: list[dict[str, Any]], cashflow_rows: list[dict[str, Any]],
                               schedule: list[dict[str, Any]], risk: Decimal, ohp: Decimal, ps_total: Decimal,
                               peak_neg: Decimal, fb: FactBook) -> Any:
    wb = openpyxl.Workbook()
    ws_exec = wb.active
    ws_exec.title = "Executive_Settlement"
    ws_pre = wb.create_sheet("Preliminaries_BuildUp")
    ws_cf = wb.create_sheet("Cashflow_Model")
    ws_boq = wb.create_sheet("Selling_BOQ_Schedule")
    dec, mode = int(f["amt_dec"]), f["amt_mode"]

    def header(ws: Any, cols: list[str]) -> None:
        ws.append(cols)
        for c in range(1, len(cols) + 1):
            ws.cell(1, c).font = FONT_HEADER
            ws.cell(1, c).fill = FILL_NAVY
        ws.freeze_panes = "A2"

    header(ws_pre, ["Code", "Preliminary / Indirect Item", "Unit", "Quantity", "Unit Rate", "Total Amount"])
    for n, p in enumerate(prelims, start=1):
        r = n + 1
        ws_pre.append([p.get("code") or f"PRE-{n:02d}", p["description"], p["unit"], float(_num(p["quantity"])),
                       float(_num(p["unit_rate"])), f"=D{r}*E{r}"])
        ws_pre.cell(r, 6).font = FONT_FORMULA
        for cc in (4, 5, 6):
            ws_pre.cell(r, cc).number_format = "#,##0.00"
    if not prelims:
        ws_pre.append(["", "(Confirmed: no separate preliminaries)", "", None, None, None])
    pre_tot = ws_pre.max_row + 1
    ws_pre.append(["", "TOTAL SITE PRELIMINARIES & INDIRECTS", "", None, None, f"=SUM(F2:F{pre_tot - 1})"])
    ws_pre.cell(pre_tot, 6).font = FONT_FORMULA_BOLD
    ws_pre.cell(pre_tot, 6).number_format = "#,##0.00"
    auto_fit_columns(ws_pre)

    header(ws_cf, ["Month", "Cost Outflow", "Cash Inflow", "Monthly Net Cash", "Cumulative Cash Position",
                   "Monthly Financing Cost"])
    for r, row in enumerate(cashflow_rows, start=2):
        ws_cf.append([row["month"], float(row["outflow"]), float(row["inflow"]), f"=C{r}-B{r}",
                      f"=D{r}" if r == 2 else f"=E{r - 1}+D{r}", float(row["monthly_financing_cost"])])
        for cc in range(2, 7):
            ws_cf.cell(r, cc).number_format = "#,##0.00"
    cf_tot = len(cashflow_rows) + 2
    ws_cf.append(["TOTAL / PEAK", f"=SUM(B2:B{cf_tot - 1})", f"=SUM(C2:C{cf_tot - 1})", "",
                  f"=MIN(E2:E{cf_tot - 1})", f"=SUM(F2:F{cf_tot - 1})"])
    for cc in (2, 3, 5, 6):
        ws_cf.cell(cf_tot, cc).font = FONT_FORMULA_BOLD
        ws_cf.cell(cf_tot, cc).number_format = "#,##0.00"
    auto_fit_columns(ws_cf)

    header(ws_boq, ["Master_BOQ_ID", "Item Code", "Discipline", "Description", "Unit", "Quantity", "Dry Unit Rate",
                    "Dry Amount", "Selling Unit Rate", "Selling Amount"])
    r = 1
    for s in schedule:
        if str(s["row_kind"]).upper() != "MEASURED_ITEM":
            continue
        r += 1
        pct = s["master_boq_id"] in f["pct_lines"] and f["pct_rule"] == "qty_x_rate_div_100"
        ext = f"F{r}*I{r}/100" if pct else f"F{r}*I{r}"
        sell_f = _sheet_round(ext, dec, mode)
        ws_boq.append([
            s["master_boq_id"], s.get("item_code", ""), s.get("discipline", ""), s.get("description", ""),
            s.get("unit", ""), float(_num(s["quantity"])), float(_num(s["dry_unit_rate"])),
            f"=F{r}*G{r}/100" if pct else f"=F{r}*G{r}", float(s["selling_unit_rate"]),
            sell_f if sell_f else float(s["selling_amount"]),
        ])
        for cc in (6, 7, 8, 9, 10):
            ws_boq.cell(r, cc).number_format = "#,##0.00##"
    boq_tot = r + 1
    ws_boq.append(["", "", "", "TOTAL MEASURED WORKS", "", None, None, f"=SUM(H2:H{r})", None, f"=SUM(J2:J{r})"])
    for cc in (8, 10):
        ws_boq.cell(boq_tot, cc).font = FONT_FORMULA_BOLD
        ws_boq.cell(boq_tot, cc).number_format = "#,##0.00"
    auto_fit_columns(ws_boq)

    header(ws_exec, ["Commercial Settlement Component", "Amount / Metric", "Notes"])
    exec_rows = [
        ("1. Measured Direct Dry Cost (M+L+P+S)", f"=Selling_BOQ_Schedule!H{boq_tot}", "From the dry-cost build-up"),
        ("2. Site Preliminaries & Indirects", f"=Preliminaries_BuildUp!F{pre_tot}", f"{f['duration']} months duration"),
        ("3. Risk & Escalation Contingency", float(risk), f"{f['risk_pct']}% on {f.get('risk_base') or 'n/a'}"),
        ("4. Net Cash-Flow Financing Cost", f"=Cashflow_Model!F{cf_tot}", f"Peak negative cash: {peak_neg}"),
        ("5. Head-Office Overhead & Profit (OH&P)", float(ohp), f"{f['ohp_pct']}% on {f.get('ohp_base') or 'n/a'}"),
        ("6. Target Measured Selling Sum (Excl. PS)", "=SUM(B2:B6)", "Before rate rounding"),
        ("7. Measured Selling Sum from Rounded Rates", f"=Selling_BOQ_Schedule!J{boq_tot}", "Sum of extensions"),
        ("8. Rate-Rounding Variance", "=B8-B7", f"Policy: {f['drift']}"),
        ("9. Client Provisional Sums", float(ps_total), "Carried as stated"),
        ("10. FINAL COMMERCIAL TENDER SUM (Excl. VAT)", "=B8+B10", "See Provenance for every fact used"),
    ]
    for i, (lbl, val, note) in enumerate(exec_rows, start=2):
        ws_exec.append([lbl, val, note])
        ws_exec.cell(i, 2).number_format = "#,##0.00"
        if isinstance(val, str) and val.startswith("="):
            ws_exec.cell(i, 2).font = FONT_FORMULA_BOLD if i in (7, 8, 11) else FONT_FORMULA
    auto_fit_columns(ws_exec)
    write_provenance_sheet(wb, fb.ledger())
    return wb


def main() -> None:
    parser = argparse.ArgumentParser(description="Build the commercial closure workbook and write rates back into the client BOQ.")
    parser.add_argument("--config-json", required=True)
    parser.add_argument("--out-settlement", required=True)
    parser.add_argument("--client-boq", help="Original unpriced Client BOQ .xlsx")
    parser.add_argument("--schema-json", help="WorkbookSchemaContract or TenderIngestionContract JSON")
    parser.add_argument("--out-priced-boq", help="Output Priced Client BOQ .xlsx")
    parser.add_argument("--db", help="Optional path to tender_graph.db")
    parser.add_argument("--language", choices=["en", "ar"], help="Engineer's language for the NEEDS_ENGINEER envelope")
    args = parser.parse_args()
    try:
        res = close_commercial_bid(
            Path(args.config_json),
            Path(args.out_settlement),
            Path(args.client_boq) if args.client_boq else None,
            Path(args.schema_json) if args.schema_json else None,
            Path(args.out_priced_boq) if args.out_priced_boq else None,
            Path(args.db) if args.db else None,
        )
    except NeedsEngineer as err:
        emit_needs_engineer(err, language=args.language, findings=getattr(err, "findings", None))
    except (ValueError, RuntimeError) as err:
        print(f"[FAIL] {err}", file=sys.stderr)
        sys.exit(2)
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
