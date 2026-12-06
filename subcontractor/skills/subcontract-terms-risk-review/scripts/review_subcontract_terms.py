#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2", "pymupdf>=1.24.0", "python-docx>=1.1.0"]
# ///
"""Subcontract terms risk review: clause segmentation, cited risk register and numeric tokens.

Two-Pass, Zero-Hardcode, EITL:
- Pass 1 `--probe`: reports the document's line-start token shapes (digits masked as '#') and the repeated
  running lines (page headers / footers, digits masked) so the agent can write the structure contract. With
  `--clause-id-pattern` it also segments the clauses. The script holds no numbering pattern and no risk
  vocabulary of its own.
- Agent Brain: writes a `RiskTaxonomyContract`: `clause_id_pattern` (required), `strip_repeated_lines` (masked
  running lines to drop), topics with the phrases or clause ids that may evidence them.
- Pass 2 `--schema-json`: every keyword or clause-id hit is a PROPOSED flag with the full verbatim clause text and
  `[File - Page N - Clause X]`. A topic with no hit is proposed as NO_MATCH (not "silent": a keyword miss proves
  nothing). Only an Engineer review fact (`engineer_review[]`) turns a proposal into CONFIRMED or REJECTED.
"""

from __future__ import annotations

import argparse
from collections import Counter
import json
import re
import sys
import unicodedata
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_eitl import FactBook, NeedsEngineer, Question, emit_needs_engineer  # noqa: E402
from qs_excel_engine import FILL_ALERT, FILL_NAVY, FONT_HEADER, auto_fit_columns, to_decimal  # noqa: E402

_ARABIC_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789")
PCT_RE = re.compile(r"(\d+(?:[.,]\d+)?)\s*(?:%|٪)")
NUM_RE = re.compile(r"(?<![\w.])(\d{1,3}(?:[ ,]\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?)(?![\w.])")
REVIEW_VALUES = ("CONFIRMED", "REJECTED")
PROPOSED = "PROPOSED_FOR_ENGINEER_REVIEW"


def norm(s: str) -> str:
    return re.sub(r"\s+", " ", unicodedata.normalize("NFKC", s or "")).strip()


def mask_digits(s: str) -> str:
    return re.sub(r"\d+", "#", norm(s).translate(_ARABIC_DIGITS))


# ----------------------------------------------------------------------------------------------
# Document lines with page anchors
# ----------------------------------------------------------------------------------------------
def doc_lines(path: Path) -> list[dict[str, Any]]:
    """Return [{'page': n, 'text': line, 'x0', 'y0'}] in reading order. .docx / .txt use the paragraph / line index."""
    suf = path.suffix.lower()
    out: list[dict[str, Any]] = []
    if suf == ".pdf":
        import pymupdf

        doc = pymupdf.open(str(path))
        for pno, page in enumerate(doc, start=1):
            # Content-stream order keeps multi-column prose and table cells in reading order.
            for blk in page.get_text("dict")["blocks"]:
                for ln in blk.get("lines", []):
                    t = "".join(sp["text"] for sp in ln["spans"]).strip()
                    if t:
                        out.append({"page": pno, "text": t, "x0": ln["bbox"][0], "y0": round(ln["bbox"][1])})
    elif suf == ".docx":
        import docx

        d = docx.Document(str(path))
        counters: dict[int, int] = {}
        for i, para in enumerate(d.paragraphs, start=1):
            txt = para.text.strip()
            if not txt:
                continue
            numpr = para._p.pPr.numPr if para._p.pPr is not None else None
            if numpr is not None and numpr.ilvl is not None:
                lvl = int(numpr.ilvl.val)
                counters[lvl] = counters.get(lvl, 0) + 1
                for deeper in [k for k in counters if k > lvl]:
                    del counters[deeper]
                auto = ".".join(str(counters.get(k, 1)) for k in range(lvl + 1))
                txt = f"{auto} {txt}"  # derived Word auto-numbering (cited as paragraph index)
            for ln in txt.splitlines():
                out.append({"page": i, "text": ln, "x0": 0.0, "y0": 0})
    else:
        for i, ln in enumerate(path.read_text(encoding="utf-8-sig").splitlines(), start=1):
            if ln.strip():
                out.append({"page": i, "text": ln, "x0": 0.0, "y0": 0})
    return out


def repeated_line_candidates(lines: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Running-line candidates for the agent: the same digit-masked text on more than one page. Never stripped here."""
    pages: dict[str, set[int]] = {}
    ys: dict[str, Counter[int]] = {}
    sample: dict[str, str] = {}
    for ln in lines:
        m = mask_digits(ln["text"])
        if m:
            pages.setdefault(m, set()).add(ln["page"])
            ys.setdefault(m, Counter())[int(ln.get("y0") or 0)] += 1
            sample.setdefault(m, ln["text"])
    rows = [{"masked_text": m, "pages": len(pg), "y0_counts": {str(y): n for y, n in sorted(ys[m].items())}, "example": sample[m]}
            for m, pg in pages.items() if len(pg) > 1]
    return sorted(rows, key=lambda r: (-r["pages"], r["masked_text"]))


def line_start_shapes(lines: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """First-token shapes (digits masked) with counts and one example, so the agent can write clause_id_pattern."""
    cnt: Counter[str] = Counter()
    ex: dict[str, str] = {}
    for ln in lines:
        first = norm(ln["text"]).translate(_ARABIC_DIGITS).partition(" ")[0]
        if any(ch.isdigit() for ch in first):
            shape = re.sub(r"\d+", "#", first)
            cnt[shape] += 1
            ex.setdefault(shape, first)
    return [{"shape": k, "count": v, "example": ex[k]} for k, v in cnt.most_common(40)]


def strip_lines(lines: list[dict[str, Any]], declared: list[Any]) -> tuple[list[dict[str, Any]], dict[str, int]]:
    """Drop the running lines the contract declares: {"masked_text", "y0": [...]} (a PDF line must also sit at one
    of the declared heights, so the same words in the body are kept) or a bare masked string (any position)."""
    drop: dict[str, set[int] | None] = {}
    for d in declared:
        if isinstance(d, dict):
            drop[norm(str(d.get("masked_text")))] = {int(y) for y in (d.get("y0") or [])} or None
        else:
            drop[norm(str(d))] = None
    counts = {m: 0 for m in drop}
    kept = []
    for ln in lines:
        m = mask_digits(ln["text"])
        if m in drop and (drop[m] is None or int(ln.get("y0") or 0) in drop[m]):
            counts[m] += 1
        else:
            kept.append(ln)
    return kept, counts


def segment_clauses(lines: list[dict[str, Any]], pattern: str, max_label_x: float | None,
                    label_x_positions: list[float] | None = None) -> list[dict[str, Any]]:
    """Split lines into clauses at structural numbering labels.

    `label_x_positions` (from the probe's `label_x`) restricts labels to the document's numbering margins,
    so a wrapped line that happens to start with a number ("12 years after ...") is not a new clause.
    """
    pat = re.compile(pattern)
    clauses: list[dict[str, Any]] = []
    cur: dict[str, Any] | None = None
    for ln in lines:
        text = norm(ln["text"]).translate(_ARABIC_DIGITS)
        if not text:
            continue
        first, _, rest = text.partition(" ")
        label_ok = bool(pat.fullmatch(first.rstrip(".)")))
        x_ok = (max_label_x is None or ln["x0"] <= max_label_x) and (
            not label_x_positions or any(abs(ln["x0"] - x) <= 3.0 for x in label_x_positions))
        if label_ok and x_ok:
            cur = {"clause": first.rstrip(".)"), "page": ln["page"], "text": rest, "x0": ln["x0"]}
            clauses.append(cur)
        elif cur is not None:
            cur["text"] = (cur["text"] + " " + text).strip()
    return clauses


def extract_numbers(text: str, duration_tokens: list[str]) -> dict[str, list[str]]:
    """Numeric tokens as written in the clause. They are reading aids, never values used in a calculation."""
    t = text.translate(_ARABIC_DIGITS)
    pcts = [m.group(1).replace(",", ".") for m in PCT_RE.finditer(t)]
    durations: list[str] = []
    for tok in duration_tokens:
        for m in re.finditer(rf"(\d+(?:\.\d+)?)\s*(?:\([^)]*\)\s*)?{re.escape(tok)}\b", t, flags=re.IGNORECASE):
            durations.append(f"{m.group(1)} {tok}")
    numbers = []
    for m in NUM_RE.finditer(t):
        d = to_decimal(m.group(1))
        if d is not None:
            numbers.append(str(d))
    return {"percentages": pcts, "durations": durations, "numbers": numbers}


def _reviews(contract: dict[str, Any]) -> tuple[dict[tuple[str, str], dict[str, Any]], FactBook]:
    """Engineer reviews of proposed flags. A review is the Engineer's decision: a document source is refused."""
    fb = FactBook({})
    out: dict[tuple[str, str], dict[str, Any]] = {}
    for rv in contract.get("engineer_review") or []:
        topic, clause = str(rv.get("topic")), str(rv.get("clause") if rv.get("clause") is not None else "-")
        field = f"engineer_review[{topic}|{clause}]"
        q = Question(field, "Only the Engineer confirms or rejects a proposed risk flag.",
                     f"Does clause {clause} evidence the risk '{topic}'? A) CONFIRMED  B) REJECTED",
                     f"هل يثبت البند {clause} الخطر '{topic}'؟ أ) مؤكد  ب) مرفوض")
        src = rv.get("source") if isinstance(rv, dict) else None
        sub = FactBook({"r": rv if isinstance(rv, dict) else None})
        val = sub.get("r", q, kind="enum", choices=REVIEW_VALUES)
        if val is not None and (src or {}).get("type") != "engineer":
            sub.missing.append({"field": field, "reason": f"'{field}' is a review decision: only an engineer source is accepted",
                                "question": q.as_dict()})
            sub.used.clear()
            val = None
        fb.used.extend(sub.used)
        fb.missing.extend(sub.missing)
        if val is not None:
            out[(topic, clause)] = {"status": val, "source": src}
    return out, fb


def review(path: Path, contract: dict[str, Any]) -> tuple[dict[str, Any], FactBook]:
    pattern = contract.get("clause_id_pattern")
    if not pattern:
        raise ValueError("[AGENT_SCHEMA_REQUIRED] clause_id_pattern is required: read the probe's line_start_shapes "
                         "and write the document's own clause numbering pattern.")
    max_x = contract.get("clause_label_max_x")
    lines = doc_lines(path)
    page_ranges = [(int(a), int(b)) for a, b in (contract.get("page_ranges") or [])]
    if page_ranges:
        lines = [ln for ln in lines if any(a <= ln["page"] <= b for a, b in page_ranges)]
    lines, stripped = strip_lines(lines, list(contract.get("strip_repeated_lines") or []))
    ignore = [re.compile(p) for p in (contract.get("ignore_line_patterns") or [])]
    if ignore:
        lines = [ln for ln in lines if not any(rx.search(ln["text"]) for rx in ignore)]
    clauses = segment_clauses(lines, str(pattern), float(max_x) if max_x is not None else None,
                              [float(x) for x in (contract.get("clause_label_x_positions") or [])])
    prefix = str(contract.get("clause_prefix") or "")
    dur_tokens = [str(t) for t in (contract.get("duration_unit_tokens") or [])]
    reviews, fb = _reviews(contract)
    register: list[dict[str, Any]] = []
    not_found: list[dict[str, Any]] = []
    for topic in contract.get("risk_topics") or []:
        name = str(topic.get("topic"))
        phrases = [norm(p).casefold() for p in (topic.get("match_any") or []) if norm(p)]
        ids = {str(x) for x in (topic.get("clause_ids") or [])}
        hits = []
        for cl in clauses:
            body = norm(cl["text"]).casefold()
            matched = [p for p in phrases if p in body]
            if matched or cl["clause"] in ids:
                hits.append((cl, matched))
        if not hits:
            rv = reviews.get((name, "-"))
            not_found.append({"topic": name, "proposed_severity": str(topic.get("severity_if_absent") or topic.get("severity") or ""),
                              "finding": "NO_MATCH: none of the contract's phrases or clause ids occur in the segmented clauses; "
                                         "the Engineer confirms whether the document is silent",
                              "review_status": rv["status"] if rv else PROPOSED})
            continue
        for cl, matched in hits:
            rv = reviews.get((name, f"{prefix}{cl['clause']}"))
            register.append({
                "topic": name,
                "proposed_severity": str(topic.get("severity") or ""),
                "clause": f"{prefix}{cl['clause']}",
                "page": cl["page"],
                "basis": "KEYWORD_MATCH" if matched else "AGENT_CITED_CLAUSE_ID",
                "matched_phrases": matched,
                "clause_text": norm(cl["text"]),
                **extract_numbers(cl["text"], dur_tokens),
                "citation": f"[{path.name} - Page {cl['page']} - Clause {prefix}{cl['clause']}]",
                "agent_note": str(topic.get("why") or ""),
                "review_status": rv["status"] if rv else PROPOSED,
            })
    pending = [r for r in register if r["review_status"] == PROPOSED] + [n for n in not_found if n["review_status"] == PROPOSED]
    res = {"clauses_segmented": len(clauses), "repeated_lines_stripped": stripped, "register": register,
           "not_found": not_found, "proposed_pending_review": len(pending)}
    if pending:
        p = pending[0]
        where = f"clause {p['clause']} {p['citation']}" if "clause" in p else "no clause (NO_MATCH)"
        res["next_review_question"] = {
            "field": f"engineer_review[{p['topic']}|{p.get('clause', '-')}]",
            "question_en": f"Proposed flag '{p['topic']}' at {where}. A) CONFIRMED  B) REJECTED",
            "question_ar": f"علامة مقترحة '{p['topic']}' في {where}. أ) مؤكد  ب) مرفوض",
        }
    return res, fb


def write_register(out: Path, res: dict[str, Any], src: str, ledger: list[dict[str, Any]]) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Subcontract_Risk_Register"
    hdr = ["Topic", "Proposed Severity", "Review Status", "Basis", "Clause", "Page", "Percentages", "Durations", "Numbers",
           "Verbatim Clause Text", "Citation", "Agent Note"]
    ws.append(hdr)
    for c in range(1, len(hdr) + 1):
        ws.cell(1, c).font = FONT_HEADER
        ws.cell(1, c).fill = FILL_NAVY
    for r in res["register"]:
        ws.append([r["topic"], r["proposed_severity"], r["review_status"], r["basis"], r["clause"], r["page"],
                   ", ".join(r["percentages"]), ", ".join(r["durations"]), ", ".join(r["numbers"]), r["clause_text"],
                   r["citation"], r["agent_note"]])
        ws.cell(ws.max_row, 10).alignment = Alignment(wrap_text=True, vertical="top")
    for nf in res["not_found"]:
        ws.append([nf["topic"], nf["proposed_severity"], nf["review_status"], "NO_MATCH", "-", "-", "", "", "",
                   nf["finding"], f"[{src} - segmented clauses]", ""])
        for c in range(1, len(hdr) + 1):
            ws.cell(ws.max_row, c).fill = FILL_ALERT
    auto_fit_columns(ws)
    ws.column_dimensions["J"].width = 90
    pv = wb.create_sheet("Provenance")
    pv.append(["Field", "Value", "Source"])
    for e in ledger:
        s = e["source"]
        pv.append([e["field"], e["value"], f"Engineer: Q '{s.get('question')}' A '{s.get('answer')}' at {s.get('confirmed_at')}"])
    wb.save(str(out))


def main() -> None:
    ap = argparse.ArgumentParser(description="Cited subcontract terms risk register (proposed flags for Engineer review).")
    ap.add_argument("--input", required=True)
    ap.add_argument("--probe", action="store_true")
    ap.add_argument("--clause-id-pattern", help="probe only: segment with this pattern (from line_start_shapes)")
    ap.add_argument("--schema-json")
    ap.add_argument("--out-xlsx")
    args = ap.parse_args()
    path = Path(args.input)
    if args.probe:
        lines = doc_lines(path)
        out: dict[str, Any] = {"file": path.name, "lines": len(lines), "line_start_shapes": line_start_shapes(lines),
                               "repeated_line_candidates": repeated_line_candidates(lines)}
        if args.clause_id_pattern:
            clauses = segment_clauses(lines, args.clause_id_pattern, None)
            out.update({
                "clause_id_pattern": args.clause_id_pattern,
                "clauses_count": len(clauses),
                "label_x_histogram": {str(k): v for k, v in sorted(Counter(round(c.get("x0", 0.0)) for c in clauses).items())},
                "clauses": [{"clause": c["clause"], "page": c["page"], "label_x": round(c.get("x0", 0.0), 1), "chars": len(c["text"]),
                             "head": c["text"][:160], "percentages": extract_numbers(c["text"], [])["percentages"]} for c in clauses],
            })
        print(json.dumps(out, ensure_ascii=False, indent=2))
        return
    if not args.schema_json:
        print("[AGENT_SCHEMA_REQUIRED] Run --probe, read the clauses, then pass a RiskTaxonomyContract via --schema-json.", file=sys.stderr)
        sys.exit(4)
    contract = json.loads(Path(args.schema_json).read_text(encoding="utf-8-sig"))
    try:
        res, fb = review(path, contract)
    except ValueError as exc:
        print(str(exc), file=sys.stderr)
        sys.exit(4)
    try:
        fb.require_complete()
    except NeedsEngineer as err:
        emit_needs_engineer(err, language=contract.get("language"))
    if args.out_xlsx:
        write_register(Path(args.out_xlsx), res, path.name, fb.ledger())
        res["risk_register_xlsx"] = args.out_xlsx
    res["status"] = PROPOSED if res["proposed_pending_review"] else "ok"
    res["provenance"] = fb.ledger()
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
