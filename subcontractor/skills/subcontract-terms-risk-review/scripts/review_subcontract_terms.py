#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2", "pymupdf>=1.24.0", "python-docx>=1.1.0"]
# ///
"""Subcontract terms risk review: clause segmentation, cited risk register and numeric term extraction.

Two-Pass, Zero-Hardcode:
- Pass 1 `--probe`: segments a subcontract / enquiry (.pdf, .docx, .txt) into numbered clauses using a
  STRUCTURAL numbering pattern only, and reports per-clause page, length and every percentage / number
  token. No risk vocabulary lives in this script.
- Agent Brain: reads the clauses in the document's own language and writes a `RiskTaxonomyContract`
  (topics such as pay-when-paid, set-off, LDs, retention, bonds, flow-down, time bars, deemed inclusion),
  each with the exact phrases or clause ids that evidence it, plus the duration unit words of the language.
- Pass 2 `--schema-json`: deterministic register: every topic -> matched clauses with verbatim excerpt,
  page citation `[File - Page N - Clause X]`, extracted percentages / durations / amounts, and a
  NOT_FOUND line for every expected topic the document is silent on (silence is itself a risk).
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

from qs_excel_engine import FILL_ALERT, FILL_NAVY, FONT_HEADER, auto_fit_columns, to_decimal  # noqa: E402

# Structural default: decimal outline numbering at the start of a line ("1", "1.3", "2.1.4", "14.2.3").
DEFAULT_CLAUSE_PATTERN = r"^\d{1,3}(?:\.\d{1,3}){0,4}$"
_ARABIC_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789")
PCT_RE = re.compile(r"(\d+(?:[.,]\d+)?)\s*(?:%|٪)")
NUM_RE = re.compile(r"(?<![\w.])(\d{1,3}(?:[ ,]\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?)(?![\w.])")


def norm(s: str) -> str:
    return re.sub(r"\s+", " ", unicodedata.normalize("NFKC", s or "")).strip()


# ----------------------------------------------------------------------------------------------
# Document lines with page anchors
# ----------------------------------------------------------------------------------------------
def doc_lines(path: Path) -> list[dict[str, Any]]:
    """Return [{'page': n, 'text': line}] in reading order. Pages are 1-based; .docx uses paragraph index."""
    suf = path.suffix.lower()
    out: list[dict[str, Any]] = []
    if suf == ".pdf":
        import pymupdf

        doc = pymupdf.open(str(path))
        raw: list[dict[str, Any]] = []
        for pno, page in enumerate(doc, start=1):
            # Content-stream order keeps multi-column prose and table cells in reading order.
            for blk in page.get_text("dict")["blocks"]:
                for ln in blk.get("lines", []):
                    t = "".join(sp["text"] for sp in ln["spans"]).strip()
                    if t:
                        raw.append({"page": pno, "text": t, "x0": ln["bbox"][0], "y0": round(ln["bbox"][1])})
        # Structural running header/footer removal: identical text at the same height on >= half the pages.
        n_pages = max(1, doc.page_count)
        seen: dict[tuple[str, int], set[int]] = {}
        for r in raw:
            seen.setdefault((r["text"], r["y0"]), set()).add(r["page"])
        running = {k for k, pg in seen.items() if n_pages >= 3 and len(pg) >= max(2, n_pages // 2)}
        out = [r for r in raw if (r["text"], r["y0"]) not in running]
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
                out.append({"page": i, "text": ln, "x0": 0.0})
    else:
        for i, ln in enumerate(path.read_text(encoding="utf-8-sig").splitlines(), start=1):
            if ln.strip():
                out.append({"page": i, "text": ln, "x0": 0.0})
    return out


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
    t = text.translate(_ARABIC_DIGITS)
    pcts = [m.group(1).replace(",", ".") for m in PCT_RE.finditer(t)]
    durations: list[str] = []
    for tok in duration_tokens:
        for m in re.finditer(rf"(\d+(?:\.\d+)?)\s*(?:\([^)]*\)\s*)?{re.escape(tok)}\b", t, flags=re.IGNORECASE):
            durations.append(f"{m.group(1)} {tok}")
    amounts = []
    for m in NUM_RE.finditer(t):
        d = to_decimal(m.group(1))
        if d is not None and d >= 1000:
            amounts.append(str(d))
    return {"percentages": pcts, "durations": durations, "amounts": amounts}


def review(path: Path, contract: dict[str, Any]) -> dict[str, Any]:
    pattern = str(contract.get("clause_id_pattern") or DEFAULT_CLAUSE_PATTERN)
    max_x = contract.get("clause_label_max_x")
    lines = doc_lines(path)
    page_ranges = [(int(a), int(b)) for a, b in (contract.get("page_ranges") or [])]
    if page_ranges:
        lines = [ln for ln in lines if any(a <= ln["page"] <= b for a, b in page_ranges)]
    ignore = [re.compile(p) for p in (contract.get("ignore_line_patterns") or [])]
    if ignore:
        lines = [ln for ln in lines if not any(rx.search(ln["text"]) for rx in ignore)]
    clauses = segment_clauses(lines, pattern, float(max_x) if max_x is not None else None,
                              [float(x) for x in (contract.get("clause_label_x_positions") or [])])
    prefix = str(contract.get("clause_prefix") or "")
    dur_tokens = [str(t) for t in (contract.get("duration_unit_tokens") or [])]
    register: list[dict[str, Any]] = []
    not_found: list[dict[str, str]] = []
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
            not_found.append({"topic": name, "severity": str(topic.get("severity_if_absent") or topic.get("severity") or ""),
                              "finding": "NOT_FOUND: the document is silent on this topic"})
            continue
        for cl, matched in hits:
            excerpt = cl["text"]
            if matched:
                i = norm(excerpt).casefold().find(matched[0])
                excerpt = norm(excerpt)[max(0, i - 160): i + 340]
            nums = extract_numbers(cl["text"], dur_tokens)
            register.append({
                "topic": name,
                "severity": str(topic.get("severity") or ""),
                "clause": f"{prefix}{cl['clause']}",
                "page": cl["page"],
                "matched_phrases": matched,
                "excerpt": excerpt[:500],
                **nums,
                "citation": f"[{path.name} - Page {cl['page']} - Clause {prefix}{cl['clause']}]",
                "engineer_note": str(topic.get("why") or ""),
            })
    return {"clauses_segmented": len(clauses), "register": register, "not_found": not_found}


def write_register(out: Path, res: dict[str, Any], src: str) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Subcontract_Risk_Register"
    hdr = ["Topic", "Severity", "Clause", "Page", "Percentages", "Durations", "Amounts", "Verbatim Excerpt", "Citation", "Engineer Note"]
    ws.append(hdr)
    for c in range(1, len(hdr) + 1):
        ws.cell(1, c).font = FONT_HEADER
        ws.cell(1, c).fill = FILL_NAVY
    for r in res["register"]:
        ws.append([r["topic"], r["severity"], r["clause"], r["page"], ", ".join(r["percentages"]), ", ".join(r["durations"]),
                   ", ".join(r["amounts"]), r["excerpt"], r["citation"], r["engineer_note"]])
        ws.cell(ws.max_row, 8).alignment = Alignment(wrap_text=True, vertical="top")
    for nf in res["not_found"]:
        ws.append([nf["topic"], nf["severity"], "-", "-", "", "", "", nf["finding"], f"[{src} - whole document]", ""])
        for c in range(1, len(hdr) + 1):
            ws.cell(ws.max_row, c).fill = FILL_ALERT
    auto_fit_columns(ws)
    ws.column_dimensions["H"].width = 90
    wb.save(str(out))


def main() -> None:
    ap = argparse.ArgumentParser(description="Cited subcontract terms risk register (pay-when-paid, set-off, LDs, retention, bonds).")
    ap.add_argument("--input", required=True)
    ap.add_argument("--probe", action="store_true")
    ap.add_argument("--clause-id-pattern", default=DEFAULT_CLAUSE_PATTERN)
    ap.add_argument("--schema-json")
    ap.add_argument("--out-xlsx")
    args = ap.parse_args()
    path = Path(args.input)
    if args.probe:
        clauses = segment_clauses(doc_lines(path), args.clause_id_pattern, None)
        print(json.dumps({
            "file": path.name,
            "clause_id_pattern": args.clause_id_pattern,
            "clauses_count": len(clauses),
            "label_x_histogram": {str(k): v for k, v in sorted(Counter(round(c.get("x0", 0.0)) for c in clauses).items())},
            "clauses": [{"clause": c["clause"], "page": c["page"], "label_x": round(c.get("x0", 0.0), 1), "chars": len(c["text"]), "head": c["text"][:160],
                         "percentages": extract_numbers(c["text"], [])["percentages"]} for c in clauses],
        }, ensure_ascii=False, indent=2))
        return
    if not args.schema_json:
        print("[AGENT_SCHEMA_REQUIRED] Run --probe, read the clauses, then pass a RiskTaxonomyContract via --schema-json.", file=sys.stderr)
        sys.exit(4)
    contract = json.loads(Path(args.schema_json).read_text(encoding="utf-8-sig"))
    res = review(path, contract)
    if args.out_xlsx:
        write_register(Path(args.out_xlsx), res, path.name)
        res["risk_register_xlsx"] = args.out_xlsx
    res["status"] = "ok"
    res["eitl_next_question"] = (
        f"{len(res['not_found'])} expected risk topic(s) are not addressed by the document ({', '.join(n['topic'] for n in res['not_found'])}). "
        "A) Raise as tender qualifications  B) Ask the Main Contractor to confirm in writing  C) Accept as silent"
        if res["not_found"] else "")
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
