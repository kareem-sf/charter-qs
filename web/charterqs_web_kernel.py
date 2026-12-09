#!/usr/bin/env python3
"""CharterQS Zero-Install Web-Chat Sandbox Micro-Kernel (`web/charterqs_web_kernel.py`).

Compact single-file Python 3.11+ micro-kernel for air-gapped Web Chat Code Interpreters
(ChatGPT Web/Enterprise, Claude.ai/Cowork, Gemini Web):
- `probe` & `parse-boq` work on `.xlsx`/`.xlsm`/`.docx` with 100% Python stdlib (`zipfile + ElementTree`)
  even when `openpyxl` is absent, and upgrade to `openpyxl` automatically when installed.
- `writeback` performs atomic Zero-Mutation Client `.xlsx` rate write-back (requires `openpyxl`).
- When bundled inside `charterqs.pyz`, automatically delegates `parse-boq` and `writeback` to `_shared/qs_excel_engine` when available.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import sys
import tempfile
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any

ZERO_DEC = {"BIF", "CLP", "DJF", "GNF", "ISK", "JPY", "KMF", "KRW", "PYG", "RWF", "UGX", "UYI", "VND", "VUV", "XAF", "XOF", "XPF"}
THREE_DEC = {"BHD", "IQD", "JOD", "KWD", "LYD", "OMR", "TND", "KD", "BD", "JD", "DT"}
FOUR_DEC = {"CLF", "UYW"}
UNIT_DENY = {
    "AMP", "BAG", "BAR", "BBL", "BOX", "BTU", "CAL", "CFM", "CM", "CM2", "CM3", "CUM", "CWT", "DAY", "DEG", "DOZ",
    "FT", "FT2", "FT3", "GAL", "GPM", "HA", "HEC", "HP", "HR", "HRS", "HZ", "IN", "INC", "KG", "KGS", "KM", "KM2",
    "KN", "KPA", "KW", "KVA", "KWH", "LB", "LBS", "LIN", "LIT", "LPM", "LOT", "LTR", "LUX", "MAX", "MIN", "ML",
    "MM", "MM2", "MM3", "MPA", "MTR", "MTS", "MW", "MWH", "NOS", "OHM", "OZ", "OZS", "PAIR", "PCS", "PKT", "PSI",
    "QTY", "REV", "RFT", "RM", "RMT", "RPM", "SEC", "SET", "SFT", "SQF", "SQM", "SQY", "SUM", "SYD", "TON", "TR",
    "TRN", "UNT", "VOL", "WAT", "WK", "WKS", "YD", "YDS", "YR", "YRS", "NAN", "INF",
}
AR_MAP = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹٫٬", "01234567890123456789.,")
BIDI_RE = re.compile(r"[\u200b-\u200f\u202a-\u202e\u2066-\u2069\ufeff\u00a0\u202f]")


def resolve_dp(cur: str, explicit: Any = None) -> int:
    if explicit is not None and str(explicit).strip() != "":
        return int(explicit)
    c = cur.upper()
    return 4 if c in FOUR_DEC else (3 if c in THREE_DEC else (0 if c in ZERO_DEC else 2))


def qdec(val: Decimal, dp: int = 2) -> Decimal:
    return val.quantize(Decimal(10) ** (-dp) if dp > 0 else Decimal("1"), rounding=ROUND_HALF_UP)


def to_dec(val: Any, comma_mode: str = "auto") -> Decimal | None:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, Decimal)):
        d = Decimal(val) if isinstance(val, int) else val
        return d if d.is_finite() else None
    if isinstance(val, float):
        return Decimal(str(val)) if Decimal(str(val)).is_finite() else None
    s = BIDI_RE.sub(" ", str(val).translate(AR_MAP)).strip()
    if not s or "\n" in s or s.lower() in {"-", "--", "n/a", "nil", "tba", "rate only", "incl.", "included"}:
        return None
    neg = False
    for _ in range(3):
        changed = False
        if s.startswith("(") and s.endswith(")"):
            neg, s, changed = True, s[1:-1].strip(), True
        elif s and s[0] in "+-−":
            neg, s, changed = neg or (s[0] in "-−"), s[1:].strip(), True
        elif s and s[-1] in "-−":
            neg, s, changed = True, s[:-1].strip(), True
        if s and unicodedata.category(s[0]) == "Sc":
            s, changed = s[1:].strip(), True
        elif s and unicodedata.category(s[-1]) == "Sc":
            s, changed = s[:-1].strip(), True
        else:
            mp = re.match(r"^([A-Za-z]{3})\.?(?=[ \t+\-(0-9.])", s)
            ms = re.search(r"[ \t]*([A-Za-z]{3})\.?$", s) if not mp else None
            if mp and mp.group(1).upper() not in UNIT_DENY:
                s, changed = s[mp.end() :].strip(), True
            elif ms and ms.group(1).upper() not in UNIT_DENY and any(ch.isdigit() for ch in s[: ms.start()]):
                s, changed = s[: ms.start()].strip(), True
        if not changed:
            break
    s = re.sub(r"(?<=\d)['\u2019](?=\d{3}(?:\D|$))", "", s).replace(" ", "")
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    elif "," in s:
        if comma_mode == "true" or re.fullmatch(r"0+,\d+|\d+,\d{1,2}|\d+,\d{4,}", s):
            s = s.replace(",", ".") if s.count(",") == 1 else ""
        elif re.fullmatch(r"[1-9]\d{0,2}(?:,\d{3})+", s):
            s = s.replace(",", "")
        else:
            return None
    elif s.count(".") > 1:
        s = s.replace(".", "") if re.fullmatch(r"[1-9]\d{0,2}(?:\.\d{3})+", s) else ""
    elif comma_mode == "true" and re.fullmatch(r"[1-9]\d{0,2}\.\d{3}", s):
        s = s.replace(".", "")
    if not s or any(c.isalpha() for c in s.replace("e", "").replace("E", "")):
        return None
    try:
        d = Decimal(s)
        return (-d if neg and d != 0 else d) if d.is_finite() else None
    except InvalidOperation:
        return None


def _safe_sheet_map(sheetnames: list[str]) -> dict[str, str]:
    raw_map: dict[str, str] = {}
    counts: dict[str, int] = {}
    for idx, s in enumerate(sheetnames, 1):
        base = re.sub(r"[^A-Za-z0-9]+", "_", s).strip("_").upper()[:18]
        tok = base if base else f"S{idx}_{hashlib.sha256(s.encode('utf-8')).hexdigest()[:6].upper()}"
        raw_map[s] = tok
        counts[tok] = counts.get(tok, 0) + 1
    return {
        s: (f"{tok}_{hashlib.sha256(s.encode('utf-8')).hexdigest()[:6].upper()}" if counts[tok] > 1 else tok)
        for s, tok in raw_map.items()
    }


def _extract_xlsx_xml_sheets(path: Path) -> tuple[list[tuple[str, str, list[tuple[int, bool, dict[int, tuple[Any, str]]]]]], dict[str, str]]:
    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        shared: list[str] = []
        if "xl/sharedStrings.xml" in names:
            for si in ET.fromstring(zf.read("xl/sharedStrings.xml")).findall("m:si", ns):
                shared.append("".join(t.text or "" for t in si.findall(".//m:t", ns)))
        rels = {el.attrib["Id"]: el.attrib.get("Target", "") for el in ET.fromstring(zf.read("xl/_rels/workbook.xml.rels")) if "Id" in el.attrib}
        wb_xml = ET.fromstring(zf.read("xl/workbook.xml"))
        parsed_sheets: list[tuple[str, str, list[tuple[int, bool, dict[int, tuple[Any, str]]]]]] = []
        snames: list[str] = []
        for sh in wb_xml.findall(".//m:sheets/m:sheet", ns):
            sname = sh.attrib.get("name", "Sheet")
            snames.append(sname)
            state = sh.attrib.get("state", "visible")
            rid = next((v for k, v in sh.attrib.items() if k.endswith("id")), "")
            tgt = rels.get(rid, "").lstrip("/")
            tgt = tgt if tgt.startswith("xl/") else f"xl/{tgt}"
            rows_data: list[tuple[int, bool, dict[int, tuple[Any, str]]]] = []
            if tgt in names:
                for r_el in ET.fromstring(zf.read(tgt)).findall(".//m:sheetData/m:row", ns):
                    r_no = int(r_el.attrib.get("r", "0") or 0)
                    hid = r_el.attrib.get("hidden", "0") in ("1", "true")
                    cmap: dict[int, tuple[Any, str]] = {}
                    for c_el in r_el.findall("m:c", ns):
                        ref = c_el.attrib.get("r", "")
                        col_lets = "".join(ch for ch in ref if ch.isalpha()).upper()
                        c_idx = 0
                        for ch in col_lets:
                            c_idx = c_idx * 26 + (ord(ch) - 64)
                        t = c_el.attrib.get("t", "")
                        f_el, v_el = c_el.find("m:f", ns), c_el.find("m:v", ns)
                        val: Any = v_el.text if v_el is not None else None
                        if t == "s" and val is not None and val.isdigit() and int(val) < len(shared):
                            val = shared[int(val)]
                        elif t == "inlineStr":
                            val = "".join(x.text or "" for x in c_el.findall(".//m:t", ns))
                        ftxt = f"={f_el.text}" if (f_el is not None and f_el.text) else ""
                        if c_idx > 0:
                            cmap[c_idx] = (val, ftxt)
                    if cmap:
                        rows_data.append((r_no, hid, cmap))
            parsed_sheets.append((sname, state, rows_data))
        return parsed_sheets, _safe_sheet_map(snames)


def probe_any(target: Path) -> dict[str, Any]:
    files = [target] if target.is_file() else sorted(
        p for p in target.rglob("*")
        if p.is_file() and not p.name.startswith(("~$", ".~lock.", "."))
    )
    out: dict[str, Any] = {"files_count": len(files), "workbooks": {}, "pdfs": {}, "docx": {}, "other": []}
    for f in files:
        ext = f.suffix.lower()
        try:
            if ext in (".xlsx", ".xlsm"):
                psheets, _ = _extract_xlsx_xml_sheets(f)
                out["workbooks"][f.name] = {
                    "workbook_file": f.name,
                    "sheets": [
                        {
                            "sheet_name": sn,
                            "sheet_state": st,
                            "non_empty_rows": len(rdata),
                            "sample_rows": [
                                {"row": rno, "cells": {f"C{ci}": ({"v": v, "f": ft} if ft else v) for ci, (v, ft) in cm.items()}}
                                for rno, _hid, cm in (rdata[:18] + rdata[-6:] if len(rdata) > 24 else rdata)
                            ],
                        }
                        for sn, st, rdata in psheets
                    ],
                }
            elif ext == ".pdf":
                import pypdf
                rd = pypdf.PdfReader(str(f))
                out["pdfs"][f.name] = {"pages": len(rd.pages), "front_preview": [(rd.pages[i].extract_text() or "")[:500] for i in range(min(3, len(rd.pages)))]}
            elif ext == ".docx":
                with zipfile.ZipFile(f, "r") as zf:
                    xml_t = ET.fromstring(zf.read("word/document.xml"))
                    paras = ["".join(t.text or "" for t in p.iter() if t.tag.endswith("}t")).strip() for p in xml_t.iter() if p.tag.endswith("}p")]
                    out["docx"][f.name] = {"non_empty_blocks": len([x for x in paras if x]), "preview": [x for x in paras if x][:25]}
            else:
                out["other"].append(f.name)
        except Exception as exc:
            out.setdefault("errors", {})[f.name] = str(exc)
    return out


def parse_and_optionally_writeback(boq: Path, schema: dict[str, Any], rates: dict[str, Any] | None = None, out_path: Path | None = None) -> dict[str, Any]:
    # Delegate to full _shared/qs_excel_engine when bundled inside charterqs.pyz
    try:
        import qs_excel_engine as _qse
        if _qse.openpyxl is not None:
            rep = _qse.parse_boq_with_schema(boq, schema, include_hidden_rows=bool(schema.get("include_hidden_rows", False)))
            cur = str(schema.get("currency") or "USD").upper()
            dp = resolve_dp(cur, schema.get("currency_decimals"))
            rows_list = [r.__dict__ for r in rep.rows if r.row_kind in ("MEASURED_ITEM", "PROVISIONAL_SUM", "RATE_ONLY")]
            if rates is not None and out_path is not None:
                wb_rep = _qse.writeback_rates_to_client_boq(boq, out_path, schema, rates)
                return {**wb_rep, "items": rows_list, "rows": rows_list}
            tot = sum((Decimal(r["amount"]) for r in rows_list if r.get("amount")), Decimal("0"))
            return {"status": "ok", "currency": cur, "decimals": dp, "items_count": len(rows_list), "computed_total": str(qdec(tot, dp)), "items": rows_list, "rows": rows_list}
    except ImportError:
        pass

    cur = str(schema.get("currency") or "USD").upper()
    dp = resolve_dp(cur, schema.get("currency_decimals"))
    rdp = int(schema.get("rate_decimals", dp))
    try:
        import openpyxl
        from openpyxl.utils import get_column_letter
    except ImportError:
        openpyxl = None  # type: ignore[assignment]
        if rates is not None and out_path is not None:
            print("[OPENPYXL_REQUIRED_FOR_WRITEBACK] Install openpyxl to write .xlsx BOQ files.", file=sys.stderr)
            sys.exit(3)

    if openpyxl is None:
        psheets, smap = _extract_xlsx_xml_sheets(boq)
        by_name = {sn: rdata for sn, _st, rdata in psheets}
        items: list[dict[str, Any]] = []
        tot = Decimal("0")
        for s_spec in schema.get("sheets", []):
            if str(s_spec.get("sheet_role", "")).upper() != "BOQ_BILL":
                continue
            sname, cols, sem = s_spec["sheet_name"], s_spec["columns"], s_spec.get("row_semantics") or {}
            cmode = str(sem.get("decimal_comma_mode", "auto")).lower()
            subs = [str(x).lower() for x in (sem.get("subtotal_phrases") or []) if str(x).strip()]
            ps_units = {str(x).upper() for x in (sem.get("provisional_unit_tokens") or [])}
            ps_phrases = [str(x).lower() for x in (sem.get("provisional_phrases") or [])]
            start_r = int(s_spec.get("data_start_row", 2))
            end_r = int(s_spec.get("data_end_row") or 0)
            for r, hid, cmap in by_name.get(sname, []):
                if r < start_r or (end_r and r > end_r) or (hid and not schema.get("include_hidden_rows")):
                    continue
                desc = str((cmap.get(int(cols["description_col"])) or ("", ""))[0] or "").strip()
                unit = str((cmap.get(int(cols.get("unit_col", 0))) or ("", ""))[0] or "").strip() if cols.get("unit_col") else ""
                qty = to_dec((cmap.get(int(cols.get("qty_col", 0))) or (None, ""))[0], cmode) if cols.get("qty_col") else None
                if not desc or (any(sp in desc.lower() for sp in subs) and qty is None):
                    continue
                is_ps = (unit.upper() in ps_units) or any(pp in desc.lower() for pp in ps_phrases)
                if qty is None and not unit and not is_ps:
                    continue
                mid = f"BOQ-{smap[sname]}-R{r:04d}"
                if is_ps:
                    amt_c = int(cols.get("amount_col", 0))
                    ps_amt = to_dec((cmap.get(amt_c) or (None, ""))[0], cmode) if amt_c else Decimal("0")
                    items.append({"master_boq_id": mid, "sheet": sname, "row": r, "row_kind": "PROVISIONAL_SUM", "description": desc, "unit": unit, "quantity": str(qty or 1), "rate": None, "amount": str(qdec(ps_amt or Decimal("0"), dp))})
                    continue
                rate = to_dec((cmap.get(int(cols.get("rate_col", 0))) or (None, ""))[0], cmode) if cols.get("rate_col") else None
                ext = qdec(qty * qdec(rate, rdp), dp) if (qty is not None and rate is not None) else Decimal("0")
                tot += ext
                items.append({"master_boq_id": mid, "sheet": sname, "row": r, "row_kind": "MEASURED_ITEM", "description": desc, "unit": unit, "quantity": str(qty) if qty is not None else None, "rate": str(qdec(rate, rdp)) if rate is not None else None, "amount": str(ext)})
        return {"status": "ok", "engine": "stdlib_ooxml_fallback", "currency": cur, "decimals": dp, "items_count": len(items), "computed_total": str(qdec(tot, dp)), "items": items, "rows": items}

    wb_v = openpyxl.load_workbook(str(boq), data_only=True)
    wb_f = openpyxl.load_workbook(str(boq), data_only=False, keep_vba=(boq.suffix.lower() == ".xlsm"))
    smap = _safe_sheet_map(wb_f.sheetnames)
    items, total, writes = [], Decimal("0"), []
    for s_spec in schema.get("sheets", []):
        if str(s_spec.get("sheet_role", "")).upper() != "BOQ_BILL":
            continue
        sname, cols, sem = s_spec["sheet_name"], s_spec["columns"], s_spec.get("row_semantics") or {}
        ws_v, ws_f = wb_v[sname], wb_f[sname]
        cmode = str(sem.get("decimal_comma_mode", "auto")).lower()
        subs = [str(x).lower() for x in (sem.get("subtotal_phrases") or []) if str(x).strip()]
        ps_units = {str(x).upper() for x in (sem.get("provisional_unit_tokens") or [])}
        ps_phrases = [str(x).lower() for x in (sem.get("provisional_phrases") or [])]
        for r in range(int(s_spec.get("data_start_row", 2)), int(s_spec.get("data_end_row") or ws_v.max_row) + 1):
            if ws_f.row_dimensions.get(r) and ws_f.row_dimensions[r].hidden and not schema.get("include_hidden_rows"):
                continue
            desc = str(ws_v.cell(r, int(cols["description_col"])).value or "").strip()
            qty_c, rate_c, amt_c = int(cols.get("qty_col", 0)), int(cols.get("rate_col", 0)), int(cols.get("amount_col", 0))
            unit = str(ws_v.cell(r, int(cols.get("unit_col", 0))).value or "").strip() if cols.get("unit_col") else ""
            qty = to_dec(ws_v.cell(r, qty_c).value, cmode) if qty_c else None
            if not desc or (any(sp in desc.lower() for sp in subs) and qty is None):
                continue
            is_ps = (unit.upper() in ps_units) or any(pp in desc.lower() for pp in ps_phrases)
            if qty is None and not unit and not is_ps:
                continue
            mid = f"BOQ-{smap[sname]}-R{r:04d}"
            if is_ps:
                ps_amt = to_dec(ws_v.cell(r, amt_c).value, cmode) if amt_c else Decimal("0")
                items.append({"master_boq_id": mid, "sheet": sname, "row": r, "row_kind": "PROVISIONAL_SUM", "description": desc, "unit": unit, "quantity": str(qty or 1), "rate": None, "amount": str(qdec(ps_amt or Decimal("0"), dp))})
                continue
            rate = to_dec(rates[mid], cmode) if (rates and mid in rates) else (to_dec(ws_v.cell(r, rate_c).value, cmode) if rate_c else None)
            ext = qdec(qty * qdec(rate, rdp), dp) if (qty is not None and rate is not None) else Decimal("0")
            total += ext
            items.append({"master_boq_id": mid, "sheet": sname, "row": r, "row_kind": "MEASURED_ITEM", "description": desc, "unit": unit, "quantity": str(qty) if qty is not None else None, "rate": str(qdec(rate, rdp)) if rate is not None else None, "amount": str(ext)})
            if rates is not None and out_path is not None:
                if rate is None and qty is not None:
                    raise ValueError(f"Zero-Blank Gate: missing selling rate for {mid}")
                if rate is not None and rate_c > 0:
                    writes.append((sname, r, rate_c, amt_c, qty_c, qdec(rate, rdp)))
    wb_v.close()
    if rates is not None and out_path is not None:
        written_coords: set[tuple[str, int, int]] = set()
        for sname, r, rate_c, amt_c, qty_c, rq in writes:
            ws = wb_f[sname]
            ws.cell(r, rate_c).value = rq
            written_coords.add((sname, r, rate_c))
            raw_amt_f = ws.cell(r, amt_c).value if amt_c > 0 else None
            has_f = (isinstance(raw_amt_f, str) and raw_amt_f.startswith("=")) or str(getattr(raw_amt_f, "text", "")).startswith("=")
            if amt_c > 0 and qty_c > 0 and not has_f:
                ws.cell(r, amt_c).value = f"=ROUND({get_column_letter(qty_c)}{r}*{get_column_letter(rate_c)}{r},{dp})"
                written_coords.add((sname, r, amt_c))
        out_path.parent.mkdir(parents=True, exist_ok=True)
        tmp_commit = out_path.parent / f".{out_path.name}.{os.getpid()}.tmp"
        def _norm_cell_val(v: Any) -> Any:
            if v is not None and hasattr(v, "text") and type(v).__name__ in ("ArrayFormula", "DataTableFormula"):
                return (type(v).__name__, str(getattr(v, "text", "")), str(getattr(v, "ref", "")))
            return v

        try:
            wb_f.save(str(tmp_commit))
            wb_o = openpyxl.load_workbook(str(boq), data_only=False, keep_vba=(boq.suffix.lower() == ".xlsm"))
            for sn in wb_o.sheetnames:
                wso, wsn = wb_o[sn], wb_f[sn]
                for rr in range(1, wso.max_row + 1):
                    for cc in range(1, wso.max_column + 1):
                        if (sn, rr, cc) not in written_coords and _norm_cell_val(wso.cell(rr, cc).value) != _norm_cell_val(wsn.cell(rr, cc).value):
                            raise RuntimeError(f"Zero-Mutation violation at {sn}!R{rr}C{cc}")
            wb_o.close()
            os.replace(tmp_commit, out_path)
        except Exception:
            if tmp_commit.exists():
                tmp_commit.unlink(missing_ok=True)
            raise
    wb_f.close()
    return {"status": "ok", "currency": cur, "decimals": dp, "items_count": len(items), "computed_total": str(qdec(total, dp)), "computed_measured_selling_total": str(qdec(total, dp)), "mutated_non_rate_cells_count": 0, "items": items, "rows": items}


def main() -> None:
    ap = argparse.ArgumentParser(description="CharterQS Web-Chat Sandbox Micro-Kernel")
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("probe").add_argument("--input", required=True)
    p2 = sub.add_parser("parse-boq")
    p2.add_argument("--boq", "--boq-in", dest="boq", required=True)
    p2.add_argument("--schema-json", required=True)
    p3 = sub.add_parser("writeback")
    p3.add_argument("--boq", "--boq-in", dest="boq", required=True)
    p3.add_argument("--schema-json", required=True)
    p3.add_argument("--rates-json", required=True)
    p3.add_argument("--out", "--boq-out", dest="out", required=True)
    args = ap.parse_args()
    if args.cmd == "probe":
        res = probe_any(Path(args.input))
    elif args.cmd == "parse-boq":
        res = parse_and_optionally_writeback(Path(args.boq), json.loads(Path(args.schema_json).read_text(encoding="utf-8")))
    else:
        res = parse_and_optionally_writeback(Path(args.boq), json.loads(Path(args.schema_json).read_text(encoding="utf-8")), json.loads(Path(args.rates_json).read_text(encoding="utf-8")), Path(args.out))
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):
        if hasattr(_s, "reconfigure"):
            _s.reconfigure(encoding="utf-8", errors="replace")
    main()
