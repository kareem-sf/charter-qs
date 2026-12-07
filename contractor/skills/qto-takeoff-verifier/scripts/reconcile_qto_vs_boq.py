#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl>=3.1.2", "ezdxf>=1.3.0", "shapely>=2.0.0"]
# ///
"""Deterministic CAD (.dxf) & BIM (.ifc) Quantity Take-Off Extractor & Client BOQ Variance Reconciler.

Strict EITL rule: every value that changes a number or a status is a Fact (cited from a document or confirmed by
the Engineer), read through ``qs_eitl.FactBook``. Missing Facts exit 3 with a NEEDS_ENGINEER envelope whose
``ask_now`` is the single next question:

* ``contract_type`` (REMEASURED | LUMP_SUM) and ``tolerance_pct`` (the variance limit);
* per mapping: ``mapping_source`` (who/what binds the layer / block / IFC class to the BOQ item),
  ``boq_quantity`` (cited BOQ row; 0 only when the Engineer confirms the item is not billed) and, unless the
  BOQ unit is the measured SI unit itself, ``unit_scale_factor``;
* per DXF without a stated unit ($INSUNITS 0 / absent / unknown): ``confirmed_insunits``;
* per IFC whose IfcUnitAssignment omits a unit type the mapped quantities use: ``confirmed_unit_scale_to_si``;
* an ambiguous IFC quantity name: ``quantity_set`` (candidates with their totals are offered).

Plausibility envelopes (DXF model extent, IFC median element length) are optional Facts: without them no
plausibility judgement is made; with them an out-of-envelope file only raises a question in the output and never
changes or blocks a quantity. No quantity or percentage is rounded.
"""

from __future__ import annotations

import argparse
import json
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment

SCRIPT_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPT_DIR))

from qs_eitl import FactBook, NeedsEngineer, Question, emit_needs_engineer  # noqa: E402
from qs_excel_engine import (  # noqa: E402
    FILL_ALERT,
    FILL_BEST,
    FILL_NAVY,
    FONT_FORMULA,
    FONT_HEADER,
    auto_fit_columns,
    recalculate_and_verify_xlsx,
)
from qs_graph_db import _DXF_INSUNITS_MAP, GraphEdge, GraphNode, TenderGraphDB  # noqa: E402
from qs_qto_engine import (  # noqa: E402
    dxf_unit_plausibility,
    extract_ifc_qto,
    _DEFINITIONAL_LENGTH_UNITS,
    ifc_length_unit_check,
    ifc_unit_evidence,
    ifc_unit_plausibility,
    measure_dxf_layers,
)

CAD_METRICS = {  # metric -> SI label once the drawing unit is known
    "open_linear_length": "m", "closed_area": "m2", "closed_perimeter": "m", "hatch_area": "m2",
    "block_count": "nr", "entity_count": "nr",
}
SOURCE_TYPES = ("CAD_LAYER", "CAD_BLOCK", "IFC_QUANTITY")
# Statuses that are NOT a measured variance: the model cannot answer the mapping yet, the Engineer decides.
EITL_STATUSES = {
    "NO_MODEL_SOURCE": "Mapped layer / block / IFC class does not exist in the supplied files. Confirm the mapping with the Engineer.",
    "NOT_MEASURABLE": "The IFC class exists but none of its elements carries this quantity (geometry-only export). Request an IFC export with base quantities, or measure manually.",
    "PARTIAL_MODEL_COVERAGE": "Only some model elements carry this quantity, so the total is incomplete. Request complete quantity sets or confirm the scope subset.",
    "POSSIBLE_EXPLODED_BLOCK": "The block is defined in the drawing but never inserted: its instances may have been exploded into loose geometry. Count manually or request the un-exploded drawing.",
    "UNREADABLE_SOURCE": "A mapped source file could not be read. Request a clean re-export.",
}


def _fail(msg: str) -> None:
    print(f"[FAIL] {msg}", file=sys.stderr)
    sys.exit(2)


def _as_list(v: Any) -> list[str]:
    if v is None:
        return []
    return [str(x) for x in v] if isinstance(v, (list, tuple)) else [str(v)]


def _unit_token(u: str) -> str:
    """Notation-only normalisation (case, spaces, superscripts, trailing dot); never maps one unit to another."""
    return str(u).strip().lower().replace(" ", "").replace("²", "2").replace("³", "3").rstrip(".")


def _sub_get(fb: FactBook, obj: dict[str, Any], key: str, label: str, q: Question, **kw: Any) -> Any:
    """Read Fact ``obj[key]`` into the main FactBook under the display field ``label``."""
    sub = FactBook({key: obj.get(key)} if isinstance(obj, dict) else {})
    q.field = label
    val = sub.get(key, q, **kw)
    for m in sub.missing:
        m["field"] = label
        m["reason"] = m["reason"].replace(f"'{key}'", f"'{label}'", 1)
    fb.missing.extend(sub.missing)
    for u in sub.used:
        u["field"] = label
    fb.used.extend(sub.used)
    return val


def _envelope(fb: FactBook, cfg: dict[str, Any], key: str) -> tuple[Decimal, Decimal] | None:
    env = cfg.get("plausibility_envelopes") or {}
    if key not in env:
        return None
    val = _sub_get(fb, env, key, f"plausibility_envelopes.{key}", Question(
        key, "Only raises a question when a file falls outside it; never changes a quantity.",
        f"What envelope (min, max in metres) should '{key}' use?", f"ما النطاق المقبول (الأدنى والأقصى بالمتر) لـ '{key}'؟"),
        kind="text")
    if val is None:
        return None
    try:
        lo, hi = (Decimal(str(x)) for x in val)
    except (TypeError, ValueError, ArithmeticError):
        _fail(f"plausibility_envelopes.{key} must be [min, max] in metres")
    return lo, hi


def _aggregate_cad(fb: FactBook, dxf_entries: list[Any], envelope: tuple[Decimal, Decimal] | None) -> dict[str, Any]:
    """Measure every DXF once; layer quantities in metres via $INSUNITS or the Engineer's ``confirmed_insunits``."""
    layers: dict[str, dict[str, Decimal]] = {}
    blocks: dict[str, Decimal] = {}
    defined_unused: set[str] = set()
    unit_questions: dict[str, list[str]] = {}
    unreadable: dict[str, str] = {}
    layer_files: dict[str, set[str]] = {}
    unit_source: dict[str, str] = {}
    checks: dict[str, dict[str, Any]] = {}
    scales: dict[str, Decimal | None] = {}
    for entry in dxf_entries:
        e = entry if isinstance(entry, dict) else {"path": entry}
        path = Path(e["path"])
        try:
            meta = measure_dxf_layers(path)
        except Exception as exc:  # noqa: BLE001 - reported per mapping, never a silent zero
            unreadable[path.name] = str(exc)
            continue
        scale: Decimal | None = Decimal(meta["unit_scale_to_meters"]) if meta["insunits_code"] else None
        if scale is None or "confirmed_insunits" in e:
            code = _sub_get(fb, e, "confirmed_insunits", f"dxf_files[{path.name}].confirmed_insunits", Question(
                "confirmed_insunits", "Converts drawing units to metres.",
                f"'{path.name}' states no drawing unit ($INSUNITS={meta['insunits_name']}). Which unit is it drawn in?",
                f"لا يحدد الملف '{path.name}' وحدة الرسم. ما وحدة الرسم؟",
                options=[{"value": c, "label": nm} for c, (nm, _) in _DXF_INSUNITS_MAP.items() if c]),
                kind="int", impact="DECISIVE")
            if code is not None:
                if code not in _DXF_INSUNITS_MAP or code == 0:
                    _fail(f"confirmed_insunits={code} for {path.name} is not a known DXF length unit code.")
                scale = _DXF_INSUNITS_MAP[code][1]
                unit_source[path.name] = f"Engineer/document fact: {_DXF_INSUNITS_MAP[code][0]}"
        else:
            unit_source[path.name] = f"file $INSUNITS: {meta['insunits_name']}"
            warn = dxf_unit_plausibility(meta, envelope)
            if warn:
                unit_questions[path.name] = warn
        checks[path.name] = meta.get("drawing_checks") or {}
        scales[path.name] = scale
        for b, n in meta["block_counts"].items():
            blocks[b] = blocks.get(b, Decimal(0)) + Decimal(n)
        defined_unused.update(meta["blocks_defined_not_inserted"])
        for lyr, st in meta["layer_qto_summary"].items():
            q = layers.setdefault(lyr, {m: Decimal(0) for m in CAD_METRICS})
            layer_files.setdefault(lyr, set()).add(path.name)
            q["block_count"] += Decimal(st["block_count"])
            q["entity_count"] += Decimal(st["entity_count"])
            for m in ("open_linear_length", "closed_perimeter", "closed_area", "hatch_area"):
                power = 2 if m in ("closed_area", "hatch_area") else 1
                q[m] = None if scale is None or q[m] is None else q[m] + Decimal(st[f"raw_{m}"]) * scale ** power
    return {"layers": layers, "blocks": blocks, "defined_unused": defined_unused - set(blocks),
            "unit_questions": unit_questions, "unreadable": unreadable, "layer_files": layer_files,
            "unit_source": unit_source, "checks": checks, "scales": scales}


def _drawing_check(fb: FactBook, mp: dict[str, Any], label: str, cad: dict[str, Any], kind: str, names: list[str],
                   metric: str, measured: Decimal) -> tuple[Decimal | None, str]:
    """Drawing-integrity flags that touch this mapping become ONE decisive question whose options are the cited
    readings of the drawing (as measured / duplicates removed / unclosed outlines closed / exploded copies counted).
    Returns (quantity to use or None while unanswered, evidence note)."""
    opts: list[dict[str, Any]] = []
    notes: list[str] = []
    dup_extra = hatch_open_area = cross_delta_union = cross_delta_added = Decimal(0)
    exploded = 0
    dup_cites: list[str] = []
    open_outlines: list[tuple[Decimal, Decimal, str]] = []  # (gap in drawing units, quantity if closed, citation)
    cross_notes: list[str] = []
    for fname, ch in cad["checks"].items():
        sc = cad["scales"].get(fname)
        if sc is None:
            continue
        power = 2 if metric in ("closed_area", "hatch_area") else 1
        if kind == "CAD_LAYER" and metric in ("closed_area", "closed_perimeter"):
            for grp in ch.get("duplicate_closed_outlines_same_layer", []) + ch.get("duplicate_closed_outlines_across_layers", []):
                on = [o for o in grp["occurrences"] if o["layer"] in names]
                if len(on) > 1:
                    v = Decimal(repr(on[0]["raw_area" if metric == "closed_area" else "raw_perimeter"])) * sc ** power
                    dup_extra += v * (len(on) - 1)
                    dup_cites.append(f"{fname} handles {', '.join(o['handle'] for o in on)}")
            for op in ch.get("unclosed_outlines", []):
                if op["layer"] in names:
                    q_if = (Decimal(repr(op["raw_area_if_closed"])) * sc ** 2 if metric == "closed_area"
                            else Decimal(repr(op["raw_perimeter_if_closed"])) * sc)
                    gap = Decimal(0) if op.get("ends_meet", op["end_gap"] <= 1e-6) else Decimal(repr(op["end_gap"]))
                    open_outlines.append((gap, q_if, f"{fname} {op['handle']} (end gap {gap} drawing units)"))
        if kind == "CAD_LAYER" and metric == "hatch_area":
            for hh in ch.get("hatches_with_open_boundary", []):
                if hh["layer"] in names:
                    hatch_open_area += Decimal(repr(hh["raw_area_as_measured"])) * sc ** 2
                    notes.append(f"hatch {fname} {hh['handle']} boundary gap {hh['gap']} drawing units")
            for hm in ch.get("hatches_with_several_loops", []):
                if hm["layer"] in names and hm.get("crossing_loops"):
                    base = Decimal(repr(hm["raw_area_as_measured"]))
                    cross_delta_union += (Decimal(repr(hm["area_if_loops_united"])) - base) * sc ** 2
                    cross_delta_added += (Decimal(repr(hm["area_if_loops_added"])) - base) * sc ** 2
                    cross_notes.append(f"hatch {fname} {hm['handle']} loops {hm['crossing_loops']} cross each other")
        if kind == "CAD_BLOCK":
            for b in names:
                ex = (ch.get("exploded_block_copies") or {}).get(b)
                if ex:
                    exploded += ex["exploded_copies"]
                    notes.append(f"{ex['exploded_copies']} exploded copies of block {b} in {fname} "
                                 f"(handles {', '.join(ex['copies'][0]['handles'][:6])}...)")
    src = lambda what: {"type": "document", "file": ", ".join(sorted(cad["checks"])), "locator": what}  # noqa: E731
    if dup_extra:
        opts.append({"value": "AS_MEASURED", "quantity": str(measured), "source": src("every outline as drawn")})
        opts.append({"value": "EXCLUDE_DUPLICATE_OUTLINES", "quantity": str(measured - dup_extra),
                     "source": src("duplicate outlines " + "; ".join(dup_cites))})
    if open_outlines:
        # No gap heuristic: each open outline is listed with its actual end gap. A cited / confirmed closing
        # tolerance (drawing units) decides which are closed; without one, each distinct gap is offered as a reading
        # and the Engineer's choice is the tolerance.
        tol = None
        if "outline_closing_tolerance" in mp or "outline_closing_tolerance" in (cad.get("closing_tolerance") or {}):
            holder = mp if "outline_closing_tolerance" in mp else cad["closing_tolerance"]
            tol = _sub_get(fb, holder, "outline_closing_tolerance", f"{label}.outline_closing_tolerance", Question(
                "outline_closing_tolerance", "decides which open outlines are treated as closed",
                "Up to what end gap (drawing units) is an open outline treated as closed?",
                "حتى أي فجوة (بوحدات الرسم) يُعامل الشكل المفتوح كأنه مغلق؟"), kind="decimal", minimum=Decimal(0))
        if not opts:
            opts.append({"value": "AS_MEASURED", "quantity": str(measured), "source": src("open outlines not closed")})
        meet = [o for o in open_outlines if o[0] == 0]  # ends coincide: closed in fact, only the flag is missing
        gapped = sorted((o for o in open_outlines if o[0] > 0), key=lambda o: o[0])
        add_meet = sum((o[1] for o in meet), Decimal(0))
        if meet:
            opts.append({"value": "CLOSE_UNCLOSED_OUTLINES", "quantity": str(measured + add_meet),
                         "source": src("; ".join(o[2] for o in meet[:20]))})
            if dup_extra:
                opts.append({"value": "EXCLUDE_DUPLICATES_AND_CLOSE_UNCLOSED",
                             "quantity": str(measured - dup_extra + add_meet), "source": src("both")})
        if gapped and tol is not None:
            within = [o for o in gapped if o[0] <= tol]
            if within:
                add = add_meet + sum((o[1] for o in within), Decimal(0))
                opts.append({"value": "CLOSE_OUTLINES_WITHIN_TOLERANCE", "quantity": str(measured + add),
                             "tolerance_drawing_units": str(tol), "source": src("; ".join(o[2] for o in within[:20]))})
        elif gapped:
            for g in sorted({o[0] for o in gapped}):
                within = [o for o in gapped if o[0] <= g]
                add = add_meet + sum((o[1] for o in within), Decimal(0))
                opts.append({"value": f"CLOSE_OUTLINES_WITH_GAP_UP_TO:{g}", "quantity": str(measured + add),
                             "outlines_closed": len(within) + len(meet),
                             "source": src("; ".join(o[2] for o in within[:20]))})
        notes.extend(f"open outline {o[2]}" for o in open_outlines[:20])
    if cross_notes:
        if not opts:
            opts.append({"value": "AS_MEASURED", "quantity": str(measured), "source": src("hatch loops, even-odd fill")})
        opts.append({"value": "HATCH_CROSSING_LOOPS_UNITED", "quantity": str(measured + cross_delta_union),
                     "source": src("; ".join(cross_notes))})
        opts.append({"value": "HATCH_CROSSING_LOOPS_ADDED", "quantity": str(measured + cross_delta_added),
                     "source": src("; ".join(cross_notes))})
        notes.extend(cross_notes)
    if hatch_open_area:
        opts.append({"value": "AS_MEASURED", "quantity": str(measured), "source": src("hatch areas on implicitly closed boundaries")})
        opts.append({"value": "EXCLUDE_OPEN_HATCHES", "quantity": str(measured - hatch_open_area), "source": src("; ".join(notes))})
    if exploded:
        opts.append({"value": "INSERTS_ONLY", "quantity": str(measured), "source": src("INSERT count")})
        opts.append({"value": "INSERTS_AND_EXPLODED_COPIES", "quantity": str(measured + exploded), "source": src("; ".join(notes))})
    if not opts:
        return measured, ""
    choices = [o["value"] for o in opts]
    ans = _sub_get(fb, mp, "drawing_check", f"{label}.drawing_check", Question(
        "drawing_check", "the drawing itself gives more than one reading of this quantity",
        f"The drawing gives several readings of {metric or 'the count'} on {names}: "
        + "; ".join(f"{o['value']} = {o['quantity']}" for o in opts) + ". Which reading is the take-off?",
        f"الرسم يعطي أكثر من قراءة للكمية على {names}: " + "؛ ".join(f"{o['value']} = {o['quantity']}" for o in opts)
        + ". أي قراءة تُعتمد؟", options=opts), kind="enum", choices=choices, impact="DECISIVE")
    if ans is None:
        return None, "awaits the Engineer's reading of the drawing (readings: " + "; ".join(
            f"{o['value']} = {o['quantity']}" for o in opts) + ")"
    chosen = next(o for o in opts if o["value"] == ans)
    return Decimal(chosen["quantity"]), f"drawing check: {ans} ({'; '.join(notes) or 'duplicates'})"


def _needed_unit_types(q: dict[str, Any], wanted: list[tuple[list[str], str]]) -> set[str]:
    """Unit types the file omits that a mapped (IFC class, quantity) actually uses."""
    out: set[str] = set()
    for (cls, key), ut in q["unit_missing_by_key"].items():
        for classes, qname in wanted:
            if cls in classes and (key == qname or key.split(".", 1)[1] == qname.split(".")[-1]):
                out.add(ut)
    return out


def _aggregate_ifc(fb: FactBook, ifc_entries: list[Any], envelope: tuple[Decimal, Decimal] | None,
                   wanted: list[tuple[list[str], str]],
                   ifc_envelopes: dict[str, tuple[Decimal, Decimal]] | None = None) -> dict[str, Any]:
    agg: dict[str, Any] = {"totals": {}, "qset_totals": {}, "carriers": {}, "counts": {}, "ambiguous": {},
                           "unit_evidence": {},
                           "units": {}, "unreadable": {}, "unit_questions": {}, "missing_unit_types": {},
                           "unit_check": {}, "type_occurrence_conflicts": {}, "conflict_keys": set()}
    for entry in ifc_entries:
        e = entry if isinstance(entry, dict) else {"path": entry}
        f = Path(e["path"])
        try:
            q = extract_ifc_qto(f)
            confirmed: dict[str, Decimal] = {}
            for utype in sorted(_needed_unit_types(q, wanted)):
                v = _sub_get(fb, e.get("confirmed_unit_scale_to_si") or {}, utype,
                             f"ifc_files[{f.name}].confirmed_unit_scale_to_si.{utype}", Question(
                                 utype, "Converts the model's quantities of this type to SI.",
                                 f"'{f.name}' declares no {utype} in IfcUnitAssignment, yet mapped quantities "
                                 f"use it ({q['missing_unit_types'][utype]} values). What is its scale to SI "
                                 "(e.g. 0.001 if millimetres)?",
                                 f"لا يحدد النموذج '{f.name}' الوحدة {utype}. ما معامل تحويلها إلى النظام الدولي؟"),
                             kind="decimal", minimum=Decimal("0"), impact="DECISIVE")
                if v is not None and v > 0:
                    confirmed[utype] = v
            override: dict[str, Decimal] = {}
            docu = [d for d in (e.get("documented_length_units") or []) if isinstance(d, dict)]
            agg["unit_evidence"][f.name] = ifc_unit_evidence(q, docu)
            # No built-in plausibility bound: the unit is asked when the agent, having read the evidence, requests it
            # (ask_length_unit), when a cited / confirmed envelope is not met, or when an answer is already recorded.
            chk = ifc_length_unit_check(q, docu, envelopes=ifc_envelopes,
                                        requested=bool(e.get("ask_length_unit")) or "length_unit_check" in e)
            if chk is not None and wanted:
                # UNIT_CHECK_REQUIRED: the declared length unit contradicts the model's own magnitudes. The engine
                # never rescales by itself; the Engineer confirms the declared unit or names the scale.
                opts = [{"value": "DECLARED", "label": f"keep the declared {chk['declared']['name']} "
                         f"(scale {chk['declared']['scale_to_si']})", "signals_m": chk["evidence_si"],
                         "source": {"type": "document", "file": f.name, "locator": "IfcUnitAssignment LENGTHUNIT"}}]
                # Only a unit whose scale is a definition (SI prefix of the metre, international inch / foot / yard /
                # mile) or a unit a document states is offered; never an undocumented power of ten.
                opts += [{"value": c["value"], "label": f"{c['unit']} (x{c['factor_vs_declared']} the declared unit; "
                          f"{c['basis'].lower()})", "signals_m": c["signals_m"],
                          **({"source": c["source"]} if c.get("source") else {})} for c in chk["candidates"]]
                ans = _sub_get(fb, e, "length_unit_check", f"ifc_files[{f.name}].length_unit_check", Question(
                    "length_unit_check", "UNIT_CHECK_REQUIRED: " + "; ".join(chk["reasons"]),
                    f"UNIT_CHECK_REQUIRED for '{f.name}': it declares {chk['declared']['name']} but "
                    + "; ".join(chk["reasons"]) + ". Is the declared length unit right, or what is the true scale "
                    "to metres of its length values?",
                    f"مطلوب التحقق من الوحدة في '{f.name}': الوحدة المعلنة {chk['declared']['name']} لكن "
                    + "؛ ".join(chk["reasons"]) + ". هل الوحدة المعلنة صحيحة أم ما معامل التحويل الصحيح إلى المتر؟",
                    options=opts), kind="text", impact="DECISIVE")
                if ans is not None and str(ans).upper() != "DECLARED":
                    try:
                        override["LENGTHUNIT"] = Decimal(str(ans))
                    except ArithmeticError:
                        _fail(f"ifc_files[{f.name}].length_unit_check must be DECLARED or a scale to metres.")
                    raw_ans = e.get("length_unit_check") or {}
                    offered = {Decimal(c["value"]) for c in chk["candidates"]} | {
                        Decimal(str(sc)) for sc in _DEFINITIONAL_LENGTH_UNITS.values()}
                    if override["LENGTHUNIT"] not in offered and (raw_ans.get("source") or {}).get("type") != "engineer":
                        _fail(f"ifc_files[{f.name}].length_unit_check {ans} is neither a definitional unit nor a "
                              "documented one; only the Engineer can state another scale.")
                agg["unit_check"][f.name] = {**chk, "engineer_answer": ans}
            resolution: dict[tuple[str, str], str] = {}
            for (cls, key), lst in sorted(q["type_occurrence_conflict_keys"].items()):
                if "." not in key or not any(cls in classes and (qn == key or qn == key.split(".", 1)[1])
                                             for classes, qn in wanted):
                    continue
                c0 = lst[0]
                occ_vals = sorted({c["occurrence_value"] for c in lst})
                typ_vals = sorted({c["type_value"] for c in lst})
                inv = next((ci for ci in q.get("conflicted_quantity_inventory") or []
                            if ci["ifc_class"] == cls and ci["key"] == key), None)
                tot = {r["value"]: r["total"] for r in (inv or {}).get("readings", [])}
                ch = _sub_get(fb, {"choice": (e.get("type_occurrence_resolution") or {}).get(f"{cls}.{key}")}, "choice",
                              f"ifc_files[{f.name}].type_occurrence_resolution.{cls}.{key}", Question(
                    "type_occurrence_resolution", f"{len(lst)} {cls} elements carry {c0['quantity']} on the element "
                    "AND on their type with different values",
                    f"In '{f.name}', {len(lst)} {cls} elements state {c0['quantity']} = {', '.join(occ_vals)} "
                    f"{c0['unit']} on the element but {', '.join(typ_vals)} {c0['unit']} on their type "
                    f"({c0['type_source']['locator']}). Which value governs?",
                    f"في '{f.name}'، {len(lst)} عنصرًا من {cls} تذكر {c0['quantity']} = {', '.join(occ_vals)} على العنصر "
                    f"و{', '.join(typ_vals)} على النوع. أي قيمة تُعتمد؟",
                    options=[{"value": "OCCURRENCE", "quantity_values": occ_vals, "total": tot.get("OCCURRENCE"),
                              "source": c0["occurrence_source"]},
                             {"value": "TYPE", "quantity_values": typ_vals, "total": tot.get("TYPE"),
                              "source": c0["type_source"]}]),
                    kind="enum", choices=["OCCURRENCE", "TYPE"], impact="DECISIVE")
                if ch is not None:
                    resolution[(cls, key)] = ch
                agg["type_occurrence_conflicts"].setdefault(f.name, []).extend(lst)
            if confirmed or override or resolution:
                q = extract_ifc_qto(f, confirmed_unit_scales=confirmed, override_unit_scales=override,
                                    conflict_resolution=resolution)
        except Exception as exc:  # noqa: BLE001
            agg["unreadable"][f.name] = str(exc)
            continue
        agg["missing_unit_types"][f.name] = q["missing_unit_types"]
        for key in ("totals", "qset_totals"):
            for k, v in q[key].items():
                agg[key][k] = agg[key].get(k, Decimal(0)) + v
        for k, v in q["carriers"].items():
            agg["carriers"][k] = agg["carriers"].get(k, 0) + v
        for k, v in q["element_counts"].items():
            agg["counts"][k] = agg["counts"].get(k, 0) + v
        for k, v in q["ambiguous"].items():
            agg["ambiguous"].setdefault(k, set()).update(v)
        agg["conflict_keys"].update(q["type_occurrence_conflict_keys"])
        agg["units"].update(q["quantity_units"])
        warn = ifc_unit_plausibility(q, envelope)
        if warn:
            agg["unit_questions"][f.name] = warn
    return agg


def _measure_mapping(fb: FactBook, mp: dict[str, Any], label: str, cad: dict[str, Any], bim: dict[str, Any]
                     ) -> tuple[Decimal | None, str | None, str, str | None]:
    """Return (quantity in SI or None, EITL status or None, evidence, SI unit label or None) for one mapping."""
    kind = str(mp.get("source_type") or "").upper()
    if kind not in SOURCE_TYPES:
        _fail(f"{label}: source_type must be one of {SOURCE_TYPES} (got {mp.get('source_type')!r}); it is not defaulted.")
    if kind == "CAD_LAYER":
        names = _as_list(mp.get("layer"))
        metric = str(mp.get("metric") or "")
        if metric not in CAD_METRICS or not names:
            _fail(f"{label}: CAD_LAYER needs 'layer' and 'metric' (one of {sorted(CAD_METRICS)}); neither is defaulted.")
        present = [n for n in names if n in cad["layers"]]
        if not present:
            return None, ("UNREADABLE_SOURCE" if cad["unreadable"] else "NO_MODEL_SOURCE"), f"layers {names} not found", None
        vals = [cad["layers"][n][metric] for n in present]
        if any(v is None for v in vals):  # unit not yet confirmed: the FactBook already holds the question
            return None, None, f"{metric} on layers {present} awaits the drawing unit", None
        files = sorted(set().union(*(cad["layer_files"][n] for n in present)))
        qty, note = _drawing_check(fb, mp, label, cad, "CAD_LAYER", present, metric, sum(vals, Decimal(0)))
        if qty is None:
            return None, None, f"{metric} on layers {present} {note}", None
        return qty, None, f"{metric} on layers {present} ({files})" + (f" | {note}" if note else ""), CAD_METRICS[metric]
    if kind == "CAD_BLOCK":
        names = _as_list(mp.get("block_name"))
        if not names:
            _fail(f"{label}: CAD_BLOCK needs 'block_name'.")
        qty = sum((cad["blocks"].get(n, Decimal(0)) for n in names), Decimal(0))
        if qty == 0 and any(n in cad["defined_unused"] for n in names):
            return None, "POSSIBLE_EXPLODED_BLOCK", f"blocks {names} defined but never inserted", None
        if qty == 0 and cad["unreadable"]:
            return None, "UNREADABLE_SOURCE", f"unreadable: {sorted(cad['unreadable'])}", None
        qty2, note = _drawing_check(fb, mp, label, cad, "CAD_BLOCK", names, "", qty)
        if qty2 is None:
            return None, None, f"INSERT count of {names} {note}", None
        return qty2, None, f"INSERT count of {names}" + (f" | {note}" if note else ""), "nr"
    classes = [c.upper() for c in _as_list(mp.get("ifc_class"))]
    qname = str(mp.get("quantity_name") or "").upper()
    if not classes or not qname:
        _fail(f"{label}: IFC_QUANTITY needs 'ifc_class' and 'quantity_name' (COUNT or a quantity); neither is defaulted.")
    n_elems = sum(bim["counts"].get(c, 0) for c in classes)
    if n_elems == 0:
        return None, ("UNREADABLE_SOURCE" if bim["unreadable"] else "NO_MODEL_SOURCE"), f"no {classes} in the model", None
    if qname == "COUNT":
        return Decimal(n_elems), None, f"{n_elems} occurrences of {classes}", "nr"
    if "." not in qname and any((c, qname) in bim["ambiguous"] for c in classes):
        sets = sorted(set().union(*(bim["ambiguous"][(c, qname)] for c in classes if (c, qname) in bim["ambiguous"])))
        cands = []
        for qs in sets:
            key = f"{qs}.{qname}".upper()
            tot = sum((bim["qset_totals"].get((c, key), Decimal(0)) for c in classes), Decimal(0))
            unit = next((bim["units"][(c, key)] for c in classes if (c, key) in bim["units"]), "")
            cands.append({"value": qs, "evidence": f"{qs}.{qname} = {tot} {unit} over {classes}"})
        chosen = _sub_get(fb, mp, "quantity_set", f"{label}.quantity_set", Question(
            "quantity_set", f"'{qname}' has different values in several quantity sets.",
            f"Which quantity set governs '{qname}' for {classes}? Candidates: "
            + "; ".join(c["evidence"] for c in cands),
            f"أي مجموعة كميات تُعتمد للكمية '{qname}'؟", options=cands), kind="enum", choices=sets, impact="DECISIVE")
        if chosen is None:
            return None, None, f"{qname} awaits the governing quantity set", None
        qname = f"{chosen}.{qname}".upper()
    if any((c, qname) in bim["conflict_keys"] for c in classes):
        return None, None, f"{qname} awaits the Engineer's type/occurrence decision", None
    table = bim["qset_totals"] if "." in qname else bim["totals"]
    carriers = sum(bim["carriers"].get((c, qname), 0) for c in classes)
    qty = sum((table.get((c, qname), Decimal(0)) for c in classes), Decimal(0))
    unit = next((bim["units"][(c, qname)] for c in classes if (c, qname) in bim["units"]), None)
    if carriers == 0:
        missing = {k: v for k, v in bim["missing_unit_types"].items() if v}
        note = f"; unit types without a stated unit: {missing}" if missing else ""
        return None, "NOT_MEASURABLE", f"{n_elems} {classes} elements, none carries {qname}{note}", None
    if carriers < n_elems:
        return qty, "PARTIAL_MODEL_COVERAGE", f"{qname} on {carriers} of {n_elems} {classes} elements", unit
    return qty, None, f"{qname} (SI) summed over {carriers} {classes} elements", unit


def reconcile_qto(cfg: dict[str, Any], out_xlsx: Path, db_path: Path | None = None) -> dict[str, Any]:
    fb = FactBook(cfg)
    # Impact ranking (qs_eitl): every missing fact is collected first, and ask_now is the one that decides the result:
    # document conflicts, then decisive facts (drawing / model units, BOQ unit conversion, governing quantity set),
    # then material ones (BOQ quantities, mapping, tolerance). The contract type only changes the commercial action
    # of a significant variance, so it is asked only once a significant variance exists.
    ct_q = Question(
        "contract_type", "Decides how an overrun / underrun is treated commercially.",
        "Is the contract re-measured or lump sum (cite the clause)?", "هل العقد بإعادة القياس أم مقطوعية (اذكر البند)؟",
        options=[{"value": "REMEASURED"}, {"value": "LUMP_SUM"}])
    contract_type = fb.get("contract_type", ct_q, kind="enum", choices=["REMEASURED", "LUMP_SUM"],
                           impact="MATERIAL") if "contract_type" in cfg else None
    tol_pct = fb.get("tolerance_pct", Question(
        "tolerance_pct", "Decides which variances are reported as significant.",
        "Above what percentage is a quantity variance significant (cite the procedure, or confirm)?",
        "ما نسبة فرق الكميات التي تُعدّ جوهرية (اذكر الإجراء المعتمد أو أكّدها)؟"), kind="percent", impact="MATERIAL")
    mappings: list[dict[str, Any]] = cfg.get("mappings") or []
    if not mappings:
        _fail("No QTO mappings provided in configuration.")
    ids = [str(mp.get("master_boq_id") or "").strip() for mp in mappings]
    if not all(ids) or len(set(ids)) != len(ids):
        _fail("Every mapping needs a unique master_boq_id (for scope the BOQ does not bill, use an explicit label "
              "such as 'UNBILLED-01').")

    cad = _aggregate_cad(fb, list(cfg.get("dxf_files") or []), _envelope(fb, cfg, "dxf_extent_m"))
    cad["closing_tolerance"] = ({"outline_closing_tolerance": cfg["outline_closing_tolerance"]}
                                if "outline_closing_tolerance" in cfg else {})
    wanted = [([c.upper() for c in _as_list(mp.get("ifc_class"))], str(mp.get("quantity_name") or "").upper())
              for mp in mappings if str(mp.get("source_type") or "").upper() == "IFC_QUANTITY"]
    med_env = _envelope(fb, cfg, "ifc_median_length_m")
    ifc_env = {sig: env for sig, key in (("storey_height", "ifc_storey_height_m"), ("door_width", "ifc_door_width_m"),
                                         ("door_height", "ifc_door_height_m"),
                                         ("element_width_or_thickness_quantity", "ifc_wall_thickness_m"))
               if (env := _envelope(fb, cfg, key)) is not None}
    if med_env is not None:
        ifc_env["median_length"] = med_env
    bim = _aggregate_ifc(fb, list(cfg.get("ifc_files") or []), med_env, wanted, ifc_env)

    rows: list[dict[str, Any]] = []
    for mp, mid in zip(mappings, ids):
        label = f"mappings[{mid}]"
        desc = f"{mid} {mp.get('item_code') or ''} {mp.get('description') or ''}".strip()
        _sub_get(fb, {"mapping_source": {"value": json.dumps({k: mp.get(k) for k in (
            "source_type", "layer", "metric", "block_name", "ifc_class", "quantity_name")}),
            "source": mp.get("mapping_source")}}, "mapping_source", f"{label}.mapping_source", Question(
            "mapping_source", "Binds model geometry to this BOQ item.",
            f"Do you confirm that BOQ item {desc} is measured by {mp.get('source_type')} "
            f"{mp.get('layer') or mp.get('block_name') or mp.get('ifc_class')} ({mp.get('metric') or mp.get('quantity_name')})?",
            f"هل تؤكد أن البند {desc} يُقاس من {mp.get('layer') or mp.get('block_name') or mp.get('ifc_class')}؟"),
            kind="text")
        boq_q = _sub_get(fb, mp, "boq_quantity", f"{label}.boq_quantity", Question(
            "boq_quantity", "The Client BOQ quantity the measurement is compared with.",
            f"What quantity does the Client BOQ state for {desc} (cite file, sheet and row; 0 only if the item is not billed)?",
            f"ما الكمية الواردة في مقايسة المالك للبند {desc} (اذكر الملف والورقة والصف)؟"), kind="decimal",
            minimum=Decimal("0"))
        qty, status, evidence, si_unit = _measure_mapping(fb, mp, label, cad, bim)
        boq_unit = str(mp.get("unit") or "")
        scale: Decimal | None = None
        scale_basis = ""
        if "unit_scale_factor" in mp or (si_unit is not None and _unit_token(boq_unit) != si_unit):
            scale = _sub_get(fb, mp, "unit_scale_factor", f"{label}.unit_scale_factor", Question(
                "unit_scale_factor", "Converts the measured SI quantity into the BOQ unit.",
                f"The model measures {desc} in '{si_unit}' but the BOQ unit is '{boq_unit}'. "
                "By what factor is the measured quantity multiplied to give the BOQ unit (cite the basis)?",
                f"تقاس الكمية بوحدة '{si_unit}' ووحدة المقايسة '{boq_unit}'. ما معامل التحويل؟"),
                kind="decimal", minimum=Decimal("0"), impact="DECISIVE")
            scale_basis = "fact"
        elif si_unit is not None:
            scale, scale_basis = Decimal(1), f"BOQ unit '{boq_unit}' is the measured SI unit '{si_unit}'"
        rows.append({"mp": mp, "mid": mid, "boq_q": boq_q, "qty": qty, "status": status, "evidence": evidence,
                     "scale": scale, "scale_basis": scale_basis, "si_unit": si_unit})
    if fb.missing:
        # Non-blocking: every quantity the files already give is returned with the questions; a line whose BOQ
        # quantity, unit factor or reading is pending keeps it blank (never filled).
        pend = {m_["field"] for m_ in fb.missing}
        prov = []
        for row in rows:
            q_ = row["qty"] * row["scale"] if row["qty"] is not None and row["scale"] is not None else None
            lbl = f"mappings[{row['mid']}]"
            prov.append({"master_boq_id": row["mid"], "measured_si": None if row["qty"] is None else str(row["qty"]),
                         "si_unit": row["si_unit"], "qto_qty_in_boq_unit": None if q_ is None else str(q_),
                         "boq_qty": None if row["boq_q"] is None else str(row["boq_q"]),
                         "variance_pct": (str((q_ - row["boq_q"]) / row["boq_q"] * 100)
                                          if q_ is not None and row["boq_q"] not in (None, 0) else None),
                         "model_status": row["status"], "evidence": row["evidence"],
                         "pending": sorted(f_ for f_ in pend if f_.startswith(lbl))})
        try:
            fb.require_complete()
        except NeedsEngineer as err:
            err.provisional = {  # type: ignore[attr-defined]
                "status": "PROVISIONAL", "line_items": prov,
                "drawing_checks": {f: c for f, c in cad["checks"].items() if c.get("flags")},
                "ifc_unit_checks": bim["unit_check"], "ifc_unit_evidence": bim["unit_evidence"],
                "type_occurrence_conflicts": bim["type_occurrence_conflicts"],
                "unreadable_sources": {**cad["unreadable"], **bim["unreadable"]},
                "drawing_unit_basis": cad["unit_source"]}
            raise
    if contract_type is None:
        significant = False
        for row in rows:
            qto_q = row["qty"] * row["scale"] if row["qty"] is not None and row["scale"] is not None else None
            if row["status"] or qto_q is None or row["boq_q"] == 0:
                continue
            if abs((qto_q - row["boq_q"]) / row["boq_q"] * 100) > tol_pct:
                significant = True
        if significant:
            contract_type = fb.get("contract_type", ct_q, kind="enum", choices=["REMEASURED", "LUMP_SUM"],
                                   impact="DECISIVE")
            fb.require_complete()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "QTO_vs_BOQ_Variance"
    headers = ["Master_BOQ_ID", "Item Code", "Description", "Unit", "Client BOQ Qty", "Measured QTO Qty",
               "Net Variance", "Variance %", "Status Classification", "Commercial Action / Risk", "Measurement Evidence"]
    ws.append(headers)
    for c in range(1, len(headers) + 1):
        cell = ws.cell(1, c)
        cell.font = FONT_HEADER
        cell.fill = FILL_NAVY
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    variance_alerts: list[dict[str, Any]] = []
    line_items: list[dict[str, Any]] = []
    for r_idx, row in enumerate(rows, start=2):
        mp, mid, boq_q, eitl_status, evidence = row["mp"], row["mid"], row["boq_q"], row["status"], row["evidence"]
        qto_q = row["qty"] * row["scale"] if row["qty"] is not None and row["scale"] is not None else None
        var_pct: Decimal | None = None
        if eitl_status == "PARTIAL_MODEL_COVERAGE" and boq_q == 0 and qto_q is not None and qto_q > 0:
            status = "UNMEASURED_IN_BOQ"
            action = "URGENT RFI: Drawn/modeled scope missing from Client BOQ! (model total is a lower bound: partial quantity coverage)"
        elif eitl_status:
            status = eitl_status
            action = f"EITL: {EITL_STATUSES[eitl_status]}"
        elif boq_q == 0 and qto_q is not None and qto_q > 0:
            status = "UNMEASURED_IN_BOQ"
            action = "URGENT RFI: Drawn/modeled scope missing from Client BOQ (BOQ quantity confirmed as 0)."
        else:
            diff_q = qto_q - boq_q
            var_pct = diff_q / boq_q * 100 if boq_q != 0 else None
            if var_pct is None:
                status, action = "WITHIN_TOLERANCE", "BOQ and model both 0"
            elif abs(var_pct) <= tol_pct:
                status, action = "WITHIN_TOLERANCE", f"Verified within the confirmed {tol_pct}% tolerance"
            elif diff_q > 0:
                status = "SIGNIFICANT_OVERRUN"
                action = ("CRITICAL LUMP-SUM LOSS TRAP: Raise RFI / price full QTO!" if contract_type == "LUMP_SUM"
                          else "Re-measured overrun opportunity (+Qty on IPC); check prelim recovery")
            else:
                status = "SIGNIFICANT_UNDERRUN"
                action = ("Lump-sum quantity cushion (verify drawings precedence)" if contract_type == "LUMP_SUM"
                          else "Re-measured underrun risk: avoid loading fixed overheads here!")
        kind = str(mp["source_type"]).upper()
        pool = bim["unit_questions"] if kind == "IFC_QUANTITY" else cad["unit_questions"]
        questions = [w for f, ws_ in pool.items() if kind != "CAD_LAYER" or f in evidence for w in ws_]
        ws.append([mid, str(mp.get("item_code") or ""), str(mp.get("description") or ""), str(mp.get("unit") or ""),
                   float(boq_q), float(qto_q) if qto_q is not None else None,
                   f'=IF(F{r_idx}="","",F{r_idx}-E{r_idx})', f'=IF(OR(E{r_idx}=0,F{r_idx}=""),"",G{r_idx}/E{r_idx})',
                   status, action, evidence + (f" | UNIT QUESTION: {' '.join(questions)}" if questions else "")])
        ws.cell(r_idx, 8).number_format = "0.0###%"
        ws.cell(r_idx, 7).font = FONT_FORMULA
        ws.cell(r_idx, 8).font = FONT_FORMULA
        item = {"master_boq_id": mid, "boq_qty": str(boq_q), "qto_qty": None if qto_q is None else str(qto_q),
                "variance_pct": None if var_pct is None else str(var_pct), "status": status, "evidence": evidence,
                "unit_scale_factor": None if row["scale"] is None else str(row["scale"]),
                "unit_scale_basis": row["scale_basis"], "unit_questions": questions}
        line_items.append(item)
        if status != "WITHIN_TOLERANCE":
            ws.cell(r_idx, 9).fill = FILL_ALERT
            variance_alerts.append({**item, "item_code": str(mp.get("item_code") or ""), "commercial_action": action})
        else:
            ws.cell(r_idx, 9).fill = FILL_BEST

    auto_fit_columns(ws)
    prov = wb.create_sheet("Provenance")
    prov.append(["Fact", "Value", "Source"])
    for u in fb.ledger():
        prov.append([u["field"], u["value"], json.dumps(u["source"], ensure_ascii=False)])
    out_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out_xlsx))
    recalc = recalculate_and_verify_xlsx(out_xlsx)

    if db_path and db_path.exists() and variance_alerts:
        db = TenderGraphDB(db_path)
        rfi_nodes, rfi_edges = [], []
        for idx_a, al in enumerate(variance_alerts, 1):
            rid = f"RFI:QTO-{idx_a:03d}"
            rfi_nodes.append(GraphNode(
                node_id=rid, node_type="RFI",
                title=f"QTO ({al['status']}): {al['item_code']} ({al['qto_qty']} vs BOQ {al['boq_qty']})",
                body=f"{al['commercial_action']} | Variance %: {al['variance_pct']} | Evidence: {al['evidence']}",
                status_flag="RFI_CONFLICT", tracking_stage="OPEN_RFI",
                source_file=out_xlsx.name, source_locator=al["master_boq_id"]))
            rfi_edges.append(GraphEdge(source_id=rid, target_id=al["master_boq_id"], edge_type="CONFLICTS_WITH",
                                       reason=al["commercial_action"]))
        db.upsert_nodes(rfi_nodes)
        db.upsert_edges(rfi_edges)
        db.close()

    return {
        "status": "ok",
        "reconciliation_workbook": str(out_xlsx),
        "contract_type": contract_type if contract_type is not None else
        "NOT_ASKED: no measured variance exceeds the tolerance, so the contract type changes no action",
        "unit_checks": bim["unit_check"],
        "ifc_unit_evidence": bim["unit_evidence"],
        "drawing_checks": {f: {"flags": c.get("flags", [])} for f, c in cad["checks"].items()},
        "type_occurrence_conflicts": bim["type_occurrence_conflicts"],
        "tolerance_pct": str(tol_pct),
        "items_checked": len(rows),
        "variance_alerts_count": len(variance_alerts),
        "eitl_items_count": sum(1 for a in variance_alerts if a["status"] in EITL_STATUSES),
        "variance_alerts": variance_alerts,
        "line_items": line_items,
        "unreadable_sources": {**cad["unreadable"], **bim["unreadable"]},
        "unit_questions": {**cad["unit_questions"], **bim["unit_questions"]},
        "plausibility_checked": {"dxf": "dxf_extent_m" in (cfg.get("plausibility_envelopes") or {}),
                                 "ifc": "ifc_median_length_m" in (cfg.get("plausibility_envelopes") or {})},
        "drawing_unit_basis": cad["unit_source"],
        "formula_verification": recalc,
        "provenance": fb.ledger(),
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Reconcile CAD/BIM QTO against Client BOQ (fact-gated).")
    parser.add_argument("--config-json", required=True)
    parser.add_argument("--out", required=True)
    parser.add_argument("--db", help="Optional path to tender_graph.db")
    parser.add_argument("--language", help="Engineer's language for the question envelope (ar | en)")
    args = parser.parse_args()
    cfg = json.loads(Path(args.config_json).read_text(encoding="utf-8-sig"))
    try:
        res = reconcile_qto(cfg, Path(args.out), Path(args.db) if args.db else None)
    except NeedsEngineer as err:
        prov = getattr(err, "provisional", None)
        emit_needs_engineer(err, language=args.language or cfg.get("language"),
                            findings=[{"flag": "PROVISIONAL_RESULT", "result": json.loads(json.dumps(prov, default=str))}]
                            if prov else [])
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
