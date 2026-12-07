#!/usr/bin/env python3
"""CharterQS deterministic CAD (.dxf) / BIM (.ifc) quantity engine used by `qto-takeoff-verifier` and the probe.

Why this module exists (round-01 real-file findings, graded against IfcOpenShell / ezdxf oracles):
  * IFC quantities were summed in raw project units but labelled m / m2 / m3, a 1000x error on millimetre
    models; type-level quantity sets were ignored; identically named quantities in two quantity sets
    silently overwrote each other; geometry-only models produced 0 and a false "-100 % underrun".
  * DXF R12 POLYLINE, ELLIPSE, SPLINE and HATCH entities were not measured at all, corrupt files crashed,
    and the agent had no drawing extents to sanity-check a mislabelled $INSUNITS.

Zero-hardcode contract: nothing here guesses tender structure. IFC unit factors come from the file's own
IfcUnitAssignment, IFC class membership comes from the buildingSMART EXPRESS schemas (a standard, not a
project convention), and every ambiguity (duplicate quantity names, partial quantity coverage, geometry-only
classes, implausible drawing size) is reported for an Engineer-in-the-Loop decision instead of resolved.
"""

from __future__ import annotations

import bisect
import math
import re
from collections import Counter
from decimal import Decimal
from pathlib import Path
from typing import Any, Iterable

from qs_graph_db import (
    _DXF_INSUNITS_MAP,
    _iter_step21_entities,
    _lwpolyline_exact_metrics,
    _split_step_args,
    _unquote_step_str,
)

# --------------------------------------------------------------------------------------------------------
# IFC
# --------------------------------------------------------------------------------------------------------

# Every subtype of IfcElement in the IFC2X3, IFC4 and IFC4X3 EXPRESS schemas (buildingSMART), upper case.
IFC_ELEMENT_CLASSES: frozenset[str] = frozenset(
    """
IFCACTUATOR IFCAIRTERMINAL IFCAIRTERMINALBOX IFCAIRTOAIRHEATRECOVERY IFCALARM IFCAUDIOVISUALAPPLIANCE IFCBEAM
IFCBEAMSTANDARDCASE IFCBEARING IFCBOILER IFCBOREHOLE IFCBUILDINGELEMENT IFCBUILDINGELEMENTCOMPONENT
IFCBUILDINGELEMENTPART IFCBUILDINGELEMENTPROXY IFCBUILTELEMENT IFCBURNER IFCCABLECARRIERFITTING
IFCCABLECARRIERSEGMENT IFCCABLEFITTING IFCCABLESEGMENT IFCCAISSONFOUNDATION IFCCHAMFEREDGEFEATURE IFCCHILLER
IFCCHIMNEY IFCCIVILELEMENT IFCCOIL IFCCOLUMN IFCCOLUMNSTANDARDCASE IFCCOMMUNICATIONSAPPLIANCE IFCCOMPRESSOR
IFCCONDENSER IFCCONTROLLER IFCCONVEYORSEGMENT IFCCOOLEDBEAM IFCCOOLINGTOWER IFCCOURSE IFCCOVERING IFCCURTAINWALL
IFCDAMPER IFCDEEPFOUNDATION IFCDISCRETEACCESSORY IFCDISTRIBUTIONBOARD IFCDISTRIBUTIONCHAMBERELEMENT
IFCDISTRIBUTIONCONTROLELEMENT IFCDISTRIBUTIONELEMENT IFCDISTRIBUTIONFLOWELEMENT IFCDOOR IFCDOORSTANDARDCASE
IFCDUCTFITTING IFCDUCTSEGMENT IFCDUCTSILENCER IFCEARTHWORKSCUT IFCEARTHWORKSELEMENT IFCEARTHWORKSFILL IFCEDGEFEATURE
IFCELECTRICALELEMENT IFCELECTRICAPPLIANCE IFCELECTRICDISTRIBUTIONBOARD IFCELECTRICDISTRIBUTIONPOINT
IFCELECTRICFLOWSTORAGEDEVICE IFCELECTRICFLOWTREATMENTDEVICE IFCELECTRICGENERATOR IFCELECTRICMOTOR
IFCELECTRICTIMECONTROL IFCELEMENT IFCELEMENTASSEMBLY IFCELEMENTCOMPONENT IFCENERGYCONVERSIONDEVICE IFCENGINE
IFCEQUIPMENTELEMENT IFCEVAPORATIVECOOLER IFCEVAPORATOR IFCFAN IFCFASTENER IFCFEATUREELEMENT
IFCFEATUREELEMENTADDITION IFCFEATUREELEMENTSUBTRACTION IFCFILTER IFCFIRESUPPRESSIONTERMINAL IFCFLOWCONTROLLER
IFCFLOWFITTING IFCFLOWINSTRUMENT IFCFLOWMETER IFCFLOWMOVINGDEVICE IFCFLOWSEGMENT IFCFLOWSTORAGEDEVICE
IFCFLOWTERMINAL IFCFLOWTREATMENTDEVICE IFCFOOTING IFCFURNISHINGELEMENT IFCFURNITURE IFCGEOGRAPHICELEMENT IFCGEOMODEL
IFCGEOSLICE IFCGEOTECHNICALASSEMBLY IFCGEOTECHNICALELEMENT IFCGEOTECHNICALSTRATUM IFCHEATEXCHANGER IFCHUMIDIFIER
IFCIMPACTPROTECTIONDEVICE IFCINTERCEPTOR IFCJUNCTIONBOX IFCKERB IFCLAMP IFCLIGHTFIXTURE IFCLIQUIDTERMINAL
IFCMECHANICALFASTENER IFCMEDICALDEVICE IFCMEMBER IFCMEMBERSTANDARDCASE IFCMOBILETELECOMMUNICATIONSAPPLIANCE
IFCMOORINGDEVICE IFCMOTORCONNECTION IFCNAVIGATIONELEMENT IFCOPENINGELEMENT IFCOPENINGSTANDARDCASE IFCOUTLET
IFCPAVEMENT IFCPILE IFCPIPEFITTING IFCPIPESEGMENT IFCPLATE IFCPLATESTANDARDCASE IFCPROJECTIONELEMENT
IFCPROTECTIVEDEVICE IFCPROTECTIVEDEVICETRIPPINGUNIT IFCPUMP IFCRAIL IFCRAILING IFCRAMP IFCRAMPFLIGHT
IFCREINFORCEDSOIL IFCREINFORCINGBAR IFCREINFORCINGELEMENT IFCREINFORCINGMESH IFCROOF IFCROUNDEDEDGEFEATURE
IFCSANITARYTERMINAL IFCSENSOR IFCSHADINGDEVICE IFCSIGN IFCSIGNAL IFCSLAB IFCSLABELEMENTEDCASE IFCSLABSTANDARDCASE
IFCSOLARDEVICE IFCSPACEHEATER IFCSTACKTERMINAL IFCSTAIR IFCSTAIRFLIGHT IFCSURFACEFEATURE IFCSWITCHINGDEVICE
IFCSYSTEMFURNITUREELEMENT IFCTANK IFCTENDON IFCTENDONANCHOR IFCTENDONCONDUIT IFCTRACKELEMENT IFCTRANSFORMER
IFCTRANSPORTATIONDEVICE IFCTRANSPORTELEMENT IFCTUBEBUNDLE IFCUNITARYCONTROLELEMENT IFCUNITARYEQUIPMENT IFCVALVE
IFCVEHICLE IFCVIBRATIONDAMPER IFCVIBRATIONISOLATOR IFCVIRTUALELEMENT IFCVOIDINGFEATURE IFCWALL IFCWALLELEMENTEDCASE
IFCWALLSTANDARDCASE IFCWASTETERMINAL IFCWINDOW IFCWINDOWSTANDARDCASE
""".split()
)
# Spatial elements that legitimately carry measured quantities (room / zone areas and volumes).
IFC_MEASURED_SPATIAL_CLASSES: frozenset[str] = frozenset({"IFCSPACE", "IFCSPATIALZONE"})

_SI_PREFIX: dict[str, Decimal] = {
    "EXA": Decimal("1e18"), "PETA": Decimal("1e15"), "TERA": Decimal("1e12"), "GIGA": Decimal("1e9"),
    "MEGA": Decimal("1e6"), "KILO": Decimal("1e3"), "HECTO": Decimal("1e2"), "DECA": Decimal("1e1"),
    "DECI": Decimal("1e-1"), "CENTI": Decimal("1e-2"), "MILLI": Decimal("1e-3"), "MICRO": Decimal("1e-6"),
    "NANO": Decimal("1e-9"), "PICO": Decimal("1e-12"), "FEMTO": Decimal("1e-15"), "ATTO": Decimal("1e-18"),
}
# Power applied to the prefix for derived SI names, and the base factor of the unprefixed name.
_SI_NAME_POWER: dict[str, tuple[int, Decimal]] = {
    "METRE": (1, Decimal(1)), "SQUARE_METRE": (2, Decimal(1)), "CUBIC_METRE": (3, Decimal(1)),
    "GRAM": (1, Decimal("0.001")),  # SI mass reference for quantities is the kilogram
    "SECOND": (1, Decimal(1)),
}
_QTY_KIND: dict[str, tuple[str, str]] = {  # quantity entity -> (unit type it is measured in, SI unit label)
    "IFCQUANTITYLENGTH": ("LENGTHUNIT", "m"),
    "IFCQUANTITYAREA": ("AREAUNIT", "m2"),
    "IFCQUANTITYVOLUME": ("VOLUMEUNIT", "m3"),
    "IFCQUANTITYWEIGHT": ("MASSUNIT", "kg"),
    "IFCQUANTITYCOUNT": ("", "nr"),
    "IFCQUANTITYTIME": ("TIMEUNIT", "s"),
}
_REF_RE = re.compile(r"#(\d+)")
_DOOR_WINDOW = frozenset({"IFCDOOR", "IFCDOORSTANDARDCASE", "IFCWINDOW", "IFCWINDOWSTANDARDCASE"})


def _enum(tok: str) -> str:
    return tok.strip().strip(".").upper()


def _num(tok: str) -> Decimal | None:
    t = tok.strip()
    m = re.match(r"^[A-Z0-9_]+\((.*)\)$", t)  # typed value, e.g. IFCLENGTHMEASURE(0.3048)
    if m:
        t = m.group(1).strip()
    try:
        return Decimal(t)
    except Exception:
        return None


def _resolve_unit(unit_defs: dict[str, tuple[str, list[str]]], uid: str, notes: list[str],
              depth: int = 0) -> tuple[str, str, Decimal] | None:
    """Return (unit_type, readable name, factor to SI) for a unit entity id."""
    ent = unit_defs.get(uid)
    if not ent or depth > 6:
        return None
    ucls, a = ent
    if ucls == "IFCSIUNIT" and len(a) >= 4:
        utype, prefix, name = _enum(a[1]), _enum(a[2]) if a[2].strip() != "$" else "", _enum(a[3])
        power, base = _SI_NAME_POWER.get(name, (1, Decimal(1)))
        factor = base * (_SI_PREFIX.get(prefix, Decimal(1)) ** power)
        if name == "GRAM":
            factor = _SI_PREFIX.get(prefix, Decimal(1)) * Decimal("0.001")
        return utype, (prefix + " " if prefix else "") + name, factor
    if ucls.startswith("IFCCONVERSIONBASEDUNIT") and len(a) >= 4:
        utype, name = _enum(a[1]), _unquote_step_str(a[2])
        mref = _REF_RE.findall(a[3])
        mw = unit_defs.get(mref[0]) if mref else None
        if mw and mw[0] == "IFCMEASUREWITHUNIT" and len(mw[1]) >= 2:
            val = _num(mw[1][0])
            comp = _REF_RE.findall(mw[1][1])
            inner = _resolve_unit(unit_defs, comp[0], notes, depth + 1) if comp else None
            if val is not None and inner is not None:
                return utype, name, val * inner[2]
        notes.append(f"Conversion-based unit '{name}' could not be resolved; treated as unknown.")
    return None


_UNIT_ENTITIES = ("IFCSIUNIT", "IFCCONVERSIONBASEDUNIT", "IFCMEASUREWITHUNIT", "IFCCONVERSIONBASEDUNITWITHOFFSET")


def read_ifc_project_units(ifc_path: Path) -> dict[str, dict[str, str]]:
    """Stream only the unit entities and return {unit_type: {name, scale_to_si}} from IfcUnitAssignment."""
    unit_defs: dict[str, tuple[str, list[str]]] = {}
    assignment: list[str] = []
    with ifc_path.open("r", encoding="utf-8", errors="replace") as fh:
        for sid, cls, raw in _iter_step21_entities(fh):
            if cls in _UNIT_ENTITIES:
                unit_defs[sid] = (cls, _split_step_args(raw))
            elif cls == "IFCUNITASSIGNMENT":
                assignment = _REF_RE.findall(raw)
    out: dict[str, dict[str, str]] = {}
    for uid in assignment:
        r = _resolve_unit(unit_defs, uid, [])
        if r:
            out[r[0]] = {"name": r[1], "scale_to_si": str(r[2])}
    return out


def normalize_bim_node_quantities(nodes: list[Any], units: dict[str, dict[str, str]]) -> int:
    """Legacy helper: rescale raw-unit BIM node quantities (labelled m / m2 / m3 / kg) to true SI.

    ``stream_parse_ifc`` now returns SI values from ``extract_ifc_qto`` directly, so ingest no longer calls this
    (calling it on those nodes would scale twice). Kept for callers holding raw-unit nodes.

    Returns the number of quantity values changed. Nodes are edited in place (metadata + primary quantity).
    """
    scale = {"IFCQUANTITY" + k: Decimal(units[t]["scale_to_si"]) for k, t in
             (("LENGTH", "LENGTHUNIT"), ("AREA", "AREAUNIT"), ("VOLUME", "VOLUMEUNIT"), ("WEIGHT", "MASSUNIT"))
             if t in units}
    if not scale or all(v == 1 for v in scale.values()):
        return 0
    changed = 0
    for n in nodes:
        qmap = (n.metadata or {}).get("quantities") or {}
        prim_old, prim_unit, prim_new, node_changed = str(n.quantity or ""), str(n.unit or ""), None, False
        for q in qmap.values():
            f = scale.get(str(q.get("ifc_type", "")).upper())
            v = _num(str(q.get("value", "")))
            if f is None or v is None or f == 1:
                continue
            new = str((v * f).normalize())
            if prim_new is None and prim_old and str(q.get("value")) == prim_old and q.get("unit") == prim_unit:
                prim_new = new
            q["value"] = new
            changed += 1
            node_changed = True
        if prim_new is not None:
            n.quantity = prim_new
        if node_changed and isinstance(n.metadata, dict):
            n.metadata["quantity_units_normalized_to_si"] = True
    return changed


def extract_ifc_qto(ifc_path: Path, *, confirmed_unit_scales: dict[str, Decimal] | None = None,
                    override_unit_scales: dict[str, Decimal] | None = None,
                    conflict_resolution: dict[tuple[str, str], str] | None = None) -> dict[str, Any]:
    """Stream an IFC (STEP) file once and return SI-normalised quantity take-off data.

    ``confirmed_unit_scales`` ({"LENGTHUNIT": Decimal, ...}) supplies the scale to SI of a unit type that the file's
    IfcUnitAssignment does not declare (an Engineer Fact). Without it, quantities of that type are NOT summed and
    the type is listed in ``missing_unit_types`` (never read as scale 1). ``override_unit_scales`` replaces a
    DECLARED unit only after the Engineer answered the UNIT_CHECK_REQUIRED question (see ``ifc_length_unit_check``).
    ``conflict_resolution`` ({(CLASS, "QSET.QNAME"): "OCCURRENCE" | "TYPE"}) is the Engineer's answer to a
    type-versus-occurrence DOCUMENT_CONFLICT; without it a contradicting quantity is never summed.

    Returned keys (all quantities are ``Decimal`` in SI: m, m2, m3, kg, nr, s):
      schema, units{unit_type: {name, scale_to_si}}, element_counts{CLASS: n},
      totals{(CLASS, QNAME): Decimal}            - only where the name is unambiguous per element,
      qset_totals{(CLASS, "QSET.QNAME"): Decimal} - always available, quantity-set qualified,
      carriers{(CLASS, QNAME|QSET.QNAME): n}      - how many occurrences actually carry that quantity,
      ambiguous{(CLASS, QNAME): [qset names]}     - same name, different values in two sets on one element,
      elements_with_quantities{CLASS: n}, type_level_links, complex_quantities_skipped, unit_notes[].
    """
    schema = ""
    unit_defs: dict[str, tuple[str, list[str]]] = {}   # id -> (class, args) for unit-related entities
    unit_assignment: list[str] = []
    qty_leaf: dict[str, tuple[str, str, str, Decimal | None]] = {}  # id -> (qcls, name, unit_ref, value)
    qsets: dict[str, tuple[str, list[str]]] = {}                    # id -> (qset name, [qty ids])
    occ_links: list[tuple[list[str], list[str]]] = []               # ([object ids], [definition ids])
    type_links: list[tuple[list[str], str]] = []                    # ([object ids], type id)
    type_psets: dict[str, list[str]] = {}                           # type id -> HasPropertySets ids
    products: dict[str, str] = {}                                   # id -> class
    complex_skipped = 0
    storey_elev_raw: list[Decimal] = []                             # IfcBuildingStorey.Elevation (declared length unit)
    extrusion_depth_raw: list[Decimal] = []                         # IfcExtrudedAreaSolid.Depth (declared length unit)
    opening_raw: dict[str, list[Decimal]] = {}                      # door / window overall sizes (declared length unit)

    with ifc_path.open("r", encoding="utf-8", errors="replace") as fh:
        for line in fh:  # header: FILE_SCHEMA(('IFC4'));
            if "FILE_SCHEMA" in line.upper():
                m = re.search(r"'([^']+)'", line)
                schema = m.group(1).upper() if m else ""
                break
            if line.strip().upper().startswith("DATA;"):
                break
        fh.seek(0)
        for sid, cls, raw in _iter_step21_entities(fh):
            if cls in _QTY_KIND:
                a = _split_step_args(raw)
                qty_leaf[sid] = (
                    cls,
                    _unquote_step_str(a[0]) if a else cls,
                    a[2].strip() if len(a) > 2 else "$",
                    _num(a[3]) if len(a) > 3 else None,
                )
            elif cls == "IFCELEMENTQUANTITY":
                a = _split_step_args(raw)
                qsets[sid] = (_unquote_step_str(a[2]) if len(a) > 2 and a[2] != "$" else f"#{sid}",
                              _REF_RE.findall(a[5]) if len(a) > 5 else [])
            elif cls == "IFCPHYSICALCOMPLEXQUANTITY":
                complex_skipped += 1
            elif cls == "IFCRELDEFINESBYPROPERTIES":
                a = _split_step_args(raw)
                if len(a) >= 6:
                    occ_links.append((_REF_RE.findall(a[4]), _REF_RE.findall(a[5])))
            elif cls == "IFCRELDEFINESBYTYPE":
                a = _split_step_args(raw)
                if len(a) >= 6:
                    t = _REF_RE.findall(a[5])
                    if t:
                        type_links.append((_REF_RE.findall(a[4]), t[0]))
            elif cls == "IFCBUILDINGSTOREY":
                a = _split_step_args(raw)
                ev = _num(a[9]) if len(a) > 9 else None
                if ev is not None:
                    storey_elev_raw.append(ev)
            elif cls == "IFCEXTRUDEDAREASOLID":
                a = _split_step_args(raw)
                dv = _num(a[3]) if len(a) > 3 else None
                if dv is not None and dv > 0:
                    extrusion_depth_raw.append(dv)
            elif cls in _UNIT_ENTITIES:
                unit_defs[sid] = (cls, _split_step_args(raw))
            elif cls == "IFCUNITASSIGNMENT":
                unit_assignment = _REF_RE.findall(raw)
            elif cls in IFC_ELEMENT_CLASSES or cls in IFC_MEASURED_SPATIAL_CLASSES:
                products[sid] = cls
                if cls in _DOOR_WINDOW:  # OverallHeight / OverallWidth attributes, in the declared length unit
                    a = _split_step_args(raw)
                    for idx, key in ((8, "height"), (9, "width")):
                        v = _num(a[idx]) if len(a) > idx else None
                        if v is not None and v > 0:
                            opening_raw.setdefault(f"{'door' if 'DOOR' in cls else 'window'}_{key}", []).append(v)
            elif cls.endswith(("TYPE", "STYLE")):
                a = _split_step_args(raw)
                if len(a) > 5 and "#" in a[5]:
                    type_psets[sid] = _REF_RE.findall(a[5])

    # ---- units: the file's own IfcUnitAssignment, never an assumption ----
    unit_notes: list[str] = []

    def _unit_scale(uid: str) -> tuple[str, str, Decimal] | None:
        return _resolve_unit(unit_defs, uid, unit_notes)

    units: dict[str, dict[str, str]] = {}
    for uid in unit_assignment:
        r = _unit_scale(uid)
        if r:
            units[r[0]] = {"name": r[1], "scale_to_si": str(r[2])}
    scale_by_type = {k: Decimal(v["scale_to_si"]) for k, v in units.items()}
    for utype, sc in (confirmed_unit_scales or {}).items():
        if utype not in scale_by_type:
            scale_by_type[utype] = Decimal(sc)
            unit_notes.append(f"{utype} is not in IfcUnitAssignment; Engineer-confirmed scale to SI {sc} applied.")
    for utype, sc in (override_unit_scales or {}).items():
        declared = units.get(utype, {}).get("scale_to_si")
        scale_by_type[utype] = Decimal(sc)
        unit_notes.append(f"{utype}: declared scale {declared} replaced by the Engineer-confirmed scale {sc} "
                          "(UNIT_CHECK_REQUIRED answered).")
    missing_unit_types: Counter[str] = Counter()
    unit_missing_by_key: dict[tuple[str, str], str] = {}  # (CLASS, "QSET.QNAME") -> unit type the file omits

    def _qty_si(qid: str) -> tuple[str, Decimal] | None:
        leaf = qty_leaf.get(qid)
        if not leaf or leaf[3] is None:
            return None
        qcls, _, unit_ref, value = leaf
        utype, si_label = _QTY_KIND[qcls]
        own = _REF_RE.findall(unit_ref)
        if own:  # per-quantity Unit attribute overrides the project default
            r = _unit_scale(own[0])
            if r:
                return si_label, value * r[2]
        if not utype:  # count-type quantities have no unit
            return si_label, value
        if utype not in scale_by_type:
            missing_unit_types[utype] += 1  # the file states no unit for this quantity: never assume scale 1
            return None
        return si_label, value * scale_by_type[utype]

    # ---- per occurrence: {(qset, qname): (si_label, value)}, occurrence sets override type sets ----
    per_elem: dict[str, dict[tuple[str, str], tuple[str, Decimal]]] = {}

    per_elem_unit_missing: dict[str, dict[str, str]] = {}  # eid -> {"QSET.QNAME": unit type the file omits}
    type_occ_conflicts: list[dict[str, Any]] = []
    occ_source: dict[tuple[str, tuple[str, str]], str] = {}  # (eid, (qset, qname)) -> occurrence qset STEP id

    def _attach(eid: str, qset_id: str, from_type: bool, type_id: str = "") -> None:
        qs = qsets.get(qset_id)
        if not qs:
            return
        store = per_elem.setdefault(eid, {})
        for qid in qs[1]:
            leaf = qty_leaf.get(qid)
            v = _qty_si(qid)
            if leaf and v is None and leaf[3] is not None:
                ut = _QTY_KIND[leaf[0]][0]
                if ut and ut not in scale_by_type:
                    unit_missing_by_key[(products[eid], f"{qs[0]}.{leaf[1]}".upper())] = ut
                    per_elem_unit_missing.setdefault(eid, {})[f"{qs[0]}.{leaf[1]}"] = ut
            if not leaf or v is None:
                continue
            key = (qs[0], leaf[1])
            if from_type and key in store:
                choice = (conflict_resolution or {}).get((products[eid], f"{qs[0]}.{leaf[1]}".upper()))
                if store[key][1] != v[1] and choice == "TYPE":
                    store[key] = v
                elif store[key][1] != v[1] and choice != "OCCURRENCE":
                    # The type says one value and the occurrence another: the model contradicts itself. Both are
                    # cited; the quantity is not summed until the Engineer decides (DOCUMENT_CONFLICT).
                    type_occ_conflicts.append({
                        "element": f"#{eid}", "ifc_class": products[eid], "quantity": f"{qs[0]}.{leaf[1]}",
                        "unit": v[0], "occurrence_value": str(store[key][1]), "type_value": str(v[1]),
                        "occurrence_source": {"type": "document", "file": ifc_path.name,
                                              "locator": f"#{eid} IfcElementQuantity #{occ_source.get((eid, key), '?')} "
                                                         f"{qs[0]}.{leaf[1]}"},
                        "type_source": {"type": "document", "file": ifc_path.name,
                                        "locator": f"type #{type_id} IfcElementQuantity #{qset_id} {qs[0]}.{leaf[1]}"}})
                continue
            store[key] = v
            if not from_type:
                occ_source[(eid, key)] = qset_id

    for objs, defs in occ_links:
        for d in defs:
            if d in qsets:
                for eid in objs:
                    if eid in products:
                        _attach(eid, d, from_type=False)
    type_level_links = 0
    for objs, tid in type_links:
        for pid in type_psets.get(tid, []):
            if pid in qsets:
                for eid in objs:
                    if eid in products:
                        type_level_links += 1
                        _attach(eid, pid, from_type=True, type_id=tid)

    element_counts: Counter[str] = Counter(products.values())
    totals: dict[tuple[str, str], Decimal] = {}
    qset_totals: dict[tuple[str, str], Decimal] = {}
    carriers: Counter[tuple[str, str]] = Counter()
    units_by_key: dict[tuple[str, str], str] = {}
    key_parts: dict[tuple[str, str], tuple[str, str]] = {}  # (cls, "QSET.QNAME") -> (qset, qname) as written
    ambiguous: dict[tuple[str, str], set[str]] = {}
    with_q: Counter[str] = Counter()
    lengths: list[Decimal] = []
    for eid, store in per_elem.items():
        cls = products[eid]
        if store:
            with_q[cls] += 1
        lengths.extend(v for (lab, v) in store.values() if lab == "m" and v > 0)
        by_name: dict[str, list[tuple[str, str, Decimal]]] = {}
        by_qk: dict[tuple[str, str], list[tuple[str, Decimal]]] = {}
        for (qset, qname), (lab, val) in store.items():
            by_qk.setdefault((cls, f"{qset}.{qname}".upper()), []).append((lab, val))
            key_parts.setdefault((cls, f"{qset}.{qname}".upper()), (qset, qname))
            by_name.setdefault(qname.upper(), []).append((qset, lab, val))
        for qk, vals in by_qk.items():
            if len({v for _, v in vals}) > 1:  # e.g. "Breite links" and "Breite Links" in one set
                ambiguous.setdefault(qk, set()).add("case-variant duplicate names in one quantity set")
                continue
            qset_totals[qk] = qset_totals.get(qk, Decimal(0)) + vals[0][1]
            carriers[qk] += 1
            units_by_key[qk] = vals[0][0]
        for qname, lst in by_name.items():
            k = (cls, qname)
            if len({v for _, _, v in lst}) > 1:
                ambiguous.setdefault(k, set()).update(q for q, _, _ in lst)
                continue
            totals[k] = totals.get(k, Decimal(0)) + lst[0][2]
            carriers[k] += 1
            units_by_key[k] = lst[0][1]
    conflict_keys: dict[tuple[str, str], list[dict[str, Any]]] = {}
    for c in type_occ_conflicts:
        qs_, qn_ = c["quantity"].split(".", 1)
        for k in ((c["ifc_class"], c["quantity"].upper()), (c["ifc_class"], qn_.upper())):
            conflict_keys.setdefault(k, []).append(c)
    # The inventory keeps every conflicted quantity with both readings (never dropped): a type-versus-occurrence
    # conflict is totalled under each reading; a quantity a set states twice under case-variant names lists its values.
    conflicted_inventory: list[dict[str, Any]] = []
    for (cls_, qk), lst in sorted(conflict_keys.items()):
        if "." not in qk or (cls_, qk) not in qset_totals:
            continue
        occ_total = qset_totals[(cls_, qk)]
        type_total = occ_total + sum((Decimal(c["type_value"]) - Decimal(c["occurrence_value"]) for c in lst), Decimal(0))
        conflicted_inventory.append({
            "ifc_class": cls_, "quantity": ".".join(key_parts.get((cls_, qk), (qk, ""))).strip("."), "key": qk,
            "unit": units_by_key.get((cls_, qk)), "elements_carrying": carriers.get((cls_, qk), 0),
            "elements_in_conflict": len(lst), "kind": "TYPE_VS_OCCURRENCE",
            "readings": [{"value": "OCCURRENCE", "total": str(occ_total), "source": lst[0]["occurrence_source"]},
                         {"value": "TYPE", "total": str(type_total), "source": lst[0]["type_source"]}]})
    for (cls_, qk), why in sorted(ambiguous.items()):
        if "." in qk and "case-variant duplicate names in one quantity set" in why:
            vals = sorted({str(v) for eid, st in per_elem.items() if products[eid] == cls_
                           for (qs, qn), (lab, v) in st.items() if f"{qs}.{qn}".upper() == qk})
            conflicted_inventory.append({"ifc_class": cls_, "quantity": qk, "key": qk, "kind": "STATED_TWICE_IN_ONE_SET",
                                         "values_stated": vals})
    for k in list(ambiguous) + list(conflict_keys):  # ambiguous or self-contradicting quantities are never summed
        totals.pop(k, None)
        qset_totals.pop(k, None)
        carriers.pop(k, None)

    return {
        "ifc_file": ifc_path.name,
        "schema": schema,
        "units": units,
        "unit_notes": unit_notes,
        "element_counts": dict(element_counts),
        "elements_with_quantities": dict(with_q),
        "totals": totals,
        "qset_totals": qset_totals,
        "carriers": dict(carriers),
        "quantity_units": units_by_key,
        "qset_key_parts": key_parts,
        "ambiguous": {k: sorted(v) for k, v in ambiguous.items()},
        "type_level_links": type_level_links,
        "complex_quantities_skipped": complex_skipped,
        "length_quantity_count": len(lengths),
        "length_quantity_median_m": str(sorted(lengths)[len(lengths) // 2]) if lengths else None,
        "missing_unit_types": dict(missing_unit_types),
        "unit_missing_by_key": unit_missing_by_key,
        # STEP id -> {"QSET.QNAME": {"value": exact SI string, "unit": SI label}} (occurrence sets override type sets)
        "per_element": {eid: {f"{qs}.{qn}": {"value": str(v), "unit": lab} for (qs, qn), (lab, v) in st.items()}
                        for eid, st in per_elem.items()},
        "per_element_unit_missing": per_elem_unit_missing,
        "type_occurrence_conflicts": type_occ_conflicts,
        "type_occurrence_conflict_keys": {k: v for k, v in conflict_keys.items()},
        "conflicted_quantity_inventory": conflicted_inventory,
        "length_units_defined_in_file": [
            {"step_id": f"#{uid}", "name": r[1], "scale_to_si": str(r[2]), "assigned": uid in unit_assignment}
            for uid in sorted(unit_defs, key=int) for r in [_resolve_unit(unit_defs, uid, [])]
            if r is not None and r[0] == "LENGTHUNIT"],
        "length_evidence_raw": {"storey_elevations": [str(x) for x in storey_elev_raw],
                                "extrusion_depths": [str(x) for x in extrusion_depth_raw],
                                **{k: [str(x) for x in v] for k, v in opening_raw.items()}},
    }


def _median(vals: list[Decimal]) -> Decimal | None:
    v = sorted(vals)
    return v[len(v) // 2] if v else None


# Length units whose scale to the metre is a definition, not an estimate: the IFC SI prefixes of the metre and the
# international inch / foot / yard / mile (exact since 1959). A reading is offered only from this list or from a unit
# a document states (a length unit defined in the IFC itself, or one the agent cites from a document).
_DEFINITIONAL_LENGTH_UNITS: dict[str, Decimal] = {
    **{f"{pfx} METRE": f for pfx, f in _SI_PREFIX.items()}, "METRE": Decimal(1),
    "INCH": Decimal("0.0254"), "FOOT": Decimal("0.3048"), "YARD": Decimal("0.9144"), "MILE": Decimal("1609.344"),
}
# The readings shown side by side (presentation only: any other definitional or documented unit is still accepted).
_SHOWN_READINGS = ("METRE", "DECI METRE", "CENTI METRE", "MILLI METRE", "FOOT", "INCH")


def ifc_unit_evidence(q: dict[str, Any], documented_units: list[dict[str, Any]] | None = None) -> dict[str, Any] | None:
    """The magnitudes that show whether the declared length unit is right, in metres under the declared unit and under
    each alternative reading - for the agent (and the Engineer) to judge. No plausibility bound is built in.

    Signals: storey heights (gaps between storey elevations), extrusion depths, door / window overall sizes, wall and
    slab thickness / width quantities, and the median length quantity. Readings: the declared unit, every length unit
    the file defines, units the agent cites from a document (`documented_units`), and the common definitional units."""
    lu = q["units"].get("LENGTHUNIT")
    if not lu:
        return None
    scale = Decimal(lu["scale_to_si"])
    raw = q.get("length_evidence_raw") or {}

    def stats(vals: list[Decimal]) -> dict[str, str] | None:
        if not vals:
            return None
        v = sorted(vals)
        return {"count": str(len(v)), "min": str(v[0]), "median": str(_median(v)), "max": str(v[-1])}

    elev = sorted({Decimal(x) for x in raw.get("storey_elevations", [])})
    sig_raw: dict[str, list[Decimal]] = {"storey_height": [b - a for a, b in zip(elev, elev[1:]) if b - a > 0],
                                        "extrusion_depth": [Decimal(x) for x in raw.get("extrusion_depths", [])]}
    for k in ("door_width", "door_height", "window_width", "window_height"):
        sig_raw[k] = [Decimal(x) for x in raw.get(k, [])]
    signals = {k: {**st, "unit": "as written in the file (declared unit)"} for k, v in sig_raw.items()
               if (st := stats(v)) is not None}
    # quantities are already converted with the declared unit (SI): back to the declared unit for one common basis
    thick: list[Decimal] = []
    for eid, qs_ in (q.get("per_element") or {}).items():
        for name, val in qs_.items():
            if val.get("unit") == "m" and name.upper().rsplit(".", 1)[-1] in ("WIDTH", "THICKNESS", "DEPTH") \
                    and Decimal(val["value"]) > 0:
                thick.append(Decimal(val["value"]) / scale)
    if thick:
        signals["element_width_or_thickness_quantity"] = {**stats(thick), "unit": "as written in the file"}
    if q.get("length_quantity_median_m") is not None:
        signals["length_quantity_median"] = {"median": str(Decimal(q["length_quantity_median_m"]) / scale),
                                             "count": str(q.get("length_quantity_count")), "unit": "as written in the file"}
    pool: list[dict[str, Any]] = [{"unit": lu["name"], "scale": scale, "basis": "DECLARED",
                                   "source": {"type": "document", "file": q.get("ifc_file", ""),
                                              "locator": "IfcUnitAssignment LENGTHUNIT"}}]
    for d in documented_units or []:
        try:
            pool.append({"unit": str(d.get("name") or d["value"]), "scale": Decimal(str(d["value"])), "basis": "DOCUMENT",
                         "source": d["source"]})
        except (KeyError, ArithmeticError, TypeError):
            continue
    for u in q.get("length_units_defined_in_file") or []:
        if not u.get("assigned"):
            pool.append({"unit": u["name"], "scale": Decimal(u["scale_to_si"]), "basis": "DOCUMENT",
                         "source": {"type": "document", "file": q.get("ifc_file", ""),
                                    "locator": f"{u['step_id']} length unit defined in the file (not assigned)"}})
    pool += [{"unit": nm, "scale": _DEFINITIONAL_LENGTH_UNITS[nm], "basis": "DEFINITIONAL", "source": None}
             for nm in _SHOWN_READINGS]
    readings, seen = [], set()
    for u in pool:
        if u["scale"] <= 0 or u["scale"] in seen:
            continue
        seen.add(u["scale"])
        readings.append({"value": "DECLARED" if u["basis"] == "DECLARED" else format(u["scale"].normalize(), "f"),
                         "unit": u["unit"], "scale_to_m": format(u["scale"].normalize(), "f"), "basis": u["basis"],
                         "source": u["source"],
                         "signals_m": {k: str(Decimal(v["median"]) * u["scale"]) for k, v in signals.items()}})
    return {"declared": {"name": lu["name"], "scale_to_si": str(scale)}, "signals": signals, "readings": readings,
            "note": "No plausibility bound is built in. Judge the magnitudes (a storey height, a door width, a wall "
                    "thickness) under each reading against the drawings or the specification; if the declared reading "
                    "does not fit, set ifc_files[].ask_length_unit: true (or cite a plausibility envelope) and the "
                    "unit is asked with this evidence."}


def ifc_length_unit_check(q: dict[str, Any], documented_units: list[dict[str, Any]] | None = None, *,
                          envelopes: dict[str, tuple[Decimal, Decimal]] | None = None,
                          requested: bool = False) -> dict[str, Any] | None:
    """UNIT_CHECK_REQUIRED evidence, or None. It is raised only by a cited / confirmed envelope the evidence falls
    outside (`envelopes`: {signal: (min_m, max_m)}, e.g. storey_height or door_width under the declared unit), or by
    the agent after reading `ifc_unit_evidence` (`requested`). Candidates are definitional or documented units only."""
    ev = ifc_unit_evidence(q, documented_units)
    if ev is None:
        return None
    scale = Decimal(ev["declared"]["scale_to_si"])
    reasons = []
    for key, (lo, hi) in (envelopes or {}).items():
        sig = "length_quantity_median" if key == "median_length" else key
        if sig in ev["signals"]:
            v = Decimal(ev["signals"][sig]["median"]) * scale
            if not lo <= v <= hi:
                reasons.append(f"{sig} median {v} m (declared unit) is outside the cited envelope {lo}..{hi} m")
    if requested:
        reasons.append("the agent judged the magnitudes under the declared unit implausible and asks for the unit")
    if not reasons:
        return None
    cands = [{"value": r["value"], "unit": r["unit"], "basis": r["basis"], "source": r["source"],
              "signals_m": r["signals_m"], "factor_vs_declared": format((Decimal(r["scale_to_m"]) / scale).normalize(), "f")}
             for r in ev["readings"] if r["basis"] != "DECLARED"]
    return {"declared": ev["declared"], "evidence_si": ev["readings"][0]["signals_m"],
            "signals": ev["signals"], "reasons": reasons, "candidates": cands}


def ifc_unit_plausibility(q: dict[str, Any], envelope_m: tuple[Decimal, Decimal] | None) -> list[str]:
    """Question (never a block, never a rescale) when the median element length lies outside an envelope.

    The envelope is itself a Fact (confirmed by the Engineer or cited); without one, no check runs and the caller
    reports that plausibility was not checked. ``extract_ifc_qto`` always reports the median and the declared unit
    so the agent can show them to the Engineer.
    """
    med = q.get("length_quantity_median_m")
    if envelope_m is None or med is None:
        return []
    lo, hi = envelope_m
    if lo <= Decimal(med) <= hi:
        return []
    unit = (q["units"].get("LENGTHUNIT") or {}).get("name") or "undeclared"
    return [
        f"Median element length quantity is {med} m with LENGTHUNIT '{unit}', outside the confirmed envelope "
        f"{lo}..{hi} m. Is the IfcUnitAssignment right (e.g. millimetre values declared as metres)?"
    ]


def summarize_ifc_qto(ifc_path: Path) -> dict[str, Any]:
    """Compact, JSON-safe X-ray of the IFC quantity structure for the Pass-1 probe."""
    q = extract_ifc_qto(ifc_path)
    # {class: {quantity set: ["Name [unit] xN", ...]}} so every set (e.g. BaseQuantities) stays visible
    qsets_by_class: dict[str, dict[str, list[str]]] = {}
    for (cls, key), (qset, qname) in sorted(q["qset_key_parts"].items()):
        n = q["carriers"].get((cls, key))
        if n:
            qsets_by_class.setdefault(cls, {}).setdefault(qset, []).append(
                f"{qname} [{q['quantity_units'].get((cls, key), '')}] x{n}")
    for ci in q.get("conflicted_quantity_inventory") or []:
        qset, _, qname = ci["quantity"].partition(".")
        if ci["kind"] == "TYPE_VS_OCCURRENCE":
            r = {x["value"]: x["total"] for x in ci["readings"]}
            label = (f"{qname} [{ci.get('unit') or ''}] x{ci['elements_carrying']} CONFLICT on {ci['elements_in_conflict']} "
                     f"elements: OCCURRENCE total {r['OCCURRENCE']} / TYPE total {r['TYPE']}")
        else:
            label = f"{qname} STATED TWICE in one set: values {', '.join(ci['values_stated'])}"
        qsets_by_class.setdefault(ci["ifc_class"], {}).setdefault(qset, []).append(label)
    geometry_only = sorted(c for c, n in q["element_counts"].items() if n and not q["elements_with_quantities"].get(c))
    return {
        "ifc_file": q["ifc_file"],
        "schema": q["schema"],
        "project_units": q["units"],
        "unit_notes": q["unit_notes"],
        "missing_unit_types": q["missing_unit_types"],
        "length_quantity_count": q["length_quantity_count"],
        "length_quantity_median_m": q["length_quantity_median_m"],
        "element_counts": dict(sorted(q["element_counts"].items(), key=lambda kv: -kv[1])),
        "elements_with_quantities": q["elements_with_quantities"],
        "classes_without_any_quantity_set": geometry_only,
        "quantity_sets_by_class": qsets_by_class,
        "mapping_hint": "IFC_QUANTITY mappings accept quantity_name 'Name' (only if unambiguous) or 'QuantitySet.Name', "
                        "and ifc_class as one class or a list (e.g. IfcWall + IfcWallStandardCase).",
        "ambiguous_quantity_names": [f"{c}.{n}: {', '.join(s)}" for (c, n), s in q["ambiguous"].items()],
        "type_level_quantity_links": q["type_level_links"],
        "type_occurrence_conflicts": q["type_occurrence_conflicts"],
        "conflicted_quantities": q.get("conflicted_quantity_inventory") or [],
        "length_units_defined_in_file": q.get("length_units_defined_in_file") or [],
        # evidence for the agent to judge (no built-in bound); unit_check is raised only on request / cited envelope
        "unit_evidence": ifc_unit_evidence(q),
        "quantities_reported_in": "SI (m, m2, m3, kg) after applying the file's IfcUnitAssignment",
    }


# --------------------------------------------------------------------------------------------------------
# DXF
# --------------------------------------------------------------------------------------------------------
_LAYER_KEYS = ("open_linear_length", "closed_area", "closed_perimeter", "hatch_area")


def _read_dxf(dxf_path: Path) -> tuple[Any, bool, list[str]]:
    """Read a DXF strictly; fall back to ezdxf's recover mode for structurally damaged files."""
    import ezdxf
    from ezdxf import recover

    try:
        return ezdxf.readfile(str(dxf_path)), False, []
    except Exception as strict_err:  # DXFStructureError, OSError on non-DXF bytes, encoding errors, ...
        try:
            doc, auditor = recover.readfile(str(dxf_path))
        except Exception as rec_err:
            raise ValueError(
                f"DXF '{dxf_path.name}' is structurally damaged and unreadable even in recover mode "
                f"({strict_err}; {rec_err}). Ask the Engineer for a clean DXF re-export."
            ) from rec_err
        return doc, True, [str(e.message) for e in auditor.errors]  # every audit error, untruncated


def _shoelace(pts: list[tuple[float, float]]) -> float:
    n = len(pts)
    return abs(sum(pts[i][0] * pts[(i + 1) % n][1] - pts[(i + 1) % n][0] * pts[i][1] for i in range(n))) / 2.0


def _newell_area(pts: list[tuple[float, float, float]]) -> float:
    nx = ny = nz = 0.0
    n = len(pts)
    for i in range(n):
        x1, y1, z1 = pts[i]
        x2, y2, z2 = pts[(i + 1) % n]
        nx += (y1 - y2) * (z1 + z2)
        ny += (z1 - z2) * (x1 + x2)
        nz += (x1 - x2) * (y1 + y2)
    return math.sqrt(nx * nx + ny * ny + nz * nz) / 2.0


def _ellipse_arc_length(a: float, b: float, t0: float, t1: float, steps: int = 4096) -> float:
    """Composite Simpson integration of the ellipse speed sqrt(a^2 sin^2 t + b^2 cos^2 t)."""
    if t1 <= t0:
        t1 += 2.0 * math.pi
    h = (t1 - t0) / steps
    f = lambda t: math.sqrt((a * math.sin(t)) ** 2 + (b * math.cos(t)) ** 2)  # noqa: E731
    s = f(t0) + f(t1)
    for i in range(1, steps):
        s += (4 if i % 2 else 2) * f(t0 + i * h)
    return s * h / 3.0


def _edge_ends(ed: Any) -> tuple[tuple[float, float], tuple[float, float]] | None:
    t = getattr(ed, "type", None)
    name = getattr(t, "name", str(t))
    try:
        if name == "LINE":
            return (ed.start[0], ed.start[1]), (ed.end[0], ed.end[1])
        if name == "SPLINE":
            cps = list(ed.control_points or ed.fit_points or [])
            return ((cps[0][0], cps[0][1]), (cps[-1][0], cps[-1][1])) if len(cps) >= 2 else None
        return (ed.start_point[0], ed.start_point[1]), (ed.end_point[0], ed.end_point[1])
    except Exception:
        return None


def _edge_chains(bp: Any) -> list[list[int]] | None:
    """Indices of the edges of an edge boundary path grouped into chains: an edge whose start meets the previous
    edge's end continues the chain, any other edge starts a new one. None when an edge's ends are not exposed."""
    chains: list[list[int]] = []
    prev_end = None
    for k, ed in enumerate(bp.edges):
        ends = _edge_ends(ed)
        if ends is None:
            return None
        if chains and prev_end is not None and math.dist(prev_end, ends[0]) <= _DXF_TOL:
            chains[-1].append(k)
        else:
            chains.append([k])
        prev_end = ends[1]
    return chains


_HATCH_STYLE_DEPTH = {0: None, 1: 1, 2: 0}  # DXF hatch style: 0 normal (odd parity), 1 outer, 2 ignore islands


def _hatch_loops(h: Any) -> list[dict[str, Any]]:
    """Every boundary loop of a HATCH, measured on its own. A boundary path whose stored edges form several closed
    chains is split into one loop per chain (never flattened into one ring that jumps between them)."""
    from ezdxf import path as zpath
    from ezdxf.entities.boundary_paths import EdgePath

    ocs, elevation = h.ocs(), h.dxf.elevation.z
    loops: list[dict[str, Any]] = []
    for bi, bp in enumerate(h.paths):
        flags = int(getattr(bp, "path_type_flags", 0) or 0)
        parts = [bp]
        chains = _edge_chains(bp) if hasattr(bp, "edges") else None
        if chains and len(chains) > 1:  # one stored boundary path holding several loops: one path per loop
            parts = []
            for ch in chains:
                ep = EdgePath()
                ep.edges = [bp.edges[k] for k in ch]
                parts.append(ep)
        subs = []
        for part in parts:
            pth = zpath.from_hatch_boundary_path(part, ocs, elevation=elevation)
            subs += list(pth.sub_paths()) if pth.has_sub_paths else [pth]
        for si, sp in enumerate(subs):
            pts = [(v.x, v.y) for v in sp.flattening(_path_tol(sp))]
            if len(pts) > 1 and math.dist(pts[0], pts[-1]) <= _DXF_TOL:
                pts = pts[:-1]
            if len(pts) < 3:
                continue
            loops.append({"boundary_path": bi + 1, "sub_loop": si + 1, "flags": flags,
                          "external": bool(flags & 1), "outermost": bool(flags & 16), "textbox": bool(flags & 8),
                          "pts": pts, "area": _shoelace(pts)})
    return loops


def _hatch_area_by_style(h: Any, loops: list[dict[str, Any]]) -> dict[str, Any]:
    """Net hatch area as the file defines it: the hatch style says which nested loops are holes (normal: odd
    parity; outer: only the first level of islands is cut out; ignore: islands are not holes). Loops that cross each
    other (neither inside the other, not disjoint) have no single reading: both readings are returned."""
    from shapely.geometry import Polygon
    from shapely.validation import make_valid

    style = int(h.dxf.get("hatch_style", 0) or 0)
    geoms = []
    for lp in loops:
        g = Polygon(lp["pts"])
        if not g.is_valid:
            g = make_valid(g)
        geoms.append(g)
    n = len(loops)
    depth = [0] * n
    crossing: list[tuple[int, int]] = []
    for i in range(n):
        for j in range(n):
            if i == j or geoms[i].is_empty or geoms[j].is_empty:
                continue
            if geoms[j].area > geoms[i].area and geoms[j].buffer(_DXF_TOL).contains(geoms[i]):
                depth[i] += 1
            elif i < j and geoms[i].intersects(geoms[j]) and geoms[i].intersection(geoms[j]).area > _DXF_TOL \
                    and not geoms[i].buffer(_DXF_TOL).contains(geoms[j]) and not geoms[j].buffer(_DXF_TOL).contains(geoms[i]):
                crossing.append((i, j))
    max_depth = _HATCH_STYLE_DEPTH.get(style)
    kept = [lp["pts"] for k, lp in enumerate(loops) if max_depth is None or depth[k] <= max_depth]
    area = _even_odd_area(kept)
    for k, lp in enumerate(loops):
        lp["nesting_depth"] = depth[k]
        lp["role"] = ("ignored (hatch style)" if max_depth is not None and depth[k] > max_depth
                      else ("hole" if depth[k] % 2 else "filled"))
    out: dict[str, Any] = {"hatch_style": style, "area": area, "crossing_loops": [[a + 1, b + 1] for a, b in crossing]}
    if crossing:
        from shapely.ops import unary_union

        out["area_if_loops_united"] = float(unary_union([g for g in geoms if not g.is_empty]).area)
        out["area_if_loops_added"] = float(sum(lp["area"] for lp in loops))
    return out


def _even_odd_area(loops: list[list[tuple[float, float]]]) -> float:
    """Net area of hatch boundary loops under the even-odd fill rule (islands inside holes count again)."""
    from shapely.geometry import Polygon
    from shapely.validation import make_valid

    geoms = []
    for pts in loops:
        if len(pts) < 3:
            continue
        g = Polygon(pts)
        if not g.is_valid:
            g = make_valid(g)
        if not g.is_empty and g.area > 0:
            geoms.append(g)
    while len(geoms) > 1:  # balanced pairwise XOR keeps large hatches fast
        nxt = [geoms[i].symmetric_difference(geoms[i + 1]) for i in range(0, len(geoms) - 1, 2)]
        if len(geoms) % 2:
            nxt.append(geoms[-1])
        geoms = nxt
    return float(geoms[0].area) if geoms else 0.0


def measure_dxf_layers(dxf_path: Path) -> dict[str, Any]:
    """Measure every modelspace entity per layer, in drawing units and in metres (via $INSUNITS).

    The result keeps the ``parse_dxf_drawing`` metadata shape (``layer_qto_summary``, ``block_counts``,
    ``insunits_*``) and adds ``hatch_area`` per layer, POLYLINE / ELLIPSE / SPLINE / HATCH support, MINSERT
    arrays, ``extents``, ``unmeasured_entities``, ``unexploded_inserts``, ``invalid_closed_shapes`` and
    ``blocks_defined_not_inserted`` so nothing is silently dropped.
    """
    doc, recovered, audit_errors = _read_dxf(dxf_path)
    raw_code = doc.header.get("$INSUNITS", 0)
    try:
        ins_code = int(raw_code)
    except (TypeError, ValueError):
        ins_code = 0
    unit_scale: Decimal | None
    if ins_code not in _DXF_INSUNITS_MAP:  # unknown code: never pretend it is metres
        ins_name, unit_scale, ins_code = f"Unknown ({ins_code})", None, 0
    else:
        ins_name, unit_scale = _DXF_INSUNITS_MAP[ins_code]
    if ins_code == 0:
        unit_scale = None  # unitless: metric values exist only after the Engineer confirms the unit
    measurement = doc.header.get("$MEASUREMENT", None)

    layer_q: dict[str, dict[str, Any]] = {}
    block_counts: Counter[str] = Counter()
    unmeasured: Counter[str] = Counter()
    unexploded: Counter[str] = Counter()
    invalid_closed: Counter[str] = Counter()
    excluded: Counter[str] = Counter()
    bbox = [math.inf, math.inf, -math.inf, -math.inf]
    # drawing-integrity evidence (flags only; quantities are never changed by these)
    closed_keys: dict[tuple[Any, ...], list[dict[str, Any]]] = {}
    open_polys: list[dict[str, Any]] = []
    hatch_open: list[dict[str, Any]] = []
    hatch_multi: list[dict[str, Any]] = []
    insert_layers: dict[str, Counter[str]] = {}

    def _grow(pts: Iterable[tuple[float, ...]]) -> None:
        for p in pts:
            if p[0] < bbox[0]:
                bbox[0] = p[0]
            if p[1] < bbox[1]:
                bbox[1] = p[1]
            if p[0] > bbox[2]:
                bbox[2] = p[0]
            if p[1] > bbox[3]:
                bbox[3] = p[1]

    def _L(lyr: str) -> dict[str, Any]:
        if lyr not in layer_q:
            layer_q[lyr] = {"entity_count": 0, "block_count": 0, "hatch_count": 0,
                            **{k: 0.0 for k in _LAYER_KEYS}}
        return layer_q[lyr]

    def _closed(lq: dict[str, Any], area: float, perim: float) -> None:
        lq["closed_area"] += area
        lq["closed_perimeter"] += perim

    def _visit(e: Any, parent_layer: str = "", stack: frozenset[str] = frozenset(), depth: int = 0) -> None:
        raw_lyr = (e.dxf.get("layer", "0") if hasattr(e.dxf, "get") else getattr(e.dxf, "layer", "0")) or "0"
        lyr = parent_layer if (raw_lyr == "0" and parent_layer) else raw_lyr
        lq = _L(lyr)
        lq["entity_count"] += 1
        t = e.dxftype()
        try:
            if t == "INSERT":
                name = e.dxf.name
                inserts = list(e.multi_insert()) if getattr(e, "mcount", 1) > 1 else [e]
                block_counts[name] += len(inserts)
                insert_layers.setdefault(name, Counter())[lyr] += len(inserts)
                lq["block_count"] += len(inserts)
                if name in stack or depth >= 16:
                    return
                for ins in inserts:
                    try:
                        children = list(ins.virtual_entities())
                    except Exception:  # non-uniform scaling of unsupported content, broken block, ...
                        unexploded[name] += 1
                        continue
                    for ve in children:
                        _visit(ve, lyr, stack | {name}, depth + 1)
            elif t == "LINE":
                s, f = e.dxf.start, e.dxf.end
                lq["open_linear_length"] += math.dist((s.x, s.y, s.z), (f.x, f.y, f.z))
                _grow([(s.x, s.y), (f.x, f.y)])
            elif t == "ARC":
                r = float(e.dxf.radius)
                ang = (float(e.dxf.end_angle) - float(e.dxf.start_angle)) % 360.0 or 360.0
                lq["open_linear_length"] += r * math.radians(ang)
                c = e.dxf.center
                _grow([(c.x - r, c.y - r), (c.x + r, c.y + r)])
            elif t == "CIRCLE":
                r = float(e.dxf.radius)
                _closed(lq, math.pi * r * r, 2.0 * math.pi * r)
                c = e.dxf.center
                _note_closed(("CIRCLE", _rk(c.x), _rk(c.y), _rk(r)), lyr, e, stack, math.pi * r * r, 2.0 * math.pi * r)
                _grow([(c.x - r, c.y - r), (c.x + r, c.y + r)])
            elif t == "ELLIPSE":
                a = float(e.dxf.major_axis.magnitude)
                b = a * float(e.dxf.ratio)
                t0, t1 = float(e.dxf.start_param), float(e.dxf.end_param)
                span = (t1 - t0) % (2.0 * math.pi)
                full = span < 1e-9 or abs(span - 2.0 * math.pi) < 1e-9
                if full:
                    _closed(lq, math.pi * a * b, _ellipse_arc_length(a, b, 0.0, 2.0 * math.pi))
                else:
                    lq["open_linear_length"] += _ellipse_arc_length(a, b, t0, t0 + span)
                _grow([(v.x, v.y) for v in e.vertices([t0, t0 + span / 2, t0 + span])])
            elif t == "LWPOLYLINE":
                pts = [(float(p[0]), float(p[1]), float(p[2])) for p in e.get_points("xyb")]
                _grow(pts)
                _measure_poly(lq, lyr, pts, bool(e.closed))
                _note_poly(pts, bool(e.closed), lyr, e, stack)
            elif t == "POLYLINE":
                if e.is_poly_face_mesh or e.is_polygon_mesh:
                    unmeasured["POLYLINE_MESH"] += 1
                    return
                verts = [v for v in e.vertices if not (v.dxf.flags & 16)]  # skip spline frame control points
                if e.is_3d_polyline:
                    p3 = [(float(v.dxf.location.x), float(v.dxf.location.y), float(v.dxf.location.z)) for v in verts]
                    _grow(p3)
                    seg = len(p3) if e.is_closed else len(p3) - 1
                    length = sum(math.dist(p3[i], p3[(i + 1) % len(p3)]) for i in range(max(seg, 0)))
                    if e.is_closed and len(p3) >= 3:
                        _closed(lq, _newell_area(p3), length)
                    else:
                        lq["open_linear_length"] += length
                else:
                    pts = [(float(v.dxf.location.x), float(v.dxf.location.y), float(v.dxf.get("bulge", 0.0))) for v in verts]
                    _grow(pts)
                    _measure_poly(lq, lyr, pts, bool(e.is_closed))
                    _note_poly(pts, bool(e.is_closed), lyr, e, stack)
            elif t == "SPLINE":
                pts3 = [tuple(v) for v in e.flattening(_spline_tol(e))]
                _grow(pts3)
                length = sum(math.dist(pts3[i], pts3[i + 1]) for i in range(len(pts3) - 1))
                if e.closed and len(pts3) >= 3:
                    _closed(lq, _shoelace([(p[0], p[1]) for p in pts3]), length)
                else:
                    lq["open_linear_length"] += length
            elif t == "HATCH":
                loops = _hatch_loops(e)
                for lp in loops:
                    _grow(lp["pts"])
                res = _hatch_area_by_style(e, loops)
                lq["hatch_area"] += res["area"]
                lq["hatch_count"] += 1
                if len(loops) > 1:
                    hatch_multi.append({"layer": lyr, "handle": _handle(e, stack), "hatch_style": res["hatch_style"],
                                        "raw_area_as_measured": res["area"],
                                        "loops": [{k: (round(v, 9) if isinstance(v, float) else v) for k, v in lp.items()
                                                   if k != "pts"} for lp in loops],
                                        **{k: v for k, v in res.items() if k.startswith("area_if") or k == "crossing_loops"}})
                gap = _hatch_boundary_gap(e)
                if gap is not None:
                    hatch_open.append({"layer": lyr, "handle": _handle(e, stack), "gap": gap,
                                       "raw_area_as_measured": res["area"],
                                       "note": "the area is computed on the implicitly closed boundary"})
            elif t in ("DIMENSION", "LEADER", "MULTILEADER", "TEXT", "MTEXT", "ATTRIB", "ATTDEF", "POINT",
                       "VIEWPORT", "IMAGE", "WIPEOUT", "SOLID", "TRACE", "3DFACE", "XLINE", "RAY"):
                excluded[t] += 1  # annotation / reference geometry: deliberately not a measured quantity
            else:
                unmeasured[t] += 1
        except Exception:
            unmeasured[f"{t}_ERROR"] += 1

    def _note_closed(key: tuple[Any, ...], lyr: str, e: Any, stack: frozenset[str], area: float, perim: float) -> None:
        closed_keys.setdefault(key, []).append({"layer": lyr, "handle": _handle(e, stack), "raw_area": area,
                                                "raw_perimeter": perim})

    def _note_poly(pts: list[tuple[float, float, float]], closed: bool, lyr: str, e: Any, stack: frozenset[str]) -> None:
        if len(pts) < 2:
            return
        if closed and len(pts) >= 3:
            perim, area = _lwpolyline_exact_metrics(pts, closed=True)
            _note_closed(_outline_key(pts), lyr, e, stack, area, perim)
            return
        length, _ = _lwpolyline_exact_metrics(pts, closed=False)
        gap = math.dist(pts[0][:2], pts[-1][:2])
        ring = pts[:-1] if gap <= _DXF_TOL and len(pts) > 3 else pts
        cperim, carea = _lwpolyline_exact_metrics(ring, closed=True) if len(ring) >= 3 else (0.0, 0.0)
        open_polys.append({"layer": lyr, "handle": _handle(e, stack), "vertices": len(pts), "length": length,
                           "end_gap": gap, "raw_area_if_closed": carea, "raw_perimeter_if_closed": cperim})

    def _measure_poly(lq: dict[str, Any], lyr: str, pts: list[tuple[float, float, float]], closed: bool) -> None:
        if len(pts) < 2:
            return
        has_bulge = any(abs(p[2]) >= 1e-12 for p in pts)
        if closed and (len(pts) >= 3 or has_bulge):
            if not has_bulge:
                from shapely.geometry import Polygon

                poly = Polygon([(p[0], p[1]) for p in pts])
                if not poly.is_valid or poly.area <= 0:
                    invalid_closed[lyr] += 1  # self-intersecting / degenerate: reported, never guessed
                    return
            perim, area = _lwpolyline_exact_metrics(pts, closed=True)
            if area > 0.0:
                _closed(lq, area, perim)
            else:
                invalid_closed[lyr] += 1
        else:
            length, _ = _lwpolyline_exact_metrics(pts, closed=False)
            lq["open_linear_length"] += length

    for ent in doc.modelspace():
        _visit(ent)
    checks = _dxf_integrity(doc, layer_q, closed_keys, open_polys, hatch_open, insert_layers, block_counts, hatch_multi)

    used = set(block_counts)
    defined_unused = sorted(
        b.name for b in doc.blocks
        if not b.name.startswith("*") and b.name not in used and len(b) > 0
    )

    area_scale = unit_scale * unit_scale if unit_scale is not None else None
    summary: dict[str, dict[str, Any]] = {}
    for lyr, v in sorted(layer_q.items()):
        row: dict[str, Any] = {"entity_count": v["entity_count"], "block_count": v["block_count"],
                               "hatch_count": v["hatch_count"]}
        for k in _LAYER_KEYS:
            raw = Decimal(repr(v[k]))
            sc = area_scale if k in ("closed_area", "hatch_area") else unit_scale
            row[k] = str(raw * sc) if sc is not None else None  # exact; no rounding
            row[f"raw_{k}"] = str(raw)
        summary[lyr] = row

    extents = None
    if bbox[0] != math.inf:
        w, h = bbox[2] - bbox[0], bbox[3] - bbox[1]
        extents = {
            "min_xy": [bbox[0], bbox[1]], "max_xy": [bbox[2], bbox[3]],
            "width_drawing_units": w, "height_drawing_units": h,
            "width_m": str(Decimal(repr(w)) * unit_scale) if unit_scale is not None else None,
            "height_m": str(Decimal(repr(h)) * unit_scale) if unit_scale is not None else None,
        }
    return {
        "dxf_file": dxf_path.name,
        "recovered_from_structure_errors": recovered,
        "audit_errors": audit_errors,
        "insunits_code": ins_code,
        "insunits_name": ins_name,
        "measurement_system": {0: "imperial", 1: "metric"}.get(measurement, None) if measurement is not None else None,
        "unit_scale_to_meters": str(unit_scale) if unit_scale is not None else None,
        "normalized_unit_linear": "m" if ins_code else "drawing_units",
        "normalized_unit_area": "m2" if ins_code else "drawing_units2",
        "layers": sorted(layer_q),
        "block_counts": dict(block_counts),
        "layer_qto_summary": summary,
        "extents": extents,
        "unmeasured_entities": dict(unmeasured),
        "excluded_annotation_entities": dict(excluded),
        "unexploded_inserts": dict(unexploded),
        "invalid_closed_shapes_by_layer": dict(invalid_closed),
        "blocks_defined_not_inserted": defined_unused,
        "drawing_checks": checks,
    }


_DXF_TOL = 1e-6  # coordinate equality in drawing units for the integrity flags below (flags only, never a quantity)


def _hatch_boundary_gap(h: Any) -> float | None:
    """Largest gap in a hatch's own boundary definition (edge paths whose edges do not join, or a polyline path not
    flagged closed whose ends differ); None when every boundary is closed. ezdxf's path conversion closes boundaries
    silently, so this reads the stored edges."""
    worst = None
    for bp in h.paths:
        if hasattr(bp, "edges"):
            ends = []
            for ed in bp.edges:
                t = getattr(ed, "type", None)
                name = getattr(t, "name", str(t))
                if name == "LINE":
                    ends.append(((ed.start[0], ed.start[1]), (ed.end[0], ed.end[1])))
                elif name in ("ARC", "ELLIPSE") or hasattr(ed, "start_point"):
                    try:
                        ends.append(((ed.start_point[0], ed.start_point[1]), (ed.end_point[0], ed.end_point[1])))
                    except Exception:
                        return None  # an edge whose end points are not exposed: no claim is made
                elif name == "SPLINE":
                    cps = list(ed.control_points or ed.fit_points or [])
                    if len(cps) < 2:
                        return None
                    ends.append(((cps[0][0], cps[0][1]), (cps[-1][0], cps[-1][1])))
                else:
                    return None
            if not ends:
                continue
            # Edges that join end-to-start form a chain; a jump to an edge that does not join starts a new chain (a
            # second loop of the same boundary path). Only a chain whose own ends do not meet is open.
            chains: list[list[tuple[tuple[float, float], tuple[float, float]]]] = [[ends[0]]]
            for ed in ends[1:]:
                if math.dist(chains[-1][-1][1], ed[0]) <= _DXF_TOL:
                    chains[-1].append(ed)
                else:
                    chains.append([ed])
            g = max(math.dist(ch[-1][1], ch[0][0]) for ch in chains)
        else:
            vs = list(getattr(bp, "vertices", []))
            if len(vs) < 2 or getattr(bp, "is_closed", True):
                continue
            g = math.dist((vs[0][0], vs[0][1]), (vs[-1][0], vs[-1][1]))
        if g > _DXF_TOL and (worst is None or g > worst):
            worst = g
    return worst


def _rk(v: float) -> float:
    return round(float(v), 6)


def _handle(e: Any, stack: frozenset[str]) -> str:
    h = e.dxf.get("handle", None) if hasattr(e.dxf, "get") else None
    return f"{h or '(in block)'}" + (f" via block {'/'.join(sorted(stack))}" if stack else "")


def _outline_key(pts: list[tuple[float, float, float]]) -> tuple[Any, ...]:
    """Same closed outline whatever its start vertex or direction (bulges reversed with the direction)."""
    v = [(_rk(p[0]), _rk(p[1]), _rk(p[2])) for p in pts]
    if len(v) > 1 and v[0][:2] == v[-1][:2]:
        v = v[:-1]
    n = len(v)
    fwd = [v[(i) % n] for i in range(n)]
    rev = [(v[(-i) % n][0], v[(-i) % n][1], -v[(-i - 1) % n][2]) for i in range(n)]
    best = None
    for seq in (fwd, rev):
        for k in range(n):
            cand = tuple(seq[k:] + seq[:k])
            if best is None or cand < best:
                best = cand
    return ("POLY", best)


def _wcs_xy(e: Any, pts: list[tuple[float, float]]) -> list[tuple[float, float]]:
    """CIRCLE / ARC centres and LWPOLYLINE vertices are stored in the entity's OCS; a mirrored entity has extrusion
    (0, 0, -1), so its stored x is the negative of its real position. Convert to WCS (exact for a flipped z axis)."""
    try:
        ocs = e.ocs()
        if not ocs.transform:
            return pts
        z = float(e.dxf.get("elevation", 0.0) or 0.0) if e.dxftype() == "LWPOLYLINE" else 0.0
        return [(w.x, w.y) for w in (ocs.to_wcs((x, y, z)) for x, y in pts)]
    except Exception:
        return pts


def _block_shapes(doc: Any, name: str) -> list[tuple[str, list[tuple[float, float]], float]] | None:
    """Block-local shapes used to recognise an exploded copy: (type, points, size)."""
    out = []
    try:
        blk = doc.blocks.get(name)
    except Exception:
        return None
    if blk is None:
        return None
    for be in blk:
        t = be.dxftype()
        if t == "LINE":
            out.append(("LINE", [(be.dxf.start.x, be.dxf.start.y), (be.dxf.end.x, be.dxf.end.y)],
                        math.dist((be.dxf.start.x, be.dxf.start.y), (be.dxf.end.x, be.dxf.end.y))))
        elif t in ("ARC", "CIRCLE"):
            out.append((t, _wcs_xy(be, [(be.dxf.center.x, be.dxf.center.y)]), float(be.dxf.radius)))
        elif t == "LWPOLYLINE":
            pts = _wcs_xy(be, [(float(p[0]), float(p[1])) for p in be.get_points("xy")])
            out.append(("LWPOLYLINE", pts, float(len(pts))))
        elif t in ("TEXT", "MTEXT", "ATTDEF", "ATTRIB", "POINT", "DIMENSION"):
            continue
        else:
            return None  # a shape this matcher does not compare: no exploded-copy claim is made
    return out


def _loose_shapes(doc: Any) -> list[tuple[str, list[tuple[float, float]], float, str, str]]:
    out = []
    for e in doc.modelspace():
        t = e.dxftype()
        h = e.dxf.get("handle", "")
        lyr = e.dxf.get("layer", "0")
        if t == "LINE":
            a, b = (e.dxf.start.x, e.dxf.start.y), (e.dxf.end.x, e.dxf.end.y)
            out.append(("LINE", [a, b], math.dist(a, b), h, lyr))
        elif t in ("ARC", "CIRCLE"):
            out.append((t, _wcs_xy(e, [(e.dxf.center.x, e.dxf.center.y)]), float(e.dxf.radius), h, lyr))
        elif t == "LWPOLYLINE":
            pts = _wcs_xy(e, [(float(p[0]), float(p[1])) for p in e.get_points("xy")])
            out.append(("LWPOLYLINE", pts, float(len(pts)), h, lyr))
    return out


def _exploded_copies(doc: Any, block_counts: Counter[str]) -> dict[str, dict[str, Any]]:
    """Loose modelspace geometry that reproduces a block's own geometry under ANY similarity transform - translation,
    any rotation, uniform scale and mirroring - i.e. an exploded copy of a block inserted at any angle, size or hand.
    Each hypothesis comes from mapping two points of one block shape onto two points of one loose entity of the same
    kind; it is accepted only when EVERY block shape lands exactly (coordinates equal to floating precision) on a loose
    entity of the same kind (radii scaled). Counted per block with the handles and the transform found; nothing is
    added to the insert count (the Engineer decides). Non-uniformly scaled copies (circles become ellipses) and blocks
    without a line or polyline are not claimed."""
    loose = _loose_shapes(doc)
    eps = 1e-5
    grid: dict[tuple[str, int, int], list[int]] = {}
    for i, (t, pts, _size, _, _) in enumerate(loose):
        for p in pts:
            grid.setdefault((t, round(p[0] / eps), round(p[1] / eps)), []).append(i)

    def near(t: str, x: float, y: float, tol: float) -> set[int]:
        out: set[int] = set()
        kx, ky = round(x / eps), round(y / eps)
        r = max(1, int(math.ceil(tol / eps)))
        for dx in range(-r, r + 1):
            for dy in range(-r, r + 1):
                for j in grid.get((t, kx + dx, ky + dy), []):
                    if any(math.dist(q, (x, y)) <= tol for q in loose[j][1]):
                        out.add(j)
        return out

    by_kind: dict[tuple[str, int], list[int]] = {}
    sizes: dict[str, list[float]] = {}
    for i, (t, pts, sz, _, _) in enumerate(loose):
        by_kind.setdefault((t, len(pts)), []).append(i)
        if t in ("LINE", "ARC", "CIRCLE"):
            sizes.setdefault(t, []).append(sz)
    for v in sizes.values():
        v.sort()

    def size_exists(t: str, target: float, tol: float) -> bool:
        v = sizes.get(t, [])
        k = bisect.bisect_left(v, target - tol)
        return k < len(v) and v[k] <= target + tol
    out: dict[str, dict[str, Any]] = {}
    used: set[int] = set()
    for name in sorted({b.name for b in doc.blocks if not b.name.startswith("*")}):
        shapes = _block_shapes(doc, name)
        if not shapes or len(shapes) < 2:
            continue
        anchors = [k for k, (t, pts, _s) in enumerate(shapes) if t in ("LINE", "LWPOLYLINE") and len(pts) >= 2
                   and math.dist(pts[0], pts[1]) > eps]
        if not anchors:
            continue
        a_idx = min(anchors, key=lambda k: len(by_kind.get((shapes[k][0], len(shapes[k][1])), [])))
        at, apts, _as = shapes[a_idx]
        A, B = apts[0], apts[1]
        ab = math.dist(A, B)
        copies = []
        for i in by_kind.get((at, len(apts)), []):
            if i in used:
                continue
            lpts = loose[i][1]
            pairs = [(lpts[k], lpts[(k + 1) % len(lpts)]) for k in range(len(lpts) - (0 if at == "LWPOLYLINE" else 1))]
            pairs += [(q, p) for p, q in pairs]
            found = None
            for P, Q in pairs:
                s = math.dist(P, Q) / ab
                if s <= 0:
                    continue
                # cheap position-free test first: every scaled length / radius of the block must exist in the drawing
                if not all(size_exists(bt, bsize * s, eps * max(1.0, s)) for bt, _bp, bsize in shapes
                           if bt in ("LINE", "ARC", "CIRCLE")):
                    continue
                for mirror in (False, True):
                    ax, ay = A[0], (-A[1] if mirror else A[1])
                    bx, by = B[0], (-B[1] if mirror else B[1])
                    ang = math.atan2(Q[1] - P[1], Q[0] - P[0]) - math.atan2(by - ay, bx - ax)
                    c, sn = math.cos(ang) * s, math.sin(ang) * s

                    def tf(pt: tuple[float, float]) -> tuple[float, float]:
                        x, y = pt[0], (-pt[1] if mirror else pt[1])
                        return (P[0] + c * (x - ax) - sn * (y - ay), P[1] + sn * (x - ax) + c * (y - ay))

                    tol = eps * max(1.0, s)
                    hit: list[int] = []
                    for bt, bpts, bsize in shapes:
                        cands: set[int] | None = None
                        for bp in bpts:
                            x, y = tf(bp)
                            ids = near(bt, x, y, tol)
                            cands = ids if cands is None else cands & ids
                            if not cands:
                                break
                        if bt in ("ARC", "CIRCLE"):
                            cands = {j for j in (cands or set()) if abs(loose[j][2] - bsize * s) <= tol}
                        elif bt == "LWPOLYLINE":
                            cands = {j for j in (cands or set()) if len(loose[j][1]) == len(bpts)}
                        cands = (cands or set()) - used - set(hit)
                        if not cands:
                            break
                        hit.append(min(cands))
                    if len(hit) == len(shapes):
                        found = (hit, math.degrees(ang) % 360.0, s, mirror)
                        break
                if found:
                    break
            if found:
                hit, deg, s, mirror = found
                used.update(hit)
                copies.append({"handles": [loose[j][3] for j in hit], "layers": sorted({loose[j][4] for j in hit}),
                               "rotation_deg": round(deg, 6), "scale": round(s, 9), "mirrored": mirror})
        if copies:
            out[name] = {"inserted": block_counts.get(name, 0), "exploded_copies": len(copies), "copies": copies}
    return out


def _tokens(s: str) -> set[str]:
    return {t for t in re.split(r"[^0-9A-Za-z\u0600-\u06FF]+", s.upper()) if len(t) >= 3 and not t.isdigit()}


def _dxf_integrity(doc: Any, layer_q: dict[str, Any], closed_keys: dict[tuple[Any, ...], list[dict[str, Any]]],
                   open_polys: list[dict[str, Any]], hatch_open: list[dict[str, Any]],
                   insert_layers: dict[str, Counter[str]], block_counts: Counter[str],
                   hatch_multi: list[dict[str, Any]] | None = None) -> dict[str, Any]:
    """Drawing-integrity flags that change a take-off if ignored. Each lists the evidence (layer, handle); none of
    them changes a measured quantity: the reconciler turns those touching a mapped layer / block into a question."""
    dup_same, dup_cross = [], []
    for key, occ in closed_keys.items():
        if len(occ) < 2:
            continue
        layers = Counter(o["layer"] for o in occ)
        rec = {"outline": key[0], "occurrences": occ}
        (dup_cross if len(layers) > 1 else dup_same).append(rec)
    area_layers = {o["layer"] for occ in closed_keys.values() for o in occ}
    unclosed = []
    for op in open_polys:
        if op["vertices"] < 3 or op["length"] <= 0:
            continue
        if op["end_gap"] <= _DXF_TOL:
            unclosed.append({**op, "ends_meet": True,
                             "reason": "ends meet but the outline is not flagged closed: measured as a length, "
                                       "its area is not counted"})
        elif op["layer"] in area_layers:
            # No gap heuristic: every open outline of 3+ vertices on a layer that holds closed areas is listed with
            # its actual end gap. Whether a gap is small enough to close is a tolerance Fact (cited or Engineer).
            unclosed.append({**op, "ends_meet": False,
                             "reason": f"open outline on a layer that holds closed areas; its ends are {op['end_gap']} "
                                       "drawing units apart"})
    mixed, name_vs_layer = [], []
    layer_tokens = {lyr: _tokens(lyr) for lyr in layer_q}
    for name, lc in sorted(insert_layers.items()):
        if len(lc) > 1:
            main = lc.most_common(1)[0][0]
            mixed.append({"block": name, "layers": dict(lc), "minority_layers": sorted(set(lc) - {main})})
        bt = _tokens(name)
        if not bt:
            continue
        for lyr in lc:
            if bt & layer_tokens.get(lyr, set()):
                continue
            better = sorted(L for L, tk in layer_tokens.items() if L != lyr and bt & tk)
            if better:
                name_vs_layer.append({"block": name, "inserted_on": lyr, "count": lc[lyr],
                                      "layers_matching_block_name": better})
    exploded = _exploded_copies(doc, block_counts)
    hatch_multi = hatch_multi or []
    flags = []
    if dup_same:
        flags.append("DUPLICATE_CLOSED_OUTLINE_SAME_LAYER")
    if dup_cross:
        flags.append("DUPLICATE_CLOSED_OUTLINE_ACROSS_LAYERS")
    if unclosed:
        flags.append("UNCLOSED_OUTLINE")
    if hatch_open:
        flags.append("HATCH_BOUNDARY_NOT_CLOSED")
    if any(hm["crossing_loops"] for hm in hatch_multi):
        flags.append("HATCH_LOOPS_CROSS")
    if exploded:
        flags.append("EXPLODED_BLOCK_COPIES")
    if mixed:
        flags.append("BLOCK_ON_SEVERAL_LAYERS")
    if name_vs_layer:
        flags.append("BLOCK_NAME_MATCHES_ANOTHER_LAYER")
    return {"flags": flags, "duplicate_closed_outlines_same_layer": dup_same,
            "duplicate_closed_outlines_across_layers": dup_cross, "unclosed_outlines": unclosed,
            "hatches_with_open_boundary": hatch_open, "hatches_with_several_loops": hatch_multi,
            "exploded_block_copies": exploded,
            "blocks_on_several_layers": mixed, "block_name_vs_layer": name_vs_layer,
            "tolerance_drawing_units": _DXF_TOL}


def _spline_tol(e: Any) -> float:
    try:
        cps = list(e.control_points) or list(e.fit_points)
        xs = [p[0] for p in cps]
        ys = [p[1] for p in cps]
        diag = math.hypot(max(xs) - min(xs), max(ys) - min(ys))
        return max(diag * 1e-6, 1e-9)
    except Exception:
        return 1e-4


def _path_tol(p: Any) -> float:
    try:
        cps = list(p.control_vertices())
        xs = [v.x for v in cps]
        ys = [v.y for v in cps]
        return max(math.hypot(max(xs) - min(xs), max(ys) - min(ys)) * 1e-6, 1e-9)
    except Exception:
        return 1e-4


def dxf_unit_plausibility(meta: dict[str, Any], envelope_m: tuple[Decimal, Decimal] | None = None) -> list[str]:
    """Engineer-facing questions about the drawing unit. Never rescales and never blocks.

    * A unitless drawing ($INSUNITS 0 / absent / unknown) is always reported: it is a fact stated by the file, and
      metric quantities need the Engineer's unit confirmation.
    * The size check runs only with an ``envelope_m`` (min, max model extent in metres) that is itself a Fact;
      without one, nothing is judged. When the extent lies outside it, the alternative readings are listed.
    """
    ext = meta.get("extents") or {}
    out: list[str] = []
    if not meta.get("insunits_code"):
        out.append("$INSUNITS is 0 (unitless): quantities stay in drawing units until the Engineer confirms the unit.")
        return out
    if envelope_m is None or not ext.get("width_m"):
        return out
    size = max(Decimal(ext["width_m"]), Decimal(ext["height_m"]))
    lo, hi = envelope_m
    if lo <= size <= hi:
        return out
    raw = max(Decimal(repr(ext["width_drawing_units"])), Decimal(repr(ext["height_drawing_units"])))
    alts = ", ".join(f"{raw * sc} m if {nm}" for code, (nm, sc) in _DXF_INSUNITS_MAP.items() if code in (1, 2, 4, 5, 6))
    out.append(
        f"Model extent is {size} m when read as {meta.get('insunits_name')} ($INSUNITS), outside the confirmed envelope "
        f"{lo}..{hi} m. Alternative readings of the {raw}-unit extent: {alts}. Which unit is the drawing in?"
    )
    return out
