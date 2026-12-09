#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "pymupdf>=1.24.0,<2.0.0",
#     "ezdxf>=1.3.0",
#     "shapely>=2.0.0",
# ]
# ///
"""CharterQS v0.0.1 Universal CAD Format Converter (.dwg -> .dxf) & Calibrated Vector PDF QTO Engine.

100% Zero-Hardcode & Dynamic Architecture:
1. Multi-Backend `.dwg` -> `.dxf` Conversion (Auto-Discovery, Zero OS Hardcodes):
   - Tier 1: ODA File Converter (`ODAFileConverter` / `CHARTERQS_ODA_BIN` / `ezdxf.addons.odafc`) — highest fidelity (R12..R2026+),
     with automatic headless Linux `xvfb-run` / `QT_QPA_PLATFORM=offscreen` support.
   - Tier 2: Custom User/Enterprise CLI (`CHARTERQS_DWG_CONVERTER_CMD`, e.g. Rust `acadrust-cli {input} {output}`,
     `dwgdxf`, `accoreconsole.exe`, BricsCAD, DraftSight) — safely tokenized via `shlex.split` (zero `shell=True`).
   - Tier 3: Open-Source Rust / WASM CLI auto-discovered on `PATH` (`acadrust-cli`, `acadrust`, `dwgdxf`).
   - Tier 4: GNU LibreDWG (`dwg2dxf` / `CHARTERQS_DWG2DXF_BIN`) — 100% FOSS GPLv3 CLI.
   - Tier 5: Optional Python `aspose.cad` fallback if installed in the active environment.
   - Pure-Stdlib Binary DWG Header Inspector (`AC1015`..`AC1032`) works even with ZERO converters installed.

2. Calibrated Vector PDF Quantity Take-Off (`probe_vector_pdf_drawings` & `parse_vector_pdf_qto`):
   - Inspects PDF page sizes (`pt` & `mm` -> ISO A0/A1/A2/A3/A4 / ANSI detection), embedded PDF OCG layers (`doc.get_ocgs()`),
     vector drawing primitives (`l`, `re`, `qu`, `c`), stroke/fill hex colors, and advisory title-block scale candidates.
   - Enforces Zero-Assumption Calibration Gate: requires explicit Engineer-confirmed `scale_denominator` (e.g. `100` for `1:100`)
     OR two-point `calibration` (`{"measured_pt": ..., "real_length": ...}`) to neutralize Print-to-Fit scaling distortion.
   - Uses 16-segment de Casteljau subdivision for cubic Bezier curves (`'c'`), `shapely.Polygon` (with exact Shoelace fallback)
     for closed areas, page-frame border exclusion, and exact `Decimal` (`ROUND_HALF_UP`) arithmetic.
"""

from __future__ import annotations

import hashlib
import math
import os
import re
import shlex
import shutil
import subprocess
import sys
import tempfile
from collections import Counter
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from qs_core_math import quantize_dec, to_decimal  # noqa: E402

# ---------------------------------------------------------------------------
# 1. Pure-Stdlib DWG Binary Header Inspector & Dynamic Backend Discovery
# ---------------------------------------------------------------------------

DWG_VERSION_MAP: dict[str, str] = {
    "AC1006": "AutoCAD R10",
    "AC1009": "AutoCAD R11/R12",
    "AC1012": "AutoCAD R13",
    "AC1014": "AutoCAD R14",
    "AC1015": "AutoCAD 2000/2000i/2002",
    "AC1018": "AutoCAD 2004/2005/2006",
    "AC1021": "AutoCAD 2007/2008/2009",
    "AC1024": "AutoCAD 2010/2011/2012",
    "AC1027": "AutoCAD 2013/2014/2015/2016/2017",
    "AC1032": "AutoCAD 2018-2026+",
}

PROPRIETARY_CAD_BIM_NOTES: dict[str, str] = {
    ".dwg": (
        "Proprietary binary AutoCAD DWG. CharterQS auto-converts .dwg -> .dxf when ODA File Converter, "
        "LibreDWG (dwg2dxf), a Rust acadrust/dwgdxf CLI, or CHARTERQS_DWG_CONVERTER_CMD is available; "
        "otherwise export to ASCII DXF (R2010/R2018) from AutoCAD/BricsCAD/ODA File Converter or plot as Vector PDF."
    ),
    ".rvt": (
        "Proprietary Autodesk Revit (.rvt) database cannot be converted offline by open-source Python alone. "
        "Export to IFC 2x3 / IFC4 with 'Export base quantities' enabled inside Revit (or via Autodesk Platform Services APS) "
        "for deterministic CharterQS BIM QTO."
    ),
    ".nwd": (
        "Proprietary Autodesk Navisworks (.nwd) file. Export source BIM models to IFC4 (with BaseQuantities) "
        "or export Navisworks Quantification Workbook (.xlsx) for deterministic CharterQS reconciliation."
    ),
    ".nwc": (
        "Proprietary Autodesk Navisworks Cache (.nwc) file. Export source BIM models to IFC4 (with BaseQuantities) "
        "for deterministic CharterQS BIM QTO."
    ),
}

DWG_INSTALL_NOTES: dict[str, str] = {
    "oda_file_converter": (
        "Recommended (highest accuracy across AutoCAD R12-R2026+): Download free ODA File Converter from "
        "https://www.opendesign.com/guestfiles/oda_file_converter (Windows/macOS/Linux) and ensure `ODAFileConverter` "
        "is on PATH or set env var `CHARTERQS_ODA_BIN=/path/to/ODAFileConverter`."
    ),
    "libredwg": (
        "100% FOSS GNU GPLv3 CLI (`dwg2dxf`): Install LibreDWG (`brew install libredwg` / Linux package / source build) "
        "or set `CHARTERQS_DWG2DXF_BIN=/path/to/dwg2dxf`. Best for R14-R2010 DWGs; complex R2018+ entities may prefer ODA."
    ),
    "rust_or_custom_cli": (
        "Rust / Custom CLI Bridge: Install a Rust `acadrust`-based CLI (`acadrust-cli` / `dwgdxf`) on PATH, or configure "
        "ANY custom converter via `CHARTERQS_DWG_CONVERTER_CMD='my_converter {input} {output}'`."
    ),
    "manual_fallback": (
        "Zero-Install Fallback: Save/Export `.dwg` -> ASCII `.dxf` (R2010/R2018) from AutoCAD / BricsCAD / ODA GUI, "
        "or supply scaled Vector PDF drawings for CharterQS calibrated Vector PDF QTO."
    ),
}


def _file_sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as fh:
        while True:
            chunk = fh.read(65536)
            if not chunk:
                break
            h.update(chunk)
    return h.hexdigest()


def inspect_dwg_header(dwg_path: str | Path) -> dict[str, Any]:
    """Pure-stdlib inspection of the 6-byte AutoCAD DWG version signature (works with zero external converters)."""
    p = Path(dwg_path)
    if not p.is_file():
        return {"file_name": p.name, "exists": False, "valid_dwg_signature": False, "version_code": "", "version_name": "Missing"}
    try:
        raw = p.read_bytes()[:32]
    except OSError as exc:
        return {"file_name": p.name, "exists": True, "valid_dwg_signature": False, "error": str(exc)}
    sig = raw[:6].decode("ascii", errors="ignore")
    v_name = DWG_VERSION_MAP.get(sig, "Unknown/Non-Standard DWG")
    is_valid = sig.startswith("AC10") and len(sig) == 6
    return {
        "file_name": p.name,
        "exists": True,
        "size_bytes": p.stat().st_size,
        "valid_dwg_signature": is_valid,
        "version_code": sig if is_valid else "",
        "version_name": v_name if is_valid else "Unrecognized Header (verify file is not renamed/corrupt)",
        "sha256_prefix": _file_sha256(p)[:16],
    }


def _find_oda_binary() -> str | None:
    env_bin = os.environ.get("CHARTERQS_ODA_BIN", "").strip()
    if env_bin and Path(env_bin).is_file():
        return env_bin
    for cand in ("ODAFileConverter", "ODAFileConverter.exe", "oda-file-converter", "ODAFileConverter.AppImage"):
        hit = shutil.which(cand)
        if hit:
            return hit
    # Probe common OS install directories without hardcoding a single platform
    common_paths: list[Path] = [
        Path("/usr/bin/ODAFileConverter"),
        Path("/usr/local/bin/ODAFileConverter"),
        Path("/opt/ODAFileConverter/ODAFileConverter"),
        Path("/Applications/ODAFileConverter.app/Contents/MacOS/ODAFileConverter"),
    ]
    for prog_dir in (os.environ.get("ProgramFiles"), os.environ.get("ProgramFiles(x86)")):
        if prog_dir:
            oda_root = Path(prog_dir) / "ODA"
            if oda_root.is_dir():
                for exe in sorted(oda_root.glob("ODAFileConverter*/ODAFileConverter.exe"), reverse=True):
                    common_paths.append(exe)
    for cp in common_paths:
        if cp.is_file():
            return str(cp)
    try:
        from ezdxf.addons import odafc  # type: ignore

        if hasattr(odafc, "is_installed") and odafc.is_installed():
            exe_cfg = getattr(odafc, "unix_exec_path", None) or getattr(odafc, "win_exec_path", None)
            if exe_cfg and Path(str(exe_cfg)).is_file():
                return str(exe_cfg)
    except Exception:
        pass
    return None


def _find_libredwg_binary() -> str | None:
    env_bin = os.environ.get("CHARTERQS_DWG2DXF_BIN", "").strip()
    if env_bin and Path(env_bin).is_file():
        return env_bin
    for cand in ("dwg2dxf", "dwg2dxf.exe"):
        hit = shutil.which(cand)
        if hit:
            return hit
    return None


def _find_rust_dwg_cli() -> str | None:
    for cand in ("acadrust-cli", "acadrust", "dwgdxf", "cadcraft-cli"):
        hit = shutil.which(cand)
        if hit:
            return hit
    return None


def _has_aspose_cad() -> bool:
    try:
        import aspose.cad  # type: ignore # noqa: F401

        return True
    except Exception:
        return False


def detect_dwg_backends() -> dict[str, Any]:
    """Dynamically detect all installed DWG -> DXF conversion backends on the current machine."""
    oda_bin = _find_oda_binary()
    custom_cmd = os.environ.get("CHARTERQS_DWG_CONVERTER_CMD", "").strip()
    rust_bin = _find_rust_dwg_cli()
    libredwg_bin = _find_libredwg_binary()
    aspose_ok = _has_aspose_cad()

    backends: list[dict[str, Any]] = []
    if oda_bin:
        backends.append({"name": "oda", "executable": oda_bin, "fidelity": "HIGHEST (R12-R2026+)"})
    if custom_cmd:
        backends.append({"name": "custom", "command_template": custom_cmd, "fidelity": "USER_CONFIGURED"})
    if rust_bin:
        backends.append({"name": "acadrust", "executable": rust_bin, "fidelity": "OPEN_SOURCE_RUST (R12-R2018+)"})
    if libredwg_bin:
        backends.append({"name": "libredwg", "executable": libredwg_bin, "fidelity": "FOSS_GPLV3 (R14-R2010+)"})
    if aspose_ok:
        backends.append({"name": "aspose", "module": "aspose.cad", "fidelity": "COMMERCIAL_PYTHON"})

    return {
        "has_converter": bool(backends),
        "recommended_backend": backends[0]["name"] if backends else None,
        "available_backends": backends,
        "headless_xvfb_available": bool(shutil.which("xvfb-run")),
        "install_notes": DWG_INSTALL_NOTES,
    }


def _validate_dxf_output(dxf_path: Path) -> tuple[bool, str]:
    if not dxf_path.is_file():
        return False, "Converter did not emit an output DXF file."
    size = dxf_path.stat().st_size
    if size < 32:
        return False, f"Converted DXF is empty/too small ({size} bytes)."
    try:
        head = dxf_path.read_bytes()[:4096]
        tail = dxf_path.read_bytes()[-1024:]
    except OSError as exc:
        return False, f"Could not read converted DXF: {exc}"
    if b"AutoCAD Binary DXF" in head:
        return True, "binary_dxf"
    head_txt = head.decode("latin-1", errors="ignore").upper()
    tail_txt = tail.decode("latin-1", errors="ignore").upper()
    if "SECTION" not in head_txt:
        return False, "Converted DXF header is missing 'SECTION' marker."
    if "EOF" not in tail_txt:
        return False, "Converted DXF appears truncated (missing 'EOF')."
    return True, "ascii_dxf"


def _run_oda_convert(oda_bin: str, dwg_path: Path, staged_dxf: Path, target_version: str, timeout_sec: int) -> None:
    with tempfile.TemporaryDirectory() as oda_tmp:
        in_dir = Path(oda_tmp) / "in"
        out_dir = Path(oda_tmp) / "out"
        in_dir.mkdir()
        out_dir.mkdir()
        in_copy = in_dir / dwg_path.name
        shutil.copy2(dwg_path, in_copy)

        cmd = [oda_bin, str(in_dir), str(out_dir), target_version, "DXF", "0", "1", dwg_path.name]
        env = dict(os.environ)
        if sys.platform.startswith("linux") and not env.get("DISPLAY"):
            xvfb = shutil.which("xvfb-run")
            if xvfb:
                cmd = [xvfb, "-a", *cmd]
            else:
                env.setdefault("QT_QPA_PLATFORM", "offscreen")

        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout_sec, env=env)
        produced = out_dir / f"{dwg_path.stem}.dxf"
        if not produced.is_file():
            dxf_cands = list(out_dir.glob("*.dxf")) + list(out_dir.glob("*.DXF"))
            if dxf_cands:
                produced = dxf_cands[0]
        if not produced.is_file():
            raise RuntimeError(
                f"ODAFileConverter failed (rc={proc.returncode}): {(proc.stderr or proc.stdout or '').strip()[:300]}"
            )
        shutil.copy2(produced, staged_dxf)


def _run_custom_cmd_convert(cmd_template: str, dwg_path: Path, staged_dxf: Path, timeout_sec: int) -> None:
    if "{input}" not in cmd_template or "{output}" not in cmd_template:
        raise RuntimeError(
            "CHARTERQS_DWG_CONVERTER_CMD must include both '{input}' and '{output}' placeholders."
        )
    raw_tokens = shlex.split(cmd_template)
    argv = [tok.replace("{input}", str(dwg_path)).replace("{output}", str(staged_dxf)) for tok in raw_tokens]
    proc = subprocess.run(argv, capture_output=True, text=True, timeout=timeout_sec)
    if proc.returncode != 0 or not staged_dxf.is_file():
        raise RuntimeError(
            f"Custom DWG converter exited {proc.returncode}: {(proc.stderr or proc.stdout or '').strip()[:300]}"
        )


def _run_rust_cli_convert(rust_bin: str, dwg_path: Path, staged_dxf: Path, timeout_sec: int) -> None:
    attempts = [
        [rust_bin, "convert", str(dwg_path), str(staged_dxf)],
        [rust_bin, str(dwg_path), "-o", str(staged_dxf)],
        [rust_bin, str(dwg_path), str(staged_dxf)],
    ]
    last_err = ""
    for argv in attempts:
        proc = subprocess.run(argv, capture_output=True, text=True, timeout=timeout_sec)
        if proc.returncode == 0 and staged_dxf.is_file() and staged_dxf.stat().st_size > 32:
            return
        last_err = (proc.stderr or proc.stdout or f"rc={proc.returncode}").strip()[:250]
    raise RuntimeError(f"Rust DWG CLI ({Path(rust_bin).name}) failed: {last_err}")


def _run_libredwg_convert(libredwg_bin: str, dwg_path: Path, staged_dxf: Path, timeout_sec: int) -> None:
    attempts = [
        [libredwg_bin, "--as=r2010", "-o", str(staged_dxf), str(dwg_path)],
        [libredwg_bin, "-o", str(staged_dxf), str(dwg_path)],
    ]
    last_err = ""
    for argv in attempts:
        proc = subprocess.run(argv, capture_output=True, text=True, timeout=timeout_sec)
        if staged_dxf.is_file() and staged_dxf.stat().st_size > 32:
            return
        last_err = (proc.stderr or proc.stdout or f"rc={proc.returncode}").strip()[:250]
    raise RuntimeError(f"LibreDWG dwg2dxf failed: {last_err}")


def _run_aspose_convert(dwg_path: Path, staged_dxf: Path) -> None:
    import aspose.cad as cad  # type: ignore

    with cad.Image.load(str(dwg_path)) as img:
        opts = cad.imageoptions.DxfOptions()
        img.save(str(staged_dxf), opts)


def convert_dwg_to_dxf(
    dwg_path: str | Path,
    out_dir: str | Path | None = None,
    backend: str = "auto",
    target_version: str = "ACAD2018",
    timeout_sec: int = 120,
    cache_by_hash: bool = True,
) -> dict[str, Any]:
    """Convert a `.dwg` file to `.dxf` via cascading multi-backend discovery with atomic commit & hash caching."""
    src = Path(dwg_path).resolve()
    header = inspect_dwg_header(src)
    if not src.is_file():
        return {"status": "error", "error": f"DWG file not found: {src}", "dwg_header": header}

    dest_root = Path(out_dir).resolve() if out_dir else (Path(tempfile.gettempdir()) / "charterqs_converted_dxf")
    dest_root.mkdir(parents=True, exist_ok=True)
    sha12 = header.get("sha256_prefix", "")[:12] or _file_sha256(src)[:12]
    out_name = f"{src.stem}.{sha12}.dxf" if cache_by_hash else f"{src.stem}.dxf"
    final_dxf = dest_root / out_name

    if cache_by_hash and final_dxf.is_file():
        ok_cached, fmt_cached = _validate_dxf_output(final_dxf)
        if ok_cached:
            return {
                "status": "ok",
                "source_dwg": str(src),
                "dxf_path": str(final_dxf),
                "backend_used": "cache",
                "cached": True,
                "dxf_format": fmt_cached,
                "dwg_header": header,
                "warnings": [],
            }

    det = detect_dwg_backends()
    avail_by_name = {b["name"]: b for b in det["available_backends"]}
    req_backend = (backend or "auto").strip().lower()

    if req_backend == "auto":
        order = [b["name"] for b in det["available_backends"]]
    else:
        if req_backend not in avail_by_name:
            return {
                "status": "converter_missing",
                "source_dwg": str(src),
                "dxf_path": None,
                "requested_backend": req_backend,
                "available_backends": det["available_backends"],
                "dwg_header": header,
                "error": f"Requested DWG backend '{req_backend}' is not installed on this machine.",
                "install_notes": DWG_INSTALL_NOTES,
            }
        order = [req_backend]

    if not order:
        return {
            "status": "converter_missing",
            "source_dwg": str(src),
            "dxf_path": None,
            "available_backends": [],
            "dwg_header": header,
            "error": (
                f"No DWG -> DXF converter installed for '{src.name}' ({header.get('version_name', 'DWG')}). "
                "Install ODA File Converter (recommended), LibreDWG (`dwg2dxf`), a Rust `acadrust` CLI, "
                "or set `CHARTERQS_DWG_CONVERTER_CMD`."
            ),
            "install_notes": DWG_INSTALL_NOTES,
        }

    attempt_errors: list[str] = []
    warnings: list[str] = []

    with tempfile.TemporaryDirectory() as stg_dir:
        for bname in order:
            staged_dxf = Path(stg_dir) / f"{src.stem}_{bname}.dxf"
            try:
                if bname == "oda":
                    _run_oda_convert(avail_by_name[bname]["executable"], src, staged_dxf, target_version, timeout_sec)
                elif bname == "custom":
                    _run_custom_cmd_convert(avail_by_name[bname]["command_template"], src, staged_dxf, timeout_sec)
                elif bname == "acadrust":
                    _run_rust_cli_convert(avail_by_name[bname]["executable"], src, staged_dxf, timeout_sec)
                elif bname == "libredwg":
                    if header.get("version_code") in ("AC1027", "AC1032"):
                        warnings.append(
                            f"LibreDWG converted modern {header['version_name']} DWG; verify hatches/blocks "
                            "or install ODA File Converter for maximum R2013-R2026 fidelity."
                        )
                    _run_libredwg_convert(avail_by_name[bname]["executable"], src, staged_dxf, timeout_sec)
                elif bname == "aspose":
                    _run_aspose_convert(src, staged_dxf)

                ok_dxf, dxf_fmt_or_msg = _validate_dxf_output(staged_dxf)
                if not ok_dxf:
                    raise RuntimeError(dxf_fmt_or_msg)

                tmp_commit = dest_root / f".{final_dxf.name}.{os.getpid()}.tmp"
                shutil.copy2(staged_dxf, tmp_commit)
                os.replace(tmp_commit, final_dxf)
                return {
                    "status": "ok",
                    "source_dwg": str(src),
                    "dxf_path": str(final_dxf),
                    "backend_used": bname,
                    "cached": False,
                    "dxf_format": dxf_fmt_or_msg,
                    "dwg_header": header,
                    "warnings": warnings,
                }
            except Exception as exc:
                attempt_errors.append(f"{bname}: {exc}")

    return {
        "status": "conversion_failed",
        "source_dwg": str(src),
        "dxf_path": None,
        "dwg_header": header,
        "errors": attempt_errors,
        "install_notes": DWG_INSTALL_NOTES,
    }


def batch_convert_dwgs(
    input_path: str | Path,
    out_dir: str | Path,
    backend: str = "auto",
    target_version: str = "ACAD2018",
    timeout_sec: int = 120,
    cache_by_hash: bool = False,
) -> dict[str, Any]:
    """Convert a single `.dwg` file or recursively batch-convert all `.dwg` files in a folder."""
    src = Path(input_path)
    if not src.exists():
        return {"status": "error", "error": f"Input path not found: {src}", "results": []}

    base = src if src.is_dir() else src.parent
    dwg_files = (
        [src]
        if src.is_file()
        else sorted(
            p
            for p in src.rglob("*")
            if p.is_file()
            and p.suffix.lower() == ".dwg"
            and not any(part.startswith(("_", ".")) for part in p.relative_to(base).parts)
            and not p.name.startswith("~$")
        )
    )
    if not dwg_files:
        return {"status": "ok", "dwg_files_found": 0, "converted_count": 0, "failed_count": 0, "results": []}

    results: list[dict[str, Any]] = []
    out_root = Path(out_dir)
    for df in dwg_files:
        rel_parent = df.relative_to(base).parent if src.is_dir() else Path(".")
        target_sub = out_root / rel_parent
        res = convert_dwg_to_dxf(
            df,
            out_dir=target_sub,
            backend=backend,
            target_version=target_version,
            timeout_sec=timeout_sec,
            cache_by_hash=cache_by_hash,
        )
        results.append(res)

    ok_cnt = sum(1 for r in results if r.get("status") == "ok")
    fail_cnt = len(results) - ok_cnt
    overall = "ok" if fail_cnt == 0 else ("partial" if ok_cnt > 0 else results[0].get("status", "error"))
    return {
        "status": overall,
        "dwg_files_found": len(dwg_files),
        "converted_count": ok_cnt,
        "failed_count": fail_cnt,
        "backends_detected": detect_dwg_backends(),
        "results": results,
    }


# ---------------------------------------------------------------------------
# 2. Calibrated Vector PDF CAD Drawing QTO Engine (PyMuPDF + OCG Layers)
# ---------------------------------------------------------------------------

_ISO_ANSI_SHEETS_MM: list[tuple[str, float, float]] = [
    ("ISO A0", 1189.0, 841.0),
    ("ISO A1", 841.0, 594.0),
    ("ISO A2", 594.0, 420.0),
    ("ISO A3", 420.0, 297.0),
    ("ISO A4", 297.0, 210.0),
    ("ARCH E1", 1066.8, 762.0),
    ("ARCH D", 914.4, 609.6),
    ("ANSI D", 863.6, 558.8),
    ("ANSI B", 431.8, 279.4),
    ("ANSI Letter", 279.4, 215.9),
]

_SCALE_CANDIDATE_RE = re.compile(
    r"(?:scale|مقياس(?:\s+الرسم)?)\s*[:=\-]?\s*(1\s*[:/]\s*\d{1,5}|N\.?T\.?S\.?|\d+(?:/\d+)?\s*[\"']\s*=\s*\d+'[\-\s]*\d+\"?)"
    r"|\b(1\s*:\s*(?:5|10|20|25|50|75|100|125|150|200|250|300|400|500|750|1000|1250|1500|2000|2500|5000))\b",
    re.IGNORECASE,
)

# Exact conversion factors from PDF points (1 pt = 1/72 inch = 0.0254/72 m) at 1:1 scale
_PT_TO_UNIT_1_1: dict[str, Decimal] = {
    "m": Decimal("0.0254") / Decimal("72"),
    "mm": Decimal("25.4") / Decimal("72"),
    "cm": Decimal("2.54") / Decimal("72"),
    "ft": Decimal("1") / Decimal("864"),
    "in": Decimal("1") / Decimal("72"),
}


def _load_pymupdf() -> Any:
    try:
        import pymupdf  # type: ignore

        return pymupdf
    except ImportError:
        try:
            import fitz  # type: ignore

            return fitz
        except ImportError as exc:
            raise RuntimeError(
                "[DEPENDENCY_MISSING] Vector PDF QTO requires `pymupdf` (`pip install pymupdf`)."
            ) from exc


def _classify_sheet_size(w_mm: float, h_mm: float) -> str:
    long_side, short_side = max(w_mm, h_mm), min(w_mm, h_mm)
    for name, ref_l, ref_s in _ISO_ANSI_SHEETS_MM:
        if abs(long_side - ref_l) <= 12.0 and abs(short_side - ref_s) <= 12.0:
            orient = "Landscape" if w_mm >= h_mm else "Portrait"
            return f"{name} ({orient})"
    return f"Custom ({round(w_mm, 1)}x{round(h_mm, 1)} mm)"


def _rgb_tuple_to_hex(col: Any) -> str:
    if not col:
        return "(NONE)"
    if isinstance(col, (tuple, list)):
        if len(col) == 1:
            g = max(0, min(255, int(round(float(col[0]) * 255))))
            return f"#{g:02X}{g:02X}{g:02X}"
        if len(col) >= 3:
            r = max(0, min(255, int(round(float(col[0]) * 255))))
            g = max(0, min(255, int(round(float(col[1]) * 255))))
            b = max(0, min(255, int(round(float(col[2]) * 255))))
            return f"#{r:02X}{g:02X}{b:02X}"
    return "(NONE)"


def _bezier_subdivide(
    p0: tuple[float, float],
    p1: tuple[float, float],
    p2: tuple[float, float],
    p3: tuple[float, float],
    segments: int = 16,
) -> list[tuple[float, float]]:
    pts: list[tuple[float, float]] = []
    for i in range(segments + 1):
        t = i / segments
        mt = 1.0 - t
        x = (mt**3) * p0[0] + 3 * (mt**2) * t * p1[0] + 3 * mt * (t**2) * p2[0] + (t**3) * p3[0]
        y = (mt**3) * p0[1] + 3 * (mt**2) * t * p1[1] + 3 * mt * (t**2) * p2[1] + (t**3) * p3[1]
        pts.append((x, y))
    return pts


def _shoelace_area(pts: list[tuple[float, float]]) -> float:
    if len(pts) < 3:
        return 0.0
    try:
        from shapely.geometry import Polygon  # type: ignore

        poly = Polygon(pts)
        if not poly.is_valid:
            poly = poly.buffer(0)
        return float(abs(poly.area))
    except Exception:
        area = 0.0
        n = len(pts)
        for i in range(n):
            x1, y1 = pts[i]
            x2, y2 = pts[(i + 1) % n]
            area += x1 * y2 - x2 * y1
        return abs(area) * 0.5


def _measure_drawing_primitive(
    d: dict[str, Any],
    page_area_pt2: float,
    exclude_page_border_pct: float = 92.0,
    curve_segments: int = 16,
) -> dict[str, Any]:
    """Measure one PyMuPDF `page.get_drawings()` dictionary in raw PDF points (`pt` and `pt^2`)."""
    items = d.get("items") or []
    if not items:
        return {"skipped_border": False, "open_len_pt": 0.0, "closed_perim_pt": 0.0, "closed_area_pt2": 0.0, "rect_count": 0, "closed_loops": 0}

    rect = d.get("rect")
    if rect is not None and page_area_pt2 > 0 and exclude_page_border_pct > 0:
        r_area = max(0.0, float(rect.width) * float(rect.height))
        if (r_area / page_area_pt2) * 100.0 >= exclude_page_border_pct:
            return {"skipped_border": True, "open_len_pt": 0.0, "closed_perim_pt": 0.0, "closed_area_pt2": 0.0, "rect_count": 0, "closed_loops": 0}

    open_len = 0.0
    closed_perim = 0.0
    closed_area = 0.0
    rect_cnt = 0
    closed_loops = 0

    subpaths: list[list[tuple[float, float]]] = []
    cur_path: list[tuple[float, float]] = []

    def _push_seg(a: tuple[float, float], b: tuple[float, float]) -> None:
        nonlocal cur_path
        if not cur_path:
            cur_path = [a, b]
        elif math.hypot(cur_path[-1][0] - a[0], cur_path[-1][1] - a[1]) <= 0.75:
            cur_path.append(b)
        else:
            subpaths.append(cur_path)
            cur_path = [a, b]

    for item in items:
        verb = item[0]
        if verb == "l":
            p1, p2 = item[1], item[2]
            _push_seg((float(p1.x), float(p1.y)), (float(p2.x), float(p2.y)))
        elif verb == "c":
            p1, p2, p3, p4 = item[1], item[2], item[3], item[4]
            pts = _bezier_subdivide(
                (float(p1.x), float(p1.y)),
                (float(p2.x), float(p2.y)),
                (float(p3.x), float(p3.y)),
                (float(p4.x), float(p4.y)),
                segments=curve_segments,
            )
            for k in range(len(pts) - 1):
                _push_seg(pts[k], pts[k + 1])
        elif verb == "re":
            r = item[1]
            w, h = abs(float(r.width)), abs(float(r.height))
            rect_cnt += 1
            closed_loops += 1
            closed_perim += 2.0 * (w + h)
            closed_area += w * h
        elif verb == "qu":
            q = item[1]
            qpts = [
                (float(q.ul.x), float(q.ul.y)),
                (float(q.ur.x), float(q.ur.y)),
                (float(q.lr.x), float(q.lr.y)),
                (float(q.ll.x), float(q.ll.y)),
            ]
            closed_loops += 1
            for k in range(4):
                a, b = qpts[k], qpts[(k + 1) % 4]
                closed_perim += math.hypot(b[0] - a[0], b[1] - a[1])
            closed_area += _shoelace_area(qpts)

    if cur_path:
        subpaths.append(cur_path)

    force_close = bool(d.get("closePath")) or (d.get("fill") is not None)
    for sp in subpaths:
        if len(sp) < 2:
            continue
        gap = math.hypot(sp[-1][0] - sp[0][0], sp[-1][1] - sp[0][1])
        # Handle degenerate 2-vertex back-and-forth segment [A, B, A] emitted by PDF `m ... l ... h S` line exporters
        if len(sp) == 3 and gap <= 0.75:
            open_len += math.hypot(sp[1][0] - sp[0][0], sp[1][1] - sp[0][1])
            continue
        seg_len = sum(math.hypot(sp[i + 1][0] - sp[i][0], sp[i + 1][1] - sp[i][1]) for i in range(len(sp) - 1))
        poly_a = _shoelace_area(sp) if len(sp) >= 3 else 0.0
        is_closed = len(sp) >= 3 and (force_close or gap <= 0.75) and poly_a > 1e-4
        if is_closed:
            closed_loops += 1
            closed_perim += seg_len + (gap if gap > 0.75 else 0.0)
            closed_area += poly_a
        else:
            open_len += seg_len

    return {
        "skipped_border": False,
        "open_len_pt": open_len,
        "closed_perim_pt": closed_perim,
        "closed_area_pt2": closed_area,
        "rect_count": rect_cnt,
        "closed_loops": closed_loops,
    }


def probe_vector_pdf_drawings(pdf_path: str | Path, max_pages: int = 50) -> dict[str, Any]:
    """Pass-1 Structural X-Ray for Vector CAD PDF drawings (OCG layers, stroke colors, page sizes & advisory scales)."""
    p = Path(pdf_path)
    if not p.is_file():
        return {"status": "error", "file_name": p.name, "error": f"PDF file not found: {p}"}

    fitz_mod = _load_pymupdf()
    doc = fitz_mod.open(str(p))
    try:
        total_pages = len(doc)
        ocgs_raw = doc.get_ocgs() if hasattr(doc, "get_ocgs") else {}
        ocg_names = sorted({str(v.get("name", "")).strip() for v in ocgs_raw.values() if isinstance(v, dict) and v.get("name")})

        pages_summary: list[dict[str, Any]] = []
        all_layers: Counter[str] = Counter()
        all_colors: Counter[str] = Counter()
        all_scale_candidates: list[str] = []
        vector_pages = 0

        for idx in range(min(total_pages, max_pages)):
            page = doc[idx]
            w_pt, h_pt = float(page.rect.width), float(page.rect.height)
            w_mm, h_mm = w_pt * 25.4 / 72.0, h_pt * 25.4 / 72.0
            drawings = page.get_drawings() or []
            p_layers: Counter[str] = Counter()
            p_colors: Counter[str] = Counter()
            for d in drawings:
                lyr = str(d.get("layer") or "").strip() or "(UNLAYERED)"
                col = _rgb_tuple_to_hex(d.get("color") or d.get("fill"))
                p_layers[lyr] += 1
                p_colors[col] += 1
                all_layers[lyr] += 1
                all_colors[col] += 1

            txt = page.get_text("text") or ""
            scales_found: list[str] = []
            for m in _SCALE_CANDIDATE_RE.finditer(txt):
                cand = (m.group(1) or m.group(2) or "").strip()
                cand_clean = re.sub(r"\s+", "", cand)
                if cand_clean and cand_clean not in scales_found:
                    scales_found.append(cand_clean)
                if cand_clean and cand_clean not in all_scale_candidates:
                    all_scale_candidates.append(cand_clean)

            p_area_pt2 = max(1.0, w_pt * h_pt)
            max_raster_ratio = 0.0
            try:
                for img_inf in page.get_image_info() or []:
                    bb = img_inf.get("bbox")
                    if bb and len(bb) == 4:
                        ia = abs(float(bb[2]) - float(bb[0])) * abs(float(bb[3]) - float(bb[1]))
                        max_raster_ratio = max(max_raster_ratio, ia / p_area_pt2)
            except Exception:
                pass
            has_large_raster = max_raster_ratio >= 0.20
            # A presentation slide with a raster floorplan + callout leader lines (< 60 primitives) is NOT a pure CAD vector plot
            is_vec = (len(drawings) >= 3) and (not has_large_raster or len(drawings) >= 60)
            if is_vec:
                vector_pages += 1

            pages_summary.append(
                {
                    "page": idx + 1,
                    "width_pt": round(w_pt, 2),
                    "height_pt": round(h_pt, 2),
                    "width_mm": round(w_mm, 1),
                    "height_mm": round(h_mm, 1),
                    "sheet_size_guess": _classify_sheet_size(w_mm, h_mm),
                    "vector_primitives_count": len(drawings),
                    "has_large_raster_image": has_large_raster,
                    "vector_qto_eligible": is_vec,
                    "hybrid_raster_drawing_detected": bool(has_large_raster and not is_vec),
                    "layers_top": dict(p_layers.most_common(25)),
                    "colors_top": dict(p_colors.most_common(15)),
                    "detected_scale_candidates": scales_found[:10],
                }
            )

        return {
            "status": "ok",
            "file_name": p.name,
            "total_pages": total_pages,
            "pages_probed": len(pages_summary),
            "vector_qto_eligible_pages": vector_pages,
            "has_embedded_ocg_layers": bool(ocg_names),
            "embedded_ocg_layers": ocg_names,
            "drawing_layers_counts": dict(all_layers.most_common(60)),
            "stroke_fill_colors_counts": dict(all_colors.most_common(30)),
            "detected_scale_candidates_advisory_only": all_scale_candidates[:15],
            "pages": pages_summary,
            "engineering_notes": [
                "Zero-Assumption Calibration Gate: NEVER auto-apply `detected_scale_candidates_advisory_only` without Engineer confirmation.",
                "Fit-to-Page Warning: If a drawing was plotted 'Fit to Page' (e.g. A1 shrunk onto A3), the title-block scale (e.g. 1:100) is distorted; use two-point `calibration: {measured_pt, real_length}` against a known grid dimension for exact takeoff.",
                "Flattened CAD PDFs without OCG layers can still be taken off via `PDF_VECTOR_COLOR` (stroke/fill hex color) or `PDF_VECTOR_LAYER` with `(UNLAYERED)` + `stroke_color`.",
                "Scanned/raster PDF pages (`vector_qto_eligible: false`) cannot be measured via vector geometry; request source `.dxf`/`.dwg` or confirm quantities via Engineer/Vision.",
            ],
        }
    finally:
        doc.close()


def parse_vector_pdf_qto(
    pdf_path: str | Path,
    pages: list[int] | None = None,
    scale_denominator: str | int | float | Decimal | None = None,
    calibration: dict[str, Any] | None = None,
    target_unit: str = "m",
    exclude_page_border_pct: float = 92.0,
    curve_segments: int = 16,
) -> dict[str, Any]:
    """Pass-2 Calibrated Vector PDF Geometry Take-Off using exact `Decimal` scaling."""
    p = Path(pdf_path)
    if not p.is_file():
        raise FileNotFoundError(f"PDF drawing not found: {p}")

    unit_key = (target_unit or "m").strip().lower()
    if unit_key not in _PT_TO_UNIT_1_1:
        raise ValueError(f"Unsupported target_unit {target_unit!r}. Choose from: {sorted(_PT_TO_UNIT_1_1.keys())}")

    # Zero-Assumption Calibration Gate
    units_per_pt: Decimal | None = None
    calibration_mode = ""
    if calibration:
        m_pt = to_decimal(calibration.get("measured_pt"))
        r_len = to_decimal(calibration.get("real_length"))
        if m_pt is None or r_len is None or m_pt <= Decimal("0") or r_len <= Decimal("0"):
            raise ValueError(
                "[INVALID_CALIBRATION] Two-point calibration requires positive 'measured_pt' and 'real_length'."
            )
        units_per_pt = r_len / m_pt
        calibration_mode = f"TWO_POINT_CALIBRATION ({r_len} {unit_key} / {m_pt} pt)"
    elif scale_denominator is not None and str(scale_denominator).strip() != "":
        s_den = to_decimal(scale_denominator)
        if s_den is None or s_den <= Decimal("0"):
            raise ValueError(f"[INVALID_SCALE] scale_denominator must be > 0, got {scale_denominator!r}.")
        units_per_pt = _PT_TO_UNIT_1_1[unit_key] * s_den
        calibration_mode = f"NOMINAL_SCALE (1:{s_den} -> {unit_key})"
    else:
        raise ValueError(
            "[CALIBRATION_REQUIRED] Vector PDF QTO requires explicit Engineer-confirmed `scale_denominator` "
            "(e.g. 100 for 1:100) OR two-point `calibration: {\"measured_pt\": ..., \"real_length\": ...}`."
        )

    area_factor = units_per_pt * units_per_pt
    fitz_mod = _load_pymupdf()
    doc = fitz_mod.open(str(p))

    def _empty_bucket() -> dict[str, float]:
        return {
            "open_len_pt": 0.0,
            "closed_perim_pt": 0.0,
            "closed_area_pt2": 0.0,
            "rect_count": 0.0,
            "closed_loops": 0.0,
            "entity_count": 0.0,
        }

    def _accum(bucket: dict[str, float], m: dict[str, Any]) -> None:
        bucket["open_len_pt"] += m["open_len_pt"]
        bucket["closed_perim_pt"] += m["closed_perim_pt"]
        bucket["closed_area_pt2"] += m["closed_area_pt2"]
        bucket["rect_count"] += m["rect_count"]
        bucket["closed_loops"] += m["closed_loops"]
        bucket["entity_count"] += 1.0

    def _finalize_bucket(b: dict[str, float]) -> dict[str, str]:
        open_u = quantize_dec(Decimal(str(b["open_len_pt"])) * units_per_pt, 4)
        perim_u = quantize_dec(Decimal(str(b["closed_perim_pt"])) * units_per_pt, 4)
        tot_u = quantize_dec(open_u + perim_u, 4)
        area_u = quantize_dec(Decimal(str(b["closed_area_pt2"])) * area_factor, 4)
        return {
            "open_linear_length": str(open_u),
            "closed_perimeter": str(perim_u),
            "total_length": str(tot_u),
            "closed_area": str(area_u),
            "rect_count": str(int(b["rect_count"])),
            "closed_loop_count": str(int(b["closed_loops"])),
            "entity_count": str(int(b["entity_count"])),
        }

    try:
        total_pages = len(doc)
        sel_pages = sorted({int(pg) for pg in pages if 1 <= int(pg) <= total_pages}) if pages else list(range(1, total_pages + 1))
        if not sel_pages:
            raise ValueError(f"Requested pages {pages!r} out of range for PDF '{p.name}' ({total_pages} pages).")

        by_layer_raw: dict[str, dict[str, float]] = {}
        by_color_raw: dict[str, dict[str, float]] = {}
        by_layer_color_raw: dict[str, dict[str, float]] = {}
        per_page_layers: dict[int, dict[str, dict[str, float]]] = {}
        scanned_pages_skipped: list[int] = []
        borders_skipped = 0

        for pno in sel_pages:
            page = doc[pno - 1]
            page_area_pt2 = float(page.rect.width) * float(page.rect.height)
            drawings = page.get_drawings() or []
            if not drawings:
                scanned_pages_skipped.append(pno)
                continue
            p_lyr_map = per_page_layers.setdefault(pno, {})
            for d in drawings:
                m = _measure_drawing_primitive(
                    d,
                    page_area_pt2=page_area_pt2,
                    exclude_page_border_pct=exclude_page_border_pct,
                    curve_segments=curve_segments,
                )
                if m["skipped_border"]:
                    borders_skipped += 1
                    continue
                lyr = str(d.get("layer") or "").strip() or "(UNLAYERED)"
                col = _rgb_tuple_to_hex(d.get("color") or d.get("fill"))
                lc_key = f"{lyr}|{col}"

                _accum(by_layer_raw.setdefault(lyr, _empty_bucket()), m)
                _accum(by_color_raw.setdefault(col, _empty_bucket()), m)
                _accum(by_layer_color_raw.setdefault(lc_key, _empty_bucket()), m)
                _accum(p_lyr_map.setdefault(lyr, _empty_bucket()), m)

        return {
            "status": "ok",
            "file_name": p.name,
            "target_unit": unit_key,
            "area_unit": f"{unit_key}2",
            "calibration_mode": calibration_mode,
            "units_per_pt": str(quantize_dec(units_per_pt, 8)),
            "pages_evaluated": sel_pages,
            "scanned_or_empty_pages": scanned_pages_skipped,
            "page_borders_excluded_count": borders_skipped,
            "by_layer": {k: _finalize_bucket(v) for k, v in sorted(by_layer_raw.items())},
            "by_color": {k: _finalize_bucket(v) for k, v in sorted(by_color_raw.items())},
            "by_layer_color": {k: _finalize_bucket(v) for k, v in sorted(by_layer_color_raw.items())},
            "per_page_by_layer": {
                str(pg): {k: _finalize_bucket(v) for k, v in sorted(lmap.items())}
                for pg, lmap in sorted(per_page_layers.items())
            },
            "engineering_notes": [
                "Verify one known grid/room dimension against measured values when using NOMINAL_SCALE to rule out Fit-to-Page print shrinking.",
                "CAD block/symbol names are not preserved inside standard PDF vector streams; use source `.dxf`/`.dwg` for exact block counts.",
            ],
        }
    finally:
        doc.close()
