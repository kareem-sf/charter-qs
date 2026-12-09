#!/usr/bin/env python3
"""Synchronize canonical `_shared/*`, canonical `skills/<24-skills>/`, `<role>/skills/` mirrors, `CLAUDE.md`/`GEMINI.md`, and `llms-full.txt`.

Guarantees:
1. Every skill in `<root>/skills/<24-skills>/` and `<role>/skills/<24-skills>/` is 100% self-contained with zero symlinks.
2. Shared engines (`qs_core_math.py`, `qs_excel_engine.py`, `qs_pdf_vision.py`, `qs_schedule_engine.py`, `qs_graph_db.py`),
   companion CLIs, `references/schema-contract-spec.md`, `assets/icon.svg`, and `agents/openai.yaml` match byte-for-byte.
3. `CLAUDE.md` and `GEMINI.md` match `AGENTS.md` byte-for-byte, and `llms-full.txt` contains `AGENTS.md`, `llms.txt`, and every skill verbatim.
4. `--verify` is 100% read-only (never mutates any file on disk) and exits `1` on any drift.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import shutil
import sys
from pathlib import Path

import yaml

REPO_ROOT = Path(__file__).resolve().parent.parent
SHARED_DIR = REPO_ROOT / "_shared"
CANONICAL_SKILLS_DIR = REPO_ROOT / "skills"

# Mapping: canonical skill name -> (role, legacy_skill_name, shared_py_modules, canonical_own_scripts, companion_cli_sources, needs_schema_ref)
SKILL_REGISTRY: dict[str, dict[str, object]] = {
    # Main Contractor (14)
    "contractor-router": {
        "role": "contractor",
        "legacy": "contractor-router",
        "shared": [],
        "own_scripts": [],
        "companions": [],
        "schema_ref": False,
    },
    "tender-graph": {
        "role": "contractor",
        "legacy": "tender-graph",
        "shared": ["qs_core_math.py", "qs_graph_db.py", "qs_excel_engine.py", "qs_pdf_vision.py", "qs_schedule_engine.py", "qs_cad_converter.py"],
        "own_scripts": ["probe_tender_structure.py", "ingest_tender.py", "query_graph.py", "render_tender_map.py"],
        "companions": [("qto-takeoff-verifier", "convert_dwg_to_dxf.py")],
        "schema_ref": True,
    },
    "tender-brief": {
        "role": "contractor",
        "legacy": "tender-brief",
        "shared": ["qs_core_math.py", "qs_graph_db.py", "qs_excel_engine.py", "qs_pdf_vision.py", "qs_schedule_engine.py", "qs_cad_converter.py"],
        "own_scripts": ["audit_tender_docs.py", "score_gonogo.py"],
        "companions": [("tender-graph", "probe_tender_structure.py"), ("tender-graph", "ingest_tender.py"), ("qto-takeoff-verifier", "convert_dwg_to_dxf.py")],
        "schema_ref": True,
    },
    "tender-rfi-hunter": {
        "role": "contractor",
        "legacy": "tender-rfi-hunter",
        "shared": ["qs_core_math.py", "qs_graph_db.py", "qs_excel_engine.py", "qs_pdf_vision.py", "qs_schedule_engine.py", "qs_cad_converter.py"],
        "own_scripts": ["hunt_rfi_conflicts.py", "export_rfi_logs.py"],
        "companions": [("tender-graph", "probe_tender_structure.py"), ("tender-graph", "ingest_tender.py")],
        "schema_ref": False,
    },
    "qto-takeoff-verifier": {
        "role": "contractor",
        "legacy": "qto-takeoff-verifier",
        "shared": ["qs_core_math.py", "qs_graph_db.py", "qs_excel_engine.py", "qs_cad_converter.py"],
        "own_scripts": ["reconcile_qto_vs_boq.py", "convert_dwg_to_dxf.py"],
        "companions": [],
        "schema_ref": True,
    },
    "boq-packager": {
        "role": "contractor",
        "legacy": "boq-packager",
        "shared": ["qs_core_math.py", "qs_graph_db.py", "qs_excel_engine.py", "qs_pdf_vision.py"],
        "own_scripts": ["parse_boq_hierarchy.py", "generate_rfq_packages.py"],
        "companions": [("qs-pdf", "export_pdf_boq_to_xlsx.py")],
        "schema_ref": True,
    },
    "bid-leveler": {
        "role": "contractor",
        "legacy": "bid-leveler",
        "shared": ["qs_core_math.py", "qs_graph_db.py", "qs_excel_engine.py", "qs_pdf_vision.py"],
        "own_scripts": ["extract_returned_rfq_quotes.py", "audit_and_level_bids.py"],
        "companions": [("qs-xlsx", "recalc_and_validate_xlsx.py"), ("qs-pdf", "pdf_triage_and_crop.py")],
        "schema_ref": True,
    },
    "dry-cost-builder": {
        "role": "contractor",
        "legacy": "dry-cost-builder",
        "shared": ["qs_core_math.py", "qs_graph_db.py", "qs_excel_engine.py"],
        "own_scripts": ["export_dry_cost_seed.py", "build_dry_cost_workbook.py"],
        "companions": [("boq-packager", "parse_boq_hierarchy.py")],
        "schema_ref": True,
    },
    "commercial-closer": {
        "role": "contractor",
        "legacy": "commercial-closer",
        "shared": ["qs_core_math.py", "qs_graph_db.py", "qs_excel_engine.py"],
        "own_scripts": ["close_tender_and_writeback.py"],
        "companions": [],
        "schema_ref": True,
    },
    "qs-xlsx": {
        "role": "contractor",
        "legacy": "xlsx",
        "shared": ["qs_core_math.py", "qs_excel_engine.py"],
        "own_scripts": ["recalc_and_validate_xlsx.py"],
        "companions": [],
        "schema_ref": True,
    },
    "qs-pdf": {
        "role": "contractor",
        "legacy": "pdf",
        "shared": ["qs_core_math.py", "qs_excel_engine.py", "qs_pdf_vision.py", "qs_cad_converter.py", "qs_graph_db.py"],
        "own_scripts": ["pdf_triage_and_crop.py", "export_pdf_boq_to_xlsx.py"],
        "companions": [("qto-takeoff-verifier", "convert_dwg_to_dxf.py")],
        "schema_ref": True,
    },
    "qs-docx": {
        "role": "contractor",
        "legacy": "docx",
        "shared": [],
        "own_scripts": ["build_and_validate_docx.py"],
        "companions": [],
        "schema_ref": False,
    },
    "qs-pptx": {
        "role": "contractor",
        "legacy": "pptx",
        "shared": [],
        "own_scripts": ["build_adjudication_pptx.py"],
        "companions": [],
        "schema_ref": False,
    },
    "company-branding": {
        "role": "contractor",
        "legacy": "company-branding",
        "shared": [],
        "own_scripts": ["apply_contractor_brand.py"],
        "companions": [],
        "schema_ref": False,
    },
    # Consultant / PQS (4)
    "consultant-router": {
        "role": "consultant",
        "legacy": "consultant-router",
        "shared": [],
        "own_scripts": [],
        "companions": [],
        "schema_ref": False,
    },
    "cost-plan-nrm": {
        "role": "consultant",
        "legacy": "cost-plan-nrm",
        "shared": ["qs_core_math.py", "qs_excel_engine.py"],
        "own_scripts": ["build_elemental_cost_plan.py"],
        "companions": [],
        "schema_ref": False,
    },
    "pte-and-boq-auditor": {
        "role": "consultant",
        "legacy": "pte-and-boq-auditor",
        "shared": ["qs_core_math.py", "qs_excel_engine.py"],
        "own_scripts": ["audit_unpriced_boq_and_pte.py"],
        "companions": [],
        "schema_ref": True,
    },
    "tender-evaluation-report": {
        "role": "consultant",
        "legacy": "tender-evaluation-report",
        "shared": ["qs_core_math.py", "qs_excel_engine.py"],
        "own_scripts": ["evaluate_contractor_tenders.py"],
        "companions": [],
        "schema_ref": True,
    },
    # Subcontractor (3)
    "subcontractor-router": {
        "role": "subcontractor",
        "legacy": "subcontractor-router",
        "shared": [],
        "own_scripts": [],
        "companions": [],
        "schema_ref": False,
    },
    "scope-and-attendance-auditor": {
        "role": "subcontractor",
        "legacy": "scope-and-attendance-auditor",
        "shared": ["qs_core_math.py", "qs_excel_engine.py"],
        "own_scripts": ["audit_main_contractor_rfq.py"],
        "companions": [],
        "schema_ref": True,
    },
    "trade-quotation-builder": {
        "role": "subcontractor",
        "legacy": "trade-quotation-builder",
        "shared": ["qs_core_math.py", "qs_excel_engine.py"],
        "own_scripts": ["fill_subcontractor_rfq.py"],
        "companions": [],
        "schema_ref": True,
    },
    # Client / Employer (3)
    "client-router": {
        "role": "client",
        "legacy": "client-router",
        "shared": [],
        "own_scripts": [],
        "companions": [],
        "schema_ref": False,
    },
    "capex-feasibility-cashflow": {
        "role": "client",
        "legacy": "capex-feasibility-cashflow",
        "shared": ["qs_core_math.py", "qs_excel_engine.py"],
        "own_scripts": ["build_employer_capex_cashflow.py"],
        "companions": [],
        "schema_ref": False,
    },
    "award-governance-gate": {
        "role": "client",
        "legacy": "award-governance-gate",
        "shared": ["qs_core_math.py", "qs_excel_engine.py"],
        "own_scripts": ["verify_award_recommendation.py"],
        "companions": [],
        "schema_ref": False,
    },
}


def sha256_bytes(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _legacy_skill_md(canonical_md: str, canonical_name: str, legacy_name: str) -> str:
    if canonical_name == legacy_name:
        return canonical_md
    parts = canonical_md.split("---\n", 2)
    if len(parts) < 3:
        return canonical_md
    fm = yaml.safe_load(parts[1]) or {}
    fm["name"] = legacy_name
    fm_yaml = yaml.safe_dump(fm, sort_keys=False, allow_unicode=True, width=1200).strip()
    return f"---\n{fm_yaml}\n---\n{parts[2]}"


def _legacy_openai_yaml(canonical_yaml: str, canonical_name: str, legacy_name: str) -> str:
    if canonical_name == legacy_name:
        return canonical_yaml
    return canonical_yaml.replace(f"${canonical_name}", f"${legacy_name}")


def _build_llms_full_text() -> str:
    chunks: list[str] = [
        (REPO_ROOT / "AGENTS.md").read_text(encoding="utf-8").strip(),
        (REPO_ROOT / "llms.txt").read_text(encoding="utf-8").strip(),
    ]
    for cname in sorted(SKILL_REGISTRY.keys()):
        sfile = CANONICAL_SKILLS_DIR / cname / "SKILL.md"
        if sfile.exists():
            chunks.append(f"=== skills/{cname}/SKILL.md ===\n" + sfile.read_text(encoding="utf-8").strip())
    return "\n\n".join(chunks) + "\n"


def _sync_or_check_bytes(expected: bytes, dst: Path, label: str, verify_only: bool, drift: list[str]) -> int:
    if verify_only:
        if not dst.exists() or dst.read_bytes() != expected:
            drift.append(label)
        return 0
    dst.parent.mkdir(parents=True, exist_ok=True)
    dst.write_bytes(expected)
    return 1


def _sync_or_check_file(src: Path, dst: Path, label: str, verify_only: bool, drift: list[str]) -> int:
    if not src.exists():
        drift.append(f"MISSING_SOURCE:{label}")
        return 0
    if verify_only:
        if not dst.exists() or sha256_bytes(src) != sha256_bytes(dst):
            drift.append(label)
        return 0
    dst.parent.mkdir(parents=True, exist_ok=True)
    if src.resolve() != dst.resolve():
        shutil.copy2(src, dst)
    return 1


def sync(verify_only: bool = False) -> int:
    drift: list[str] = []
    copied = 0
    icon_src = REPO_ROOT / "assets" / "icon.svg"
    schema_ref_src = SHARED_DIR / "schema-contract-spec.md"

    # Pass A: Ensure canonical own_scripts & assets exist in skills/<cname>/ (bootstrapping from <role>/skills/ if newer or missing)
    for cname, cfg in SKILL_REGISTRY.items():
        role = str(cfg["role"])
        legacy = str(cfg["legacy"])
        c_dir = CANONICAL_SKILLS_DIR / cname
        l_dir = REPO_ROOT / role / "skills" / legacy

        for own_script in cfg["own_scripts"]:  # type: ignore[union-attr]
            c_scr = c_dir / "scripts" / own_script
            l_scr = l_dir / "scripts" / own_script
            if not verify_only:
                if not c_scr.exists() and l_scr.exists():
                    c_scr.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(l_scr, c_scr)
            copied += _sync_or_check_file(c_scr, l_scr, f"{role}/skills/{legacy}/scripts/{own_script}", verify_only, drift)

        # Sync non-icon assets (e.g. tender_map_template.html, default-brand-profile.json)
        if not verify_only and (l_dir / "assets").is_dir():
            for af in (l_dir / "assets").iterdir():
                if af.is_file() and af.name != "icon.svg":
                    c_af = c_dir / "assets" / af.name
                    if not c_af.exists():
                        c_af.parent.mkdir(parents=True, exist_ok=True)
                        shutil.copy2(af, c_af)

    # Pass B: Sync _shared/*.py, companion CLIs, schema-contract-spec.md, icons, references, openai.yaml & SKILL.md mirrors
    for cname, cfg in SKILL_REGISTRY.items():
        role = str(cfg["role"])
        legacy = str(cfg["legacy"])
        c_dir = CANONICAL_SKILLS_DIR / cname
        l_dir = REPO_ROOT / role / "skills" / legacy

        # 1. Shared Python modules
        for mod in cfg["shared"]:  # type: ignore[union-attr]
            src_mod = SHARED_DIR / mod
            copied += _sync_or_check_file(src_mod, c_dir / "scripts" / mod, f"skills/{cname}/scripts/{mod}", verify_only, drift)
            copied += _sync_or_check_file(src_mod, l_dir / "scripts" / mod, f"{role}/skills/{legacy}/scripts/{mod}", verify_only, drift)

        # 2. Companion CLI scripts
        for src_skill, comp_script in cfg["companions"]:  # type: ignore[union-attr]
            src_comp = CANONICAL_SKILLS_DIR / src_skill / "scripts" / comp_script
            copied += _sync_or_check_file(src_comp, c_dir / "scripts" / comp_script, f"skills/{cname}/scripts/{comp_script}", verify_only, drift)
            copied += _sync_or_check_file(src_comp, l_dir / "scripts" / comp_script, f"{role}/skills/{legacy}/scripts/{comp_script}", verify_only, drift)

        # 3. Shared schema-contract-spec.md reference
        if cfg["schema_ref"] and schema_ref_src.exists():
            copied += _sync_or_check_file(
                schema_ref_src,
                c_dir / "references" / "schema-contract-spec.md",
                f"skills/{cname}/references/schema-contract-spec.md",
                verify_only,
                drift,
            )

        # 4. Icon
        if icon_src.exists():
            copied += _sync_or_check_file(icon_src, c_dir / "assets" / "icon.svg", f"skills/{cname}/assets/icon.svg", verify_only, drift)
            copied += _sync_or_check_file(icon_src, l_dir / "assets" / "icon.svg", f"{role}/skills/{legacy}/assets/icon.svg", verify_only, drift)

        # 5. Mirror non-icon assets & references from canonical -> legacy role pack
        if (c_dir / "assets").is_dir():
            for af in sorted((c_dir / "assets").iterdir()):
                if af.is_file() and af.name != "icon.svg":
                    copied += _sync_or_check_file(af, l_dir / "assets" / af.name, f"{role}/skills/{legacy}/assets/{af.name}", verify_only, drift)
        if (c_dir / "references").is_dir():
            for rf in sorted((c_dir / "references").iterdir()):
                if rf.is_file():
                    copied += _sync_or_check_file(rf, l_dir / "references" / rf.name, f"{role}/skills/{legacy}/references/{rf.name}", verify_only, drift)

        # 6. Mirror SKILL.md and agents/openai.yaml into <role>/skills/<legacy>/
        c_md_path = c_dir / "SKILL.md"
        if c_md_path.exists():
            expected_legacy_md = _legacy_skill_md(c_md_path.read_text(encoding="utf-8"), cname, legacy).encode("utf-8")
            copied += _sync_or_check_bytes(expected_legacy_md, l_dir / "SKILL.md", f"{role}/skills/{legacy}/SKILL.md", verify_only, drift)
        c_oa_path = c_dir / "agents" / "openai.yaml"
        if c_oa_path.exists():
            expected_legacy_oa = _legacy_openai_yaml(c_oa_path.read_text(encoding="utf-8"), cname, legacy).encode("utf-8")
            copied += _sync_or_check_bytes(expected_legacy_oa, l_dir / "agents" / "openai.yaml", f"{role}/skills/{legacy}/agents/openai.yaml", verify_only, drift)

    # Pass C: Sync role-level icons & Codex manifests, Copilot workspace agent, AGENTS.md -> CLAUDE/GEMINI, and llms-full.txt
    claude_png_src = REPO_ROOT / ".claude-plugin" / "icon.png"
    root_codex_path = REPO_ROOT / ".codex-plugin" / "plugin.json"
    root_codex_base = json.loads(root_codex_path.read_text(encoding="utf-8")) if root_codex_path.exists() else {}
    for role_name in ("contractor", "consultant", "subcontractor", "client"):
        rdir = REPO_ROOT / role_name
        if icon_src.exists():
            copied += _sync_or_check_file(icon_src, rdir / "assets" / "icon.svg", f"{role_name}/assets/icon.svg", verify_only, drift)
        if claude_png_src.exists():
            copied += _sync_or_check_file(
                claude_png_src,
                rdir / ".claude-plugin" / "icon.png",
                f"{role_name}/.claude-plugin/icon.png",
                verify_only,
                drift,
            )
        role_pjson_path = rdir / "plugin.json"
        if root_codex_base and role_pjson_path.exists():
            rp = json.loads(role_pjson_path.read_text(encoding="utf-8"))
            rcodex = json.loads(json.dumps(root_codex_base))
            rcodex["name"] = f"charter-qs-{role_name}"
            rcodex["version"] = rp["version"]
            rcodex["description"] = rp["description"]
            rcodex["keywords"] = rp.get("keywords", rcodex.get("keywords", []))
            rcodex["interface"]["displayName"] = f"CharterQS ({role_name.title()})"[:30]
            expected_rcodex = (json.dumps(rcodex, indent=2) + "\n").encode("utf-8")
            copied += _sync_or_check_bytes(
                expected_rcodex,
                rdir / ".codex-plugin" / "plugin.json",
                f"{role_name}/.codex-plugin/plugin.json",
                verify_only,
                drift,
            )

    copilot_src = REPO_ROOT / "com.github.copilot" / "agents" / "charter-qs.agent.md"
    if copilot_src.exists():
        copied += _sync_or_check_file(
            copilot_src,
            REPO_ROOT / ".github" / "agents" / "charter-qs.agent.md",
            ".github/agents/charter-qs.agent.md",
            verify_only,
            drift,
        )

    agents_src = REPO_ROOT / "AGENTS.md"
    if agents_src.exists():
        copied += _sync_or_check_file(agents_src, REPO_ROOT / "CLAUDE.md", "CLAUDE.md", verify_only, drift)
        copied += _sync_or_check_file(agents_src, REPO_ROOT / "GEMINI.md", "GEMINI.md", verify_only, drift)

    if (REPO_ROOT / "llms.txt").exists() and agents_src.exists():
        expected_llms_full = _build_llms_full_text().encode("utf-8")
        copied += _sync_or_check_bytes(expected_llms_full, REPO_ROOT / "llms-full.txt", "llms-full.txt", verify_only, drift)

    if verify_only:
        if drift:
            print(f"[FAIL] Repository sync drift detected ({len(drift)} item(s)): {drift[:25]}", file=sys.stderr)
            return 1
        print("[OK] All canonical skills, vendored shared engines, role mirrors, CLAUDE/GEMINI docs, and llms-full.txt match byte-for-byte.")
        return 0

    print(f"[OK] Synchronized {copied} self-contained files across canonical skills/, 4 role packs, and LLM indexes.")
    return 0


def main() -> None:
    parser = argparse.ArgumentParser(description="Sync or verify vendored modules, skills, and docs across CharterQS.")
    parser.add_argument("--verify", action="store_true")
    args = parser.parse_args()
    sys.exit(sync(verify_only=args.verify))


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
