#!/usr/bin/env python3
"""CharterQS Strict Universal Repository, Multi-Harness Manifest, Zero-Hardcode & CLI Smoke Validator."""

from __future__ import annotations

import ast
import json
import re
import subprocess
import sys
from pathlib import Path
from typing import Any

import yaml

REPO_ROOT = Path(__file__).resolve().parent.parent
ROLE_PACKS = ("contractor", "consultant", "subcontractor", "client")
ALLOWED_FRONTMATTER_KEYS = {"name", "description", "license", "compatibility", "metadata", "allowed-tools"}
REL_PATH_RE = re.compile(r"(?:scripts|references|assets)/[A-Za-z0-9_./-]+")
SHARED_LIB_MODULES = {"qs_core_math.py", "qs_excel_engine.py", "qs_pdf_vision.py", "qs_schedule_engine.py", "qs_graph_db.py"}

# Banned domain-hardcode symbol regressions in Python engines/scripts
BANNED_HARDCODE_PATTERNS: list[tuple[str, re.Pattern[str]]] = [
    ("Hardcoded 22-currency regex (_CURRENCY_CODE_PAT)", re.compile(r"\b_CURRENCY_CODE_PAT\b")),
    ("Deleted parse_and_audit_boq import", re.compile(r"\bparse_and_audit_boq\b")),
    ("External Google Fonts CDN link", re.compile(r"fonts\.googleapis\.com|fonts\.gstatic\.com")),
]


def _validate_skill_tree(
    skills_dir: Path,
    tree_label: str,
    expected_version: str,
    require_role_meta: bool,
    run_cli_smoke: bool,
    errors: list[str],
) -> list[dict[str, object]]:
    stats: list[dict[str, object]] = []
    seen_names: set[str] = set()

    if not skills_dir.exists():
        errors.append(f"Missing skills directory: {tree_label}")
        return stats

    for p in skills_dir.rglob("*"):
        if p.is_symlink():
            errors.append(f"Forbidden symlink inside {tree_label}: {p.relative_to(REPO_ROOT)}")

    for sdir in sorted(d for d in skills_dir.iterdir() if d.is_dir()):
        sfile = sdir / "SKILL.md"
        if not sfile.exists():
            errors.append(f"Missing SKILL.md in {tree_label}/{sdir.name}")
            continue
        raw = sfile.read_text(encoding="utf-8-sig")
        if not raw.startswith("---\n"):
            errors.append(f"{tree_label}/{sdir.name}/SKILL.md missing opening YAML frontmatter delimiter")
            continue
        parts = raw.split("---\n", 2)
        if len(parts) < 3:
            errors.append(f"{tree_label}/{sdir.name}/SKILL.md malformed YAML frontmatter")
            continue

        fm = yaml.safe_load(parts[1]) or {}
        body = parts[2]
        body_lines = body.strip().splitlines()

        extra_keys = set(fm.keys()) - ALLOWED_FRONTMATTER_KEYS
        if extra_keys:
            errors.append(f"{tree_label}/{sdir.name}/SKILL.md has non-standard frontmatter keys: {sorted(extra_keys)}")

        name = fm.get("name", "")
        desc = fm.get("description", "")
        if name != sdir.name:
            errors.append(f"{tree_label}/{sdir.name}/SKILL.md name '{name}' != directory '{sdir.name}'")
        if name in seen_names:
            errors.append(f"Duplicate skill name in {tree_label}: '{name}'")
        seen_names.add(name)
        if not re.fullmatch(r"[a-z0-9]+(?:-[a-z0-9]+)*", name) or len(name) > 64:
            errors.append(f"{tree_label}/{sdir.name}/SKILL.md invalid kebab-case name '{name}'")
        if not isinstance(desc, str) or not (20 <= len(desc) <= 1024):
            errors.append(f"{tree_label}/{sdir.name}/SKILL.md description length {len(str(desc))} outside [20, 1024]")
        if "<" in str(desc) or ">" in str(desc):
            errors.append(f"{tree_label}/{sdir.name}/SKILL.md description contains forbidden '<' or '>'")

        meta = fm.get("metadata") or {}
        if meta.get("version") != expected_version:
            errors.append(f"{tree_label}/{sdir.name}/SKILL.md metadata.version != {expected_version}")
        role_val = str(meta.get("role", ""))
        if require_role_meta and role_val not in ROLE_PACKS:
            errors.append(f"{tree_label}/{sdir.name}/SKILL.md metadata.role '{role_val}' not in {ROLE_PACKS}")

        if len(body_lines) > 500:
            errors.append(f"{tree_label}/{sdir.name}/SKILL.md body has {len(body_lines)} lines (exceeds 500)")
        if "—" in body or "–" in body:
            errors.append(f"{tree_label}/{sdir.name}/SKILL.md body contains em-dash or en-dash")

        for ref_match in REL_PATH_RE.findall(body):
            clean_ref = ref_match.rstrip(".,;:)`'\"")
            if "<" in clean_ref or "*" in clean_ref:
                continue
            if not (sdir / clean_ref).exists():
                errors.append(f"{tree_label}/{sdir.name}/SKILL.md references missing local file '{clean_ref}'")

        # Check assets/icon.svg and agents/openai.yaml
        if not (sdir / "assets" / "icon.svg").is_file():
            errors.append(f"{tree_label}/{sdir.name} missing assets/icon.svg")
        oa_file = sdir / "agents" / "openai.yaml"
        if not oa_file.is_file():
            errors.append(f"{tree_label}/{sdir.name} missing agents/openai.yaml")
        else:
            oa_data = yaml.safe_load(oa_file.read_text(encoding="utf-8")) or {}
            iface = oa_data.get("interface") or {}
            sd = str(iface.get("short_description", ""))
            dp = str(iface.get("default_prompt", ""))
            if not (25 <= len(sd) <= 64):
                errors.append(f"{tree_label}/{sdir.name}/agents/openai.yaml short_description len {len(sd)} outside [25, 64]")
            if f"${name}" not in dp:
                errors.append(f"{tree_label}/{sdir.name}/agents/openai.yaml default_prompt missing '${name}'")

        # AST + local import closure + CLI --help smoke check on scripts/*.py
        scripts_sub = sdir / "scripts"
        py_files = sorted(scripts_sub.glob("*.py")) if scripts_sub.is_dir() else []
        local_stems = {p.stem for p in py_files}
        for pyf in py_files:
            src_txt = pyf.read_text(encoding="utf-8")
            for pat_label, pat in BANNED_HARDCODE_PATTERNS:
                if pat.search(src_txt):
                    errors.append(f"{pyf.relative_to(REPO_ROOT)} contains banned pattern: {pat_label}")
            try:
                tree = ast.parse(src_txt, filename=str(pyf))
            except SyntaxError as exc:
                errors.append(f"SyntaxError in {pyf.relative_to(REPO_ROOT)}: {exc}")
                continue
            for node in ast.walk(tree):
                if isinstance(node, ast.ImportFrom) and node.module and node.module.startswith("qs_"):
                    if node.module not in local_stems:
                        errors.append(
                            f"{pyf.relative_to(REPO_ROOT)} imports local module '{node.module}' missing from {scripts_sub.relative_to(REPO_ROOT)}"
                        )
            if run_cli_smoke and pyf.name not in SHARED_LIB_MODULES:
                proc = subprocess.run(
                    [sys.executable, str(pyf), "--help"],
                    capture_output=True,
                    text=True,
                    encoding="utf-8",
                    errors="replace",
                    timeout=20,
                )
                if proc.returncode != 0:
                    errors.append(
                        f"CLI startup smoke test failed ({proc.returncode}) for {pyf.relative_to(REPO_ROOT)}: {proc.stderr.strip()[:240]}"
                    )

        # Check HTML templates for offline compliance
        for htmlf in (sdir / "assets").glob("*.html") if (sdir / "assets").is_dir() else []:
            htxt = htmlf.read_text(encoding="utf-8")
            for pat_label, pat in BANNED_HARDCODE_PATTERNS:
                if pat.search(htxt):
                    errors.append(f"{htmlf.relative_to(REPO_ROOT)} contains banned pattern: {pat_label}")

        stats.append(
            {
                "role": role_val or tree_label,
                "skill": sdir.name,
                "body_lines": len(body_lines),
                "desc_chars": len(str(desc)),
                "scripts_count": len(py_files),
            }
        )
    return stats


def validate_all() -> dict[str, Any]:
    errors: list[str] = []

    if any("NOTICES" in f.name.upper() for f in REPO_ROOT.iterdir()):
        errors.append("Unexpected notices file exists at root.")

    pyproject_txt = (REPO_ROOT / "pyproject.toml").read_text(encoding="utf-8")
    m_ver = re.search(r'^version\s*=\s*"([^"]+)"', pyproject_txt, re.MULTILINE)
    expected_version = m_ver.group(1) if m_ver else "0.0.1"

    # 1. Versioned multi-harness manifests
    versioned_manifests = [
        REPO_ROOT / "plugin.json",
        REPO_ROOT / ".plugin" / "plugin.json",
        REPO_ROOT / ".antigravity-plugin" / "plugin.json",
        REPO_ROOT / ".codex-plugin" / "plugin.json",
        REPO_ROOT / ".claude-plugin" / "plugin.json",
        REPO_ROOT / ".claude-plugin" / "marketplace.json",
        REPO_ROOT / "gemini-extension.json",
        REPO_ROOT / ".cursor-plugin" / "plugin.json",
        REPO_ROOT / ".cursor-plugin" / "marketplace.json",
    ]
    for role in ROLE_PACKS:
        versioned_manifests.extend(
            [
                REPO_ROOT / role / ".claude-plugin" / "plugin.json",
                REPO_ROOT / role / ".codex-plugin" / "plugin.json",
                REPO_ROOT / role / "plugin.json",
                REPO_ROOT / role / "gemini-extension.json",
            ]
        )
        if not (REPO_ROOT / role / "GEMINI.md").is_file():
            errors.append(f"Missing contextFileName target: {role}/GEMINI.md")
        if not (REPO_ROOT / role / ".claude-plugin" / "icon.png").is_file():
            errors.append(f"Missing role icon: {role}/.claude-plugin/icon.png")

    strict_agent_plugins_keys = {
        "$schema", "name", "version", "description", "author", "homepage", "repository", "license", "keywords", "extensions"
    }

    for mf in versioned_manifests:
        if not mf.exists():
            errors.append(f"Missing manifest: {mf.relative_to(REPO_ROOT)}")
            continue
        mdata = json.loads(mf.read_text(encoding="utf-8"))
        v = mdata.get("version") or (mdata.get("metadata") or {}).get("version")
        if v != expected_version:
            errors.append(f"Version drift in {mf.relative_to(REPO_ROOT)}: {v} != {expected_version}")
        if mf.parent.name == ".plugin":
            extra_ap = set(mdata.keys()) - strict_agent_plugins_keys
            if extra_ap:
                errors.append(f".plugin/plugin.json has non-Agent-Plugins-1.0 keys: {sorted(extra_ap)}")
        elif mf.name == "plugin.json" and mf.parent.name not in {
            ".claude-plugin", ".codex-plugin", ".cursor-plugin", ".antigravity-plugin", ".plugin"
        }:
            if "$schema" in mdata:
                errors.append(f"{mf.relative_to(REPO_ROOT)} must omit '$schema' for strict omp compatibility")
            if "skills" in mdata:
                errors.append(f"{mf.relative_to(REPO_ROOT)} must omit non-standard root 'skills' key")
        if "plugins" in mdata and isinstance(mdata["plugins"], list):
            for p_entry in mdata["plugins"]:
                pv = p_entry.get("version")
                if pv and pv != expected_version:
                    errors.append(f"Plugin entry version drift in {mf.relative_to(REPO_ROOT)}: {pv} != {expected_version}")

    # OpenAI interface bounds check on root plugin.json & .codex-plugin/plugin.json
    for oa_mf in (REPO_ROOT / "plugin.json", REPO_ROOT / ".codex-plugin" / "plugin.json"):
        if oa_mf.is_file():
            d = json.loads(oa_mf.read_text(encoding="utf-8"))
            iface = d.get("interface") or ((d.get("extensions") or {}).get("com.openai") or {}).get("interface") or {}
            if len(str(iface.get("displayName", ""))) > 30:
                errors.append(f"{oa_mf.relative_to(REPO_ROOT)} interface.displayName exceeds 30 chars")
            if len(str(iface.get("shortDescription", ""))) > 30:
                errors.append(f"{oa_mf.relative_to(REPO_ROOT)} interface.shortDescription exceeds 30 chars")

    # Non-versioned discovery manifests & assets
    required_files = [
        REPO_ROOT / ".agents" / "plugins" / "marketplace.json",
        REPO_ROOT / ".agents" / "skills.json",
        REPO_ROOT / "opencode.json",
        REPO_ROOT / ".windsurf" / "rules" / "charter-qs.md",
        REPO_ROOT / "com.github.copilot" / "agents" / "charter-qs.agent.md",
        REPO_ROOT / ".github" / "agents" / "charter-qs.agent.md",
        REPO_ROOT / "assets" / "icon.svg",
        REPO_ROOT / ".claude-plugin" / "icon.png",
        REPO_ROOT / "web" / "charterqs_web_kernel.py",
        REPO_ROOT / "AGENTS.md",
        REPO_ROOT / "CLAUDE.md",
        REPO_ROOT / "GEMINI.md",
        REPO_ROOT / "llms.txt",
        REPO_ROOT / "llms-full.txt",
    ]
    for rf in required_files:
        if not rf.is_file():
            errors.append(f"Missing required file: {rf.relative_to(REPO_ROOT)}")

    # Validate OpenAI Codex .agents/plugins/marketplace.json non-empty ./<subdir> paths
    codex_mkt_file = REPO_ROOT / ".agents" / "plugins" / "marketplace.json"
    if codex_mkt_file.is_file():
        cmkt = json.loads(codex_mkt_file.read_text(encoding="utf-8"))
        for p_entry in cmkt.get("plugins") or []:
            src_obj = p_entry.get("source")
            p_str = src_obj.get("path", "") if isinstance(src_obj, dict) else str(src_obj or "")
            if not p_str.startswith("./") or not p_str[2:].strip("/"):
                errors.append(
                    f".agents/plugins/marketplace.json plugin '{p_entry.get('name')}' source.path {p_str!r} "
                    "must start with './' and name a non-empty subdirectory for Codex CLI"
                )
            elif not (REPO_ROOT / p_str[2:].strip("/") / ".codex-plugin" / "plugin.json").is_file():
                errors.append(
                    f".agents/plugins/marketplace.json plugin '{p_entry.get('name')}' target {p_str} missing .codex-plugin/plugin.json"
                )

    # Validate Windsurf & Copilot YAML frontmatter + parity
    for md_rule in (
        REPO_ROOT / ".windsurf" / "rules" / "charter-qs.md",
        REPO_ROOT / "com.github.copilot" / "agents" / "charter-qs.agent.md",
        REPO_ROOT / ".github" / "agents" / "charter-qs.agent.md",
    ):
        if md_rule.is_file():
            rtxt = md_rule.read_text(encoding="utf-8")
            if not rtxt.startswith("---\n") or len(rtxt.split("---\n", 2)) < 3:
                errors.append(f"{md_rule.relative_to(REPO_ROOT)} missing valid YAML frontmatter")
    if (REPO_ROOT / "com.github.copilot" / "agents" / "charter-qs.agent.md").is_file() and (
        REPO_ROOT / ".github" / "agents" / "charter-qs.agent.md"
    ).is_file():
        if (REPO_ROOT / "com.github.copilot" / "agents" / "charter-qs.agent.md").read_text(encoding="utf-8") != (
            REPO_ROOT / ".github" / "agents" / "charter-qs.agent.md"
        ).read_text(encoding="utf-8"):
            errors.append(".github/agents/charter-qs.agent.md drifted from com.github.copilot/agents/charter-qs.agent.md")

    # Root doc parity
    if all((REPO_ROOT / doc).is_file() for doc in ("AGENTS.md", "CLAUDE.md", "GEMINI.md")):
        a_txt = (REPO_ROOT / "AGENTS.md").read_text(encoding="utf-8")
        if (REPO_ROOT / "CLAUDE.md").read_text(encoding="utf-8") != a_txt:
            errors.append("CLAUDE.md drifted from AGENTS.md")
        if (REPO_ROOT / "GEMINI.md").read_text(encoding="utf-8") != a_txt:
            errors.append("GEMINI.md drifted from AGENTS.md")

    # 2. Validate canonical skills/ (with CLI --help smoke tests)
    skill_stats = _validate_skill_tree(
        REPO_ROOT / "skills",
        tree_label="skills",
        expected_version=expected_version,
        require_role_meta=True,
        run_cli_smoke=True,
        errors=errors,
    )
    if len(skill_stats) != 24:
        errors.append(f"Expected 24 canonical skills in skills/, found {len(skill_stats)}")

    # 3. Validate mirrored <role>/skills/ trees
    role_stats_count = 0
    role_seen_names: set[str] = set()
    for role in ROLE_PACKS:
        r_stats = _validate_skill_tree(
            REPO_ROOT / role / "skills",
            tree_label=f"{role}/skills",
            expected_version=expected_version,
            require_role_meta=False,
            run_cli_smoke=False,
            errors=errors,
        )
        role_stats_count += len(r_stats)
        for st in r_stats:
            sname = str(st["skill"])
            if sname in role_seen_names:
                errors.append(f"Duplicate skill name across role packs: '{sname}'")
            role_seen_names.add(sname)
    if role_stats_count != 24:
        errors.append(f"Expected 24 mirrored role-pack skills across <role>/skills/, found {role_stats_count}")

    # 4. Verify llms-full.txt contains every skill body verbatim
    if (REPO_ROOT / "llms-full.txt").is_file():
        llms_full = (REPO_ROOT / "llms-full.txt").read_text(encoding="utf-8")
        for sdir in sorted((REPO_ROOT / "skills").iterdir()) if (REPO_ROOT / "skills").is_dir() else []:
            sfile = sdir / "SKILL.md"
            if sfile.is_file():
                body = sfile.read_text(encoding="utf-8").split("---", 2)[2].strip()
                if body not in llms_full:
                    errors.append(f"llms-full.txt missing verbatim body of skills/{sdir.name}/SKILL.md")

    return {
        "status": "ok" if not errors else "failed",
        "version": expected_version,
        "skills_validated": len(skill_stats),
        "skill_metrics": skill_stats,
        "errors": errors,
    }


def main() -> None:
    res = validate_all()
    print(json.dumps(res, ensure_ascii=False, indent=2))
    if res["status"] != "ok":
        sys.exit(1)


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
