#!/usr/bin/env python3
"""CharterQS Strict Repository Validator across every registered Role Pack (skill count discovered, never hard-coded)."""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path

import yaml

REPO_ROOT = Path(__file__).resolve().parent.parent


def discover_role_packs() -> tuple[str, ...]:
    """Role packs are the plugin sources registered in the marketplace manifest (single source of truth)."""
    market = json.loads((REPO_ROOT / ".claude-plugin" / "marketplace.json").read_text(encoding="utf-8"))
    return tuple(str(p["source"]).strip().removeprefix("./").strip("/") for p in market.get("plugins", []))


ROLE_PACKS = discover_role_packs()
ALLOWED_FRONTMATTER_KEYS = {"name", "description", "license", "compatibility", "metadata", "allowed-tools"}
REL_PATH_RE = re.compile(r"(?:scripts|references|assets)/[A-Za-z0-9_./-]+")


def validate_all() -> dict[str, object]:
    errors: list[str] = []
    skill_stats: list[dict[str, object]] = []
    seen_skill_names: set[str] = set()

    if any("NOTICES" in f.name.upper() for f in REPO_ROOT.iterdir()):
        errors.append("Unexpected notices file exists at root.")

    pyproject_txt = (REPO_ROOT / "pyproject.toml").read_text(encoding="utf-8")
    m_ver = re.search(r'^version\s*=\s*"([^"]+)"', pyproject_txt, re.MULTILINE)
    expected_version = m_ver.group(1) if m_ver else "0.0.1"

    manifest_files = [
        REPO_ROOT / ".claude-plugin" / "marketplace.json",
        REPO_ROOT / "gemini-extension.json",
        REPO_ROOT / ".cursor-plugin" / "plugin.json",
    ]
    unregistered = sorted(d.name for d in REPO_ROOT.iterdir()
                          if d.is_dir() and (d / "skills").is_dir() and d.name not in ROLE_PACKS)
    if unregistered:
        errors.append(f"Role pack directories not registered in marketplace.json: {unregistered}")
    for role in ROLE_PACKS:
        manifest_files.extend([
            REPO_ROOT / role / ".claude-plugin" / "plugin.json",
            REPO_ROOT / role / "plugin.json",
            REPO_ROOT / role / "gemini-extension.json",
        ])

    for mf in manifest_files:
        if not mf.exists():
            errors.append(f"Missing manifest: {mf.relative_to(REPO_ROOT)}")
            continue
        mdata = json.loads(mf.read_text(encoding="utf-8"))
        v = mdata.get("version") or (mdata.get("metadata") or {}).get("version")
        if v != expected_version:
            errors.append(f"Version drift in {mf.relative_to(REPO_ROOT)}: {v} != {expected_version}")

    for role in ROLE_PACKS:
        skills_dir = REPO_ROOT / role / "skills"
        if not skills_dir.exists():
            errors.append(f"Missing skills directory: {role}/skills")
            continue
        for p in skills_dir.rglob("*"):
            if p.is_symlink():
                errors.append(f"Forbidden symlink inside skill tree: {p.relative_to(REPO_ROOT)}")

        for sdir in sorted(d for d in skills_dir.iterdir() if d.is_dir()):
            sfile = sdir / "SKILL.md"
            if not sfile.exists():
                errors.append(f"Missing SKILL.md in {role}/skills/{sdir.name}")
                continue
            raw = sfile.read_text(encoding="utf-8-sig")
            if not raw.startswith("---\n"):
                errors.append(f"{role}/{sdir.name}/SKILL.md missing opening YAML frontmatter delimiter")
                continue
            parts = raw.split("---\n", 2)
            if len(parts) < 3:
                errors.append(f"{role}/{sdir.name}/SKILL.md malformed YAML frontmatter")
                continue

            fm = yaml.safe_load(parts[1]) or {}
            body = parts[2]
            body_lines = body.strip().splitlines()

            extra_keys = set(fm.keys()) - ALLOWED_FRONTMATTER_KEYS
            if extra_keys:
                errors.append(f"{role}/{sdir.name}/SKILL.md has non-standard frontmatter keys: {sorted(extra_keys)}")

            name = fm.get("name", "")
            desc = fm.get("description", "")
            if name != sdir.name:
                errors.append(f"{role}/{sdir.name}/SKILL.md name '{name}' != directory '{sdir.name}'")
            if name in seen_skill_names:
                errors.append(f"Duplicate skill name across role packs: '{name}'")
            seen_skill_names.add(name)
            if not re.fullmatch(r"[a-z0-9]+(?:-[a-z0-9]+)*", name) or len(name) > 64:
                errors.append(f"{role}/{sdir.name}/SKILL.md invalid kebab-case name '{name}'")
            if not isinstance(desc, str) or not (20 <= len(desc) <= 1024):
                errors.append(f"{role}/{sdir.name}/SKILL.md description length {len(str(desc))} outside [20, 1024]")
            if "<" in desc or ">" in desc:
                errors.append(f"{role}/{sdir.name}/SKILL.md description contains forbidden '<' or '>'")

            meta = fm.get("metadata") or {}
            if meta.get("version") != expected_version:
                errors.append(f"{role}/{sdir.name}/SKILL.md metadata.version != {expected_version}")

            if len(body_lines) > 500:
                errors.append(f"{role}/{sdir.name}/SKILL.md body has {len(body_lines)} lines (exceeds 500)")
            if "—" in body or "–" in body:
                errors.append(f"{role}/{sdir.name}/SKILL.md body contains em-dash or en-dash")

            for ref_match in REL_PATH_RE.findall(body):
                clean_ref = ref_match.rstrip(".,;:)`'\"")
                if "<" in clean_ref or "*" in clean_ref:
                    continue
                if not (sdir / clean_ref).exists():
                    errors.append(f"{role}/{sdir.name}/SKILL.md references missing local file '{clean_ref}'")

            skill_stats.append({
                "role": role,
                "skill": sdir.name,
                "body_lines": len(body_lines),
                "desc_chars": len(desc),
                "scripts_count": len(list((sdir / "scripts").glob("*.py"))) if (sdir / "scripts").exists() else 0,
            })

    return {
        "status": "ok" if not errors else "failed",
        "version": expected_version,
        "role_packs": list(ROLE_PACKS),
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
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
