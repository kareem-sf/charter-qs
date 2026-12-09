#!/usr/bin/env python3
"""CharterQS Universal Multi-Harness Plugin & Skill Bundler (`pack_plugin.py`).

Builds clean, self-contained, zero-symlink runtime plugin folders, reproducible `.zip` archives,
per-skill `Claude.ai` / `ChatGPT` upload bundles, and an offline `web-sandbox` `.pyz` + micro-kernel
bundle across all AI Harnesses:

  --target openai           OpenAI Codex / ChatGPT Plugin bundle (.codex-plugin/plugin.json + skills/*/agents/openai.yaml)
  --target claude           Claude Cowork / Claude Desktop / Claude Code single-root plugin (.claude-plugin/plugin.json + icon.png)
  --target antigravity      Antigravity / Agent Plugins 1.0 / Gemini CLI / Cursor / Windsurf / Copilot / omp bundle
  --target claude-ai-skills Individual per-skill <skill-name>.zip archives for Claude.ai / ChatGPT Web Settings -> Skills upload
  --target web-sandbox      Air-gapped Web Code Interpreter kit (charterqs_web_kernel.py + reproducible charterqs.pyz zipapp)
  --target all              Builds all 5 harness targets in one run

Filter by construction role with `--role all | contractor | consultant | subcontractor | client`.
"""

from __future__ import annotations

import argparse
import io
import json
import os
import shutil
import stat
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Any

import yaml

REPO_ROOT = Path(__file__).resolve().parent.parent
ROLE_PACKS = ("contractor", "consultant", "subcontractor", "client")
TARGETS = ("openai", "claude", "antigravity", "claude-ai-skills", "web-sandbox")
FIXED_ZIP_DT = (2026, 1, 1, 0, 0, 0)
IGNORE_NAMES = {"__pycache__", ".pytest_cache", ".mypy_cache", ".ruff_cache", ".DS_Store"}


def _read_version() -> str:
    txt = (REPO_ROOT / "pyproject.toml").read_text(encoding="utf-8")
    for line in txt.splitlines():
        s = line.strip()
        if s.startswith("version") and "=" in s:
            return s.split("=", 1)[1].strip().strip('"').strip("'")
    return "0.0.1"


def _force_remove(func: Any, path: str, _exc_info: Any) -> None:
    os.chmod(path, stat.S_IWRITE)
    func(path)


def _clean_dir(path: Path) -> None:
    if path.exists() or path.is_symlink():
        if path.is_symlink() or path.is_file():
            path.unlink()
        elif sys.version_info >= (3, 12):
            shutil.rmtree(path, onexc=_force_remove)
        else:
            shutil.rmtree(path, onerror=_force_remove)
    path.mkdir(parents=True, exist_ok=True)


def _skill_matches_role(skill_dir: Path, role: str) -> bool:
    if role == "all":
        return True
    sfile = skill_dir / "SKILL.md"
    if not sfile.exists():
        return False
    raw = sfile.read_text(encoding="utf-8-sig")
    parts = raw.split("---\n", 2)
    if len(parts) < 3:
        return False
    fm = yaml.safe_load(parts[1]) or {}
    meta = fm.get("metadata") or {}
    primary_role = str(meta.get("role", "")).strip()
    shared_roles = meta.get("shared_roles") or []
    if isinstance(shared_roles, str):
        shared_roles = [r.strip() for r in shared_roles.split(",") if r.strip()]
    return primary_role == role or role in shared_roles


def iter_canonical_skills(role: str = "all") -> list[Path]:
    canonical_root = REPO_ROOT / "skills"
    if canonical_root.is_dir():
        return [
            d
            for d in sorted(canonical_root.iterdir())
            if d.is_dir() and (d / "SKILL.md").exists() and _skill_matches_role(d, role)
        ]
    roles = list(ROLE_PACKS) if role == "all" else [role]
    found: list[Path] = []
    for r in roles:
        sroot = REPO_ROOT / r / "skills"
        if sroot.is_dir():
            for d in sorted(sroot.iterdir()):
                if d.is_dir() and (d / "SKILL.md").exists():
                    found.append(d)
    return found


def _copy_clean_tree(src: Path, dst: Path) -> None:
    dst.mkdir(parents=True, exist_ok=True)
    for item in sorted(src.iterdir()):
        if item.name in IGNORE_NAMES or item.suffix in {".pyc", ".pyo"} or item.is_symlink():
            continue
        target = dst / item.name
        if item.is_dir():
            _copy_clean_tree(item, target)
        elif item.is_file():
            shutil.copy2(item, target)


def write_deterministic_zip(source_dir: Path, zip_path: Path, root_prefix: str = "") -> Path:
    zip_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for f in sorted(source_dir.rglob("*")):
            if not f.is_file() or f.is_symlink():
                continue
            if any(part in IGNORE_NAMES for part in f.parts) or f.suffix in {".pyc", ".pyo"}:
                continue
            rel_posix = f.relative_to(source_dir).as_posix()
            arcname = f"{root_prefix.strip('/')}/{rel_posix}" if root_prefix else rel_posix
            info = zipfile.ZipInfo(filename=arcname, date_time=FIXED_ZIP_DT)
            info.compress_type = zipfile.ZIP_DEFLATED
            is_exec = f.suffix in {".py", ".sh"} or os.access(f, os.X_OK)
            info.external_attr = (0o755 if is_exec else 0o644) << 16
            zf.writestr(info, f.read_bytes())
    return zip_path


def _write_deterministic_pyz(source_dir: Path, pyz_path: Path, interpreter: str = "/usr/bin/env python3") -> Path:
    """Create a 100% reproducible runnable Python .pyz zipapp with fixed ZIP timestamps."""
    pyz_path.parent.mkdir(parents=True, exist_ok=True)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for f in sorted(source_dir.rglob("*")):
            if not f.is_file() or f.is_symlink():
                continue
            if any(part in IGNORE_NAMES for part in f.parts) or f.suffix in {".pyc", ".pyo"}:
                continue
            info = zipfile.ZipInfo(filename=f.relative_to(source_dir).as_posix(), date_time=FIXED_ZIP_DT)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o644 << 16
            zf.writestr(info, f.read_bytes())
    payload = f"#!{interpreter}\n".encode("utf-8") + buf.getvalue()
    pyz_path.write_bytes(payload)
    os.chmod(pyz_path, 0o755)
    return pyz_path


def _copy_common_docs_and_icons(stage: Path) -> None:
    if (REPO_ROOT / "assets" / "icon.svg").exists():
        (stage / "assets").mkdir(parents=True, exist_ok=True)
        shutil.copy2(REPO_ROOT / "assets" / "icon.svg", stage / "assets" / "icon.svg")
    for doc_name in ("README.md", "LICENSE"):
        src = REPO_ROOT / doc_name
        if src.exists():
            shutil.copy2(src, stage / doc_name)


def pack_target(
    target: str,
    out_root: Path,
    role: str = "all",
    build_zip: bool = True,
) -> dict[str, Any]:
    version = _read_version()
    pkg_name = "charter-qs" if role == "all" else f"charter-qs-{role}"
    display_name = "CharterQS" if role == "all" else f"CharterQS ({role.title()})"
    skills = iter_canonical_skills(role)
    if not skills:
        raise RuntimeError(f"No canonical skills found for role={role!r}")

    target_dir = out_root / f"{pkg_name}-{target}"
    _clean_dir(target_dir)

    if target == "claude-ai-skills":
        zips_created: list[str] = []
        for sdir in skills:
            skill_stage = target_dir / sdir.name
            _copy_clean_tree(sdir, skill_stage)
            if build_zip:
                zpath = write_deterministic_zip(
                    skill_stage,
                    out_root / "claude-ai-skills-zips" / f"{sdir.name}.zip",
                    root_prefix=sdir.name,
                )
                zips_created.append(str(zpath))
        return {
            "target": target,
            "role": role,
            "skills_count": len(skills),
            "bundle_dir": str(target_dir),
            "skill_zips": zips_created,
        }

    if target == "web-sandbox":
        kernel_src = REPO_ROOT / "web" / "charterqs_web_kernel.py"
        if kernel_src.exists():
            shutil.copy2(kernel_src, target_dir / "charterqs_web_kernel.py")
        with tempfile.TemporaryDirectory() as pyz_tmp:
            ptmp = Path(pyz_tmp)
            for mod in sorted((REPO_ROOT / "_shared").glob("*.py")):
                shutil.copy2(mod, ptmp / mod.name)
            if kernel_src.exists():
                shutil.copy2(kernel_src, ptmp / "charterqs_web_kernel.py")
            (ptmp / "__main__.py").write_text(
                "from charterqs_web_kernel import main\nif __name__ == '__main__':\n    main()\n",
                encoding="utf-8",
            )
            pyz_out = target_dir / "charterqs.pyz"
            _write_deterministic_pyz(ptmp, pyz_out)
        for sdir in skills:
            _copy_clean_tree(sdir, target_dir / "skills" / sdir.name)
        if (REPO_ROOT / "AGENTS.md").exists():
            shutil.copy2(REPO_ROOT / "AGENTS.md", target_dir / "AGENTS.md")
        _copy_common_docs_and_icons(target_dir)
        zip_out = (
            str(write_deterministic_zip(target_dir, out_root / f"{pkg_name}-web-sandbox.zip"))
            if build_zip
            else ""
        )
        return {
            "target": target,
            "role": role,
            "skills_count": len(skills),
            "bundle_dir": str(target_dir),
            "pyz_archive": str(target_dir / "charterqs.pyz"),
            "zip_archive": zip_out,
        }

    for sdir in skills:
        _copy_clean_tree(sdir, target_dir / "skills" / sdir.name)
    _copy_common_docs_and_icons(target_dir)

    root_pjson = json.loads((REPO_ROOT / "plugin.json").read_text(encoding="utf-8"))
    if role != "all" and (REPO_ROOT / role / "plugin.json").exists():
        role_pjson = json.loads((REPO_ROOT / role / "plugin.json").read_text(encoding="utf-8"))
        desc = role_pjson["description"]
        keywords = role_pjson.get("keywords", root_pjson.get("keywords", []))
    else:
        desc = root_pjson["description"]
        keywords = root_pjson.get("keywords", [])

    if target == "openai":
        codex_src = json.loads((REPO_ROOT / ".codex-plugin" / "plugin.json").read_text(encoding="utf-8"))
        codex_src["name"] = pkg_name
        codex_src["version"] = version
        codex_src["description"] = desc
        codex_src["keywords"] = keywords
        codex_src["interface"]["displayName"] = display_name[:30]
        (target_dir / ".codex-plugin").mkdir(parents=True, exist_ok=True)
        (target_dir / ".codex-plugin" / "plugin.json").write_text(
            json.dumps(codex_src, indent=2) + "\n", encoding="utf-8"
        )
        if (REPO_ROOT / "AGENTS.md").exists():
            shutil.copy2(REPO_ROOT / "AGENTS.md", target_dir / "AGENTS.md")

    elif target == "claude":
        (target_dir / ".claude-plugin").mkdir(parents=True, exist_ok=True)
        claude_manifest = {
            "name": pkg_name,
            "displayName": display_name,
            "version": version,
            "description": desc,
            "author": {"name": "Kareem Safwat", "url": "https://kareemsafwat.com"},
            "homepage": "https://github.com/kareem-sf/charter-qs",
            "repository": "https://github.com/kareem-sf/charter-qs",
            "license": "PolyForm-Noncommercial-1.0.0",
            "keywords": keywords,
            "defaultEnabled": True,
            "skills": "./skills/",
        }
        (target_dir / ".claude-plugin" / "plugin.json").write_text(
            json.dumps(claude_manifest, indent=2) + "\n", encoding="utf-8"
        )
        if (REPO_ROOT / ".claude-plugin" / "icon.png").exists():
            shutil.copy2(REPO_ROOT / ".claude-plugin" / "icon.png", target_dir / ".claude-plugin" / "icon.png")
        src_doc = REPO_ROOT / "CLAUDE.md" if (REPO_ROOT / "CLAUDE.md").exists() else REPO_ROOT / "AGENTS.md"
        if src_doc.exists():
            shutil.copy2(src_doc, target_dir / "CLAUDE.md")

    elif target == "antigravity":
        agy_manifest = dict(root_pjson)
        agy_manifest.pop("$schema", None)
        agy_manifest.pop("skills", None)
        agy_manifest.pop("suggestedPrompts", None)
        agy_manifest["name"] = pkg_name
        agy_manifest["displayName"] = display_name[:30]
        agy_manifest["version"] = version
        agy_manifest["description"] = desc
        agy_manifest["keywords"] = keywords
        (target_dir / "plugin.json").write_text(
            json.dumps(agy_manifest, indent=2) + "\n", encoding="utf-8"
        )
        (target_dir / ".plugin").mkdir(parents=True, exist_ok=True)
        (target_dir / ".plugin" / "plugin.json").write_text(
            json.dumps(
                {
                    "$schema": "https://agent-plugins.org/schemas/1.0.0/plugin.schema.json",
                    "name": pkg_name,
                    "version": version,
                    "description": desc,
                    "author": {"name": "Kareem Safwat", "url": "https://kareemsafwat.com"},
                    "homepage": "https://github.com/kareem-sf/charter-qs",
                    "repository": "https://github.com/kareem-sf/charter-qs",
                    "license": "PolyForm-Noncommercial-1.0.0",
                    "keywords": keywords,
                },
                indent=2,
            )
            + "\n",
            encoding="utf-8",
        )
        if (REPO_ROOT / ".antigravity-plugin" / "plugin.json").exists():
            agy_ui = json.loads((REPO_ROOT / ".antigravity-plugin" / "plugin.json").read_text(encoding="utf-8"))
            agy_ui["name"] = pkg_name
            agy_ui["displayName"] = display_name[:30]
            agy_ui["version"] = version
            agy_ui["description"] = desc
            (target_dir / ".antigravity-plugin").mkdir(parents=True, exist_ok=True)
            (target_dir / ".antigravity-plugin" / "plugin.json").write_text(
                json.dumps(agy_ui, indent=2) + "\n", encoding="utf-8"
            )
        (target_dir / ".agents").mkdir(parents=True, exist_ok=True)
        (target_dir / ".agents" / "skills.json").write_text(
            json.dumps({"entries": [{"path": "skills"}]}, indent=2) + "\n", encoding="utf-8"
        )
        (target_dir / "gemini-extension.json").write_text(
            json.dumps(
                {
                    "name": pkg_name,
                    "version": version,
                    "description": desc,
                    "contextFileName": "GEMINI.md",
                },
                indent=2,
            )
            + "\n",
            encoding="utf-8",
        )
        (target_dir / ".cursor-plugin").mkdir(parents=True, exist_ok=True)
        (target_dir / ".cursor-plugin" / "plugin.json").write_text(
            json.dumps(
                {
                    "name": pkg_name,
                    "displayName": display_name,
                    "version": version,
                    "description": desc,
                    "author": {"name": "Kareem Safwat", "url": "https://kareemsafwat.com"},
                    "license": "PolyForm-Noncommercial-1.0.0",
                    "logo": "assets/icon.svg",
                    "skills": "./skills/",
                },
                indent=2,
            )
            + "\n",
            encoding="utf-8",
        )
        if (REPO_ROOT / ".windsurf" / "rules" / "charter-qs.md").exists():
            (target_dir / ".windsurf" / "rules").mkdir(parents=True, exist_ok=True)
            shutil.copy2(REPO_ROOT / ".windsurf" / "rules" / "charter-qs.md", target_dir / ".windsurf" / "rules" / "charter-qs.md")
        if (REPO_ROOT / "opencode.json").exists():
            shutil.copy2(REPO_ROOT / "opencode.json", target_dir / "opencode.json")
        if (REPO_ROOT / "com.github.copilot" / "agents" / "charter-qs.agent.md").exists():
            (target_dir / "com.github.copilot" / "agents").mkdir(parents=True, exist_ok=True)
            shutil.copy2(
                REPO_ROOT / "com.github.copilot" / "agents" / "charter-qs.agent.md",
                target_dir / "com.github.copilot" / "agents" / "charter-qs.agent.md",
            )
            (target_dir / ".github" / "agents").mkdir(parents=True, exist_ok=True)
            shutil.copy2(
                REPO_ROOT / "com.github.copilot" / "agents" / "charter-qs.agent.md",
                target_dir / ".github" / "agents" / "charter-qs.agent.md",
            )
        for ctx in ("AGENTS.md", "GEMINI.md"):
            src = REPO_ROOT / ctx if (REPO_ROOT / ctx).exists() else REPO_ROOT / "AGENTS.md"
            if src.exists():
                shutil.copy2(src, target_dir / ctx)

    zip_out = (
        str(write_deterministic_zip(target_dir, out_root / f"{pkg_name}-{target}.zip"))
        if build_zip
        else ""
    )
    return {
        "target": target,
        "role": role,
        "skills_count": len(skills),
        "bundle_dir": str(target_dir),
        "zip_archive": zip_out,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Package CharterQS plugins and skills for any AI Harness.")
    parser.add_argument("--target", choices=[*TARGETS, "all"], default="all")
    parser.add_argument("--role", choices=["all", *ROLE_PACKS], default="all")
    parser.add_argument("--output", default=str(REPO_ROOT / "dist" / "packages"))
    parser.add_argument("--no-zip", action="store_true", help="Emit clean unpacked bundle directories without .zip archives")
    args = parser.parse_args()

    out_root = Path(args.output).expanduser().resolve()
    out_root.mkdir(parents=True, exist_ok=True)
    selected_targets = list(TARGETS) if args.target == "all" else [args.target]
    results = [
        pack_target(t, out_root=out_root, role=args.role, build_zip=not args.no_zip)
        for t in selected_targets
    ]
    print(json.dumps({"status": "ok", "packages": results}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
