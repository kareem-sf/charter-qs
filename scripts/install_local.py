#!/usr/bin/env python3
"""CharterQS Cross-Platform User-Space Skill Installer across All AI Harnesses (24 Self-Contained Skills).

Installs collision-free canonical skills from `<root>/skills/` (`qs-xlsx`, `qs-pdf`, `qs-docx`, `qs-pptx` + 20 role skills)
filtered by `--role all | contractor | consultant | subcontractor | client`, safely handles symlinks without crashing,
and automatically upgrades legacy CharterQS-owned `xlsx` / `pdf` / `docx` / `pptx` directories to `qs-*`.
"""

from __future__ import annotations

import argparse
import os
import shutil
import stat
import sys
from pathlib import Path

import yaml

REPO_ROOT = Path(__file__).resolve().parent.parent
ROLE_PACKS = ("contractor", "consultant", "subcontractor", "client")
LEGACY_RENAMED_SKILLS = ("xlsx", "pdf", "docx", "pptx")

# Home-directory relative paths vs. Workspace-relative paths per harness
HOME_AGENT_REL_PATHS: dict[str, Path] = {
    "agents": Path(".agents") / "skills",
    "antigravity": Path(".gemini") / "config" / "skills",
    "claude": Path(".claude") / "skills",
    "codex": Path(".codex") / "skills",
    "gemini": Path(".gemini") / "skills",
    "cursor": Path(".cursor") / "skills",
    "opencode": Path(".config") / "opencode" / "skills",
    "windsurf": Path(".codeium") / "windsurf" / "skills",
    "copilot": Path(".copilot") / "skills",
}

WORKSPACE_AGENT_REL_PATHS: dict[str, Path] = {
    "agents": Path(".agents") / "skills",
    "antigravity": Path(".agents") / "skills",
    "claude": Path(".claude") / "skills",
    "codex": Path(".agents") / "skills",
    "gemini": Path(".gemini") / "skills",
    "cursor": Path(".cursor") / "skills",
    "opencode": Path(".opencode") / "skills",
    "windsurf": Path(".windsurf") / "skills",
    "copilot": Path(".github") / "skills",
}

OWNERSHIP_MARKER = "author: Kareem Safwat"


def _parse_skill_roles(skill_dir: Path) -> tuple[str, list[str]]:
    sfile = skill_dir / "SKILL.md"
    try:
        raw = sfile.read_text(encoding="utf-8-sig")
        parts = raw.split("---\n", 2)
        if len(parts) >= 3:
            fm = yaml.safe_load(parts[1]) or {}
            meta = fm.get("metadata") or {}
            primary = str(meta.get("role", "")).strip() or "contractor"
            shared_raw = meta.get("shared_roles") or []
            if isinstance(shared_raw, str):
                shared = [r.strip() for r in shared_raw.split(",") if r.strip()]
            elif isinstance(shared_raw, list):
                shared = [str(r).strip() for r in shared_raw if str(r).strip()]
            else:
                shared = []
            return primary, shared
    except Exception:
        pass
    return "contractor", []


def iter_role_skill_dirs(roles: list[str]) -> list[tuple[str, Path]]:
    wanted = set(roles)
    canonical_root = REPO_ROOT / "skills"
    found: list[tuple[str, Path]] = []
    if canonical_root.is_dir():
        for d in sorted(canonical_root.iterdir()):
            if d.is_dir() and (d / "SKILL.md").exists():
                primary, shared = _parse_skill_roles(d)
                if "all" in wanted or primary in wanted or any(r in wanted for r in shared):
                    found.append((primary, d))
        if found:
            return found

    for r in roles:
        sroot = REPO_ROOT / r / "skills"
        if sroot.exists():
            for d in sorted(sroot.iterdir()):
                if d.is_dir() and (d / "SKILL.md").exists():
                    found.append((r, d))
    return found


def _is_charterqs_skill(skill_dir: Path) -> bool:
    """True when an installed folder is a previous CharterQS install (safe to replace or migrate)."""
    if skill_dir.is_symlink():
        try:
            resolved = skill_dir.resolve()
            return OWNERSHIP_MARKER in (resolved / "SKILL.md").read_text(encoding="utf-8-sig")
        except (OSError, UnicodeDecodeError):
            return False
    skill_md = skill_dir / "SKILL.md"
    try:
        return OWNERSHIP_MARKER in skill_md.read_text(encoding="utf-8-sig")
    except (OSError, UnicodeDecodeError):
        return False


def _force_remove(func, path, _exc_info) -> None:  # type: ignore[no-untyped-def]
    os.chmod(path, stat.S_IWRITE)
    func(path)


def _safe_delete_target(target_dir: Path) -> None:
    if target_dir.is_symlink() or target_dir.is_file():
        target_dir.unlink()
    elif target_dir.exists():
        if sys.version_info >= (3, 12):
            shutil.rmtree(target_dir, onexc=_force_remove)
        else:
            shutil.rmtree(target_dir, onerror=_force_remove)


def install_to_dir(
    dest_skills_root: Path, roles: list[str], dry_run: bool = False, force: bool = False
) -> tuple[list[str], list[str], list[str]]:
    installed: list[str] = []
    skipped: list[str] = []
    migrated_legacy: list[str] = []

    # Clean up legacy CharterQS-owned generic `xlsx`, `pdf`, `docx`, `pptx` folders upon upgrade to `qs-*`
    if dest_skills_root.exists():
        for legacy_name in LEGACY_RENAMED_SKILLS:
            legacy_path = dest_skills_root / legacy_name
            if (legacy_path.exists() or legacy_path.is_symlink()) and _is_charterqs_skill(legacy_path):
                if not dry_run:
                    _safe_delete_target(legacy_path)
                migrated_legacy.append(legacy_name)

    for _, skill_dir in iter_role_skill_dirs(roles):
        target_dir = dest_skills_root / skill_dir.name
        exists_or_link = target_dir.exists() or target_dir.is_symlink()
        if exists_or_link and not force and not _is_charterqs_skill(target_dir):
            skipped.append(skill_dir.name)
            continue
        if not dry_run:
            if exists_or_link:
                _safe_delete_target(target_dir)
            target_dir.parent.mkdir(parents=True, exist_ok=True)
            shutil.copytree(
                skill_dir,
                target_dir,
                ignore=shutil.ignore_patterns("__pycache__", "*.pyc", ".pytest_cache"),
            )
        installed.append(skill_dir.name)
    return installed, skipped, migrated_legacy


def main() -> None:
    parser = argparse.ArgumentParser(description="Install CharterQS self-contained skills into user-space Agent folders.")
    parser.add_argument("--target", choices=[*HOME_AGENT_REL_PATHS.keys(), "all"], default="agents")
    parser.add_argument("--role", choices=[*ROLE_PACKS, "all"], default="all", help="Role pack to install (default: all 24 skills)")
    parser.add_argument("--workspace", help="Install into a specific project workspace folder instead of ~")
    parser.add_argument("--dest", help="Explicit custom destination directory")
    parser.add_argument("--list", action="store_true", help="List available CharterQS skills and exit")
    parser.add_argument("--dry-run", action="store_true")
    parser.add_argument(
        "--force",
        action="store_true",
        help="Replace same-named skill folders even if they were not installed by CharterQS",
    )
    args = parser.parse_args()

    roles = list(ROLE_PACKS) if args.role == "all" else [args.role]
    entries = iter_role_skill_dirs(roles)
    if args.list:
        print(f"CharterQS Skills ({len(entries)}):")
        for r, d in entries:
            print(f"  - [{r}] {d.name}")
        return

    destinations: list[Path] = []
    seen_dests: set[Path] = set()
    if args.dest:
        destinations.append(Path(args.dest).expanduser().resolve())
    else:
        is_ws = bool(args.workspace)
        base_root = Path(args.workspace).expanduser().resolve() if is_ws else Path.home()
        rel_map = WORKSPACE_AGENT_REL_PATHS if is_ws else HOME_AGENT_REL_PATHS
        targets = list(rel_map.keys()) if args.target == "all" else [args.target]
        for t in targets:
            cand = (base_root / rel_map[t]).resolve()
            if cand not in seen_dests:
                seen_dests.add(cand)
                destinations.append(cand)

    for dst in destinations:
        copied, skipped, migrated = install_to_dir(dst, roles=roles, dry_run=args.dry_run, force=args.force)
        mode_lbl = "[DRY-RUN] Would install" if args.dry_run else "[OK] Installed"
        print(f"{mode_lbl} {len(copied)} self-contained CharterQS skills -> {dst}")
        if migrated:
            print(f"[INFO] Upgraded legacy CharterQS skill folders ({', '.join(migrated)}) -> qs-* namespace.")
        if skipped:
            print(
                f"[WARN] Skipped {len(skipped)} folder(s) owned by another skill with the same name: "
                f"{', '.join(skipped)}. Re-run with --force to replace them.",
                file=sys.stderr,
            )

    # Guard against PyMuPDF 2.x C++ find_tables() segfaults on complex Arabic/RTL PDFs
    try:
        import pymupdf as _pymupdf  # type: ignore[import-not-found]

        ver_str = str(getattr(_pymupdf, "__version__", "") or "")
        try:
            major = int(ver_str.split(".", 1)[0])
        except (ValueError, IndexError):
            major = 0
        if major >= 2:
            print(
                f"[WARN] Incompatible PyMuPDF {ver_str} detected (PyMuPDF 2.x can segfault in find_tables() on complex PDFs). "
                'Install the pinned 1.x release: pip install --upgrade "pymupdf>=1.24.0,<2.0.0"',
                file=sys.stderr,
            )
    except ImportError:
        pass


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
