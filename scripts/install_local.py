#!/usr/bin/env python3
"""CharterQS Cross-Platform User-Space Skill Installer across every registered Role Pack."""

from __future__ import annotations

import argparse
import json
import os
import shutil
import stat
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
ROLE_PACKS = tuple(
    str(p["source"]).strip().removeprefix("./").strip("/")
    for p in json.loads((REPO_ROOT / ".claude-plugin" / "marketplace.json").read_text(encoding="utf-8")).get("plugins", [])
)

AGENT_REL_PATHS = {
    "agents": Path(".agents") / "skills",
    "claude": Path(".claude") / "skills",
    "gemini": Path(".gemini") / "skills",
    "cursor": Path(".cursor") / "skills",
    "antigravity": Path(".antigravity") / "skills",
}


def iter_role_skill_dirs(roles: list[str]) -> list[tuple[str, Path]]:
    found: list[tuple[str, Path]] = []
    for r in roles:
        sroot = REPO_ROOT / r / "skills"
        if sroot.exists():
            for d in sorted(sroot.iterdir()):
                if d.is_dir() and (d / "SKILL.md").exists():
                    found.append((r, d))
    return found


OWNERSHIP_MARKER = "author: Kareem Safwat"


def _is_charterqs_skill(skill_dir: Path) -> bool:
    """True when an installed folder is a previous CharterQS install (safe to replace)."""
    skill_md = skill_dir / "SKILL.md"
    try:
        return OWNERSHIP_MARKER in skill_md.read_text(encoding="utf-8-sig")
    except (OSError, UnicodeDecodeError):
        return False


def _force_remove(func, path, _exc_info) -> None:  # type: ignore[no-untyped-def]
    # Windows marks files copied from read-only sources as read-only; clear the bit and retry.
    os.chmod(path, stat.S_IWRITE)
    func(path)


def install_to_dir(
    dest_skills_root: Path, roles: list[str], dry_run: bool = False, force: bool = False
) -> tuple[list[str], list[str]]:
    installed: list[str] = []
    skipped: list[str] = []
    for _, skill_dir in iter_role_skill_dirs(roles):
        target_dir = dest_skills_root / skill_dir.name
        if target_dir.exists() and not force and not _is_charterqs_skill(target_dir):
            # Never delete another author's skill that happens to share a name (e.g. "pdf", "xlsx").
            skipped.append(skill_dir.name)
            continue
        if not dry_run:
            if target_dir.exists():
                if sys.version_info >= (3, 12):
                    shutil.rmtree(target_dir, onexc=_force_remove)
                else:
                    shutil.rmtree(target_dir, onerror=_force_remove)
            target_dir.parent.mkdir(parents=True, exist_ok=True)
            shutil.copytree(
                skill_dir,
                target_dir,
                ignore=shutil.ignore_patterns("__pycache__", "*.pyc", ".pytest_cache"),
            )
        installed.append(skill_dir.name)
    return installed, skipped


def main() -> None:
    parser = argparse.ArgumentParser(description="Install CharterQS self-contained skills into user-space Agent folders.")
    parser.add_argument("--target", choices=[*AGENT_REL_PATHS.keys(), "all"], default="agents")
    parser.add_argument("--role", choices=[*ROLE_PACKS, "all"], default="all", help="Role pack to install (default: every registered role pack)")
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
    if args.dest:
        destinations.append(Path(args.dest).expanduser().resolve())
    else:
        base_root = Path(args.workspace).expanduser().resolve() if args.workspace else Path.home()
        targets = list(AGENT_REL_PATHS.keys()) if args.target == "all" else [args.target]
        for t in targets:
            destinations.append(base_root / AGENT_REL_PATHS[t])

    for dst in destinations:
        copied, skipped = install_to_dir(dst, roles=roles, dry_run=args.dry_run, force=args.force)
        mode_lbl = "[DRY-RUN] Would install" if args.dry_run else "[OK] Installed"
        print(f"{mode_lbl} {len(copied)} self-contained CharterQS skills -> {dst}")
        if skipped:
            print(
                f"[WARN] Skipped {len(skipped)} folder(s) owned by another skill with the same name: "
                f"{', '.join(skipped)}. Re-run with --force to replace them.",
                file=sys.stderr,
            )


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
