#!/usr/bin/env python3
"""One-Command Incremental GitHub Repo Creator, Multi-Harness Bundler & Release Shipper for CharterQS."""

from __future__ import annotations

import re
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "scripts"))

from pack_plugin import TARGETS, pack_target, write_deterministic_zip  # noqa: E402

DESCRIPTION = (
    "Chartered-grade Quantity Surveying & Construction Tendering Ecosystem for AI Agents "
    "(Zero-Hardcode BOQ, CAD/BIM QTO, Primavera P6 DCMA-14, RFQ, Bid Leveling & Dry Cost across 4 Role Packs)"
)
HOMEPAGE = "https://kareemsafwat.com"
TOPICS = [
    "quantity-surveying",
    "construction",
    "tendering",
    "boq",
    "cost-estimation",
    "primavera-p6",
    "bim",
    "ai-agents",
    "claude-code",
    "gemini-cli",
]

ROLES = ("contractor", "consultant", "subcontractor", "client")


def _read_version() -> str:
    txt = (REPO_ROOT / "pyproject.toml").read_text(encoding="utf-8")
    m = re.search(r'^version\s*=\s*"([^"]+)"', txt, re.MULTILINE)
    return m.group(1) if m else "0.0.1"


def build_role_bundle(role: str, out_dir: Path) -> Path:
    """Zip one role pack deterministically with POSIX '/' archive paths."""
    rdir = REPO_ROOT / role
    zpath = out_dir / f"{role}-plugin-bundle.zip"
    return write_deterministic_zip(rdir, zpath, root_prefix=role)


def run(cmd: list[str], check: bool = True) -> subprocess.CompletedProcess[str]:
    print(f"  $ {' '.join(cmd)}")
    return subprocess.run(cmd, cwd=str(REPO_ROOT), text=True, encoding="utf-8", errors="replace", check=check)


def main() -> None:
    if not shutil.which("gh"):
        print("[FAIL] GitHub CLI (`gh`) is required.")
        sys.exit(1)

    version = _read_version()
    tag = f"v{version}"

    auth_chk = subprocess.run(["gh", "auth", "status"], cwd=str(REPO_ROOT), capture_output=True, text=True, encoding="utf-8", errors="replace")
    if auth_chk.returncode != 0:
        run(["gh", "auth", "login", "--web", "-h", "github.com", "-p", "https"])

    run(["gh", "auth", "setup-git"], check=False)

    owner = subprocess.run(
        ["gh", "api", "user", "--jq", ".login"],
        cwd=str(REPO_ROOT), capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
    ).stdout.strip()
    repo_slug = sys.argv[1] if len(sys.argv) > 1 else f"{owner}/charter-qs"
    remote_url = f"https://github.com/{repo_slug}.git"

    view_chk = subprocess.run(["gh", "repo", "view", repo_slug], cwd=str(REPO_ROOT), capture_output=True, text=True, encoding="utf-8", errors="replace")
    if view_chk.returncode != 0:
        run(["gh", "repo", "create", repo_slug, "--public", "--description", DESCRIPTION, "--homepage", HOMEPAGE])
    else:
        run(["gh", "repo", "edit", repo_slug, "--visibility", "public", "--accept-visibility-change-consequences", "--description", DESCRIPTION, "--homepage", HOMEPAGE], check=False)

    topic_args: list[str] = []
    for t in TOPICS:
        topic_args.extend(["--add-topic", t])
    run(["gh", "repo", "edit", repo_slug, *topic_args], check=False)

    remotes = subprocess.run(["git", "remote"], cwd=str(REPO_ROOT), capture_output=True, text=True, encoding="utf-8", errors="replace").stdout.split()
    if "origin" not in remotes:
        run(["git", "remote", "add", "origin", remote_url])
    else:
        run(["git", "remote", "set-url", "origin", remote_url])

    revs = subprocess.run(
        ["git", "rev-list", "--reverse", "main"],
        cwd=str(REPO_ROOT), capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
    ).stdout.splitlines()

    for idx, sha in enumerate(revs, start=1):
        subj = subprocess.run(
            ["git", "log", "-1", "--format=%s", sha],
            cwd=str(REPO_ROOT), capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        ).stdout.strip()
        print(f"\n  -> [{idx}/{len(revs)}] Shipping {sha[:7]}: {subj}")
        run(["git", "push", "origin", f"{sha}:refs/heads/main"])
        time.sleep(0.5)

    run(["git", "push", "origin", tag], check=False)

    with tempfile.TemporaryDirectory() as td:
        tpath = Path(td)
        assets: list[str] = []
        for role in ROLES:
            assets.append(str(build_role_bundle(role, tpath)))
        for t in ("openai", "claude", "antigravity", "web-sandbox"):
            res = pack_target(t, out_root=tpath, role="all", build_zip=True)
            if res.get("zip_archive"):
                assets.append(str(res["zip_archive"]))

        rel_chk = subprocess.run(["gh", "release", "view", tag, "-R", repo_slug], cwd=str(REPO_ROOT), capture_output=True, text=True, encoding="utf-8", errors="replace")
        if rel_chk.returncode != 0:
            run(
                [
                    "gh", "release", "create", tag, *assets,
                    "-R", repo_slug,
                    "--title", f"CharterQS {tag} — Universal Multi-Harness 4-Role QS & Tendering Ecosystem",
                    "--notes-file", "CHANGELOG.md",
                ],
                check=False,
            )

    print(f"\n[DONE] Live repository shipped cleanly: https://github.com/{repo_slug}")


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
