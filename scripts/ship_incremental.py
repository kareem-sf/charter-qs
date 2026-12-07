#!/usr/bin/env python3
"""One-Command Senior-Dev Incremental GitHub Repo Creator & Shipper for CharterQS.

1. Verifies local `gh` authentication (opening your native browser via `gh auth login` if needed).
2. Creates the Public repository `charter-qs` (if not yet created) with description, homepage, and 10 topics.
3. Pushes every commit on `main` one-by-one in chronological order (oldest first).
4. Pushes annotated tag `v0.0.1`, packages all 4 role-pack `.zip` bundles, and publishes GitHub Release `v0.0.1`.
"""

from __future__ import annotations

import json
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
DESCRIPTION = (
    "Every figure, traced to its source: bilingual Quantity Surveying & Construction Tendering skills for AI Agents "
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


ROLES = tuple(
    str(p["source"]).strip().removeprefix("./").strip("/")
    for p in json.loads((REPO_ROOT / ".claude-plugin" / "marketplace.json").read_text(encoding="utf-8")).get("plugins", [])
)


def build_role_bundle(role: str, out_dir: Path) -> Path:
    """Zip one role pack. Archive paths always use "/" (zip spec), even when built on Windows."""
    rdir = REPO_ROOT / role
    zpath = out_dir / f"{role}-plugin-bundle.zip"
    with zipfile.ZipFile(zpath, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for f in sorted(rdir.rglob("*")):
            if f.is_file() and "__pycache__" not in f.parts and f.suffix != ".pyc":
                zf.write(f, arcname=(Path(role) / f.relative_to(rdir)).as_posix())
    return zpath


def run(cmd: list[str], check: bool = True) -> subprocess.CompletedProcess[str]:
    print(f"  $ {' '.join(cmd)}")
    return subprocess.run(cmd, cwd=str(REPO_ROOT), text=True, encoding="utf-8", errors="replace", check=check)


def main() -> None:
    if not shutil.which("gh"):
        print("[FAIL] GitHub CLI (`gh`) is required. Install via `sudo pacman -S github-cli` or `winget install GitHub.cli`.")
        sys.exit(1)

    auth_chk = subprocess.run(["gh", "auth", "status"], cwd=str(REPO_ROOT), capture_output=True, text=True, encoding="utf-8", errors="replace")
    if auth_chk.returncode != 0:
        print("[INFO] Logging into GitHub via your native local browser...")
        run(["gh", "auth", "login", "--web", "-h", "github.com", "-p", "https"])

    run(["gh", "auth", "setup-git"], check=False)

    owner = subprocess.run(
        ["gh", "api", "user", "--jq", ".login"],
        cwd=str(REPO_ROOT), capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
    ).stdout.strip()
    repo_slug = sys.argv[1] if len(sys.argv) > 1 else f"{owner}/charter-qs"
    remote_url = f"https://github.com/{repo_slug}.git"

    # 1. Create Public Repo if it does not exist yet
    view_chk = subprocess.run(["gh", "repo", "view", repo_slug], cwd=str(REPO_ROOT), capture_output=True, text=True, encoding="utf-8", errors="replace")
    if view_chk.returncode != 0:
        print(f"\n[Step 1] Creating public GitHub repository {repo_slug}...")
        run(["gh", "repo", "create", repo_slug, "--public", "--description", DESCRIPTION, "--homepage", HOMEPAGE])
    else:
        print(f"\n[Step 1] Repository {repo_slug} exists; updating metadata...")
        run(["gh", "repo", "edit", repo_slug, "--visibility", "public", "--accept-visibility-change-consequences", "--description", DESCRIPTION, "--homepage", HOMEPAGE], check=False)

    topic_args: list[str] = []
    for t in TOPICS:
        topic_args.extend(["--add-topic", t])
    run(["gh", "repo", "edit", repo_slug, *topic_args], check=False)

    # 2. Configure Git origin remote
    remotes = subprocess.run(["git", "remote"], cwd=str(REPO_ROOT), capture_output=True, text=True, encoding="utf-8", errors="replace").stdout.split()
    if "origin" not in remotes:
        run(["git", "remote", "add", "origin", remote_url])
    else:
        run(["git", "remote", "set-url", "origin", remote_url])

    # 3. Push every commit on main step-by-step, oldest first.
    revs = subprocess.run(
        ["git", "rev-list", "--reverse", "main"],
        cwd=str(REPO_ROOT), capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
    ).stdout.splitlines()

    print(f"\n[Step 2] Shipping {len(revs)} atomic Senior-Dev commits piece-by-piece to {remote_url}...")
    for idx, sha in enumerate(revs, start=1):
        subj = subprocess.run(
            ["git", "log", "-1", "--format=%s", sha],
            cwd=str(REPO_ROOT), capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
        ).stdout.strip()
        print(f"\n  -> [{idx}/{len(revs)}] Shipping {sha[:7]}: {subj}")
        run(["git", "push", "origin", f"{sha}:refs/heads/main"])
        time.sleep(1.0)

    # 4. Push v0.0.1 tag & publish Release with all 4 role-pack plugin bundles
    print("\n[Step 3] Pushing tag v0.0.1 and publishing GitHub Release assets...")
    run(["git", "push", "origin", "v0.0.1"])

    with tempfile.TemporaryDirectory() as td:
        tpath = Path(td)
        assets: list[str] = []
        for role in ROLES:
            assets.append(str(build_role_bundle(role, tpath)))

        rel_chk = subprocess.run(["gh", "release", "view", "v0.0.1", "-R", repo_slug], cwd=str(REPO_ROOT), capture_output=True, text=True, encoding="utf-8", errors="replace")
        if rel_chk.returncode != 0:
            run(
                [
                    "gh", "release", "create", "v0.0.1", *assets,
                    "-R", repo_slug,
                    "--title", "CharterQS v0.0.1 — 4-Role Construction QS & Tendering Ecosystem",
                    "--notes-file", "CHANGELOG.md",
                ],
                check=False,
            )

    print(f"\n[DONE] Live repository shipped cleanly: https://github.com/{repo_slug}")


if __name__ == "__main__":
    # Emit UTF-8 regardless of the OS console code page (e.g. cp1252 on Windows).
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
