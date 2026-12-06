#!/usr/bin/env python3
"""Regenerate ``llms-full.txt`` from its sources so it can never drift.

llms-full.txt = CLAUDE.md + llms.txt + every ``<role>/skills/<skill>/SKILL.md`` (sorted), each
skill wrapped in a ``=== <path> ===`` header. Run with ``--check`` in CI to fail on drift.
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
TARGET = REPO_ROOT / "llms-full.txt"


def _read(path: Path) -> str:
    return path.read_text(encoding="utf-8").rstrip("\n") + "\n"


def build() -> str:
    parts = [_read(REPO_ROOT / "CLAUDE.md"), _read(REPO_ROOT / "llms.txt")]
    for skill in sorted(REPO_ROOT.glob("*/skills/*/SKILL.md")):
        rel = skill.relative_to(REPO_ROOT).as_posix()
        parts.append(f"=== {rel} ===\n{_read(skill)}")
    return "\n".join(parts)


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--check", action="store_true", help="exit 1 if llms-full.txt is stale")
    args = ap.parse_args()
    content = build()
    current = TARGET.read_text(encoding="utf-8") if TARGET.exists() else ""
    if args.check:
        if current != content:
            print("[FAIL] llms-full.txt is stale: run python scripts/build_llms_full.py", file=sys.stderr)
            return 1
        print("[OK] llms-full.txt matches CLAUDE.md + llms.txt + all SKILL.md files.")
        return 0
    TARGET.write_text(content, encoding="utf-8", newline="\n")
    print(f"[OK] wrote {TARGET.name} ({content.count(chr(10))} lines)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
