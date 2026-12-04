"""Shared fixture gate for the optional, data-heavy CharterQS benchmarks.

The real-world tender packs these benchmarks replay are large third-party files that are not
redistributed with the repository. Contributors who have not downloaded them get a clear,
actionable SKIPPED report (exit code 0) instead of a raw traceback.
"""

from __future__ import annotations

import json
import os
import sys
import tempfile
from pathlib import Path


def fixture_dir(env_var: str) -> Path | None:
    """Return the directory named by ``env_var`` if it is set, otherwise ``None``."""
    raw = os.environ.get(env_var, "").strip()
    return Path(raw).expanduser().resolve() if raw else None


def output_dir(env_var: str, label: str) -> Path:
    """Directory for generated artefacts: ``env_var`` if set, else a fresh temp folder."""
    raw = os.environ.get(env_var, "").strip()
    if raw:
        return Path(raw).expanduser().resolve()
    return Path(tempfile.mkdtemp(prefix=f"charterqs-{label}-"))


def require_fixtures(benchmark: str, requirements: dict[str, list[str]]) -> dict[str, Path]:
    """Ensure every ``{ENV_VAR: [relative paths]}`` exists, or print setup help and exit 0.

    Returns the resolved directory for each environment variable when all fixtures are present.
    """
    resolved: dict[str, Path] = {}
    problems: list[str] = []
    for env_var, rel_paths in requirements.items():
        base = fixture_dir(env_var)
        if base is None:
            problems.append(f"{env_var} is not set")
            continue
        resolved[env_var] = base
        for rel in rel_paths:
            if not (base / rel).exists():
                problems.append(f"missing {rel!r} under {env_var}")

    if problems:
        report = {
            "benchmark": benchmark,
            "status": "SKIPPED",
            "reason": "Optional real-world tender fixtures are not available on this machine.",
            "problems": problems,
            "setup": [
                "These fixtures are large third-party tender packs and are not shipped with the repo.",
                "Download them to any folder, then point the variables below at it and re-run:",
                *[f"  export {env}=/path/to/folder   # needs: {', '.join(paths)}" for env, paths in requirements.items()],
                "On Windows PowerShell use:  $env:VAR_NAME = 'C:\\path\\to\\folder'",
                "The core gates (validate_repo.py, run_evals_and_benchmarks.py, pytest, "
                "artificial_analysis_extreme_evals.py) need no external data.",
            ],
        }
        print(json.dumps(report, ensure_ascii=False, indent=2))
        sys.exit(0)
    return resolved
