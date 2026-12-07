#!/usr/bin/env python3
"""Generate brand/tokens/tokens.css from brand/tokens/tokens.json (the single source of truth).

Light values live on :root. Dark values apply when the OS prefers dark (unless the page is
stamped data-theme="light") and whenever the page is stamped data-theme="dark", so a theme
toggle wins in both directions.

Usage:
    python brand/scripts/build_tokens.py          # write tokens.css
    python brand/scripts/build_tokens.py --check  # exit 1 if tokens.css is stale
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

TOKENS_DIR = Path(__file__).resolve().parent.parent / "tokens"


def _val(node: dict) -> str:
    return node["$value"]


def _stack(names: list[str]) -> str:
    return ", ".join(f'"{n}"' if " " in n else n for n in names)


def render(tokens: dict) -> str:
    core: list[str] = []
    for ramp in ("navy", "brass", "paper", "slate"):
        for step, node in tokens["color"][ramp].items():
            if step.startswith("$"):
                continue
            core.append(f"  --cq-{ramp}-{step}: {_val(node)};")
    for fam, node in tokens["font"].items():
        if not fam.startswith("$"):
            core.append(f"  --cq-font-{fam}: {_stack(_val(node))};")
    for group in ("size", "radius", "space"):
        for k, node in tokens[group].items():
            if not k.startswith("$"):
                core.append(f"  --cq-{group}-{k}: {_val(node)};")

    def theme_block(mode: str) -> list[str]:
        out = [f"  color-scheme: {mode};"]
        for k, node in tokens["theme"][mode].items():
            if not k.startswith("$"):
                out.append(f"  --cq-{k}: {_val(node)};")
        for role, spec in tokens["role"].items():
            if role.startswith("$"):
                continue
            out.append(f"  --cq-role-{role}: {_val(spec[mode]['fg'])};")
            out.append(f"  --cq-role-{role}-bg: {_val(spec[mode]['bg'])};")
        for i, hexv in enumerate(tokens["dataviz"]["categorical"][mode], start=1):
            out.append(f"  --cq-viz-{i}: {hexv};")
        out.append(f"  --cq-viz-mid: {tokens['dataviz']['diverging']['mid'][mode]};")
        return out

    light, dark = theme_block("light"), theme_block("dark")
    seq = [f"  --cq-seq-{i}: {h};" for i, h in enumerate(tokens["dataviz"]["sequential"]["steps"], start=1)]
    div = [f"  --cq-div-under-{i}: {h};" for i, h in enumerate(tokens["dataviz"]["diverging"]["under"], start=1)]
    div += [f"  --cq-div-over-{i}: {h};" for i, h in enumerate(tokens["dataviz"]["diverging"]["over"], start=1)]
    lines = [
        "/* CharterQS design tokens. GENERATED from tokens.json by brand/scripts/build_tokens.py: do not edit by hand. */",
        ":root {",
        *core,
        *seq,
        *div,
        *light,
        "}",
        "@media (prefers-color-scheme: dark) {",
        '  :root:where(:not([data-theme="light"])) {',
        *("  " + ln for ln in dark),
        "  }",
        "}",
        ':root[data-theme="dark"] {',
        *dark,
        "}",
        "",
    ]
    return "\n".join(lines)


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--check", action="store_true")
    args = ap.parse_args()
    css = render(json.loads((TOKENS_DIR / "tokens.json").read_text(encoding="utf-8")))
    target = TOKENS_DIR / "tokens.css"
    if args.check:
        if not target.exists() or target.read_text(encoding="utf-8") != css:
            print("[FAIL] brand/tokens/tokens.css is stale; run brand/scripts/build_tokens.py", file=sys.stderr)
            sys.exit(1)
        print("[OK] tokens.css is in sync with tokens.json")
        return
    target.write_text(css, encoding="utf-8")
    print(f"[OK] wrote {target}")


if __name__ == "__main__":
    main()
