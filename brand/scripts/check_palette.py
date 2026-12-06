#!/usr/bin/env python3
"""Verify the CharterQS colour system: WCAG 2.2 contrast + colour-vision-deficiency separation.

Contrast: WCAG 2.2 relative-luminance ratio for every text/background pairing the brand uses
(SC 1.4.3 AA 4.5:1, SC 1.4.6 AAA 7:1, SC 1.4.11 non-text 3:1).

CVD: each colour is simulated for protanopia, deuteranopia and tritanopia with the
Machado, Oliveira & Fernandes (2009) matrices at severity 1.0 (applied in linear sRGB),
then compared as Euclidean distance in OKLab x 100. Targets: >= 8 (comfortable),
>= 6 floor (legal only with a second encoding such as line style, glyph or label).
Normal-vision separation must stay >= 15.

Usage:
    python brand/scripts/check_palette.py            # human-readable report
    python brand/scripts/check_palette.py --json     # machine-readable report
Exit code 1 when any hard gate fails.
"""

from __future__ import annotations

import argparse
import itertools
import json
import math
import sys
from pathlib import Path

TOKENS = json.loads((Path(__file__).resolve().parent.parent / "tokens" / "tokens.json").read_text(encoding="utf-8"))

MACHADO_2009 = {
    "protan": ((0.152286, 1.052583, -0.204868), (0.114503, 0.786281, 0.099216), (-0.003882, -0.048116, 1.051998)),
    "deutan": ((0.367322, 0.860646, -0.227968), (0.280085, 0.672501, 0.047413), (-0.011820, 0.042940, 0.968881)),
    "tritan": ((1.255528, -0.076749, -0.178779), (-0.078411, 0.930809, 0.147602), (0.004733, 0.691367, 0.303900)),
}


# ------------------------------------------------------------------ colour maths
def hex_to_rgb(h: str) -> tuple[float, float, float]:
    h = h.lstrip("#")
    return tuple(int(h[i:i + 2], 16) / 255 for i in (0, 2, 4))  # type: ignore[return-value]


def to_linear(c: float) -> float:
    return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4


def luminance(h: str) -> float:
    r, g, b = (to_linear(c) for c in hex_to_rgb(h))
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def contrast(a: str, b: str) -> float:
    la, lb = sorted((luminance(a), luminance(b)), reverse=True)
    return (la + 0.05) / (lb + 0.05)


def oklab_from_linear(r: float, g: float, b: float) -> tuple[float, float, float]:
    lc = 0.4122214708 * r + 0.5363325363 * g + 0.0514459929 * b
    mc = 0.2119034982 * r + 0.6806995451 * g + 0.1073969566 * b
    sc = 0.0883024619 * r + 0.2817188376 * g + 0.6299787005 * b
    l_, m_, s_ = (math.copysign(abs(v) ** (1 / 3), v) for v in (lc, mc, sc))
    return (
        0.2104542553 * l_ + 0.7936177850 * m_ - 0.0040720468 * s_,
        1.9779984951 * l_ - 2.4285922050 * m_ + 0.4505937099 * s_,
        0.0259040371 * l_ + 0.7827717662 * m_ - 0.8086757660 * s_,
    )


def simulate(h: str, kind: str | None) -> tuple[float, float, float]:
    lin = [to_linear(c) for c in hex_to_rgb(h)]
    if kind:
        m = MACHADO_2009[kind]
        lin = [min(1.0, max(0.0, sum(m[i][j] * lin[j] for j in range(3)))) for i in range(3)]
    return oklab_from_linear(*lin)


def delta_e(a: str, b: str, kind: str | None = None) -> float:
    return 100 * math.dist(simulate(a, kind), simulate(b, kind))


def oklch(h: str) -> tuple[float, float]:
    lab = simulate(h, None)
    return lab[0], math.hypot(lab[1], lab[2])


# ------------------------------------------------------------------ checks
def v(path: str) -> str:
    node = TOKENS
    for p in path.split("."):
        node = node[p]
    return node["$value"] if isinstance(node, dict) else node


def contrast_checks() -> list[dict]:
    rows: list[dict] = []

    def add(mode: str, fg_name: str, fg: str, bg_name: str, bg: str, need: float, rule: str) -> None:
        ratio = contrast(fg, bg)
        rows.append({"mode": mode, "fg": fg_name, "fg_hex": fg, "bg": bg_name, "bg_hex": bg,
                     "ratio": round(ratio, 2), "required": need, "rule": rule, "pass": ratio >= need})

    for mode in ("light", "dark"):
        t = {k: n["$value"] for k, n in TOKENS["theme"][mode].items() if not k.startswith("$")}
        grounds = ("bg", "surface", "subtle", "hover")
        for g in grounds:
            add(mode, "text-1", t["text-1"], g, t[g], 7.0, "AAA body text (1.4.6)")
            add(mode, "text-2", t["text-2"], g, t[g], 7.0, "AAA body text (1.4.6)")
            add(mode, "text-3", t["text-3"], g, t[g], 4.5, "AA text (1.4.3)")
            add(mode, "link", t["link"], g, t[g], 4.5, "AA text (1.4.3)")
            add(mode, "accent", t["accent"], g, t[g], 4.5, "AA text (1.4.3)")
            for sem in ("pos", "neg", "warn"):
                add(mode, sem, t[sem], g, t[g], 4.5, "AA text (1.4.3)")
        for sem in ("pos", "neg", "warn"):
            add(mode, sem, t[sem], f"{sem}-bg", t[f"{sem}-bg"], 4.5, "AA text on tint (1.4.3)")
        add(mode, "action-fg", t["action-fg"], "action", t["action"], 7.0, "AAA button label (1.4.6)")
        add(mode, "text-1", t["text-1"], "mark", t["mark"], 7.0, "AAA highlighted text (1.4.6)")
        add(mode, "focus", t["focus"], "surface", t["surface"], 3.0, "Focus indicator (1.4.11 / 2.4.13)")
        add(mode, "focus", t["focus"], "bg", t["bg"], 3.0, "Focus indicator (1.4.11 / 2.4.13)")
        add(mode, "accent-line", t["accent-line"], "surface", t["surface"], 3.0, "Non-text graphic (1.4.11)")
        add(mode, "text-3", t["text-3"], "surface", t["surface"], 3.0, "Input / control boundary (1.4.11)")
        for role, spec in TOKENS["role"].items():
            if role.startswith("$"):
                continue
            fg, bg = spec[mode]["fg"]["$value"], spec[mode]["bg"]["$value"]
            add(mode, f"role.{role}", fg, f"role.{role}-bg", bg, 4.5, "AA role chip (1.4.3)")
            for g in ("surface", "bg", "subtle"):
                add(mode, f"role.{role}", fg, g, t[g], 4.5, "AA role text (1.4.3)")
        for i, hexv in enumerate(TOKENS["dataviz"]["categorical"][mode], start=1):
            add(mode, f"viz-{i}", hexv, "surface", t["surface"], 3.0, "Chart mark vs surface (1.4.11)")
    return rows


def separation(colours: dict[str, str], pairs: str = "all") -> dict:
    names = list(colours)
    pairlist = list(itertools.combinations(names, 2)) if pairs == "all" else list(zip(names, names[1:]))
    out: dict = {"pairs": pairs, "n": len(names)}
    for kind in (None, "protan", "deutan", "tritan"):
        worst = min(pairlist, key=lambda p: delta_e(colours[p[0]], colours[p[1]], kind))
        out[kind or "normal"] = {"min_delta_e": round(delta_e(colours[worst[0]], colours[worst[1]], kind), 1),
                                 "pair": list(worst)}
    cvd_min = min(out[k]["min_delta_e"] for k in ("protan", "deutan", "tritan"))
    out["cvd_min"] = cvd_min
    out["verdict"] = ("PASS" if cvd_min >= 8 and out["normal"]["min_delta_e"] >= 15
                      else "PASS (needs 2nd encoding)" if cvd_min >= 6 and out["normal"]["min_delta_e"] >= 15
                      else "FAIL")
    return out


def cvd_checks() -> dict:
    res: dict = {}
    dv = TOKENS["dataviz"]
    for mode in ("light", "dark"):
        cat = {f"viz-{i}": h for i, h in enumerate(dv["categorical"][mode], start=1)}
        res[f"categorical.{mode}.adjacent"] = separation(cat, "adjacent")
        res[f"categorical.{mode}.first3.all"] = separation(dict(list(cat.items())[:3]), "all")
        res[f"categorical.{mode}.first4.all"] = separation(dict(list(cat.items())[:4]), "all")
        sc = {k: s[mode] for k, s in dv["scurve"].items() if not k.startswith("$") and k != "forecast"}
        res[f"scurve.{mode}.all"] = separation(sc, "all")
        roles = {r: s[mode]["fg"]["$value"] for r, s in TOKENS["role"].items() if not r.startswith("$")}
        res[f"roles.{mode}.all"] = separation(roles, "all")
        res[f"roles.{mode}.wheel-adjacent"] = separation(roles, "adjacent")
        res[f"categorical.{mode}.band"] = [
            {"slot": f"viz-{i}", "hex": h, "L": round(oklch(h)[0], 3), "C": round(oklch(h)[1], 3)}
            for i, h in enumerate(dv["categorical"][mode], start=1)
        ]
    div = {"under-1": dv["diverging"]["under"][0], "over-3": dv["diverging"]["over"][2],
           "under-2": dv["diverging"]["under"][1], "over-2": dv["diverging"]["over"][1]}
    res["diverging.poles"] = separation(div, "all")
    return res


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()
    rows = contrast_checks()
    cvd = cvd_checks()
    fails = [r for r in rows if not r["pass"]]
    # Hard CVD gates: the data-viz order (adjacent pairs), the first three slots under all pairs
    # (scatter / small multiples cap), the S-curve set and the diverging poles must pass.
    # Role colours are identity hues that ALWAYS ship with glyph + label (seven hues at text
    # contrast cannot be CVD-separable), so their gate is normal-vision separation >= 12.
    # "first4.all" is informational: it documents why all-pairs charts cap at three series.
    cvd_fail = [k for k, r in cvd.items() if isinstance(r, dict) and r.get("verdict") == "FAIL"
                and k.startswith(("categorical", "scurve", "diverging")) and "first4" not in k]
    cvd_fail += [k for k, r in cvd.items() if k.startswith("roles") and k.endswith(".all")
                 and r["normal"]["min_delta_e"] < 12]
    report = {"contrast_pairs": len(rows), "contrast_failures": fails, "contrast": rows, "cvd": cvd,
              "cvd_failures": cvd_fail, "status": "ok" if not fails and not cvd_fail else "failed"}
    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        by_rule: dict[str, list[float]] = {}
        for r in rows:
            by_rule.setdefault(f"{r['mode']:5} {r['rule']}", []).append(r["ratio"])
        print(f"WCAG 2.2 contrast: {len(rows) - len(fails)}/{len(rows)} pairs pass")
        for k, ratios in sorted(by_rule.items()):
            print(f"  {k:48} n={len(ratios):3}  min={min(ratios):5.2f}:1  max={max(ratios):5.2f}:1")
        for r in fails:
            print(f"  FAIL {r['mode']} {r['fg']} {r['fg_hex']} on {r['bg']} {r['bg_hex']}: {r['ratio']} < {r['required']}")
        print("CVD separation (OKLab dE x100, Machado 2009 severity 1.0):")
        for k, r in cvd.items():
            if isinstance(r, dict):
                verdict = r["verdict"]
                if "first4" in k:
                    verdict = f"info: {verdict} -> all-pairs charts cap at 3 series"
                elif k.startswith("roles"):
                    gate = "PASS" if r["normal"]["min_delta_e"] >= 12 else "FAIL"
                    verdict = f"{gate} normal>=12; CVD {r['cvd_min']} -> glyph + label mandatory"
                print(f"  {k:34} normal={r['normal']['min_delta_e']:5.1f} protan={r['protan']['min_delta_e']:5.1f} "
                      f"deutan={r['deutan']['min_delta_e']:5.1f} tritan={r['tritan']['min_delta_e']:5.1f}  {verdict}")
        print(f"STATUS: {report['status']}")
    sys.exit(0 if report["status"] == "ok" else 1)


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    main()
