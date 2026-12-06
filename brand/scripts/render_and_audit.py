#!/usr/bin/env python3
"""Render every CharterQS brand surface in headless Chromium, screenshot it and audit it.

Surfaces: the tender map (demo data), brand/index.html and the social preview card.
Matrix: desktop (1440 x 900) and phone (390 x 844), light and dark, English (LTR) and Arabic (RTL).

For every state it records:
  * axe-core violations (WCAG 2.0/2.1/2.2 A + AA rule sets), when --axe points at axe.min.js
  * horizontal overflow in CSS px (must be <= 1)
  * page errors and console errors
  * every request to http(s) from the tender map (must be zero: confidential files stay local)

Usage:
    npm install axe-core   # anywhere; pass the path below
    python brand/scripts/render_and_audit.py --out /tmp/cq-shots --scale 1 --axe node_modules/axe-core/axe.min.js
    python brand/scripts/render_and_audit.py --out brand/screenshots --scale 2 --final   # curated set for the repo

Chromium: set CHARTERQS_CHROMIUM_PATH if Playwright's bundled build is not installed.
"""

from __future__ import annotations

import argparse
import json
import os
import subprocess
import shutil
import sys
import tempfile
from pathlib import Path

from playwright.sync_api import Page, sync_playwright

BRAND_DIR = Path(__file__).resolve().parent.parent
VIEWPORTS = {"desktop": (1440, 900), "phone": (390, 844)}
AXE_TAGS = ["wcag2a", "wcag2aa", "wcag21a", "wcag21aa", "wcag22aa"]

# Curated screenshot set committed to brand/screenshots (kept small on purpose).
FINAL_SET = {
    "hub-desktop-light-en-overview", "hub-desktop-dark-ar-overview", "hub-desktop-light-en-boq",
    "hub-desktop-dark-en-drawer", "hub-desktop-light-ar-versions", "hub-phone-light-ar-overview",
    "hub-phone-dark-en-boq", "brand-desktop-light-en", "brand-desktop-dark-ar", "brand-phone-light-en",
}


def run_axe(page: Page, axe_src: str | None) -> list[dict]:
    if not axe_src:
        return []
    if not page.evaluate("typeof window.axe !== 'undefined'"):
        page.add_script_tag(content=axe_src)
    res = page.evaluate("(tags) => axe.run(document, {runOnly: {type: 'tag', values: tags}, resultTypes: ['violations']})", AXE_TAGS)
    return [{"id": v["id"], "impact": v["impact"], "nodes": len(v["nodes"]), "help": v["help"],
             "targets": [n["target"] for n in v["nodes"][:5]]} for v in res["violations"]]


def overflow(page: Page) -> int:
    return int(page.evaluate("document.documentElement.scrollWidth - window.innerWidth"))


def audit_hub(browser, hub: Path, out: Path, scale: float, axe_src: str | None, final: bool) -> list[dict]:
    results = []
    for vp_name, (w, h) in VIEWPORTS.items():
        for scheme in ("light", "dark"):
            for lang in ("en", "ar"):
                ctx = browser.new_context(viewport={"width": w, "height": h}, device_scale_factor=scale, color_scheme=scheme)
                page = ctx.new_page()
                errors: list[str] = []
                remote: list[str] = []
                page.on("pageerror", lambda e, errors=errors: errors.append(str(e)))
                page.on("console", lambda m, errors=errors: errors.append(m.text) if m.type == "error" else None)
                page.on("request", lambda r, remote=remote: remote.append(r.url) if r.url.startswith("http") else None)
                page.goto(hub.as_uri())
                page.wait_for_function("document.querySelectorAll('#overview-kpis .metric-cell').length > 0")
                theme = page.evaluate("document.documentElement.getAttribute('data-theme')")
                if lang == "ar":
                    page.click("#btn-lang")
                page.wait_for_timeout(120)
                states = {"overview": None, "boq": "boq", "versions": "versions", "drawer": "drawer"}
                for state, action in states.items():
                    if action in ("boq", "versions"):
                        page.click(f'.nav-tab[data-tab="{action}"]')
                    elif action == "drawer":
                        page.click('.nav-tab[data-tab="boq"]')
                        page.focus("#boq-tbody tr.row-link")
                        page.keyboard.press("Enter")  # keyboard path, not a mouse click
                        page.wait_for_timeout(300)
                    page.wait_for_timeout(120)
                    name = f"hub-{vp_name}-{scheme}-{lang}-{state}"
                    rec = {"surface": "tender-map", "state": name, "data_theme_on_load": theme,
                           "dir": page.evaluate("document.documentElement.dir"), "overflow_px": overflow(page),
                           "axe": run_axe(page, axe_src)}
                    if state == "drawer":
                        rec["drawer_open"] = page.evaluate("document.getElementById('dossier-drawer').classList.contains('open')")
                        rec["focus_in_drawer"] = page.evaluate("document.getElementById('dossier-drawer').contains(document.activeElement)")
                        page.keyboard.press("Escape")
                        page.wait_for_timeout(250)
                        rec["focus_restored_to"] = page.evaluate("document.activeElement && document.activeElement.tagName")
                        page.keyboard.press("Enter")  # reopen for the screenshot
                        page.wait_for_timeout(300)
                    if not final or name in FINAL_SET:
                        page.screenshot(path=str(out / f"{name}.png"), full_page=False)
                    results.append(rec)
                    if action == "drawer":
                        page.keyboard.press("Escape")
                    page.click('.nav-tab[data-tab="overview"]')
                results[-1]["page_errors"] = errors
                results[-1]["remote_requests"] = remote
                ctx.close()
    return results


def audit_brand(browser, out: Path, scale: float, axe_src: str | None, final: bool) -> list[dict]:
    results = []
    page_path = BRAND_DIR / "index.html"
    for vp_name, (w, h) in VIEWPORTS.items():
        for scheme in ("light", "dark"):
            for lang in ("en", "ar"):
                ctx = browser.new_context(viewport={"width": w, "height": h}, device_scale_factor=scale, color_scheme=scheme)
                page = ctx.new_page()
                errors: list[str] = []
                page.on("pageerror", lambda e, errors=errors: errors.append(str(e)))
                page.goto(page_path.as_uri() + (f"?lang={lang}"))
                page.wait_for_load_state("networkidle")
                page.evaluate("document.fonts.ready")
                name = f"brand-{vp_name}-{scheme}-{lang}"
                results.append({"surface": "brand", "state": name, "dir": page.evaluate("document.documentElement.dir"),
                                "overflow_px": overflow(page), "axe": run_axe(page, axe_src), "page_errors": errors})
                if not final or name in FINAL_SET:
                    page.screenshot(path=str(out / f"{name}.png"), full_page=vp_name == "desktop")
                ctx.close()
    return results


def render_social(browser, axe_src: str | None) -> dict:
    ctx = browser.new_context(viewport={"width": 1280, "height": 640}, device_scale_factor=1)
    page = ctx.new_page()
    page.goto((BRAND_DIR / "social" / "social-preview.html").as_uri())
    page.wait_for_load_state("networkidle")
    page.evaluate("document.fonts.ready")
    target = BRAND_DIR / "social" / "social-preview.png"
    page.screenshot(path=str(target), clip={"x": 0, "y": 0, "width": 1280, "height": 640})
    rec = {"surface": "social", "state": "social-preview-1280x640", "overflow_px": overflow(page), "axe": run_axe(page, axe_src)}
    ctx.close()
    return rec


def shrink_pngs(folder: Path) -> None:
    """Re-encode screenshots as 256-colour palette PNGs (flat UI survives this; keeps the repo set small)."""
    try:
        from PIL import Image
    except ImportError:  # Pillow is optional; full-colour PNGs are still valid
        return
    for png in folder.glob("*.png"):
        with Image.open(png) as im:
            q = im.convert("RGB").quantize(colors=256, method=Image.Quantize.MEDIANCUT, dither=Image.Dither.NONE)
        q.save(png, optimize=True)


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--out", type=Path, required=True)
    ap.add_argument("--scale", type=float, default=1.0)
    ap.add_argument("--axe", type=Path, help="Path to axe.min.js (npm install axe-core)")
    ap.add_argument("--final", action="store_true", help="Only write the curated screenshot set")
    ap.add_argument("--surfaces", default="hub,brand,social", help="Comma list of hub, brand, social")
    args = ap.parse_args()
    args.out = args.out.resolve()
    args.out.mkdir(parents=True, exist_ok=True)
    axe_src = args.axe.read_text(encoding="utf-8") if args.axe else None

    hub = Path(tempfile.mkdtemp(prefix="charterqs-demo-")) / "demo-tender-map.html"
    subprocess.run([sys.executable, str(BRAND_DIR / "scripts" / "build_demo_hub.py"), "--out", str(hub)], check=True,
                   capture_output=True)
    with sync_playwright() as p:
        browser = p.chromium.launch(executable_path=os.environ.get("CHARTERQS_CHROMIUM_PATH") or None)
        surfaces = set(args.surfaces.split(","))
        results: list[dict] = []
        if "hub" in surfaces:
            results += audit_hub(browser, hub, args.out, args.scale, axe_src, args.final)
        if "brand" in surfaces:
            results += audit_brand(browser, args.out, args.scale, axe_src, args.final)
        if "social" in surfaces:
            results.append(render_social(browser, axe_src))
        browser.close()
    shutil.rmtree(hub.parent, ignore_errors=True)
    if args.final:
        shrink_pngs(args.out)

    summary = {
        "states": len(results),
        "axe_states_clean": sum(1 for r in results if not r["axe"]),
        "axe_violations": sorted({(v["id"], v["impact"]) for r in results for v in r["axe"]}),
        "max_overflow_px": max(r["overflow_px"] for r in results),
        "page_errors": [e for r in results for e in r.get("page_errors", [])],
        "remote_requests_from_tender_map": [u for r in results if r["surface"] == "tender-map" for u in r.get("remote_requests", [])],
        "drawer_keyboard": [{k: r[k] for k in ("state", "drawer_open", "focus_in_drawer", "focus_restored_to")}
                            for r in results if "drawer_open" in r],
    }
    # The curated set keeps only the summary next to the screenshots; exploratory runs keep every result.
    report = {"summary": summary} if args.final else {"summary": summary, "results": results}
    (args.out / ("audit-summary.json" if args.final else "_audit.json")).write_text(
        json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
