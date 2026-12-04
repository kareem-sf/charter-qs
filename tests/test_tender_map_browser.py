"""Real headless-Chromium checks for the standalone Tender Map HTML hub.

Proves, in an actual browser rather than by string inspection, that:
* hostile BOQ text (case-variant ``</ScRiPt>``, ``<!--``, ``onerror``) never executes;
* both boot paths work: inline JSON and the >4.5 MB GZIP ``DecompressionStream`` path;
* the language toggle flips the document to RTL and the theme toggle to dark;
* the layout does not overflow horizontally at phone width.

Skipped automatically when Playwright or its Chromium build is not installed.
"""

from __future__ import annotations

import json
import os
import subprocess
import sys
from pathlib import Path

import pytest

from qs_graph_db import GraphNode, TenderGraphDB

playwright_sync = pytest.importorskip("playwright.sync_api")

REPO_ROOT = Path(__file__).resolve().parent.parent
RENDER_CLI = REPO_ROOT / "contractor/skills/tender-graph/scripts/render_tender_map.py"

HOSTILE = (
    "</ScRiPt ><script>window.__pwned=1</script>"
    "<!--<script>window.__pwned=2</script>-->"
    "<img src=x onerror=\"window.__pwned=3\">"
    "   بند خرسانة مسلحة ١٢٣"
)


def _launch(p):  # type: ignore[no-untyped-def]
    exe = os.environ.get("CHARTERQS_CHROMIUM_PATH") or None
    try:
        return p.chromium.launch(executable_path=exe)
    except Exception as exc:  # pragma: no cover - depends on local browser install
        pytest.skip(f"Chromium for Playwright is not installed: {exc}")


def _build_hub(tmp_path: Path, name: str, pad_nodes: int) -> tuple[Path, dict]:
    db_path = tmp_path / f"{name}.db"
    db = TenderGraphDB(db_path)
    prose = "Post-tensioned deck waterproofing membrane with elastomeric bearings. " * 22
    nodes = [
        GraphNode(
            node_id="HOSTILE:001",
            node_type="BOQ_ITEM",
            title=f"01.01: {HOSTILE}",
            body=f"Adversarial description {HOSTILE}",
            discipline="Structures",
            system_code="SYS:STRUCTURES",
            zone_or_building="Deck",
            quantity="150",
            unit="m2",
            source_file="Hostile_BOQ.xlsx",
            source_locator="R2",
            metadata={"item_code": "01.01", "raw_description": HOSTILE, "preamble": HOSTILE},
        )
    ] + [
        GraphNode(
            node_id=f"PAD:{i:05d}",
            node_type="BOQ_ITEM",
            title=f"Item {i:05d}: Precast segment type {i % 17}",
            body=f"[Deck > Span {i % 40}] {prose}",
            discipline="Structures",
            system_code="SYS:STRUCTURES",
            zone_or_building="Deck",
            quantity="12",
            unit="nr",
            source_file="Deck_BOQ.xlsx",
            source_locator=f"R{i + 2}",
        )
        for i in range(1, pad_nodes + 1)
    ]
    db.upsert_nodes(nodes)
    db.close()

    out_html = tmp_path / f"{name}.html"
    proc = subprocess.run(
        [sys.executable, str(RENDER_CLI), "--db", str(db_path), "--out", str(out_html),
         "--title", f"Hub {HOSTILE}", "--json"],
        capture_output=True, text=True, encoding="utf-8", errors="replace", check=True,
    )
    return out_html, json.loads(proc.stdout)


@pytest.mark.parametrize(("name", "pad_nodes", "expect_gzip"), [("inline", 40, False), ("gzip", 2400, True)])
def test_hub_is_xss_safe_and_boots_in_chromium(tmp_path: Path, name: str, pad_nodes: int, expect_gzip: bool) -> None:
    html_path, stats = _build_hub(tmp_path, name, pad_nodes)
    assert stats["compressed_mode"] is expect_gzip

    with playwright_sync.sync_playwright() as p:
        browser = _launch(p)
        page = browser.new_page(viewport={"width": 1280, "height": 900})
        page_errors: list[str] = []
        console_errors: list[str] = []
        page.on("pageerror", lambda e: page_errors.append(str(e)))
        page.on("console", lambda m: console_errors.append(m.text) if m.type == "error" else None)
        # Block remote web fonts so the check is hermetic and offline-safe.
        page.route("**/*", lambda route: route.abort() if route.request.url.startswith("http") else route.continue_())

        page.goto(html_path.as_uri())
        page.wait_for_function("document.querySelectorAll('#overview-kpis .metric-cell').length > 0", timeout=20000)

        assert page.evaluate("window.__pwned") is None, "injected script executed"
        assert page.evaluate("document.querySelectorAll('img[src=\"x\"]').length") == 0
        assert not page_errors, page_errors
        assert not [c for c in console_errors if "ERR_FAILED" not in c and "net::" not in c], console_errors

        page.click("#btn-lang")
        assert page.evaluate("document.documentElement.getAttribute('dir')") == "rtl"
        page.click("#btn-theme")
        assert page.evaluate("document.documentElement.getAttribute('data-theme')") == "dark"

        page.set_viewport_size({"width": 375, "height": 812})
        page.wait_for_timeout(150)
        overflow = page.evaluate("document.documentElement.scrollWidth - window.innerWidth")
        assert overflow <= 1, f"horizontal overflow of {overflow}px at phone width"
        assert page.evaluate("window.__pwned") is None
        browser.close()
