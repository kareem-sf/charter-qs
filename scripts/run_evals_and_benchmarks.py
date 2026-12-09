#!/usr/bin/env python3
"""CharterQS 3-Tier Evaluation, Routing Collision & 200GB-Scale Streaming Benchmark Suite.

Runs:
1. Tier 1: Structural Spec, Sync, CLI Startup, Multi-Harness Manifest & Version Parity Validation
2. Tier 2: Deterministic Stemmed TF-IDF Skill Routing Accuracy (22 Cross-Role Cases) & Pairwise Collision Check
3. Tier 3: High-Scale Streaming Benchmark (25,000 Knowledge Graph Nodes + 100 MB Streaming SHA-256 + 3-Round Warm Median FTS5 Latency + Peak RAM Audit)
   AND generates a rich Demo Visual Tender Knowledge Base (`tender-map.html`)!
"""

from __future__ import annotations

import json
import math
import re
import statistics
import sys
import tempfile
import time
import tracemalloc
from collections import Counter
from pathlib import Path

import yaml

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT / "_shared"))
sys.path.insert(0, str(REPO_ROOT / "scripts"))

from qs_graph_db import GraphEdge, GraphNode, TenderGraphDB, compute_file_sha256  # noqa: E402
from validate_repo import validate_all  # noqa: E402

STOP_WORDS = {
    "the", "and", "for", "with", "from", "this", "that", "when", "use", "into", "over",
    "any", "all", "are", "is", "in", "on", "to", "of", "or", "a", "an", "by", "as",
}


def tokenize(text: str) -> list[str]:
    words = re.findall(r"[a-z0-9\u0600-\u06FF]+", text.lower())
    stemmed: list[str] = []
    for w in words:
        if w in STOP_WORDS or len(w) <= 1:
            continue
        for suf in ("ing", "tion", "ions", "ed", "es", "s"):
            if len(w) > 5 and w.endswith(suf):
                w = w[: -len(suf)]
                break
        stemmed.append(w)
    return stemmed


def run_routing_evals() -> dict[str, object]:
    docs: dict[str, list[str]] = {}
    descriptions_only: dict[str, list[str]] = {}

    canonical_root = REPO_ROOT / "skills"
    if canonical_root.is_dir():
        all_sdirs = [
            sdir
            for sdir in sorted(canonical_root.iterdir())
            if sdir.is_dir() and (sdir / "SKILL.md").exists()
        ]
    else:
        all_sdirs = [
            sdir
            for role in ("contractor", "consultant", "subcontractor", "client")
            for sdir in sorted((REPO_ROOT / role / "skills").iterdir())
            if sdir.is_dir() and (sdir / "SKILL.md").exists()
        ]
    for sdir in all_sdirs:
        raw = (sdir / "SKILL.md").read_text(encoding="utf-8-sig")
        parts = raw.split("---\n", 2)
        fm = yaml.safe_load(parts[1])
        desc = fm["description"]
        headers = " ".join(line for line in parts[2].splitlines() if line.startswith("#"))
        docs[sdir.name] = tokenize(f"{sdir.name.replace('-', ' ')} {desc} {headers}")
        descriptions_only[sdir.name] = tokenize(desc)

    n_docs = len(docs)
    df: Counter[str] = Counter()
    for toks in docs.values():
        for t in set(toks):
            df[t] += 1

    def tfidf_vec(toks: list[str]) -> dict[str, float]:
        tf = Counter(toks)
        vec = {t: (cnt / max(1, len(toks))) * (math.log((n_docs + 1) / (df[t] + 1)) + 1.0) for t, cnt in tf.items()}
        norm = math.sqrt(sum(v * v for v in vec.values())) or 1.0
        return {t: v / norm for t, v in vec.items()}

    def cosine(v1: dict[str, float], v2: dict[str, float]) -> float:
        return sum(val * v2.get(k, 0.0) for k, val in v1.items())

    skill_vecs = {k: tfidf_vec(v) for k, v in docs.items()}
    desc_vecs = {k: tfidf_vec(v) for k, v in descriptions_only.items()}

    max_pair_sim = 0.0
    max_pair = ("", "")
    names = sorted(desc_vecs.keys())
    for i in range(len(names)):
        for j in range(i + 1, len(names)):
            sim = cosine(desc_vecs[names[i]], desc_vecs[names[j]])
            if sim > max_pair_sim:
                max_pair_sim = sim
                max_pair = (names[i], names[j])

    cases = json.loads((REPO_ROOT / "evals" / "routing_cases.json").read_text(encoding="utf-8"))["routing_eval_cases"]
    passed = 0
    details: list[dict[str, object]] = []
    for c in cases:
        qvec = tfidf_vec(tokenize(c["prompt"]))
        ranked = sorted(skill_vecs.keys(), key=lambda k: cosine(qvec, skill_vecs[k]), reverse=True)
        top1 = ranked[0]
        top2 = ranked[:2]
        hit = top1 in c["expected_top_skills"] or any(x in c["expected_top_skills"] for x in top2)
        if hit:
            passed += 1
        details.append({"id": c["id"], "top_predicted": top2, "expected": c["expected_top_skills"], "hit": hit})

    acc_pct = round(100.0 * passed / len(cases), 1)
    return {
        "cases_total": len(cases),
        "cases_passed": passed,
        "top2_routing_accuracy_pct": acc_pct,
        "max_description_pairwise_similarity": round(max_pair_sim, 3),
        "closest_skill_pair": list(max_pair),
        "collision_gate_passed": max_pair_sim < 0.75,
        "case_details": details,
    }


def run_scale_benchmarks() -> dict[str, object]:
    with tempfile.TemporaryDirectory() as tmp:
        tpath = Path(tmp)

        big_file = tpath / "mega_model_100mb.ifc"
        chunk = b"0" * (1024 * 1024)
        with big_file.open("wb") as fh:
            for _ in range(100):
                fh.write(chunk)

        tracemalloc.start()
        t0 = time.perf_counter()
        sha = compute_file_sha256(big_file)
        hash_ms = round((time.perf_counter() - t0) * 1000, 2)
        _, peak_hash_bytes = tracemalloc.get_traced_memory()
        tracemalloc.stop()

        db_path = tpath / "scale_bench.db"
        tracemalloc.start()
        t1 = time.perf_counter()
        db = TenderGraphDB(db_path)

        def gen_nodes():
            for i in range(1, 25001):
                yield GraphNode(
                    node_id=f"BOQ-MEGA-R{i:06d}",
                    node_type="BOQ_ITEM",
                    title=f"09.{i:05d}: Supply and install acoustic partition / chilled water pipework zone {i % 40}",
                    body="Measured net per RICS NRM2 / POMI including accessories, hangers, firestopping, and testing",
                    discipline="MEP" if i % 2 == 0 else "Architectural",
                    package_code=f"WP-{(i % 12) + 1:02d}",
                    quantity="150.00",
                    unit="m2",
                    unit_rate="185.50",
                    total_amount="27825.00",
                    source_file="Mega_Hospital_BOQ.xlsx",
                    source_locator=f"Bill_{(i % 10) + 1}!R{i}",
                )

        def gen_edges():
            for i in range(1, 25001):
                yield GraphEdge(
                    source_id=f"BOQ-MEGA-R{i:06d}",
                    target_id=f"SPEC:09 51 {(i % 90) + 10:02d}",
                    edge_type="SPECIFIES",
                    reason="Explicit CSI spec code match",
                )

        db.upsert_nodes(gen_nodes())
        db.upsert_edges(gen_edges())
        ingest_25k_sec = round(time.perf_counter() - t1, 3)

        # Warm cache once + measure median over 3 warm rounds for CI noise immunity
        db.search_fts("chilled water firestopping zone 14", limit=25)
        round_latencies: list[float] = []
        hits: list[dict[str, object]] = []
        for _ in range(3):
            t2 = time.perf_counter()
            hits = db.search_fts("chilled water firestopping zone 14", limit=25)
            round_latencies.append((time.perf_counter() - t2) * 1000.0)
        fts_query_ms = round(statistics.median(round_latencies), 3)
        _, peak_db_bytes = tracemalloc.get_traced_memory()
        tracemalloc.stop()
        db.close()

        return {
            "streaming_100mb_sha256_ms": hash_ms,
            "streaming_100mb_peak_ram_mb": round(peak_hash_bytes / (1024 * 1024), 3),
            "sqlite_fts5_25000_nodes_and_25000_edges_ingest_sec": ingest_25k_sec,
            "sqlite_fts5_bm25_query_latency_ms": fts_query_ms,
            "sqlite_25k_peak_python_ram_mb": round(peak_db_bytes / (1024 * 1024), 2),
            "fts_hits_returned": len(hits),
            "sha256_verified_prefix": sha[:12],
        }


def build_showcase_demo_html(out_html: Path) -> dict[str, object]:
    """Generate a bilingual interactive demo tender-map.html for immediate verification."""
    import subprocess

    with tempfile.TemporaryDirectory() as tmp:
        db_path = Path(tmp) / "demo_tender.db"
        db = TenderGraphDB(db_path)

        nodes = [
            GraphNode(node_id="CLAUSE:ITT-P05", node_type="CONTRACT_CLAUSE", title="شروط العطاء: ضمان ابتدائي 2% | دفعة مقدمة 0% | غرامة 10%", body="Lump Sum Fixed Price Contract (FIDIC Red Book Amended). Payment cycle 60 days.", discipline="Commercial", system_code="SYS:COMMERCIAL", tracking_stage="VERIFIED", source_file="01_ITT_Conditions.pdf", source_locator="Page 5"),
            GraphNode(node_id="SPEC:09 51 00", node_type="SPEC_SECTION", title="Spec 09 51 00 - Acoustical Ceilings (19mm Mineral Fiber)", body="Minimum NRC 0.70, CAC 35, RH 95%, fire class A. Approved Makes: Armstrong, USG, Knauf.", discipline="Architectural", system_code="SYS:ARCHITECTURAL", package_code="WP-09", tracking_stage="VERIFIED", source_file="02_Technical_Specs.pdf", source_locator="Page 214"),
            GraphNode(node_id="SPEC:23 00 00", node_type="SPEC_SECTION", title="Spec 23 00 00 - HVAC Chilled Water & GI Ductwork", body="Chilled water FCUs with PICV valves and Eurovent certification.", discipline="MEP", system_code="SYS:MEP", package_code="WP-23", tracking_stage="VERIFIED", source_file="02_Technical_Specs.pdf", source_locator="Page 410"),
            GraphNode(node_id="DRW:A-201", node_type="DRAWING", title="CAD Drawing A-201 - Reflected Ceiling Plan (Clinic Wing)", body="Layers: A-CLNG, A-LIGHT, A-DIFF. Polygon Net Area = 1,450.00 m2. Note calls for Metal Baffle in Corridor!", discipline="Architectural", system_code="SYS:ARCHITECTURAL", package_code="WP-09", tracking_stage="VERIFIED", quantity="1450.00", unit="m2", source_file="A-201_RCP.dxf", source_locator="Modelspace"),
            GraphNode(node_id="PKG:WP-09", node_type="PACKAGE", title="WP-09: Ceilings & Drywall", body="Split Strategy: Material RFQ to Armstrong/Knauf; Installation via In-House Gang.", discipline="Architectural", system_code="SYS:ARCHITECTURAL", package_code="WP-09", tracking_stage="QUOTED", total_amount="305490.00", confidence_mode="ENGINEER_CONFIRMED", source_file="Master_Procurement_Schedule.xlsx", source_locator="WP-09"),
            GraphNode(node_id="PKG:WP-23", node_type="PACKAGE", title="WP-23: HVAC Complete Works", body="Full Supply, Install, Testing & Commissioning Back-to-Back.", discipline="MEP", system_code="SYS:MEP", package_code="WP-23", tracking_stage="QUOTED", total_amount="288600.00", confidence_mode="ENGINEER_CONFIRMED", source_file="Master_Procurement_Schedule.xlsx", source_locator="WP-23"),
            GraphNode(node_id="BOQ-ARCH-0101", node_type="BOQ_ITEM", title="09.01: توريد وتركيب أسقف معلقة أكوستيك 60×60 سم", body="[Suspended Ceilings] Supply & install 600x600mm mineral fiber ceiling per Spec 09 51 00 & Drw A-201.", discipline="Architectural", system_code="SYS:ARCHITECTURAL", zone_or_building="Bill_02_Arch", package_code="WP-09", tracking_stage="PRICED_DRY_COST", quantity="1450.00", unit="m2", unit_rate="112.40", total_amount="162980.00", status_flag="RFI_CONFLICT", source_file="01_Client_BOQ.xlsx", source_locator="Bill_02_Arch!R0014"),
            GraphNode(node_id="BOQ-MEP-0201", node_type="BOQ_ITEM", title="23.01: وحدات ملف ومروحة مياه مبردة Chilled Water FCU 3.5 TR", body="[HVAC] Supply, install, test & commission FCU 3.5 TR complete with valve package.", discipline="MEP", system_code="SYS:MEP", zone_or_building="Bill_03_MEP", package_code="WP-23", tracking_stage="QUOTED", quantity="18.00", unit="Nr", unit_rate="8900.00", total_amount="160200.00", source_file="01_Client_BOQ.xlsx", source_locator="Bill_03_MEP!R0008"),
            GraphNode(node_id="RFI:RFI-001", node_type="RFI", title="RFI-001: تعارض بلاطات منرال فايبر بالمقيسة مع شرائح ألمنيوم بلوحة A-201", body="BOQ Item 09.01 specifies mineral fiber tiles, whereas RCP A-201 calls for Linear Metal Baffle.", discipline="Architectural", system_code="SYS:ARCHITECTURAL", package_code="WP-09", status_flag="RFI_CONFLICT", source_file="Consultant_RFI_Log.xlsx", source_locator="RFI-001"),
        ]
        edges = [
            GraphEdge("BOQ-ARCH-0101", "SPEC:09 51 00", "SPECIFIES", "BOQ cites Section 09 51 00"),
            GraphEdge("BOQ-ARCH-0101", "DRW:A-201", "DRAWN_ON", "Reflected Ceiling Plan A-201"),
            GraphEdge("BOQ-ARCH-0101", "PKG:WP-09", "BELONGS_TO_PACKAGE", "Assigned to WP-09"),
            GraphEdge("RFI:RFI-001", "BOQ-ARCH-0101", "CONFLICTS_WITH", "Mineral fiber vs Metal Baffle"),
            GraphEdge("BOQ-MEP-0201", "SPEC:23 00 00", "SPECIFIES", "HVAC Spec Section 23 00 00"),
            GraphEdge("BOQ-MEP-0201", "PKG:WP-23", "BELONGS_TO_PACKAGE", "Assigned to WP-23"),
        ]
        db.upsert_revision("REV-00", "Initial Tender Baseline", files_added=4)
        db.upsert_nodes(nodes)
        db.upsert_edges(edges)
        db.record_eitl_decision("tender-brief", "final_verdict", "Go/No-Go Review", "CONDITIONAL GO (80/100)")
        db.close()

        canonical_render = REPO_ROOT / "skills" / "tender-graph" / "scripts" / "render_tender_map.py"
        render_script = canonical_render if canonical_render.exists() else REPO_ROOT / "contractor" / "skills" / "tender-graph" / "scripts" / "render_tender_map.py"
        proc = subprocess.run(
            [
                sys.executable,
                str(render_script),
                "--db",
                str(db_path),
                "--out",
                str(out_html),
                "--title",
                "Riyadh Medical Clinic - Demo Project Hub",
                "--json",
            ],
            capture_output=True,
            text=True, encoding="utf-8", errors="replace",
            check=True,
        )
        return json.loads(proc.stdout)


def main() -> None:
    t_start = time.perf_counter()
    tier1 = validate_all()
    tier2 = run_routing_evals()
    tier3 = run_scale_benchmarks()

    with tempfile.TemporaryDirectory() as demo_tmp:
        demo_info = build_showcase_demo_html(Path(demo_tmp) / "tender-map-demo.html")

    summary = {
        "total_suite_wall_time_sec": round(time.perf_counter() - t_start, 2),
        "tier1_structural_validation": {
            "status": tier1["status"],
            "skills_validated": tier1["skills_validated"],
            "errors_count": len(tier1["errors"]),
        },
        "tier2_routing_and_collision_evals": {
            "cases_passed": f"{tier2['cases_passed']}/{tier2['cases_total']}",
            "top2_accuracy_pct": tier2["top2_routing_accuracy_pct"],
            "max_pairwise_similarity": tier2["max_description_pairwise_similarity"],
            "closest_pair": tier2["closest_skill_pair"],
            "collision_gate_passed": tier2["collision_gate_passed"],
        },
        "tier3_200gb_architecture_benchmarks": tier3,
        "live_demo_map": demo_info,
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    if (
        tier1["status"] != "ok"
        or not tier2["collision_gate_passed"]
        or tier2["top2_routing_accuracy_pct"] < 90.0
        or float(tier3["sqlite_fts5_bm25_query_latency_ms"]) > 50.0
    ):
        sys.exit(1)


if __name__ == "__main__":
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, "reconfigure"):
            _stream.reconfigure(encoding="utf-8", errors="replace")
    main()
