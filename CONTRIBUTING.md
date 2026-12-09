# Contributing to CharterQS

Contributions from Quantity Surveyors, Tendering Leads, Commercial Managers, and Construction AI Engineers are welcome!

## Repository Invariants

1. **Zero-Hardcode & EITL:** Every skill must probe documents deterministically first (`probe_tender_structure.py` or `--probe-only`) and ask one clear Engineer-in-the-Loop question at a time for genuinely ambiguous mappings or internal company parameters. Never hardcode column letters, worksheet names, currency lists, or tax rates.
2. **Python `Decimal` Does All Math:** Never allow an LLM to compute sums mentally or write static numbers where Excel formulas belong. Use `_shared/qs_core_math.py` (`Decimal` + `ROUND_HALF_UP` + `resolve_currency_decimals`) and verify `.xlsx` files via `recalculate_and_verify_xlsx`.
3. **Canonical `skills/` + Self-Contained Sync (Zero Symlinks):**
   - Edit shared engines in `_shared/` (`qs_core_math.py`, `qs_excel_engine.py`, `qs_pdf_vision.py`, `qs_schedule_engine.py`, `qs_graph_db.py`, `qs_cad_converter.py`, `schema-contract-spec.md`).
   - Edit canonical skills under `skills/<24-skills>/` (or canonical scripts, then run `uv run python scripts/sync_skills.py`), which synchronizes all vendored modules, companion CLIs, `<role>/skills/` marketplace mirrors, `CLAUDE.md` / `GEMINI.md` parity with `AGENTS.md`, and `llms.txt` / `llms-full.txt`.
4. **Full Verification Gate Before PR:**
   ```bash
   uv run python scripts/sync_skills.py --verify
   uv run python scripts/validate_repo.py
   uv run pytest -q
   uv run python scripts/run_evals_and_benchmarks.py
   uv run python evals/artificial_analysis_extreme_evals.py
   uv run python evals/brutal_adversarial_gauntlet.py
   ```
5. **Cross-Platform & Air-Gapped Resilience:** Always use `pathlib.Path`, explicit `encoding="utf-8"` / `"utf-8-sig"`, UTF-8 stdout/stderr reconfiguration for Windows `cp1252`, and graceful fallbacks when optional native binaries (`soffice`, `dwg2dxf`, `pdftoppm`) are absent.
