# Contributing to CharterQS

Contributions from Quantity Surveyors, Tendering Leads, Commercial Managers, and Construction AI Engineers are welcome!

## Repository Invariants

1. **Zero-Assumption & EITL:** Every skill must inspect documents deterministically first and ask one clear Engineer-in-the-Loop question at a time for missing or internal company facts.
2. **Python Does All Math:** Never allow an LLM to compute sums or write static numbers where Excel formulas belong. Use `Decimal` in Python and verify `.xlsx` files via `recalc_and_validate_xlsx.py`.
3. **Self-Contained Skills (No Symlinks):** Edit shared Python helpers in `_shared/`, then run `python3 scripts/sync_skills.py` before committing so Windows users and single-skill installers receive real files.
4. **Validation Before PR:**
   ```bash
   python3 scripts/sync_skills.py --verify
   python3 scripts/validate_repo.py
   python3 -m pytest -q
   python3 scripts/run_evals_and_benchmarks.py
   python3 evals/artificial_analysis_extreme_evals.py
   ```
   CI runs the same gates on Linux (Python 3.11 and 3.12) and Windows (Python 3.12). `sync_skills.py --verify` fails if any vendored copy drifts from `_shared/`, so always run `python3 scripts/sync_skills.py` after editing a shared module.
5. **Money Is Decimal, Rounding Is Explicit:** Use `Decimal` with `quantize(..., rounding=ROUND_HALF_UP)` for every amount and percentage. Convert to `float` only when writing a finished value into an Excel cell, and embed percentages in formulas as exact decimal text (`f"{pct:f}"`).
6. **Cross-Platform I/O:** Use `pathlib.Path`, pass `encoding="utf-8"` (or `"utf-8-sig"` for user files) to every text read and write and to `subprocess.run(..., text=True)`, and keep CLI entry points emitting UTF-8 so Arabic output survives a Windows cp1252 console.
