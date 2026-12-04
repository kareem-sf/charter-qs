## Summary
- 

## Verification Checklist
- [ ] Zero hardcoded column names, unit lists, or language-specific regexes in `_shared/` or `skills/`
- [ ] `python scripts/sync_skills.py && python scripts/validate_repo.py` passes (`24/24` skills)
- [ ] `pytest -q` and `python evals/artificial_analysis_extreme_evals.py` pass (`100%`)
