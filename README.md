# ple-guarded-pi

Derived from the organizers' Pi + Claude Opus 5.5 template (Apache-2.0, Google LLC). Base harness and `taskbridge.py` are theirs; this entry adds:

1. `NOTE` in `harness.py`: a task-agnostic work protocol (inventory, write every deliverable early, verify from disk, state assumptions).
2. `verifykit/xlsx_audit.py`: stdlib-only workbook audit, copied to `/tmp/ple` in the task container.
3. Deliverable guard in `harness.solve`: after Pi exits, check that the file paths named in the instruction exist and are non-empty; if not (or Pi ended with no answer) and at least `PLE_RESUME_MIN_LEFT_SEC` remain, run one more Pi pass told what is missing; if Pi never answered, send an honest fallback `final_message`.

No task ids or task-specific answers are used anywhere.

## Status

- Offline tests: `python -m pytest tests -q` (9 pass; no model, no Docker).
- NOT yet run: `kit check`, `eval/run.py`, any Pi pass. `artifacts/` here is empty on purpose: it must come from `eval/run.py` run on THIS harness (the template's artifacts hash the template's files and would be rejected after any change).

## Run (from the competition repository, needs Docker + Harbor)

```bash
uv run python -m kit check ../ple-harness
uv run python eval/run.py ../ple-harness
uv run python -m kit artifacts ../ple-harness
git -C ../ple-harness add -A && git -C ../ple-harness commit -m "dev artifacts"
```

Judge model for dev scores: [fill in from your eval/run.py setup].
