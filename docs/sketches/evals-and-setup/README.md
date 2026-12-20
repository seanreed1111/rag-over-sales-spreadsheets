# Evals harness and setup sketches for the RAG-over-Excel demo

Code written and run for two documents: "RAG over Excel: Evals First" ([`docs/rag-over-excel-evals-first-build-algorithm.md`](../../rag-over-excel-evals-first-build-algorithm.md)) and "RAG over Excel: Setup Decisions, Answered in Build Order" ([`docs/rag-over-excel-setup-decisions-guide.md`](../../rag-over-excel-setup-decisions-guide.md)). **None of it is part of the reference implementation** in this repository's root; the reference code itself was not changed.

## What is here

- `evalkit/core.py`: result models, the `Eval` protocol, the results store, the regression check.
- `evalkit/slices.py`: one eval per slice of the build (s0 fixture to s8 answer quality).
- `golden/`: golden sets as JSONL. `retrieval.jsonl` and `routing.jsonl` are copied from the demo by `golden/export_golden.py`; the rest are new.
- `run_evals.py`: runs the evals, saves to `eval_results/`, compares with the baseline.
- `xlrag_cli.py`: developer CLI (Typer 0.29.5).
- `toolkit.py`, `toolkit_demo.py`: tool registry with phase-based toolsets and one error-safe dispatcher.
- `tool_sketches.py`: a copy of the `get_schema`, `lookup_values` and `read_range` sketches from the tool document, imported by `toolkit.py` and `xlrag_cli.py`.
- `api_extras.py`, `api_extras_test.py`: `/healthz`, plus `/search` and `/sql` behind `RAG_EXPOSES_DEBUG_ENDPOINTS`.
- `sample-eval-results/`: the saved results from the runs on 2026-12-20. `run-output/`: console output.

## Run it

Copy everything here into the root of a copy of this repository (next to `xlrag/`), then:

```bash
uv sync
uv add typer==0.29.5                 # only for xlrag_cli.py
uv run python run_evals.py --set-baseline
uv run python run_evals.py --fail-on-regression --tolerance 0.02
uv run python xlrag_cli.py --help
uv run python toolkit_demo.py
uv run python api_extras_test.py
```

No model key is needed; slice 8 is recorded as skipped without `RAG_ANTHROPIC_API_KEY`.

## License

MIT
