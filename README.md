# RAG over sales spreadsheets

A small, fully runnable Python reference for answering plain-English questions about an Excel workbook, for developers who want to see how retrieval-augmented generation (RAG) works on spreadsheets rather than on documents.

## Why this exists

Most RAG tutorials assume your knowledge lives in prose: you cut documents into chunks, embed them, and fetch the closest ones. Spreadsheets break that. A row means nothing without its column headers, headers are often merged across two rows, totals rows look like records, and questions like "what was West revenue in Q3?" need arithmetic, not a similar-looking paragraph.

This repo shows the approach teams use: parse the workbook's structure first, then answer "which / why / what did they say" questions by searching self-describing row chunks, and answer "how much / how many / top three" questions by running checked SQL over the same tables. One made-up workbook (Northwind Outdoor's FY2026 sales) goes through every step, so each idea can be run and inspected on its own.

## Tech stack at a glance

- **Python 3.13 and uv 0.11.32:** current Python, with one lock file (`uv.lock`) so every run uses the same packages.
- **openpyxl 3.1.5:** reads both the formulas and their cached values, plus merged cells and hidden sheets, which pandas alone loses.
- **pandas 3.1.2:** turns parsed tables into data frames for loading into DuckDB.
- **DuckDB 2.0.1:** an in-process SQL engine for the "how much" questions, locked down so queries can't read files or change settings.
- **sqlglot 30.40.0:** parses model-written SQL and refuses anything that isn't one read-only `SELECT` over known tables.
- **bm25s 0.3.17 plus an offline hash embedder:** hybrid keyword and vector search with no API key; the embedder sits behind a `typing.Protocol` so a real embedding model can be swapped in.
- **FastAPI 0.168.1, pydantic-settings 2.16.4, httpx2 2.18.1:** an async `/ask` endpoint, `RAG_`-prefixed settings, and an async HTTP client for the in-process app test and the provider adapters.
- **pytest 9.2.0 and ruff 0.16.9:** tests and linting, run in CI with gitleaks 8.30.1 (secret scanning) and zizmor 1.33.1 (workflow security checks).

## How it works

```mermaid
flowchart LR
    X["Excel workbook"] --> P["parse: tables, header paths,<br/>cached formula values, totals rows"]
    P --> C["row chunks + table cards"]
    P --> D["DuckDB tables<br/>(plus unpivoted copies of pivots)"]
    C --> H["hybrid search<br/>BM25 + vectors, RRF"]
    Q["question"] --> R{"router"}
    R -- "which / why / what" --> H
    R -- "how much / how many" --> S["model writes SQL<br/>sqlglot guard"] --> D
    H --> A["answer with chunk citations"]
    D --> A2["answer citing the SQL"]
```

- [`xlrag/parse.py`](xlrag/parse.py) finds table regions, rebuilds multi-row headers into paths like "Order > Revenue (USD)", and keeps totals rows out of the records.
- [`xlrag/chunks.py`](xlrag/chunks.py) writes one self-describing chunk per row and one "table card" per table.
- [`xlrag/search.py`](xlrag/search.py) fuses BM25 and vector rankings with reciprocal rank fusion and supports exact-match metadata filters.
- [`xlrag/sql.py`](xlrag/sql.py) loads tables into a locked DuckDB, finds real cell values the question probably means, and guards model SQL.
- [`xlrag/router.py`](xlrag/router.py) picks a path per question, falls back to the other path when the first finds nothing, and returns the path, fallback flag, SQL and citations.
- [`xlrag/app.py`](xlrag/app.py) builds everything once at startup and serves `POST /ask` on async FastAPI.

The step scripts (`step1_naive.py` to `step7_safety.py`) build up to this one stage at a time, from a naive chunk-and-embed baseline to the routed service. The [tutorial](docs/rag-over-excel-files-tutorial.md) walks through each step.

**In progress or not run here:**

- The model-calling parts are written but have not been run, because no API keys are used: `xlrag/llm.py` (Anthropic), `xlrag/agent.py` (an agentic tool loop), `xlrag/providers.py` (Voyage embeddings, Cohere rerank) and `text_to_sql()` in `xlrag/sql.py`. Their SDKs (`anthropic`, `cohere`) are not in the dependencies yet. The step scripts and tests use hand-written SQL and a fake model instead.
- There is no server entry point yet: `create_app()` in `xlrag/app.py` is an app factory that `step6_app_test.py` calls in-process.
- Known bugs, being fixed in a separate pull request: the agent loop doesn't catch DuckDB errors, retrieval's "found nothing" threshold lets unrelated rows through, `build_engine` never runs the prompt-injection check, and value lookup matches "Pacific Northwest" to the North region.

## Setup and usage

```bash
uv sync
uv run python make_workbook.py     # writes data/northwind_fy2026_sales.xlsx
soffice --headless --convert-to xlsx --outdir data/recalc data/northwind_fy2026_sales.xlsx   # recalculates formulas
uv run python step1_naive.py       # naive baseline
uv run python step2_parse.py       # table regions, headers, formulas
uv run python step3_chunks.py      # record chunks and table cards
uv run python step4_search.py      # hybrid search with filters
uv run python step5_sql.py         # text-to-SQL over DuckDB (hand-written SQL stands in for the model)
uv run python step6_app_test.py    # FastAPI app tested in-process with a fake model
uv run python step7_safety.py      # prompt-injection flagging
```

Both workbooks are already in `data/`, so the `make_workbook.py` and `soffice` lines are only needed to rebuild them. Settings use the `RAG_` prefix (see [`xlrag/config.py`](xlrag/config.py)); two-choice settings are booleans named for what `true` means, such as `RAG_INCLUDES_HIDDEN_SHEETS`.

## Testing and CI

```bash
uv run pytest -q
uv run python eval_retrieval.py && uv run python eval_sql.py && uv run python eval_routing.py
uv run ruff check .
```

The evals score each stage separately: retrieval hit@k on 12 questions, SQL execution accuracy against hand-computed answers on 4 questions, and routing accuracy on 16 labelled questions. One SQL question and two routing questions fail on purpose, to show the limits the tutorial discusses.

GitHub Actions ([`.github/workflows/checks.yml`](.github/workflows/checks.yml)) runs ruff, pytest, gitleaks over every commit, zizmor over the workflows, and a code-health report (warn only) on every pull request and push to `main`. Any fake secret in a test must contain `FAKEFAKEFAKE`, which [`.gitleaks.toml`](.gitleaks.toml) allows. Issues are tracked with [beads](https://github.com/gastownhall/beads) (`bd`) in `.beads/`.

## Docs

The [docs folder](docs/README.md) holds the tutorial, an end-to-end algorithm walkthrough, and a per-tool algorithm guide for the agent tools, each in Markdown and PDF.

## License

[MIT](LICENSE)
