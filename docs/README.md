# Docs for RAG over sales spreadsheets

Everything written for this project, in reading order.

| Document | What it covers |
|---|---|
| [RAG over Excel files: how companies do it, and how to build it in Python](rag-over-excel-files-tutorial.md) | The tutorial. Why naive chunking fails on spreadsheets, how teams do it today, and a step-by-step build of this repo's code from a naive baseline to a routed retrieval + DuckDB SQL service on async FastAPI. |
| [End-to-end algorithm](rag-over-excel-end-to-end-algorithm.md) | The whole pipeline as one annotated algorithm, from workbook ingest to the answer, with worked examples. |
| [Agent tool algorithms](rag-over-excel-agent-tool-algorithms.md) | A heuristic algorithm for each agent tool (`search_rows`, `run_sql`, `get_schema`, `lookup_values`, `read_range`) with worked examples. |
| [Evals first: building it with evals at every slice](rag-over-excel-evals-first-build-algorithm.md) | How to create, run and save evals at each build slice, with a regression gate, and what those evals found in the reference code. |
| [Setup decisions guide](rag-over-excel-setup-decisions-guide.md) | The setup questions answered in build order: DuckDB, BM25 plus vectors, CLI or API, giving the agent the right tools at the right time, and the FastAPI backend. |

PDF copies of all five are in [`pdf/`](pdf/). The scripts that produced the worked examples, including `tool_sketches.py` (three tools the demo does not ship), are in [`worked-example-scripts/`](worked-example-scripts/). Run them from the repository root with `PYTHONPATH=. uv run python docs/worked-example-scripts/run_tool_examples.py`.

The eval harness, golden sets, CLI, tool registry and API extras written for the last two docs are in [`sketches/evals-and-setup/`](sketches/evals-and-setup/), with their own README. **The sketches are not part of the reference implementation**; they import it and were run against it.

## About the `filepath::linenum` references

The algorithm docs point at code as `filepath::linenum`, relative to the repository root. Those line numbers match the original reference code in commit `b750c16`. Later commits may move lines; to see the code exactly as the docs describe it, open the file at that commit, for example `https://github.com/seanreed1111/rag-over-sales-spreadsheets/blob/b750c16/xlrag/agent.py`.
