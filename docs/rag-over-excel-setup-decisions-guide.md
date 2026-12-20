# RAG over Excel: Setup Decisions, Answered in Build Order

Practical answers to the setup questions that come up when you build question answering over Excel workbooks: whether you need DuckDB and how to install it, whether you need both BM25 and vector search, what command-line tool to give yourself while building, how to give an agent the right tools at the right time, and whether everything belongs behind FastAPI. Each answer comes with a recommendation and is checked on the Northwind demo.

**Companion documents**

- [RAG over Excel: Evals First](rag-over-excel-evals-first-build-algorithm.md): how to measure each slice of the build. Several answers below rest on its numbers.
- [RAG over Excel: The End-to-End Algorithm](rag-over-excel-end-to-end-algorithm.md) and [RAG over Excel: Agent Tool Algorithms](rag-over-excel-agent-tool-algorithms.md).
- Reference implementation: this repository (the repository root is the `xlrag-demo` folder; see the [README](../README.md)). Original tutorial: [RAG over Excel files](rag-over-excel-files-tutorial.md).
- Sketch code for this document and its companion (eval harness, golden sets, CLI, tool registry, API extras, saved results): [`docs/sketches/evals-and-setup/`](sketches/evals-and-setup/), not part of the reference implementation.

## Contents

- [1. How to read this document](#1-how-to-read-this-document)
- [2. The setup order and the short answers](#2-the-setup-order-and-the-short-answers)
- [3. Set up the project](#3-set-up-the-project)
- [4. Do I need DuckDB?](#4-do-i-need-duckdb)
- [5. How to install DuckDB and check it is locked down](#5-how-to-install-duckdb-and-check-it-is-locked-down)
- [6. Do I need both BM25 and vector search?](#6-do-i-need-both-bm25-and-vector-search)
- [7. What command-line interface to set up while building](#7-what-command-line-interface-to-set-up-while-building)
- [8. How to give the agent the right tools at the right time](#8-how-to-give-the-agent-the-right-tools-at-the-right-time)
- [9. Should everything sit behind a FastAPI backend?](#9-should-everything-sit-behind-a-fastapi-backend)
- [10. The whole setup on one page](#10-the-whole-setup-on-one-page)
- [11. Dos and don'ts](#11-dos-and-donts)
- [12. What was run and what is illustrative](#12-what-was-run-and-what-is-illustrative)
- [13. Package versions](#13-package-versions)

---

## 1. How to read this document

This section explains the order of the questions and the conventions.

**Why this order.** Your questions arrived in a different order; they are answered here in the order you would hit them while building. Storage comes first, because DuckDB holds the tables everything else queries. Search comes next, because it is the other store. Then the command-line tool you use to poke at both, then the agent's tools, which sit on top of both stores. Serving comes last, because it is the outermost layer.

**Running example.** The made-up Northwind Outfitters FY2026 sales workbook (`data/northwind_fy2026_sales.xlsx` and the recalculated copy in `data/recalc/`). The [tool document's section 2](rag-over-excel-agent-tool-algorithms.md#2-the-northwind-workbook-in-one-minute) is a one-minute tour.

**Paths and labels** follow the [evals document's section 1](rag-over-excel-evals-first-build-algorithm.md#1-how-to-read-this-document):

- Demo source: `filepath::linenum` relative to the repository root (the demo root).
- Sketch source, **not in the demo**: `sketch:filepath::linenum` relative to [`docs/sketches/evals-and-setup/`](sketches/evals-and-setup/).
- ✅ **Run**: real output from 2026-12-20, around 8:10 AM EST, in a scratch copy of the demo. 🧪 **Built for this doc**: sketch code, also run. ⚠️ **Needs a model**: not run, no API key.

---

## 2. The setup order and the short answers

This section gives every answer in one line and the order to set things up, so the rest of the document can be read as reference.

| Question | Short answer | Section |
|---|---|---|
| Do I need DuckDB? | Yes, for any question that sums, counts, ranks or filters by exact values. Retrieval cannot add up 40 rows | [4](#4-do-i-need-duckdb) |
| How do I install it? | `uv add duckdb==2.0.1`. It is an in-process library: no server, no separate install | [5](#5-how-to-install-duckdb-and-check-it-is-locked-down) |
| Do I need both BM25 and vectors? | Start with both, fused; keep vectors only if your paraphrase eval shows they earn their cost | [6](#6-do-i-need-both-bm25-and-vector-search) |
| What CLI do I set up? | A small Typer CLI over the same `Engine` the API uses: `build`, `schema`, `search`, `sql`, `route`, `ask`, plus `run_evals.py` | [7](#7-what-command-line-interface-to-set-up-while-building) |
| How do tools reach the agent at the right time? | A tool registry built at startup, bound to the engine; each request gets only the tools for its phase; every tool error goes back to the model | [8](#8-how-to-give-the-agent-the-right-tools-at-the-right-time) |
| Everything behind FastAPI? | No. One core library, two thin front doors (CLI and FastAPI). Indexing, evals and the agent's tools stay in-process | [9](#9-should-everything-sit-behind-a-fastapi-backend) |

The order, starting from the simplest working piece:

```mermaid
flowchart LR
    ENV["project + uv"] --> WB["workbook -> parse -> chunks"]
    classDef new fill:#fff4d6,stroke:#c98a00
```

Each section below adds to this diagram.

---

## 3. Set up the project

This section sets up the environment the rest of the answers assume.

**Steps:**

1. Python 3.13 and uv 0.11.32. The demo pins `requires-python >= 3.13`.
2. Pin exact versions in `pyproject.toml`, as the demo does (`pyproject.toml`), and commit `uv.lock`. Evals compare runs, and a silent upgrade of bm25s or DuckDB changes scores for reasons unrelated to your code.
3. Settings come from environment variables with the `RAG_` prefix (`xlrag/config.py::10-26`). Settings with two choices are booleans named for what `true` means, with `false` as the safe default: `RAG_USES_RERANKER`, `RAG_INCLUDES_HIDDEN_SHEETS`, `RAG_ALLOWS_CODE_EXECUTION` (`xlrag/config.py::24-26`). New ones in this guide follow the same pattern.
4. API keys go in `.env` (read by pydantic-settings, `xlrag/config.py::11`), never in code. Block committed secrets with gitleaks; any fake key a test needs contains `FAKEFAKEFAKE`, and the scanner is configured to allow those.
5. If this becomes its own repository, set up beads (`bd`) for issue tracking after checking it is installed, and license the code MIT, as the demo is.

```bash
uv sync                                   # from the demo's uv.lock
uv run python make_workbook.py            # the fixture
soffice --headless --convert-to xlsx --outdir data/recalc data/northwind_fy2026_sales.xlsx
```

```mermaid
flowchart LR
    ENV["uv + pinned pyproject + .env"]:::new --> WB["workbook -> parse -> chunks"]
    classDef new fill:#fff4d6,stroke:#c98a00
```

---

## 4. Do I need DuckDB?

This section explains why a SQL engine is needed at all, then compares the realistic choices and recommends one.

**Why retrieval alone is not enough.** "What was West revenue in Q3?" needs every West order dated July to September, added up. Retrieval returns the top 5 chunks; even a perfect search cannot return all of them and add them correctly, and a model doing arithmetic over pasted rows gets it wrong. In the evals, the aggregate questions are answered by running SQL, and the result is checked against the cells: 3 of 4 right, with the one miss caused by the SQL, not the engine ([evals section 11](rag-over-excel-evals-first-build-algorithm.md#11-slice-5-the-sql-path)).

**What the SQL engine has to do here:**

1. Load pandas DataFrames straight from the parser, including an unpivoted copy of each pivot table (`xlrag/sql.py::30-47`).
2. Run in the app's own process, with no server to operate.
3. Be locked so the model's SQL cannot read files or reach the network (`xlrag/sql.py::48-49`).
4. Be fast on analytic queries (group by, sum) over many rows.

**Options, all architecturally sound:**

| Option | Fits | Costs |
|---|---|---|
| **DuckDB 2.0.1** (the demo) | In-process, loads DataFrames with `con.register` (`xlrag/sql.py::35-36`), column store built for analytics, can switch off file and network access and lock that setting | One more dependency |
| SQLite (standard library) | In-process, nothing to install | Row store; weaker date and analytic functions; no single setting that blocks file access like DuckDB's (you would write an authorizer callback); you write the type mapping yourself |
| pandas only (no SQL) | No SQL at all | The model writes pandas code, which must run in a sandbox (`RAG_ALLOWS_CODE_EXECUTION`); far harder to guard than one SELECT checked by sqlglot |
| Postgres | Many workbooks, many users, shared storage | A server to run, connection management, and a loading job |

**Recommendation: DuckDB.** It fits every requirement above, the demo's guard and lock-down already depend on it, and SQL text is something you can check with sqlglot before it runs (`xlrag/sql.py::73-94`), which arbitrary pandas code is not. Move to Postgres only if workbooks must be shared across many app instances; sqlglot parses Postgres too, so the guard needs its dialect changed rather than a rewrite.

```mermaid
flowchart LR
    ENV["uv + pinned pyproject + .env"] --> WB["workbook -> parse -> chunks"]
    WB --> DB[("DuckDB, in-process, locked")]:::new
    classDef new fill:#fff4d6,stroke:#c98a00
```

---

## 5. How to install DuckDB and check it is locked down

This section installs DuckDB, proves it works, and proves the lock-down holds.

**Install.** DuckDB for Python is one package with the engine inside it:

```bash
uv add duckdb==2.0.1        # 2.0.1 is the demo's pin and was the current release on 2026-12-20
```

There is no server, no service to start and no separate database to create. `duckdb.connect(":memory:")` (`xlrag/sql.py::31`) gives an empty database inside your process.

**Check it works.** ✅ Run:

```text
$ uv run python -c "import duckdb; print(duckdb.__version__); print(duckdb.connect().execute('SELECT 42').fetchall())"
duckdb 2.0.1
[(42,)]
```

**Check the lock-down.** After `build_duckdb`, the connection refuses to turn file access back on and refuses to read files. ✅ Run:

```text
refused: SET enable_external_access = true   -> InvalidInputException: Cannot change configuration option "enable_external_access"
refused: SELECT * FROM read_csv('/etc/passwd') -> PermissionException: Cannot access file "/etc/passwd" - file system operations are disabled
```

The order matters: `SET enable_external_access = false` first, then `SET lock_configuration = true`, so the first setting cannot be undone (`xlrag/sql.py::48-49`). Know what the lock does not do: it freezes settings, not data. ✅ Run: after the lock, registering a DataFrame and running `CREATE TABLE` still worked. What stops the model's SQL from writing is the sqlglot guard, which allows exactly one SELECT (`xlrag/sql.py::73-94`), so every model query must go through `guard_sql`.

**Seeing the tables while you build.** The app's database is in memory and locked, so you cannot open it from outside. The developer CLI in [section 7](#7-what-command-line-interface-to-set-up-while-building) writes an unlocked copy to `.xlrag/northwind.duckdb` for inspection (`sketch:xlrag_cli.py::50-65`). ✅ Run, reading it back:

```text
$ uv run python -c "import duckdb; print(duckdb.connect('.xlrag/northwind.duckdb', read_only=True).execute(
    \"SELECT region, period, value FROM regional_summary_long WHERE region='West' ORDER BY period\").fetchall())"
[('West', 'Q1', 17786.0), ('West', 'Q2', 33250.0), ('West', 'Q3', 25182.5), ('West', 'Q4', 322.5)]
```

You do not need DuckDB's standalone command-line program; `xlrag_cli.py sql` and the read-only Python connection above cover inspection. If you want it anyway, duckdb.org's installation page has it; open the copy with read-only access so you cannot change it by accident.

**Concurrency, for when it is served.** A DuckDB connection object should not be shared by several threads at once. Give each request its own cursor, `con.cursor()`, which shares the same in-memory database and keeps the lock-down. ✅ Run: a cursor refused `read_csv('/etc/passwd')` with `PermissionException`, and eight concurrent `asyncio.to_thread` calls, each with its own cursor, all returned 190,592.5.

```mermaid
flowchart LR
    ENV["uv + pinned pyproject + .env"] --> WB["workbook -> parse -> chunks"]
    WB --> DB[("DuckDB in memory, locked")]
    DB --> CUR["one cursor per request"]:::new
    DB --> DEV[(".xlrag/northwind.duckdb dev copy, read-only use")]:::new
    classDef new fill:#fff4d6,stroke:#c98a00
```

---

## 6. Do I need both BM25 and vector search?

This section answers with measurements, explains what the measurements can and cannot show, and recommends how to decide for your own data.

**What each one is good at.**

- **BM25** scores chunks by shared words, weighted so rare words count more. It is very good at exact tokens: order ids (`SO-1015`), codes (`DMG`), terms (`net-60`), names. It cannot match "storms" to "Hurricane".
- **Vector search** scores by meaning, using an embedding model. It matches paraphrases and synonyms. It is weaker on exact codes, and it always returns something, however unrelated.
- **Hybrid** runs both and fuses the two rankings with reciprocal rank fusion: each chunk scores `1 / (60 + rank)` in each list, summed (`xlrag/search.py::47-53`).

**What the evals measured on Northwind.** ✅ Run ([evals section 10](rag-over-excel-evals-first-build-algorithm.md#10-slice-4-search)):

| Ranker | 12 golden questions: hit@1 / hit@3 / MRR@10 | 6 paraphrased questions: hit@1 / hit@3 / MRR@10 |
|---|---|---|
| dense only (offline HashEmbedder) | 0.92 / 0.92 / 0.93 | 0.33 / 0.50 / 0.43 |
| BM25 only | 1.00 / 1.00 / 1.00 | 0.17 / 0.50 / 0.31 |
| hybrid | 0.92 / 1.00 / 0.96 | 0.17 / 0.50 / 0.38 |

**What this does and does not show.**

- On questions that reuse the cells' own words, **BM25 alone is best**. Spreadsheet questions often do reuse them: ids, product names, region names, codes.
- On paraphrases, **nothing here is good**, and the reason is the demo's embedder. `HashEmbedder` hashes character n-grams (`xlrag/embed.py::22-30`), so it is a fuzzy keyword matcher, not a semantic model. Its small edge on paraphrases comes from shared word fragments ("price" in "pricing"), not from meaning. These numbers cannot tell you what a real embedding model would add.
- **Neither score is a relevance signal.** The fused score did not separate off-topic questions from real ones (0.0302 to 0.0325 against a lowest real top score of 0.0325), while the raw BM25 top score did much better (0 to 1.78 for off-topic, 1.35 to 7.22 for real). See [evals finding 2](rag-over-excel-evals-first-build-algorithm.md#16-what-the-evals-found-in-the-demo).

**Options:**

| Option | When it is the right call |
|---|---|
| BM25 only | Users ask with the workbook's own vocabulary (ids, codes, names), the free-text columns are short, and your paraphrase eval shows vectors add little |
| Vectors only | Rarely right for spreadsheets: it loses exact ids and codes, which BM25 gets for free |
| Hybrid with fusion (the demo) | Free-text columns (notes, comments, descriptions) and users who describe things in their own words |
| Hybrid plus a reranker (`RAG_USES_RERANKER`) | Many candidate chunks and a measured precision problem at the top; costs a paid call per question (`xlrag/providers.py::37-44`) |

**Recommendation: keep hybrid, then let the paraphrase eval decide whether vectors stay.** Concretely:

1. Keep BM25 always. It is free, has no model call, and wins on the questions spreadsheets get most.
2. Plug a real embedding model into the `Embedder` protocol (`xlrag/embed.py::14-15`), for example `VoyageEmbedder` (`xlrag/providers.py::10-34`, ⚠️ needs a key), and rerun the search slice: `uv run python run_evals.py --slice s4_search`.
3. Grow the paraphrase set from real user questions to 50 or more.
4. Keep vectors if hybrid beats BM25 only on the paraphrase set by a margin you care about (for example hit@3 up by 0.1 or more) without losing on the golden set. Otherwise drop them and save the embedding cost and the index.
5. Whatever you choose, decide "nothing found" from a raw score, not the fused score.

```mermaid
flowchart LR
    ENV["uv + pinned pyproject + .env"] --> WB["workbook -> parse -> chunks"]
    WB --> DB[("DuckDB, locked")]
    WB --> BM["BM25 index (always)"]:::new
    WB --> VE["vector index (if the paraphrase eval says so)"]:::new
    BM --> FU["RRF fusion"]:::new
    VE --> FU
    classDef new fill:#fff4d6,stroke:#c98a00
```

---

## 7. What command-line interface to set up while building

This section recommends a developer CLI, shows it running, and explains how it relates to the API and the evals.

**What you need from it.** While building, you want to run one stage at a time without starting a server: see the tables and their columns, run a search with filters, run a SELECT through the same guard the model's SQL goes through, see which way a question routes, and run the whole pipeline. The demo's `step*.py` scripts do this with hard-coded questions; a CLI takes the question as an argument.

**Options:**

| Option | Fits | Costs |
|---|---|---|
| argparse (standard library) | No dependency; what `run_evals.py` uses | More code per subcommand; no help formatting |
| **Typer 0.29.5** | Subcommands from type-hinted functions, help text from docstrings; matches the pydantic and type-hint style of the codebase | One small dependency |
| A REPL (IPython, a notebook) | Exploring | Nothing repeatable; easy to drift from what the app does |
| Calling the API with curl | Testing the served app | Needs a running server; slow loop while you build |

**Recommendation: a Typer CLI over the same `Engine` the API uses, plus `run_evals.py` for evals.** The CLI must call the same functions as the app, never its own copies, or it will tell you the pipeline works when the app does not.

🧪 The sketch, `sketch:xlrag_cli.py` (108 lines, Typer 0.29.5):

| Command | Calls | Sketch source |
|---|---|---|
| `build` | `build_engine`, then writes the dev DuckDB copy | `sketch:xlrag_cli.py::50-65` |
| `schema [TABLE]` | `get_schema` from the tool sketches | `sketch:xlrag_cli.py::68-71` |
| `search QUERY --where k=v` | `HybridIndex.search` | `sketch:xlrag_cli.py::74-79` |
| `sql "SELECT ..."` | `guard_sql`, then `run_sql` | `sketch:xlrag_cli.py::82-90` |
| `route QUESTION` | `route_heuristic` | `sketch:xlrag_cli.py::94-97` |
| `ask QUESTION` | `Engine.ask`; with no key, an offline stand-in prints the context the model would get | `sketch:xlrag_cli.py::31-47`, `::101-104` |

The engine is built once per process and cached (`sketch:xlrag_cli.py::40-47`). It uses the real model only when `RAG_ANTHROPIC_API_KEY` is set (⚠️ not run).

**Northwind.** ✅ Run:

```text
$ uv run python xlrag_cli.py build
65 chunks {'record': 56, 'table_card': 5, 'note': 4}; tables ['account_notes', 'orders', 'regional_summary',
'regional_summary_long', 'returns_reason_codes', 'returns_return_log']; dev copy -> .xlrag/northwind.duckdb

$ uv run python xlrag_cli.py schema
account_notes: 6 rows, records, from Account Notes!A1:C7
orders: 40 rows, records, from Orders!A4:I45
regional_summary: 4 rows, pivot, from Regional Summary!A3:F8
regional_summary_long: 16 rows, long copy of pivot, from Regional Summary!A3:F8
returns_reason_codes: 4 rows, records, from Returns!A12:B16
returns_return_log: 6 rows, records, from Returns!A2:E8

$ uv run python xlrag_cli.py search 'bent tent poles'
0.0328  orders#r20             Notes: Tent poles arrived bent; replacement sent at no charge.
0.0323  orders#card            Computed columns: Order > Revenue (USD) = =F6*G6
...

$ uv run python xlrag_cli.py sql 'SELECT region, SUM(revenue_usd) AS revenue FROM orders GROUP BY 1 ORDER BY 2 DESC'
-- SELECT region, SUM(revenue_usd) AS revenue FROM orders GROUP BY 1 ORDER BY 2 DESC LIMIT 200
region  revenue
  West  76541.0
 North  57962.0
  East  39957.5
 South  16132.0

$ uv run python xlrag_cli.py sql 'DROP TABLE orders'
refused: UnsafeSQL: only SELECT allowed, got Drop

$ uv run python xlrag_cli.py route 'What was West revenue in Q3?'
sql  (a measure over a period)

$ uv run python xlrag_cli.py ask 'Which order had bent tent poles?'
path=retrieve fell_back=False sql=None
citations=['orders#r20', 'orders#card', 'orders#r23', 'orders#r8', 'orders#r32']
[no model] context the model would get (2400 chars): ...
```

**How it fits with the evals.** The CLI is for looking at one question; `run_evals.py` is for all of them ([evals section 15](rag-over-excel-evals-first-build-algorithm.md#15-the-full-run-and-the-regression-gate-in-action)). A good habit: when the CLI shows you a wrong answer, add that question to the matching golden file before fixing it.

```mermaid
flowchart LR
    WB["workbook -> parse -> chunks"] --> ENG["Engine (one core)"]:::new
    DB[("DuckDB, locked")] --> ENG
    FU["BM25 + vectors, fused"] --> ENG
    CLI["Typer CLI: build, schema, search, sql, route, ask"]:::new --> ENG
    EV["run_evals.py"]:::new --> ENG
    classDef new fill:#fff4d6,stroke:#c98a00
```

---

## 8. How to give the agent the right tools at the right time

This section shows how to decide which tools a model sees on each request, how to gate risky ones, and how to make tool failures safe.

**The problem.** The agentic variant hands the model a fixed list of two tools on every turn (`xlrag/agent.py::27-35`), and the tool code is inline in the loop (`xlrag/agent.py::50-60`). That has three weaknesses: the model sees tools that make no sense for the question (SQL tools for "what did the note say"); risky tools cannot be switched on and off by setting; and only one kind of error is caught, so the loop crashes on a bad column ([evals section 12](rag-over-excel-evals-first-build-algorithm.md#12-slice-6-routing-the-app-and-the-agent-loop)).

**The design.** 🧪 `sketch:toolkit.py` (110 lines):

1. **Tools are objects behind a protocol**, so each can be swapped and tested alone: a name, a description, an input schema, the phases in which it is offered, `available(ctx)` and a call (`sketch:toolkit.py::27-34`).
2. **Tools are bound to the engine at startup** (`sketch:toolkit.py::80-110`). A tool's code can only reach the parsed workbook, the locked DuckDB connection and the search index, never the file system, the network or the raw `.xlsx` path from the request.
3. **Each request has a phase**: `retrieve` or `sql` from the router, or `agent` for open-ended multi-step questions (`sketch:toolkit.py::21-24`). The registry returns only the tools whose phases include it (`sketch:toolkit.py::60-61`):

| Phase | Tools offered | Why |
|---|---|---|
| `retrieve` | `search_rows`, `read_range` | Text questions: find the row, then read exact cells if needed |
| `sql` | `get_schema`, `lookup_values`, `run_sql` | Number questions: see the tables, find the real spelling of a value, then query |
| `agent` | all five | Questions that need both, such as "which customers with delivery complaints spent the most?" |

4. **Risky tools need a setting as well as a phase.** `run_pandas` is offered only in the `agent` phase and only when `RAG_ALLOWS_CODE_EXECUTION=true` (`sketch:toolkit.py::106-109`, `xlrag/config.py::26`). It is a placeholder in the sketch; a real one needs a sandbox.
5. **Every call goes through one dispatcher** (`sketch:toolkit.py::67-77`). A tool that was not offered in this phase is refused, and every error (guard refusal, DuckDB error, bad argument) comes back to the model as an `is_error` result it can correct, never as an exception that ends the loop.

The five tools themselves are described step by step in the tool document: [search_rows](rag-over-excel-agent-tool-algorithms.md#4-tool-1-search_rows), [run_sql](rag-over-excel-agent-tool-algorithms.md#5-tool-2-run_sql), [get_schema](rag-over-excel-agent-tool-algorithms.md#6-tool-3-get_schema), [lookup_values](rag-over-excel-agent-tool-algorithms.md#7-tool-4-lookup_values), [read_range](rag-over-excel-agent-tool-algorithms.md#8-tool-5-read_range). What the agent must never get is in its [section 9](rag-over-excel-agent-tool-algorithms.md#9-what-the-agent-must-not-get).

**Northwind.** 🧪 ✅ Run, `sketch:toolkit_demo.py`:

```text
'Which order had bent tent poles?' -> phase retrieve: ['search_rows', 'read_range']
'What was West revenue in Q3?' -> phase sql: ['get_schema', 'lookup_values', 'run_sql']
agent phase: ['search_rows', 'read_range', 'get_schema', 'lookup_values', 'run_sql']
agent phase, RAG_ALLOWS_CODE_EXECUTION=true: [... 'run_sql', 'run_pandas']
run_sql('SELECT SUM(revenue_usd) AS total FROM orders') -> is_error=False {"sql": "... LIMIT 200", "rows": [{"total": 190592.5}]}
run_sql('SELECT SUM(revenue) FROM orders') -> is_error=True BinderException: Binder Error: Referenced column "revenue" not found ...
run_sql('DROP TABLE orders') -> is_error=True UnsafeSQL: only SELECT allowed, got Drop
search_rows('bent poles') -> is_error=True PermissionError: tool 'search_rows' is not available in this step
```

The unknown-column call that crashes the demo's loop comes back here as an error the model can fix.

**Plugging it into the agent loop.** ⚠️ Needs a model, not run. Two changes to `agent_answer` (`xlrag/agent.py::38-62`):

```python
offered = registry.for_request(ToolContext(phase, settings))      # phase from route_heuristic or "agent"
msg = await client.messages.create(model=model, max_tokens=1500, system=system,
                                   tools=registry.specs(offered), messages=messages)
...
results = [registry.dispatch(b.name, b.input, offered, b.id)
           for b in msg.content if b.type == "tool_use"]
```

**Options for "when":**

| Option | Fits | Costs |
|---|---|---|
| All tools on every turn (the demo) | Simplest | Model picks wrong tools; risky tools always visible |
| **Phase-based sets from the router (recommended)** | Matches the two-path design; cheap; deterministic | Router mistakes limit the toolset; use `agent` phase as the fallback |
| Unlock tools step by step (for example `run_sql` only after `get_schema`) | Forces a good habit | More state per conversation; the schema can go in the system prompt instead, as the demo does (`xlrag/agent.py::39-41`) |
| Let a model pick tools from a catalogue | Large tool catalogues | An extra model call per question; not needed for five tools |

**Recommendation:** phase-based toolsets chosen from the router's answer, with the `agent` phase as the fallback when the router is unsure or the first path fails; settings flags for anything risky; one dispatcher that turns every failure into an `is_error` result. Test the loop offline with a scripted client, as the evals document does ([evals section 12](rag-over-excel-evals-first-build-algorithm.md#12-slice-6-routing-the-app-and-the-agent-loop)).

```mermaid
flowchart TD
    Q["question"] --> RT{"router: phase"}
    RT -->|retrieve| T1["search_rows, read_range"]:::new
    RT -->|sql| T2["get_schema, lookup_values, run_sql"]:::new
    RT -->|agent| T3["all five (+ run_pandas if flag)"]:::new
    T1 --> DSP["dispatcher: errors -> is_error"]:::new
    T2 --> DSP
    T3 --> DSP
    DSP --> ENG["Engine: DuckDB + indexes"]
    classDef new fill:#fff4d6,stroke:#c98a00
```

---

## 9. Should everything sit behind a FastAPI backend?

This section decides what FastAPI serves and what stays out of it.

**What FastAPI is for here.** Other programs (a web page, a chat app, another service) asking questions over HTTP. The demo's app builds the engine once at startup in a lifespan handler and answers `POST /ask` (`xlrag/app.py::30-43`).

**What should not go behind it:**

| Piece | Where it belongs | Why |
|---|---|---|
| Parsing, chunking, embedding, loading DuckDB | An indexing step at startup or a separate job | Slow and run once per workbook version, not per request |
| Evals | `run_evals.py`, run in CI and by hand | They test the engine directly; going over HTTP adds failures that are not about quality. One end-to-end slice through `ASGITransport` is enough ([evals section 12](rag-over-excel-evals-first-build-algorithm.md#12-slice-6-routing-the-app-and-the-agent-loop)) |
| The agent's tools | In-process, through the registry ([section 8](#8-how-to-give-the-agent-the-right-tools-at-the-right-time)) | Calling your own API over HTTP for each tool adds latency and a second place to secure, for no gain |
| Your developer commands | The CLI ([section 7](#7-what-command-line-interface-to-set-up-while-building)) | No server needed while building |

**What goes on the API:**

- `POST /ask`: the product endpoint (demo).
- `GET /healthz`: says whether the engine finished building (🧪 `sketch:api_extras.py::30-33`).
- `POST /search` and `POST /sql`: useful for debugging a deployed app, but they let a caller run arbitrary guarded SQL, so they are only mounted when `RAG_EXPOSES_DEBUG_ENDPOINTS=true`, with `false` the default (🧪 `sketch:api_extras.py::13-15`, `::35-48`). SQL errors come back as HTTP 422, not 500.

**Northwind.** 🧪 ✅ Run, in-process with `httpx2.ASGITransport`:

```text
RAG_EXPOSES_DEBUG_ENDPOINTS=false
  GET /healthz {'ok': True, 'chunks': 65}
  POST /search 404
  POST /sql (bad column) 404
RAG_EXPOSES_DEBUG_ENDPOINTS=true
  GET /healthz {'ok': True, 'chunks': 65}
  POST /search 200 [{'id': 'orders#r20', 'score': 0.0328, 'text': 'Workbook: northwind_fy2026_sales.xlsx | ...'}]
  POST /sql (bad column) 422 {'detail': 'BinderException: Binder Error: Referenced column "revenue" not found in FROM clause!'}
```

**Async and blocking work.** The routes are `async`, but DuckDB queries and search are ordinary blocking calls. Under load, run them with `await asyncio.to_thread(...)` and give each call its own DuckDB cursor ([section 5](#5-how-to-install-duckdb-and-check-it-is-locked-down)). Model calls are already async through the SDK, and any other HTTP call the app makes uses httpx2's `AsyncClient`, kept open for the app's lifetime (`xlrag/providers.py::29-34`).

**Options:**

| Option | Fits | Costs |
|---|---|---|
| Everything behind FastAPI, including indexing, evals and tools | One entry point | Slow requests, HTTP failures in your evals, more to secure |
| **One core library, two thin front doors: CLI and FastAPI (recommended)** | Both doors call the same `Engine`; each stays small | Two entry points to keep in step, which is easy when neither has logic of its own |
| Also an MCP server (mcp 2.4.0 or fastmcp 4.2.10) exposing the same tools | Asking workbook questions from Claude Code or Claude Desktop | A third front door; only worth it if you will use it |

**Recommendation:** one core library with two thin front doors. FastAPI serves `/ask` and `/healthz`, plus the debug endpoints only behind `RAG_EXPOSES_DEBUG_ENDPOINTS`. Indexing runs at startup (or as a job once workbooks change often), evals run from `run_evals.py`, and tools stay in-process. Add an MCP server later only if you want these tools inside Claude; it would reuse the same registry.

```mermaid
flowchart LR
    CORE["Engine: parse, chunks, DuckDB, indexes, router, tool registry"]
    CLI["Typer CLI"] --> CORE
    EV["run_evals.py"] --> CORE
    API["FastAPI: /ask, /healthz"]:::new --> CORE
    DBG["/search, /sql if RAG_EXPOSES_DEBUG_ENDPOINTS"]:::new --> CORE
    MCP["MCP server (later, optional)"]:::new -.-> CORE
    classDef new fill:#fff4d6,stroke:#c98a00
```

---

## 10. The whole setup on one page

This section puts the answers together as a checklist and a final diagram.

1. `uv sync` with pinned versions; settings with the `RAG_` prefix; keys in `.env`; gitleaks on ([section 3](#3-set-up-the-project)).
2. `uv add duckdb==2.0.1`; build tables from the parser; lock the connection after loading; one cursor per request ([sections 4](#4-do-i-need-duckdb) and [5](#5-how-to-install-duckdb-and-check-it-is-locked-down)).
3. BM25 always; vectors through the `Embedder` protocol; keep them only if the paraphrase eval says so ([section 6](#6-do-i-need-both-bm25-and-vector-search)).
4. Typer CLI over the `Engine` for building; `run_evals.py` for measuring ([section 7](#7-what-command-line-interface-to-set-up-while-building), [evals section 4](rag-over-excel-evals-first-build-algorithm.md#4-the-algorithm-on-one-page)).
5. Tool registry bound to the engine; toolsets by phase; risky tools behind flags; one dispatcher ([section 8](#8-how-to-give-the-agent-the-right-tools-at-the-right-time)).
6. FastAPI for `/ask` and `/healthz`; debug endpoints behind a flag; indexing, evals and tools stay in-process ([section 9](#9-should-everything-sit-behind-a-fastapi-backend)).

```mermaid
flowchart TD
    WB["workbook"] --> PA["parse + chunks + cards"]
    PA --> DB[("DuckDB, locked")]
    PA --> IX["BM25 + vectors, fused"]
    DB --> ENG["Engine + router + tool registry"]
    IX --> ENG
    CLI["Typer CLI"] --> ENG
    EV["run_evals.py -> eval_results/"] --> ENG
    API["FastAPI /ask"] --> ENG
    ENG --> LLM["model (answers, SQL, agent)"]
```

---

## 11. Dos and don'ts

This section collects the rules behind the recommendations.

✅ **Do** use DuckDB for every question that sums, counts, ranks or filters by exact values.

✅ **Do** lock DuckDB settings: `enable_external_access = false`, then `lock_configuration = true`, and still send every model query through the SQL guard.

✅ **Do** give each concurrent request its own DuckDB cursor.

✅ **Do** keep BM25 in the search even if you add vectors; spreadsheets are full of ids and codes.

✅ **Do** decide on vectors with a paraphrase eval and a real embedding model.

✅ **Do** make the CLI and the API call the same `Engine` functions.

✅ **Do** bind tools to the engine at startup, so they can only reach parsed data.

✅ **Do** offer tools by phase and put risky ones behind a positively named boolean that defaults to `false`.

✅ **Do** return every tool error to the model as an `is_error` result.

✅ **Do** keep indexing, evals and tools out of the request path.

❌ **Don't** let a model add up rows that retrieval returned.

❌ **Don't** give the model's SQL a connection that can read files or reach the network.

❌ **Don't** judge vector search with the demo's offline `HashEmbedder`; it is lexical.

❌ **Don't** use the fused search score as a "nothing found" threshold.

❌ **Don't** let the CLI or a test reimplement a pipeline step; it will drift from the app.

❌ **Don't** show the model every tool on every turn.

❌ **Don't** mount `/sql` on a public API without the debug flag, authentication and the guard.

❌ **Don't** call your own HTTP API from inside the agent loop.

---

## 12. What was run and what is illustrative

This section lists exactly what produced the outputs above.

**✅ Run on 2026-12-20, around 8:10 AM EST, in a scratch copy of the demo** (`uv sync` from its `uv.lock`, Python 3.13.18, the shared demo unchanged): the DuckDB version and lock-down checks, the cursor and threading check, the read-back of the dev copy, and the search numbers in section 6 (from the evals harness).

**🧪 Built for this document and run, not in the demo:** `xlrag_cli.py` (Typer 0.29.5, added to the scratch copy only), `toolkit.py` and `toolkit_demo.py`, `api_extras.py` and `api_extras_test.py`. They are in [`docs/sketches/evals-and-setup/`](sketches/evals-and-setup/). `toolkit.py` and `xlrag_cli.py` import `tool_sketches.py`, the tool document's sketches, copied into the same folder.

**⚠️ Needs a model, not run:** `ask` with a real model, the agent loop with the registry plugged in, a real embedding model, the reranker, an MCP server.

**Not checked:** DuckDB's standalone command-line program; behaviour under real load; Postgres as an alternative.

---

## 13. Package versions

This section lists every package named above. Demo versions come from `pyproject.toml` and `uv.lock`; the rest were checked on PyPI on 2026-12-20.

| Package | Version | Used for |
|---|---|---|
| Python | 3.13.18 | all |
| uv | 0.11.32 | environment |
| duckdb | 2.0.1 (also current) | SQL store |
| sqlglot | 30.40.0 (30.41.0 current) | SQL guard |
| bm25s | 0.3.17 (also current) | keyword search |
| numpy | 2.5.5 | vectors |
| openpyxl | 3.1.5 | parsing, `read_range` |
| pandas | 3.1.2 | loading DuckDB |
| pydantic | 2.14.4 | models |
| pydantic-settings | 2.16.4 | `RAG_` settings |
| fastapi | 0.168.1 (0.168.3 current) | API |
| httpx2 | 2.18.1 | in-process API tests, async HTTP |
| typer | 0.29.5 | developer CLI (sketch) |
| anthropic | 2.22.0 named by the demo, 2.23.0 current | model calls (not run) |
| mcp | 2.4.0 | option considered, not used |
| fastmcp | 4.2.10 | option considered, not used |
| uvicorn | 0.58.0 | serving the app outside tests (not run) |
| LibreOffice | 24.2.7.2 | recalculating the workbook |

Code license: MIT, as in the demo README.
