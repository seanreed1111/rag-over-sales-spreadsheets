# xlrag-demo: RAG over Excel files, step by step

The runnable companion to the Claude Doc "RAG over Excel files: how companies do it, and how to build it in Python". One made-up workbook (Northwind Outfitters FY2026 sales) goes through six steps, from naive chunk-and-embed to a routed retrieval + DuckDB SQL service on async FastAPI.

## Tech stack at a glance

- Python 3.13, uv 0.11.32
- openpyxl 3.1.5 (parsing), python-calamine 0.10.0, pandas 3.1.2
- duckdb 2.0.1 + sqlglot 30.40.0 (locked-down SQL path)
- bm25s 0.3.17 + an offline HashEmbedder (hybrid search; swap in Voyage or Cohere in production)
- fastapi 0.168.1, pydantic-settings 2.16.4, httpx2 2.18.1

## Run it

```bash
uv sync
uv run python make_workbook.py                       # writes data/northwind_fy2026_sales.xlsx
soffice --headless --convert-to xlsx --outdir data/recalc data/northwind_fy2026_sales.xlsx
uv run python step1_naive.py      # naive baseline
uv run python step2_parse.py      # table regions, headers, formulas
uv run python step3_chunks.py     # record chunks and table cards
uv run python step4_search.py     # hybrid search with filters
uv run python step5_sql.py        # text-to-SQL over DuckDB (hand-written SQL stands in for the model)
uv run python step6_app_test.py   # FastAPI app tested in-process with a fake LLM
uv run python step7_safety.py     # prompt-injection flagging
uv run python eval_retrieval.py && uv run python eval_sql.py && uv run python eval_routing.py
```

Not run here (no API keys): `xlrag/llm.py`, `xlrag/agent.py`, `xlrag/providers.py`, and `text_to_sql()` in `xlrag/sql.py`. Settings use the `RAG_` prefix (see `xlrag/config.py`).

## License

MIT
