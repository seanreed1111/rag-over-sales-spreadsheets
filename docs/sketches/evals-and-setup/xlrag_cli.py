"""Developer CLI over the same Engine the API serves. NOT part of the demo; sketch for the setup doc.
typer 0.29.5.

  uv run python xlrag_cli.py build                    # parse, chunk, index; write a dev DuckDB copy
  uv run python xlrag_cli.py schema [TABLE]
  uv run python xlrag_cli.py search "bent tent poles" --where region=West
  uv run python xlrag_cli.py sql "SELECT region, SUM(revenue_usd) FROM orders GROUP BY 1"
  uv run python xlrag_cli.py route "What was West revenue in Q3?"
  uv run python xlrag_cli.py ask "Which order had bent tent poles?"
"""
from __future__ import annotations

import asyncio
from functools import cache
from pathlib import Path
from typing import Annotated

import duckdb
import typer

from tool_sketches import get_schema
from xlrag.app import build_engine
from xlrag.config import Settings
from xlrag.router import Engine, route_heuristic
from xlrag.sql import UnsafeSQL, guard_sql, run_sql

app = typer.Typer(no_args_is_help=True, help="Poke at each stage of the RAG-over-Excel pipeline.")
WORKBOOK = "data/recalc/northwind_fy2026_sales.xlsx"


class EchoLLM:
    """Offline stand-in: shows what the model would be given. Swap in AnthropicLLM when a key is set."""
    async def sql(self, question, schema, hints):
        raise RuntimeError("text-to-SQL needs a model; use `xlrag sql` with your own SELECT")

    async def answer(self, question, context):
        return f"[no model] context the model would get ({len(context)} chars):\n{context[:400]}"


@cache
def engine(workbook: str = WORKBOOK) -> Engine:
    s = Settings()
    llm = EchoLLM()
    if s.anthropic_api_key:                      # real model only when the key is configured
        from xlrag.llm import AnthropicLLM
        llm = AnthropicLLM(s.anthropic_api_key.get_secret_value(), s.answer_model)
    return build_engine(workbook, llm, s)


@app.command()
def build(db: Path = Path(".xlrag/northwind.duckdb")) -> None:
    """Build everything once and save an unlocked DuckDB copy you can open in any DuckDB client."""
    e = engine()
    db.parent.mkdir(exist_ok=True)
    db.unlink(missing_ok=True)
    out = duckdb.connect(str(db))
    for t in sorted(e._tables):
        df = e.con.execute(f'SELECT * FROM "{t}"').df()
        out.register("_df", df)
        out.execute(f'CREATE TABLE "{t}" AS SELECT * FROM _df')
        out.unregister("_df")
    out.close()
    kinds = {k: sum(c.kind == k for c in e.index.chunks) for k in ("record", "table_card", "note")}
    typer.echo(f"{len(e.index.chunks)} chunks {kinds}; tables {sorted(e._tables)}; dev copy -> {db}")


@app.command()
def schema(table: Annotated[str | None, typer.Argument()] = None) -> None:
    """Table menu, or one table's columns (what the SQL model sees)."""
    typer.echo(get_schema(engine().con, engine().cards, table))


@app.command()
def search(query: str, k: int = 5, where: Annotated[list[str] | None, typer.Option(help="key=value")] = None) -> None:
    """Hybrid search, as the retrieval path runs it."""
    filt = dict(w.split("=", 1) for w in where) if where else None
    for c, s in engine().index.search(query, k=k, where=filt):
        typer.echo(f"{s:.4f}  {c.id:22} {c.text.splitlines()[-1][:80]}")


@app.command()
def sql(query: str) -> None:
    """Run your own SELECT through the same guard the model's SQL goes through."""
    e = engine()
    try:
        safe = guard_sql(query, e._tables)
        typer.echo(f"-- {safe}\n{run_sql(e.con, safe).to_string(index=False)}")
    except (UnsafeSQL, duckdb.Error) as err:
        typer.echo(f"refused: {type(err).__name__}: {str(err).splitlines()[0]}", err=True)
        raise typer.Exit(1)


@app.command()
def route(question: str) -> None:
    """Which path the heuristic router picks, and why."""
    r = route_heuristic(question)
    typer.echo(f"{r.path}  ({r.reason})")


@app.command()
def ask(question: str) -> None:
    """The whole pipeline (Engine.ask). Without a model key, prints the context instead of an answer."""
    a = asyncio.run(engine().ask(question))
    typer.echo(f"path={a.path} fell_back={a.fell_back} sql={a.sql}\ncitations={[c.ref for c in a.citations][:5]}\n{a.answer}")


if __name__ == "__main__":
    app()
