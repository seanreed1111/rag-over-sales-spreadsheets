"""Tool registry: which tools the model sees, when. NOT part of the demo; sketch for the setup doc.
Every tool is bound to the Engine built at startup, so a tool can only touch the parsed
workbook, never the file system or network."""

from __future__ import annotations

import json
from dataclasses import dataclass, field
from typing import Any, Literal, Protocol

import duckdb

from tool_sketches import OpenpyxlPair, get_schema, lookup_values, read_range
from xlrag.config import Settings
from xlrag.router import Engine
from xlrag.sql import UnsafeSQL, guard_sql, run_sql

Phase = Literal["retrieve", "sql", "agent"]


@dataclass
class ToolContext:
    phase: Phase                    # from the router, or "agent" for open-ended questions
    settings: Settings


class Tool(Protocol):
    name: str
    description: str
    input_schema: dict[str, Any]
    phases: frozenset[str]          # when the tool is offered

    def available(self, ctx: ToolContext) -> bool: ...
    def __call__(self, **kwargs: Any) -> Any: ...


@dataclass
class BoundTool:
    name: str
    description: str
    input_schema: dict[str, Any]
    phases: frozenset[str]
    fn: Any
    requires_flag: str | None = None   # a Settings boolean that must be True, e.g. "allows_code_execution"

    def available(self, ctx: ToolContext) -> bool:
        return ctx.phase in self.phases and (self.requires_flag is None or getattr(ctx.settings, self.requires_flag))

    def __call__(self, **kwargs: Any) -> Any:
        return self.fn(**kwargs)


@dataclass
class ToolRegistry:
    tools: dict[str, Tool] = field(default_factory=dict)

    def register(self, tool: Tool) -> None:
        self.tools[tool.name] = tool

    def for_request(self, ctx: ToolContext) -> list[Tool]:
        return [t for t in self.tools.values() if t.available(ctx)]

    def specs(self, tools: list[Tool]) -> list[dict[str, Any]]:
        """The `tools=` list for the Messages API (anthropic SDK)."""
        return [{"name": t.name, "description": t.description, "input_schema": t.input_schema} for t in tools]

    def dispatch(self, name: str, args: dict[str, Any], offered: list[Tool], tool_use_id: str) -> dict[str, Any]:
        """Run one tool call. Every failure goes back to the model as is_error, never up the stack."""
        allowed = {t.name: t for t in offered}
        try:
            if name not in allowed:
                raise PermissionError(f"tool {name!r} is not available in this step")
            out = allowed[name](**args)
            return {"type": "tool_result", "tool_use_id": tool_use_id, "content": json.dumps(out, default=str)}
        except (UnsafeSQL, duckdb.Error, KeyError, ValueError, PermissionError, TypeError) as e:
            return {"type": "tool_result", "tool_use_id": tool_use_id, "is_error": True,
                    "content": f"{type(e).__name__}: {str(e).splitlines()[0]}"}


def build_registry(engine: Engine, workbook_path: str) -> ToolRegistry:
    pair = OpenpyxlPair(workbook_path)

    def _search(query: str, where: dict | None = None) -> list[dict]:
        return [{"id": c.id, "text": c.text} for c, _ in engine.index.search(query, k=engine.top_k, where=where)]

    def _sql(sql: str) -> dict:
        safe = guard_sql(sql, engine._tables)
        return {"sql": safe, "rows": run_sql(engine.con, safe).head(50).to_dict("records")}

    reg = ToolRegistry()
    obj = lambda props, req: {"type": "object", "properties": props, "required": req}
    reg.register(BoundTool("search_rows", "Hybrid search over row chunks and notes.",
                           obj({"query": {"type": "string"}, "where": {"type": "object"}}, ["query"]),
                           frozenset({"retrieve", "agent"}), _search))
    reg.register(BoundTool("read_range", "Read cells (value, formula, stale flag) from a visible sheet.",
                           obj({"ref": {"type": "string"}}, ["ref"]), frozenset({"retrieve", "agent"}),
                           lambda ref: read_range(pair, ref)))
    reg.register(BoundTool("get_schema", "List tables, or one table's columns and examples.",
                           obj({"table": {"type": "string"}}, []), frozenset({"sql", "agent"}),
                           lambda table=None: get_schema(engine.con, engine.cards, table)))
    reg.register(BoundTool("lookup_values", "Find real cell values for a term before filtering in SQL.",
                           obj({"term": {"type": "string"}}, ["term"]), frozenset({"sql", "agent"}),
                           lambda term: lookup_values(term, engine.con, engine.cards, engine.index.embedder)))
    reg.register(BoundTool("run_sql", "Run one read-only DuckDB SELECT over the workbook tables.",
                           obj({"sql": {"type": "string"}}, ["sql"]), frozenset({"sql", "agent"}), _sql))
    reg.register(BoundTool("run_pandas", "Run pandas code in a sandbox (not implemented in this sketch).",
                           obj({"code": {"type": "string"}}, ["code"]), frozenset({"agent"}),
                           lambda code: (_ for _ in ()).throw(NotImplementedError()),
                           requires_flag="allows_code_execution"))
    return reg
