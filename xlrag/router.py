"""Step 6: pick a path per question, fall back to the other path, answer with citations."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Literal, Protocol

import duckdb
from pydantic import BaseModel

from .chunks import TableCard
from .search import HybridIndex
from .sql import UnsafeSQL, guard_sql, run_sql, schema_text, value_hints

AGG = re.compile(r"\b(how (much|many)|total|sum|average|avg|mean|median|count|top \d+|top (three|five|ten)|"
                 r"most|least|highest|lowest|rank|per (month|quarter|region)|by (month|quarter|region|customer))\b", re.IGNORECASE)


MEASURE = re.compile(r"\b(revenue|sales|spend|spent|refunds?|qty|quantity|units)\b", re.IGNORECASE)
PERIOD = re.compile(r"\b(q[1-4]|quarter|month|year|fy ?\d{2,4}|ytd|jan\w*|feb\w*|mar\w*|apr\w*|may|jun\w*|"
                    r"jul\w*|aug\w*|sep\w*|oct\w*|nov\w*|dec\w*)\b", re.IGNORECASE)


class Route(BaseModel):
    path: Literal["retrieve", "sql"]
    reason: str


def route_heuristic(question: str) -> Route:
    """Cheap first pass. Good enough to start; replace with route_llm when it misroutes."""
    if AGG.search(question):
        return Route(path="sql", reason="aggregate wording")
    if MEASURE.search(question) and PERIOD.search(question):
        return Route(path="sql", reason="a measure over a period")
    return Route(path="retrieve", reason="lookup / descriptive wording")


class LLM(Protocol):
    async def sql(self, question: str, schema: str, hints: list[str]) -> str: ...
    async def answer(self, question: str, context: str) -> str: ...


class Citation(BaseModel):
    ref: str        # "orders#r20" or "sql:orders rows [8, 18]"
    sheet: str | None = None
    row: int | None = None


class Answer(BaseModel):
    answer: str
    path: Literal["retrieve", "sql"]
    fell_back: bool = False
    sql: str | None = None
    citations: list[Citation] = []


@dataclass
class Engine:
    index: HybridIndex
    con: duckdb.DuckDBPyConnection
    cards: list[TableCard]
    llm: LLM
    top_k: int = 5
    max_term_share: float = 0.5   # a hit must share a query word found in at most this share of chunks
    value_synonyms: dict[str, dict[str, str]] = field(default_factory=dict)  # column -> {phrase: cell value}
    _tables: set[str] = field(default_factory=set)

    def __post_init__(self) -> None:
        self._tables = {n for (n,) in self.con.execute("SELECT table_name FROM information_schema.tables").fetchall()}

    async def _via_sql(self, q: str) -> Answer | None:
        hints = value_hints(q, self.con, self.cards, self.index.embedder, synonyms=self.value_synonyms)
        try:
            sql = guard_sql(await self.llm.sql(q, schema_text(self.con, self.cards), hints), self._tables)
            df = run_sql(self.con, sql)
        except (UnsafeSQL, duckdb.Error):
            return None
        if df.empty:
            return None
        cites = [Citation(ref=f"sql:{sql}")]
        context = "SQL:\n" + sql + "\n\nRESULT:\n" + df.head(50).to_csv(index=False)
        return Answer(answer=await self.llm.answer(q, context), path="sql", sql=sql, citations=cites)

    async def _via_retrieval(self, q: str) -> Answer | None:
        hits = self.index.search(q, k=self.top_k)
        if not hits or not self.index.has_lexical_support(q, [c for c, _ in hits], self.max_term_share):
            return None   # "found nothing": let the engine try the other path
        context = "\n\n".join(f"<chunk id=\"{c.id}\">\n{c.text}\n</chunk>" for c, _ in hits)
        cites = [Citation(ref=c.id, sheet=c.sheet, row=c.row) for c, _ in hits]
        return Answer(answer=await self.llm.answer(q, context), path="retrieve", citations=cites)

    async def ask(self, question: str) -> Answer:
        route = route_heuristic(question)
        first, second = (self._via_sql, self._via_retrieval) if route.path == "sql" else (self._via_retrieval, self._via_sql)
        if (ans := await first(question)) is not None:
            return ans
        if (ans := await second(question)) is not None:
            return ans.model_copy(update={"fell_back": True})
        return Answer(answer="I couldn't find that in the workbook.", path=route.path, fell_back=True)
