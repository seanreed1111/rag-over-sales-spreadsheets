"""Extra endpoints on the demo's app. NOT part of the demo; sketch for the setup doc.
/ask stays the product endpoint; /search and /sql are developer endpoints that are only
mounted when RAG_EXPOSES_DEBUG_ENDPOINTS=true (False is the safe default)."""
from fastapi import FastAPI, HTTPException, Request
from pydantic import BaseModel, Field
from pydantic_settings import BaseSettings, SettingsConfigDict

import duckdb
from xlrag.app import create_app
from xlrag.sql import UnsafeSQL, guard_sql, run_sql


class ApiFlags(BaseSettings):
    model_config = SettingsConfigDict(env_prefix="RAG_", extra="ignore")
    exposes_debug_endpoints: bool = False       # RAG_EXPOSES_DEBUG_ENDPOINTS


class SearchRequest(BaseModel):
    query: str = Field(min_length=2, max_length=300)
    k: int = Field(default=5, ge=1, le=20)


class SqlRequest(BaseModel):
    sql: str = Field(min_length=6, max_length=2000)


def create_full_app(workbook: str, llm_factory) -> FastAPI:
    app = create_app(workbook, llm_factory)

    @app.get("/healthz")
    async def healthz(request: Request) -> dict:
        e = getattr(request.app.state, "engine", None)
        return {"ok": e is not None, "chunks": len(e.index.chunks) if e else 0}

    if ApiFlags().exposes_debug_endpoints:
        @app.post("/search")
        async def search(body: SearchRequest, request: Request) -> list[dict]:
            hits = request.app.state.engine.index.search(body.query, k=body.k)
            return [{"id": c.id, "score": round(s, 4), "text": c.text} for c, s in hits]

        @app.post("/sql")
        async def sql(body: SqlRequest, request: Request) -> dict:
            e = request.app.state.engine
            try:
                safe = guard_sql(body.sql, e._tables)
                return {"sql": safe, "rows": run_sql(e.con, safe).head(200).to_dict("records")}
            except (UnsafeSQL, duckdb.Error) as err:
                raise HTTPException(422, f"{type(err).__name__}: {str(err).splitlines()[0]}")
    return app
