"""Async FastAPI service: build the index once at startup, answer on POST /ask."""

import logging
from collections.abc import Callable
from contextlib import asynccontextmanager
from pathlib import Path

from fastapi import FastAPI, Request
from pydantic import BaseModel, Field

from .chunks import build_chunks
from .config import Settings
from .embed import HashEmbedder
from .parse import parse_workbook
from .router import LLM, Answer, Engine
from .safety import flag_suspicious
from .search import HybridIndex
from .sql import build_duckdb

log = logging.getLogger(__name__)


class AskRequest(BaseModel):
    question: str = Field(min_length=3, max_length=500)


def build_engine(path: str, llm: LLM, settings: Settings) -> Engine:
    wb = parse_workbook(path, include_hidden=settings.includes_hidden_sheets)
    chunks, cards = build_chunks(wb, Path(path).name)
    for c in flag_suspicious(chunks):   # tripwire: marks meta["suspicious"] and logs, for review
        log.warning("suspicious cell text in %s (sheet %s, row %s): looks like instructions to a model", c.id, c.sheet, c.row)
    embedder = HashEmbedder()  # swap for VoyageEmbedder when settings.embedder == "voyage"
    return Engine(HybridIndex(chunks, embedder), build_duckdb(wb, cards), cards, llm, top_k=settings.top_k)


def create_app(workbook: str, llm_factory: Callable[[Settings], LLM]) -> FastAPI:
    @asynccontextmanager
    async def lifespan(app: FastAPI):
        settings = Settings()
        app.state.engine = build_engine(workbook, llm_factory(settings), settings)
        yield

    app = FastAPI(title="xlrag", lifespan=lifespan)

    @app.post("/ask", response_model=Answer)
    async def ask(body: AskRequest, request: Request) -> Answer:
        return await request.app.state.engine.ask(body.question)

    return app
