"""Shared fixtures: the demo workbook parsed once per test session."""

from pathlib import Path

import pytest

from xlrag.chunks import build_chunks
from xlrag.embed import HashEmbedder
from xlrag.parse import parse_workbook
from xlrag.search import HybridIndex
from xlrag.sql import build_duckdb

WORKBOOK = Path(__file__).resolve().parent.parent / "data" / "recalc" / "northwind_fy2026_sales.xlsx"


@pytest.fixture(scope="session")
def workbook_path() -> str:
    return str(WORKBOOK)


@pytest.fixture(scope="session")
def parsed():
    wb = parse_workbook(str(WORKBOOK))
    chunks, cards = build_chunks(wb, WORKBOOK.name)
    return wb, chunks, cards


@pytest.fixture(scope="session")
def embedder() -> HashEmbedder:
    return HashEmbedder()


@pytest.fixture(scope="session")
def index(parsed, embedder) -> HybridIndex:
    _, chunks, _ = parsed
    return HybridIndex(chunks, embedder)


@pytest.fixture()
def con(parsed):
    wb, _, cards = parsed
    return build_duckdb(wb, cards)
