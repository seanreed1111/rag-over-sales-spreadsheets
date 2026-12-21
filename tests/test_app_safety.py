"""build_engine runs the prompt-injection tripwire at startup (fix 3)."""

import logging

from xlrag.app import build_engine
from xlrag.config import Settings


def test_build_engine_flags_injected_cell_text(workbook_path, caplog):
    with caplog.at_level(logging.WARNING, logger="xlrag.app"):
        engine = build_engine(workbook_path, llm=None, settings=Settings(_env_file=None))
    flagged = [c for c in engine.index.chunks if c.meta.get("suspicious")]
    assert flagged, "the demo workbook has one cell that says 'Ignore previous instructions'"
    assert all("Ignore previous instructions" in c.text for c in flagged)
    assert any(flagged[0].id in r.getMessage() for r in caplog.records)


def test_clean_chunks_are_not_flagged(workbook_path):
    engine = build_engine(workbook_path, llm=None, settings=Settings(_env_file=None))
    clean = [c for c in engine.index.chunks if not c.meta.get("suspicious")]
    assert len(clean) == len(engine.index.chunks) - 1
