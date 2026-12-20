"""Smoke tests for the reference pipeline: parse, chunk, search, guard and query the demo workbook."""

import pytest

from xlrag.sql import UnsafeSQL, guard_sql, run_sql


def test_workbook_parses_into_known_tables(parsed):
    _, _, cards = parsed
    names = {c.name for c in cards}
    assert {"orders", "regional_summary", "account_notes"} <= names


def test_hybrid_search_finds_the_bent_tent_poles_order(index):
    hits = index.search("Which order had bent tent poles?", k=3)
    assert any("SO-1015" in chunk.text for chunk, _ in hits)


def test_sql_matches_the_workbook_total(con):
    tables = {n for (n,) in con.execute("SELECT table_name FROM information_schema.tables").fetchall()}
    sql = guard_sql("SELECT SUM(revenue_usd) AS total FROM orders", tables)
    assert run_sql(con, sql)["total"].iloc[0] == pytest.approx(190592.5)


@pytest.mark.parametrize("bad", ["DROP TABLE orders", "SELECT * FROM read_csv('/etc/passwd')",
                                 "SELECT 1; DELETE FROM orders", "SELECT * FROM secrets"])
def test_guard_refuses_unsafe_sql(con, bad):
    tables = {n for (n,) in con.execute("SELECT table_name FROM information_schema.tables").fetchall()}
    with pytest.raises(UnsafeSQL):
        guard_sql(bad, tables)
