"""Sketches of the three tools the demo does not ship as agent tools.
NOT part of xlrag-demo. Built only from demo pieces + openpyxl, run against the demo workbook."""
from __future__ import annotations

from typing import Any, Protocol

import duckdb
from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries, get_column_letter

from xlrag.chunks import TableCard, card_text
from xlrag.embed import Embedder
from xlrag.sql import schema_text


# ---------- get_schema ----------
def get_schema(con: duckdb.DuckDBPyConnection, cards: list[TableCard], table: str | None = None) -> str:
    """No table: one line per table (the menu). With a table: its full schema_text block + card."""
    names = [n for (n,) in con.execute("SELECT table_name FROM information_schema.tables ORDER BY 1").fetchall()]
    by_name = {c.name: c for c in cards}
    if table is None:
        lines = []
        for n in names:
            card = by_name.get(n) or by_name.get(n.removesuffix("_long"))
            (rows,) = con.execute(f'SELECT count(*) FROM "{n}"').fetchone()
            src = card.address if card else "?"
            kind = "long copy of pivot" if n.endswith("_long") else (card.kind if card else "?")
            lines.append(f"{n}: {rows} rows, {kind}, from {src}")
        return "\n".join(lines)
    if table not in names:
        raise KeyError(f"unknown table {table!r}; known: {names}")
    block = next(b for b in schema_text(con, cards).split("\n\n") if b.split()[1] == table)
    card = by_name.get(table)
    return block + ("\n\n" + card_text(card) if card else "")


# ---------- lookup_values ----------
def lookup_values(term: str, con: duckdb.DuckDBPyConnection, cards: list[TableCard], embedder: Embedder,
                  column: str | None = None, k: int = 5, min_score: float = 0.35) -> list[dict[str, Any]]:
    """Exact/substring match first (cheap, certain), then n-gram similarity for fuzzy spellings."""
    cands: list[tuple[str, str, str]] = []
    for card in cards:
        for col in card.columns:
            if col.dtype != "text" or (column and col.name != column):
                continue
            vals = [v for (v,) in con.execute(f'SELECT DISTINCT "{col.name}" FROM "{card.name}" '
                                              f'WHERE "{col.name}" IS NOT NULL LIMIT 500').fetchall()]
            if vals and max(len(str(v)) for v in vals) <= 40:
                cands += [(card.name, col.name, str(v)) for v in vals]
    exact = [c for c in cands if term.lower() in c[2].lower()]
    if exact:
        return [{"table": t, "column": c, "value": v, "match": "substring", "score": 1.0} for t, c, v in exact[:k]]
    if not cands:
        return []
    sim = embedder.embed([c[2] for c in cands]) @ embedder.embed([term])[0]
    order = sim.argsort()[::-1][:k]
    return [{"table": cands[i][0], "column": cands[i][1], "value": cands[i][2], "match": "similar",
             "score": round(float(sim[i]), 3)} for i in order if sim[i] >= min_score]


# ---------- read_range ----------
class WorkbookPair(Protocol):
    def formulas(self, sheet: str): ...
    def values(self, sheet: str): ...
    def is_visible(self, sheet: str) -> bool: ...


class OpenpyxlPair:
    """Same trick as parse_workbook: open once for formulas, once for cached values."""
    def __init__(self, path: str) -> None:
        self.f = load_workbook(path, data_only=False)
        self.v = load_workbook(path, data_only=True)

    def formulas(self, sheet: str):
        return self.f[sheet]

    def values(self, sheet: str):
        return self.v[sheet]

    def is_visible(self, sheet: str) -> bool:
        return self.f[sheet].sheet_state == "visible"


def read_range(wb: WorkbookPair, ref: str, max_cells: int = 200, include_hidden: bool = False) -> list[dict]:
    """ref like "Orders!F20:H20" or "'Regional Summary'!B9:F9"."""
    sheet, _, rng = ref.rpartition("!")
    sheet = sheet.strip("'")
    if not sheet or not rng:
        raise ValueError("use Sheet!A1 or Sheet!A1:B2")
    try:
        ws_f = wb.formulas(sheet)
    except KeyError:
        raise ValueError(f"no sheet {sheet!r}") from None
    if not include_hidden and not wb.is_visible(sheet):
        raise PermissionError(f"sheet {sheet!r} is hidden; set RAG_INCLUDES_HIDDEN_SHEETS to allow")
    c0, r0, c1, r1 = range_boundaries(rng)
    if (c1 - c0 + 1) * (r1 - r0 + 1) > max_cells:
        raise ValueError(f"range too large (max {max_cells} cells)")
    ws_v = wb.values(sheet)
    out = []
    for r in range(r0, r1 + 1):
        for c in range(c0, c1 + 1):
            raw, cached = ws_f.cell(r, c).value, ws_v.cell(r, c).value
            is_f = isinstance(raw, str) and raw.startswith("=")
            out.append({"cell": f"{sheet}!{get_column_letter(c)}{r}", "formula": raw if is_f else None,
                        "value": cached, "stale": is_f and cached is None})
    return out
