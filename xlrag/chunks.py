"""Step 3: record-level chunks that carry their headers, plus one 'table card'
per table for routing and for text-to-SQL.

Every chunk is a self-contained sentence-like block:
    Workbook: northwind_fy2026_sales.xlsx | Sheet: Orders | Table: orders
    Customer > Name: Harbor Trail Shop
    Customer > Region: East
    ...
so a retriever (and the LLM) can read it without the rest of the sheet.
"""

from __future__ import annotations

import datetime as dt
import re
from collections import Counter
from typing import Any, Literal

from pydantic import BaseModel

from .parse import ParsedWorkbook, TableRegion, fmt


class Chunk(BaseModel):
    id: str
    text: str
    kind: Literal["record", "table_card", "note"]
    table: str | None
    sheet: str
    row: int | None
    meta: dict[str, str | float | int | None] = {}


class ColumnCard(BaseModel):
    name: str            # SQL-safe name
    header: str          # original header path
    dtype: Literal["text", "number", "date"]
    examples: list[str]  # top values (text) or [min, max] (number/date)


class TableCard(BaseModel):
    name: str
    sheet: str
    address: str
    caption: str | None
    kind: Literal["records", "pivot"]
    row_count: int
    columns: list[ColumnCard]
    formula_columns: dict[str, str]
    has_stale_formulas: bool
    context: list[str]   # nearby notes/titles on the same sheet


def snake(s: str) -> str:
    s = re.sub(r"\(([^)]*)\)", r" \1", s)           # "Revenue (USD)" -> "Revenue USD"
    s = re.sub(r"[^0-9a-zA-Z]+", "_", s).strip("_").lower()
    return s or "col"


def table_name(t: TableRegion) -> str:
    base = snake(t.sheet)
    return f"{base}_{snake(t.caption)}" if t.caption and snake(t.caption) != base else base


def sql_columns(t: TableRegion) -> list[str]:
    names, seen = [], Counter()
    for h in t.columns:
        parts = h.split(" > ")
        n = snake(parts[-1])                      # 'Order > Revenue (USD)' -> 'revenue_usd'
        if n in seen and len(parts) > 1:          # collision: prefix the parent header
            n = snake(f"{parts[-2]} {parts[-1]}")
        seen[n] += 1
        names.append(n if seen[n] == 1 else f"{n}_{seen[n]}")
    return names


def _dtype(values: list[Any]) -> str:
    vals = [v for v in values if v is not None]
    if vals and all(isinstance(v, (dt.date, dt.datetime)) for v in vals):
        return "date"
    if vals and all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in vals):
        return "number"
    return "text"


def _is_pivot(t: TableRegion) -> bool:
    """Three or more numeric columns that share a header parent, e.g. FY2026 > Q1..Q4."""
    parents = Counter(h.split(" > ")[0] for h in t.columns if " > " in h)
    return any(n >= 3 for n in parents.values()) and _dtype([r[0] for r in t.rows]) == "text" and \
        all(_dtype([r[j] for r in t.rows]) == "number" for j in range(1, len(t.columns)))


def table_card(t: TableRegion, wb: ParsedWorkbook) -> TableCard:
    cols = []
    for j, (name, header) in enumerate(zip(sql_columns(t), t.columns)):
        values = [r[j] for r in t.rows]
        dtype = _dtype(values)
        present = [v for v in values if v is not None]
        if dtype == "text":
            examples = [fmt(v)[:60] for v, _ in Counter(present).most_common(3)]
        else:
            examples = [fmt(min(present)), fmt(max(present))] if present else []
        cols.append(ColumnCard(name=name, header=header, dtype=dtype, examples=examples))
    return TableCard(
        name=table_name(t), sheet=t.sheet, address=t.address, caption=t.caption,
        kind="pivot" if _is_pivot(t) else "records", row_count=len(t.rows), columns=cols,
        formula_columns=t.formula_columns, has_stale_formulas=bool(t.stale_cells),
        context=[n["text"] for n in wb.notes if n["sheet"] == t.sheet and n["row"] < t.top],
    )


def card_text(c: TableCard) -> str:
    lines = [f"Table {c.name} ({c.kind}, {c.row_count} rows) at {c.address}."]
    if c.caption:
        lines.append(f"Caption: {c.caption}")
    lines += [f"Context: {x}" for x in c.context]
    for col in c.columns:
        rng = "e.g. " + ", ".join(col.examples) if col.dtype == "text" else f"range {' to '.join(col.examples)}"
        lines.append(f"- {col.name} [{col.dtype}] '{col.header}': {rng}")
    if c.formula_columns:
        lines.append("Computed columns: " + "; ".join(f"{k} = {v[:70]}" for k, v in c.formula_columns.items()))
    if c.has_stale_formulas:
        lines.append("WARNING: some formulas have no cached value; recalculate before trusting totals.")
    return "\n".join(lines)


def build_chunks(wb: ParsedWorkbook, workbook_name: str) -> tuple[list[Chunk], list[TableCard]]:
    chunks, cards = [], []
    for t in wb.tables:
        card = table_card(t, wb)
        cards.append(card)
        chunks.append(Chunk(id=f"{card.name}#card", text=card_text(card), kind="table_card",
                            table=card.name, sheet=t.sheet, row=None))
        if card.kind == "pivot":
            continue  # numbers only: answer from SQL, not from embedded rows
        header = f"Workbook: {workbook_name} | Sheet: {t.sheet} | Table: {card.name}"
        if t.caption:
            header += f" ({t.caption})"
        for values, excel_row in zip(t.rows, t.row_numbers):
            body = "\n".join(f"{h}: {fmt(v)}" for h, v in zip(t.columns, values) if v not in (None, ""))
            # Filterable metadata: numbers, dates and short text (not free-text notes).
            meta = {c.name: (v if c.dtype == "number" else fmt(v))
                    for c, v in zip(card.columns, values)
                    if v is not None and (c.dtype != "text" or len(str(v)) <= 40)}
            chunks.append(Chunk(id=f"{card.name}#r{excel_row}", text=f"{header} | Row {excel_row}\n{body}",
                                kind="record", table=card.name, sheet=t.sheet, row=excel_row, meta=meta))
    for n in wb.notes:
        chunks.append(Chunk(id=f"{snake(n['sheet'])}#note{n['row']}", text=f"Sheet: {n['sheet']} | Note\n{n['text']}",
                            kind="note", table=None, sheet=n["sheet"], row=n["row"]))
    return chunks, cards
