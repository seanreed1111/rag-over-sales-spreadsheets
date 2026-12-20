"""Step 2: turn a workbook into clean, typed table regions.

What it does, in order:
1. Opens the file twice: once for formulas, once for cached values.
2. Skips hidden sheets (but records them).
3. Fills merged ranges so every covered cell carries the merged value.
4. Finds table regions with a flood fill over non-empty cells.
5. Splits each region into caption, header rows and data rows, and builds a
   header path per column ("Order > Revenue (USD)").
6. Pulls out totals rows so they are never indexed as records.
"""

from __future__ import annotations

import datetime as dt
from collections import deque
from dataclasses import dataclass, field
from typing import Any

from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet

TOTAL_WORDS = {"total", "grand total", "subtotal", "sum"}


@dataclass
class Cell:
    value: Any
    formula: str | None = None   # "=F6*G6" when the cell holds a formula
    stale: bool = False          # formula with no cached value
    bold: bool = False
    merged: bool = False


@dataclass
class TableRegion:
    sheet: str
    caption: str | None
    top: int                     # 1-based Excel row of the first header row
    left: int
    columns: list[str]           # header path per column
    rows: list[list[Any]]        # typed data rows
    row_numbers: list[int]       # Excel row number of each data row
    totals: list[dict] = field(default_factory=list)
    formula_columns: dict[str, str] = field(default_factory=dict)
    stale_cells: list[str] = field(default_factory=list)

    @property
    def address(self) -> str:
        from openpyxl.utils import get_column_letter as L
        return f"{self.sheet}!{L(self.left)}{self.top}:{L(self.left + len(self.columns) - 1)}{self.row_numbers[-1] if self.row_numbers else self.top}"


@dataclass
class ParsedWorkbook:
    tables: list[TableRegion]
    notes: list[dict]            # loose text cells: titles, footnotes, side notes
    hidden_sheets: list[str]


def _grid(ws_f: Worksheet, ws_v: Worksheet) -> dict[tuple[int, int], Cell]:
    grid: dict[tuple[int, int], Cell] = {}
    for row in ws_f.iter_rows():
        for c in row:
            if c.value is None:
                continue
            cached = ws_v.cell(c.row, c.column).value
            is_formula = isinstance(c.value, str) and c.value.startswith("=")
            grid[(c.row, c.column)] = Cell(
                value=cached if is_formula else c.value,
                formula=c.value if is_formula else None,
                stale=is_formula and cached is None,
                bold=bool(c.font and c.font.b),
            )
    # Fill merged ranges: the value lives in the top-left cell only.
    for rng in ws_f.merged_cells.ranges:
        anchor = grid.get((rng.min_row, rng.min_col))
        if anchor is None:
            continue
        anchor.merged = True
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                grid[(r, c)] = Cell(anchor.value, bold=anchor.bold, merged=True)
    return grid


def _regions(cells: set[tuple[int, int]]) -> list[set[tuple[int, int]]]:
    """Flood fill (4-neighbour) over non-empty cells, then glue one-row
    fragments that share a row (e.g. 'Total' ... '$190,592')."""
    seen, comps = set(), []
    for start in sorted(cells):
        if start in seen:
            continue
        comp, q = set(), deque([start])
        seen.add(start)
        while q:
            r, c = q.popleft()
            comp.add((r, c))
            for nb in ((r + 1, c), (r - 1, c), (r, c + 1), (r, c - 1)):
                if nb in cells and nb not in seen:
                    seen.add(nb)
                    q.append(nb)
        comps.append(comp)
    one_row = [c for c in comps if len({r for r, _ in c}) == 1]
    rest = [c for c in comps if c not in one_row]
    by_row: dict[int, set] = {}
    for c in one_row:
        by_row.setdefault(next(iter(c))[0], set()).update(c)
    return rest + list(by_row.values())


def _is_header_row(row: list[Cell | None]) -> bool:
    vals = [c for c in row if c is not None]
    return bool(vals) and all(isinstance(c.value, str) for c in vals) and any(c.bold or c.merged for c in vals)


def _header_paths(header_rows: list[list[Cell | None]], width: int) -> list[str]:
    paths = []
    for j in range(width):
        parts: list[str] = []
        for hr in header_rows:
            v = hr[j].value if hr[j] is not None else None
            if v is not None and (not parts or parts[-1] != str(v)):
                parts.append(str(v).strip())
        paths.append(" > ".join(parts) or f"column_{j + 1}")
    return paths


def parse_workbook(path: str, include_hidden: bool = False) -> ParsedWorkbook:
    wb_f = load_workbook(path, data_only=False)   # formulas
    wb_v = load_workbook(path, data_only=True)    # cached values Excel last saved
    tables, notes, hidden = [], [], []
    for ws_f in wb_f.worksheets:
        if ws_f.sheet_state != "visible" and not include_hidden:
            hidden.append(ws_f.title)
            continue
        grid = _grid(ws_f, wb_v[ws_f.title])
        for comp in sorted(_regions(set(grid)), key=min):
            r0, r1 = min(r for r, _ in comp), max(r for r, _ in comp)
            c0, c1 = min(c for _, c in comp), max(c for _, c in comp)
            rows = [[grid.get((r, c)) for c in range(c0, c1 + 1)] for r in range(r0, r1 + 1)]
            width = c1 - c0 + 1
            values0 = [x.value for x in rows[0] if x is not None]
            # A one-row 'Total ... 190,592' fragment belongs to the table above it.
            if r0 == r1 and isinstance(values0[0], str) and values0[0].strip().lower() in TOTAL_WORDS:
                if tables and tables[-1].sheet == ws_f.title:
                    t = tables[-1]
                    vals = [grid.get((r0, t.left + j)) for j in range(len(t.columns))]
                    t.totals.append({"row": r0, "values": {col: (v.value if v else None) for col, v in zip(t.columns, vals)}})
                    t.stale_cells += [f"{ws_f.title}!r{r0}c{t.left + j}" for j, v in enumerate(vals) if v and v.stale]
                continue
            # Every row holds one value (a lone cell or a row-wide merge) -> a note or title, not a table.
            if all(len({x.value for x in row if x is not None}) == 1 for row in rows):
                for k, row in enumerate(rows):
                    v = next(x.value for x in row if x is not None)
                    notes.append({"sheet": ws_f.title, "row": r0 + k, "text": str(v)})
                continue
            caption = None
            if sum(x is not None for x in rows[0]) == 1 and width > 1:
                caption = str(next(x.value for x in rows[0] if x is not None))
                rows, r0 = rows[1:], r0 + 1
            n_head = 0
            while n_head < min(3, len(rows) - 1) and _is_header_row(rows[n_head]):
                n_head += 1
            n_head = n_head or 1
            columns = _header_paths(rows[:n_head], width)
            region = TableRegion(ws_f.title, caption, r0, c0, columns, [], [])
            for k, row in enumerate(rows[n_head:]):
                excel_row = r0 + n_head + k
                values = [x.value if x else None for x in row]
                first = next((v for v in values if v is not None), None)
                if isinstance(first, str) and first.strip().lower() in TOTAL_WORDS:
                    region.totals.append({"row": excel_row, "values": dict(zip(columns, values))})
                    continue
                region.rows.append(values)
                region.row_numbers.append(excel_row)
                for j, x in enumerate(row):
                    if x is not None and x.formula:
                        region.formula_columns.setdefault(columns[j], x.formula)
                    if x is not None and x.stale:
                        region.stale_cells.append(f"{ws_f.title}!r{excel_row}c{c0 + j}")
            for t in region.totals:  # totals rows can be stale too
                for j, col in enumerate(columns):
                    cell = grid.get((t["row"], c0 + j))
                    if cell is not None and cell.stale:
                        region.stale_cells.append(f"{ws_f.title}!r{t['row']}c{c0 + j}")
            tables.append(region)
    return ParsedWorkbook(tables, notes, hidden)


def fmt(v: Any) -> str:
    if isinstance(v, dt.datetime):
        return v.date().isoformat() if v.time() == dt.time() else v.isoformat()
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return "" if v is None else str(v)
