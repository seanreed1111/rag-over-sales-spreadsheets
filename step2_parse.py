from xlrag.parse import parse_workbook, fmt

wb = parse_workbook("data/northwind_fy2026_sales.xlsx")
print("hidden sheets skipped:", wb.hidden_sheets)
print("\nnotes:")
for n in wb.notes:
    print(f"  [{n['sheet']} r{n['row']}] {n['text']}")
for t in wb.tables:
    print(f"\n{t.address}  caption={t.caption!r}  rows={len(t.rows)}")
    print("  columns:", t.columns)
    if t.rows:
        print("  first row:", [fmt(v) for v in t.rows[0]])
    if t.formula_columns:
        print("  formula columns:", t.formula_columns)
    if t.totals:
        print("  totals rows:", [x["row"] for x in t.totals])
    if t.stale_cells:
        print("  STALE (formula, no cached value):", t.stale_cells)
