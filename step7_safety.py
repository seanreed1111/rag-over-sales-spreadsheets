from xlrag.chunks import build_chunks
from xlrag.parse import parse_workbook
from xlrag.safety import as_context, flag_suspicious

wb = parse_workbook("data/recalc/northwind_fy2026_sales.xlsx")
chunks, _ = build_chunks(wb, "northwind_fy2026_sales.xlsx")
for c in flag_suspicious(chunks):
    print("flagged:", c.id, "| meta suspicious =", c.meta["suspicious"])
    print(as_context([c]))
