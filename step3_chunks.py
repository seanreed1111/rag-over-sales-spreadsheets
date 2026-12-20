from xlrag.chunks import build_chunks
from xlrag.parse import parse_workbook

wb = parse_workbook("data/northwind_fy2026_sales.xlsx")
chunks, cards = build_chunks(wb, "northwind_fy2026_sales.xlsx")
print(f"{len(chunks)} chunks:", {k: sum(c.kind == k for c in chunks) for k in ("record", "table_card", "note")})
print("\n--- one record chunk ---")
rec = next(c for c in chunks if c.id == "orders#r20")
print(rec.text); print("meta:", rec.meta)
print("\n--- one table card ---")
print(next(c for c in chunks if c.id == "regional_summary#card").text)
