from xlrag.chunks import build_chunks
from xlrag.embed import HashEmbedder
from xlrag.parse import parse_workbook
from xlrag.search import HybridIndex

wb = parse_workbook("data/northwind_fy2026_sales.xlsx")
chunks, cards = build_chunks(wb, "northwind_fy2026_sales.xlsx")
index = HybridIndex(chunks, HashEmbedder())

for q, kw in [("Which order had bent tent poles?", {}),
              ("Which customer wants to private-label trekking poles?", {}),
              ("Any delivery problems in the West region?", {"where": {"region": "West"}, "kinds": {"record"}}),
              ("What was West revenue in Q3?", {})]:
    print("Q:", q, kw or "")
    for c, s in index.search(q, k=3, **kw):
        first = c.text.splitlines()[1] if c.kind == "record" else c.text.splitlines()[0]
        print(f"  {s:.4f} {c.id:28s} {first[:70]}")
    print()
