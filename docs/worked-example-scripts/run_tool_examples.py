import sys, json
import bm25s, numpy as np, duckdb
sys.path.insert(0, str(__import__("pathlib").Path(__file__).resolve().parent))
from xlrag.parse import parse_workbook
from xlrag.chunks import build_chunks
from xlrag.embed import HashEmbedder
from xlrag.search import HybridIndex
from xlrag.sql import build_duckdb, guard_sql, run_sql, schema_text, value_hints, UnsafeSQL
from tool_sketches import get_schema, lookup_values, read_range, OpenpyxlPair

P = "data/recalc/northwind_fy2026_sales.xlsx"
wb = parse_workbook(P)
chunks, cards = build_chunks(wb, "northwind_fy2026_sales.xlsx")
emb = HashEmbedder()
index = HybridIndex(chunks, emb)
con = build_duckdb(wb, cards)
tables = {n for (n,) in con.execute("SELECT table_name FROM information_schema.tables").fetchall()}
print("TABLES", sorted(tables))

def sec(t): print("\n" + "=" * 20, t)

sec("search_rows internals: 'Any delivery problems in the West region?' where region=West")
q = "Any delivery problems in the West region?"; where = {"region": "West"}; k = 3
ok = index._allowed(where, None)
print("allowed chunks:", int(ok.sum()), "of", len(chunks))
print("allowed ids:", [chunks[i].id for i in range(len(chunks)) if ok[i]])
dense = index.vecs @ emb.embed([q])[0]; dense[~ok] = -np.inf
dr = [i for i in np.argsort(-dense) if ok[i]]
print("dense top5:", [(chunks[i].id, round(float(dense[i]), 3)) for i in dr[:5]])
idx, sc = index.bm25.retrieve(bm25s.tokenize([q], stopwords="en", show_progress=False), k=len(chunks), show_progress=False)
sr = [int(i) for i in idx[0] if ok[int(i)]]
scd = {int(i): float(s) for i, s in zip(idx[0], sc[0])}
print("query tokens:", bm25s.tokenize([q], stopwords="en", show_progress=False, return_ids=False))
print("sparse top5:", [(chunks[i].id, round(scd[i], 3)) for i in sr[:5]])
fused = {}
for name, ranking in (("dense", dr), ("sparse", sr)):
    for rank, i in enumerate(ranking[:4 * k]):
        fused[i] = fused.get(i, 0) + 1 / (60 + rank + 1)
for i in sorted(fused, key=fused.get, reverse=True)[:5]:
    print("fused", chunks[i].id, round(fused[i], 4), "dense_rank", dr.index(i) + 1 if i in dr[:4*k] else "-", "sparse_rank", sr.index(i) + 1 if i in sr[:4*k] else "-")
hits = index.search(q, k=3, where=where)
for c, s in hits:
    print("HIT", c.id, round(s, 4), "|", [l for l in c.text.splitlines() if l.startswith("Notes")] )
out = [{"id": c.id, "text": c.text} for c, _ in hits]
print("TOOL RESULT JSON (first item):", json.dumps(out[0])[:400])

sec("search_rows: bent tent poles (no filter)")
for c, s in index.search("Which order had bent tent poles?", k=3):
    print(c.id, round(s, 4), c.kind)

sec("run_sql")
cand = "SELECT name, SUM(revenue_usd) AS revenue, list(_source_row) AS rows FROM orders GROUP BY name ORDER BY revenue DESC LIMIT 3"
safe = guard_sql(cand, tables); print("guarded:", safe); df = run_sql(con, safe); print(df.to_string(index=False))
cand2 = "SELECT product, SUM(qty) AS units FROM orders WHERE region = 'West' GROUP BY product ORDER BY units DESC"
safe2 = guard_sql(cand2, tables); print("guarded2:", safe2); print(run_sql(con, safe2).to_string(index=False))
print("agent payload:", json.dumps({"sql": safe, "rows": run_sql(con, safe).head(50).to_dict("records")}, default=str)[:300])
for bad in ["WITH x AS (SELECT * FROM orders) DELETE FROM orders",
            "SELECT * FROM read_xlsx('data/northwind_fy2026_sales.xlsx')",
            "SELECT * FROM orders UNION SELECT * FROM information_schema.tables",
            "COPY orders TO 'out.csv'",
            "SELECT glob('*')"]:
    try: print("ALLOWED?", guard_sql(bad, tables))
    except UnsafeSQL as e: print("blocked:", bad, "->", e)
for raw in ["SELECT * FROM read_csv('/etc/passwd')", "SET enable_external_access = true"]:
    try: con.execute(raw); print("RAN", raw)
    except duckdb.Error as e: print("duckdb refused:", raw, "->", type(e).__name__, str(e)[:120])
try: run_sql(con, guard_sql("SELECT revenue FROM orders", tables))
except duckdb.Error as e: print("bad column ->", type(e).__name__, str(e).splitlines()[0][:150])

sec("get_schema (sketch)")
print(get_schema(con, cards))
print("---")
print(get_schema(con, cards, "returns_reason_codes"))
print("--- schema_text table headers:", [b.splitlines()[0] for b in schema_text(con, cards).split("\n\n")])
print("schema_text chars:", len(schema_text(con, cards)))

sec("lookup_values: value_hints (demo)")
qq = "How much did west coast customers spend on headlamps in Q3?"
print(value_hints(qq, con, cards, emb))
# show the scores behind it
cands = []
for card in cards:
    for col in card.columns:
        if col.dtype != "text" or card.row_count == 0: continue
        vals = [v for (v,) in con.execute(f'SELECT DISTINCT "{col.name}" FROM "{card.name}" WHERE "{col.name}" IS NOT NULL LIMIT 500').fetchall()]
        if vals and max(len(str(v)) for v in vals) <= 40: cands += [(card.name, col.name, str(v)) for v in vals]
print("candidate values:", len(cands), "columns:", sorted({(t, c) for t, c, _ in cands}))
words = qq.replace("?", " ").split(); spans = [" ".join(words[i:i+n]) for n in (1,2,3) for i in range(len(words)-n+1)]
print("spans:", len(spans))
sim = emb.embed([c[2] for c in cands]) @ emb.embed(spans).T
best = sorted(zip(sim.max(axis=1), sim.argmax(axis=1), cands), key=lambda x: -x[0])[:8]
for s, j, c in best: print(round(float(s), 3), c, "best span:", repr(spans[j]))
print("--- second question hints:", value_hints("How many sleeping bags did Cascade order?", con, cards, emb))

sec("lookup_values (sketch)")
for term in ["sleeping bag", "cascade", "west coast", "damage", "Harbour Trail"]:
    print(term, "->", lookup_values(term, con, cards, emb))

sec("read_range (sketch)")
orig = OpenpyxlPair("data/northwind_fy2026_sales.xlsx"); rec = OpenpyxlPair(P)
for r in read_range(orig, "Orders!F20:I20"): print(r)
print("-- original file, totals row")
for r in read_range(orig, "'Regional Summary'!A9:F9"): print(r)
print("-- recalculated copy, totals row")
for r in read_range(rec, "'Regional Summary'!A9:F9"): print(r)
for bad in ["'Price List'!A1:B3", "Orders!A1:Z500", "Nope!A1"]:
    try: read_range(orig, bad)
    except Exception as e: print("refused:", bad, "->", type(e).__name__, e)
