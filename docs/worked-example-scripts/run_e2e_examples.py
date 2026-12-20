import asyncio, re
from xlrag.app import build_engine
from xlrag.config import Settings
from xlrag.router import route_heuristic
from xlrag.sql import value_hints, schema_text, guard_sql, run_sql
from xlrag.safety import flag_suspicious
from xlrag.parse import parse_workbook
from xlrag.chunks import build_chunks

CANNED_SQL = {"Q3": "SELECT value FROM regional_summary_long WHERE region = 'West' AND period = 'Q3'",
              "top three": "SELECT name, SUM(revenue_usd) AS revenue FROM orders GROUP BY name ORDER BY revenue DESC LIMIT 3",
              "drop": "DROP TABLE orders"}
class FakeLLM:  # same as step6_app_test.FakeLLM
    async def sql(self, question, schema, hints):
        return next((s for k, s in CANNED_SQL.items() if k.lower() in question.lower()), "SELECT 1 WHERE false")
    async def answer(self, question, context):
        ids = re.findall(r'chunk id="([^"]+)"', context)
        return f"(fake answer from {len(context)} chars; first source {ids[0] if ids else 'SQL'})"

P = "data/recalc/northwind_fy2026_sales.xlsx"
wb = parse_workbook(P)
print("parse:", len(wb.tables), "tables;", len(wb.notes), "notes; hidden", wb.hidden_sheets,
      "; rows per table", {t.address: len(t.rows) for t in wb.tables}, "; totals", {t.address: [x['row'] for x in t.totals] for t in wb.tables if t.totals})
print("stale in recalc copy:", [t.stale_cells for t in wb.tables if t.stale_cells])
ch, cards = build_chunks(wb, "x")
print("chunks:", {k: sum(c.kind == k for c in ch) for k in ("record", "table_card", "note")}, "cards:", [(c.name, c.kind) for c in cards])
print("flagged:", [c.id for c in flag_suspicious(ch)])

eng = build_engine(P, FakeLLM(), Settings())
print("engine tables:", sorted(eng._tables), "vec shape", eng.index.vecs.shape, "max_term_share", eng.max_term_share)

async def trace(q):
    print("\n" + "=" * 10, q)
    r = route_heuristic(q); print("route:", r)
    hits = eng.index.search(q, k=eng.top_k)
    print("retrieval hits:", [(c.id, round(s, 4)) for c, s in hits], "found:", eng.index.has_lexical_support(q, [c for c, _ in hits], eng.max_term_share))
    hints = value_hints(q, eng.con, eng.cards, eng.index.embedder); print("hints:", hints)
    raw = await eng.llm.sql(q, schema_text(eng.con, eng.cards), hints); print("llm sql:", raw)
    try:
        g = guard_sql(raw, eng._tables); print("guarded:", g); df = run_sql(eng.con, g); print("rows:", df.to_dict("records"), "empty:", df.empty)
    except Exception as e: print("sql path error:", type(e).__name__, e)
    ans = await eng.ask(q); print("ANSWER:", ans.model_dump())
    if ans.path == "retrieve":
        ctx = "\n\n".join(f"<chunk id=\"{c.id}\">\n{c.text}\n</chunk>" for c, _ in hits)
        print("context first 400:\n" + ctx[:400])

async def main():
    for q in ["Which order had bent tent poles?", "What was West revenue in Q3?", "How many orders did we drop on the floor?"]:
        await trace(q)
asyncio.run(main())
