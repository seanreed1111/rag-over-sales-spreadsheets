from xlrag.chunks import build_chunks
from xlrag.embed import HashEmbedder
from xlrag.parse import parse_workbook
from xlrag.sql import UnsafeSQL, build_duckdb, guard_sql, run_sql, schema_text, value_hints

wb = parse_workbook("data/recalc/northwind_fy2026_sales.xlsx")   # recalculated copy
chunks, cards = build_chunks(wb, "northwind_fy2026_sales.xlsx")
con = build_duckdb(wb, cards)
tables = {n for (n,) in con.execute("SELECT table_name FROM information_schema.tables").fetchall()}
blocks = {b.split()[1]: b for b in schema_text(con, cards).split("\n\n")}
print(blocks["orders"], "\n")
print(blocks["regional_summary_long"], "\n")
print("hints:", value_hints("How much did west coast customers spend on headlamps in Q3?", con, cards, HashEmbedder()), "\n")

# What a model typically returns for Q3 and Q4 (hand-written here: no API key in the sandbox)
generated = {
    "Q3 West revenue in Q3": "SELECT value FROM regional_summary_long WHERE region = 'West' AND period = 'Q3'",
    "Q3 cross-check from raw orders": """SELECT SUM(revenue_usd) AS revenue FROM orders
        WHERE region = 'West' AND order_date >= DATE '2026-07-01' AND order_date < DATE '2026-10-01'""",
    "Q4 top three customers": """SELECT name, SUM(revenue_usd) AS revenue, list(_source_row) AS rows
        FROM orders GROUP BY name ORDER BY revenue DESC LIMIT 3""",
}
for label, sql in generated.items():
    safe = guard_sql(sql, tables)
    print(label, "->", safe)
    print(run_sql(con, safe).to_string(index=False), "\n")

for bad in ["DROP TABLE orders",
            "SELECT * FROM read_csv('/etc/passwd')",
            "SELECT 1; DELETE FROM orders",
            "SELECT * FROM secrets"]:
    try:
        guard_sql(bad, tables)
    except UnsafeSQL as e:
        print("blocked:", bad, "->", e)
