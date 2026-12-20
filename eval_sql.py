"""Execution-accuracy eval for the SQL path: run the generated SQL, compare the result
to an answer computed independently from the raw cells with openpyxl.
The candidate SQL is hand-written here (no API key); in CI it comes from text_to_sql()."""
from datetime import date

from openpyxl import load_workbook

from xlrag.chunks import build_chunks
from xlrag.parse import parse_workbook
from xlrag.sql import build_duckdb, guard_sql, run_sql

PATH = "data/recalc/northwind_fy2026_sales.xlsx"

# Oracle: straight from the cells, sharing no code with the pipeline.
ws = load_workbook(PATH, data_only=True)["Orders"]
orders = [dict(zip(["name", "region", "id", "date", "product", "qty", "price", "rev"],
                   [c.value for c in row[:8]])) for row in ws.iter_rows(min_row=6, max_row=45)]
def rev(pred): return round(sum(o["rev"] for o in orders if pred(o)), 2)
q3 = lambda o: date(2026, 7, 1) <= o["date"].date() < date(2026, 10, 1)

GOLDEN = [  # question, expected value, candidate SQL (stand-in for the model's output)
    ("What was West revenue in Q3?", rev(lambda o: o["region"] == "West" and q3(o)),
     "SELECT value FROM regional_summary_long WHERE region = 'West' AND period = 'Q3'"),
    ("Total FY2026 revenue?", rev(lambda o: True),
     "SELECT SUM(revenue_usd) FROM orders"),
    ("How many headlamps did we sell?", sum(o["qty"] for o in orders if o["product"] == "Headlamp 400lm"),
     "SELECT SUM(qty) FROM orders WHERE product = 'Headlamp 400lm'"),
    ("Q3 revenue across all regions?", rev(q3),
     # a typical model mistake: forgets the period filter
     "SELECT SUM(value) FROM regional_summary_long"),
]

wb = parse_workbook(PATH)
chunks, cards = build_chunks(wb, "northwind_fy2026_sales.xlsx")
con = build_duckdb(wb, cards)
tables = {n for (n,) in con.execute("SELECT table_name FROM information_schema.tables").fetchall()}

passed = 0
for question, expected, sql in GOLDEN:
    got = float(run_sql(con, guard_sql(sql, tables)).iloc[0, 0])
    ok = abs(got - float(expected)) < 0.01
    passed += ok
    print(f"{'PASS' if ok else 'FAIL'}  {question:38} expected {expected:>10}  got {got:>10}")
print(f"execution accuracy: {passed}/{len(GOLDEN)}")
