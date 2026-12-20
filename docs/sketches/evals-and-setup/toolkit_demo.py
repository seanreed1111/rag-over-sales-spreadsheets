"""Run the registry offline: which tools each question gets, and how errors come back."""
from toolkit import ToolContext, build_registry
from xlrag.app import build_engine
from xlrag.config import Settings
from xlrag.router import route_heuristic

class NoLLM:
    async def sql(self, *a): return ""
    async def answer(self, *a): return ""

PATH = "data/recalc/northwind_fy2026_sales.xlsx"
settings = Settings()
engine = build_engine(PATH, NoLLM(), settings)
reg = build_registry(engine, PATH)

for q in ["Which order had bent tent poles?", "What was West revenue in Q3?"]:
    phase = route_heuristic(q).path
    print(f"{q!r} -> phase {phase}: {[t.name for t in reg.for_request(ToolContext(phase, settings))]}")
print("agent phase:", [t.name for t in reg.for_request(ToolContext("agent", settings))])
print("agent phase, RAG_ALLOWS_CODE_EXECUTION=true:",
      [t.name for t in reg.for_request(ToolContext("agent", Settings(allows_code_execution=True)))])

offered = reg.for_request(ToolContext("sql", settings))
for name, args in [("run_sql", {"sql": "SELECT SUM(revenue_usd) AS total FROM orders"}),
                   ("run_sql", {"sql": "SELECT SUM(revenue) FROM orders"}),
                   ("run_sql", {"sql": "DROP TABLE orders"}),
                   ("search_rows", {"query": "bent poles"})]:
    r = reg.dispatch(name, args, offered, "t1")
    print(f"{name}({list(args.values())[0]!r}) -> is_error={r.get('is_error', False)} {r['content'][:90]}")
