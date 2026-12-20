import asyncio, os
import httpx2
from api_extras import create_full_app

class NoLLM:
    async def sql(self, *a): return "SELECT 1 WHERE false"
    async def answer(self, *a): return "(fake)"

async def run(flag: str) -> None:
    os.environ["RAG_EXPOSES_DEBUG_ENDPOINTS"] = flag
    app = create_full_app("data/recalc/northwind_fy2026_sales.xlsx", lambda s: NoLLM())
    async with app.router.lifespan_context(app):
        async with httpx2.AsyncClient(transport=httpx2.ASGITransport(app=app), base_url="http://test") as c:
            print(f"RAG_EXPOSES_DEBUG_ENDPOINTS={flag}")
            print("  GET /healthz", (await c.get("/healthz")).json())
            r = await c.post("/search", json={"query": "bent tent poles", "k": 1})
            print("  POST /search", r.status_code, r.json() if r.status_code == 200 else "")
            r = await c.post("/sql", json={"sql": "SELECT SUM(revenue) FROM orders"})
            print("  POST /sql (bad column)", r.status_code, r.json() if r.status_code != 404 else "")

asyncio.run(run("false")); asyncio.run(run("true"))
