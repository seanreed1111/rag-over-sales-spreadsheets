"""Exercise the FastAPI app in-process with httpx2's ASGI transport and a fake LLM."""

import asyncio
import re

import httpx2

from xlrag.app import create_app

CANNED_SQL = {  # what the model would write; stands in for AnthropicLLM.sql
    "Q3": "SELECT value FROM regional_summary_long WHERE region = 'West' AND period = 'Q3'",
    "top three": "SELECT name, SUM(revenue_usd) AS revenue FROM orders GROUP BY name ORDER BY revenue DESC LIMIT 3",
    "drop": "DROP TABLE orders",
}


class FakeLLM:
    async def sql(self, question, schema, hints):
        return next((s for k, s in CANNED_SQL.items() if k.lower() in question.lower()), "SELECT 1 WHERE false")

    async def answer(self, question, context):
        ids = re.findall(r'chunk id="([^"]+)"', context)
        return f"(fake answer from {len(context)} chars; first source {ids[0] if ids else 'SQL'})"


async def main() -> None:
    app = create_app("data/recalc/northwind_fy2026_sales.xlsx", lambda s: FakeLLM())
    async with app.router.lifespan_context(app):
        transport = httpx2.ASGITransport(app=app)
        async with httpx2.AsyncClient(transport=transport, base_url="http://test") as client:
            for q in ["Which order had bent tent poles?",
                      "What was West revenue in Q3?",
                      "Which are the top three customers by revenue?",
                      "How many orders did we drop on the floor?"]:
                r = await client.post("/ask", json={"question": q})
                body = r.json()
                print(r.status_code, q)
                print("   path:", body["path"], "| fell_back:", body["fell_back"], "| sql:", body["sql"])
                print("   cites:", [c["ref"][:60] for c in body["citations"]][:3])


asyncio.run(main())
