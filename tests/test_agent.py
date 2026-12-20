"""The agent loop hands SQL failures back to the model instead of crashing (fix 1)."""

import asyncio
import json
from types import SimpleNamespace

from xlrag.agent import agent_answer
from xlrag.router import Engine


class ScriptedClient:
    """Stands in for anthropic.AsyncAnthropic: replays canned replies and records each request."""

    def __init__(self, replies):
        self.replies, self.requests = list(replies), []
        self.messages = SimpleNamespace(create=self._create)

    async def _create(self, **kwargs):
        self.requests.append({**kwargs, "messages": list(kwargs["messages"])})  # the loop mutates its list
        return self.replies.pop(0)


def tool_call(sql: str):
    block = SimpleNamespace(type="tool_use", name="run_sql", id="tu_1", input={"sql": sql})
    return SimpleNamespace(stop_reason="tool_use", content=[block])


def final(text: str):
    return SimpleNamespace(stop_reason="end_turn", content=[SimpleNamespace(type="text", text=text)])


def make_engine(index, con, parsed):
    _, _, cards = parsed
    return Engine(index, con, cards, llm=None)


def last_tool_result(client):
    return client.requests[-1]["messages"][-1]["content"][0]


def test_duckdb_error_goes_back_to_the_model(index, con, parsed):
    client = ScriptedClient([tool_call("SELECT revenue FROM orders"),   # wrong column: a DuckDB binder error
                             tool_call("SELECT SUM(revenue_usd) AS total FROM orders"),
                             final("Total revenue was 190,592.50 [sql]")])
    answer = asyncio.run(agent_answer(make_engine(index, con, parsed), client, "fake-model", "Total revenue?"))
    assert answer.startswith("Total revenue was")
    error_result = client.requests[1]["messages"][-1]["content"][0]
    assert error_result["is_error"] is True
    assert "revenue" in error_result["content"]
    ok_result = json.loads(last_tool_result(client)["content"])
    assert ok_result["rows"][0]["total"] == 190592.5


def test_guard_refusal_still_goes_back_to_the_model(index, con, parsed):
    client = ScriptedClient([tool_call("DROP TABLE orders"), final("I can only read the workbook.")])
    asyncio.run(agent_answer(make_engine(index, con, parsed), client, "fake-model", "Drop it"))
    assert last_tool_result(client)["is_error"] is True
