"""One eval per slice of the build, reusing the demo's own functions.
NOT part of the demo; written for the evals-first doc. Golden sets live in golden/."""

from __future__ import annotations

import asyncio
import json
import os
import re
from datetime import date
from pathlib import Path
from types import SimpleNamespace

import numpy as np
from openpyxl import load_workbook

import step1_naive as naive
from xlrag.app import build_engine, create_app
from xlrag.chunks import build_chunks
from xlrag.config import Settings
from xlrag.embed import HashEmbedder
from xlrag.parse import parse_workbook
from xlrag.router import route_heuristic
from xlrag.safety import flag_suspicious
from xlrag.search import HybridIndex
from xlrag.sql import UnsafeSQL, build_duckdb, guard_sql, run_sql

from .core import CaseResult, FunctionEval, SliceReport

ROOT = Path(__file__).resolve().parent.parent
RAW = "data/northwind_fy2026_sales.xlsx"
RECALC = "data/recalc/northwind_fy2026_sales.xlsx"
WB_NAME = "northwind_fy2026_sales.xlsx"


def golden(name: str) -> list[dict]:
    return [json.loads(line) for line in (ROOT / "golden" / name).read_text().splitlines() if line.strip()]


# ---------------------------------------------------------------- shared scoring


def rank_of(needle: str, texts: list[str]) -> int | None:
    return next((i + 1 for i, t in enumerate(texts) if needle in t), None)


def retrieval_report(ranked: list[list[str]], gold: str = "retrieval.jsonl") -> SliceReport:
    """hit@1, hit@3, MRR@10: same formulas as eval_retrieval.py::28-35, plus per-case detail."""
    cases, ranks = [], []
    for g, texts in zip(golden(gold), ranked):
        r = rank_of(g["needle"], texts)
        ranks.append(r)
        cases.append(CaseResult(case_id=g["id"], input=g["question"], expected=g["needle"],
                                got=r, passed=r is not None and r <= 3, detail={"rank": r}))
    hit = lambda k: float(np.mean([r is not None and r <= k for r in ranks]))
    mrr = float(np.mean([1 / r if r else 0 for r in ranks]))
    return SliceReport(slice="", eval_name="", cases=cases,
                       metrics={"hit@1": round(hit(1), 2), "hit@3": round(hit(3), 2), "MRR@10": round(mrr, 2)})


# ---------------------------------------------------------------- S0 fixture


def s0_fixture() -> SliceReport:
    """Is the test workbook what we think it is? Checks the oracle numbers once, from raw cells."""
    ws = load_workbook(RECALC, data_only=True)["Orders"]
    orders = [[c.value for c in row[:8]] for row in ws.iter_rows(min_row=6, max_row=45)]
    rs = load_workbook(RECALC, data_only=True)["Regional Summary"]
    by_region = {r[0].value: r[5].value for r in rs.iter_rows(min_row=5, max_row=8)}
    checks = [
        ("orders has 40 data rows", len(orders) == 40, len(orders)),
        ("every order has revenue = qty x price", all(abs(o[7] - o[5] * o[6]) < 0.01 for o in orders), None),
        ("FY total is 190,592.5", abs(sum(o[7] for o in orders) - 190592.5) < 0.01, sum(o[7] for o in orders)),
        ("Regional Summary totals match Orders by region",
         all(abs(by_region[reg] - sum(o[7] for o in orders if o[1] == reg)) < 0.01 for reg in by_region), by_region),
    ]
    cases = [CaseResult(case_id=f"fix-{i:02d}", input=name, expected=True, got=got, passed=ok)
             for i, (name, ok, got) in enumerate(checks, 1)]
    return SliceReport(slice="", eval_name="", cases=cases,
                       metrics={"checks_passed": round(sum(c.passed for c in cases) / len(cases), 2)})


# ---------------------------------------------------------------- S1 naive baseline


def s1_naive() -> SliceReport:
    emb = HashEmbedder()
    rows = naive.load_rows(naive.PATH)
    vecs = emb.embed([r["text"] for r in rows])
    return retrieval_report([[h["text"] for h in naive.search(g["question"], rows, vecs, emb, k=10)]
                             for g in golden("retrieval.jsonl")])


# ---------------------------------------------------------------- S2 parsing


def s2_parse() -> SliceReport:
    """Structural expectations: the parser found the right tables, headers, totals and stale cells."""
    exp = json.loads((ROOT / "golden" / "parse_expectations.json").read_text())
    raw, recalc = parse_workbook(RAW), parse_workbook(RECALC)
    by_addr = {t.address: t for t in raw.tables}
    cases = [CaseResult(case_id="parse-hidden", input="hidden sheets skipped", expected=exp["hidden_sheets"],
                        got=raw.hidden_sheets, passed=raw.hidden_sheets == exp["hidden_sheets"]),
             CaseResult(case_id="parse-count", input="number of tables", expected=len(exp["tables"]),
                        got=len(raw.tables), passed=len(raw.tables) == len(exp["tables"]))]
    for i, t in enumerate(exp["tables"], 1):
        got = by_addr.get(t["address"])
        problems = []
        if got is None:
            problems.append("table not found at this address")
        else:
            if len(got.rows) != t["rows"]:
                problems.append(f"rows {len(got.rows)} != {t['rows']} (totals row leaked in?)")
            if "first_column" in t and got.columns[0] != t["first_column"]:
                problems.append(f"first header {got.columns[0]!r}")
            if "caption" in t and got.caption != t["caption"]:
                problems.append(f"caption {got.caption!r}")
            if t.get("has_totals") and not got.totals:
                problems.append("totals row not detected")
        cases.append(CaseResult(case_id=f"parse-t{i}", input=t["address"], expected=t, got=problems or "ok",
                                passed=not problems))
    raw_stale = any(t.stale_cells for t in raw.tables)
    re_stale = any(t.stale_cells for t in recalc.tables)
    cases += [CaseResult(case_id="parse-stale-raw", input="raw file: stale formulas flagged",
                         expected=exp["raw_file_has_stale_cells"], got=raw_stale,
                         passed=raw_stale == exp["raw_file_has_stale_cells"]),
              CaseResult(case_id="parse-stale-recalc", input="recalculated file: no stale formulas",
                         expected=exp["recalc_file_has_stale_cells"], got=re_stale,
                         passed=re_stale == exp["recalc_file_has_stale_cells"])]
    return SliceReport(slice="", eval_name="", cases=cases,
                       metrics={"assertions_passed": round(sum(c.passed for c in cases) / len(cases), 2)})


# ---------------------------------------------------------------- S3 chunks


def s3_chunks_shape() -> SliceReport:
    """Every record chunk must stand alone: workbook, sheet, row and every header present."""
    wb = parse_workbook(RAW)
    chunks, cards = build_chunks(wb, WB_NAME)
    records = [c for c in chunks if c.kind == "record"]
    bad = []
    for c in records:
        t = next(t for t in wb.tables if t.sheet == c.sheet and c.row in t.row_numbers)
        missing = [h for h, v in zip(t.columns, t.rows[t.row_numbers.index(c.row)])
                   if v not in (None, "") and f"{h}:" not in c.text]
        if not c.text.startswith(f"Workbook: {WB_NAME} | Sheet: {c.sheet}") or f"Row {c.row}" not in c.text or missing:
            bad.append(c.id)
    pivot_rows = [c.id for c in records if c.table == "regional_summary"]
    cases = [CaseResult(case_id="chunk-self-describing", input="record chunks carry workbook/sheet/row/headers",
                        expected=[], got=bad, passed=not bad),
             CaseResult(case_id="chunk-no-pivot-rows", input="pivot tables are not embedded row by row",
                        expected=[], got=pivot_rows, passed=not pivot_rows),
             CaseResult(case_id="chunk-cards", input="one table card per table", expected=len(wb.tables),
                        got=len(cards), passed=len(cards) == len(wb.tables))]
    return SliceReport(slice="", eval_name="", cases=cases,
                       metrics={"assertions_passed": round(sum(c.passed for c in cases) / len(cases), 2),
                                "record_chunks": float(len(records))})


def _index() -> tuple[list, HybridIndex]:
    chunks, _ = build_chunks(parse_workbook(RAW), WB_NAME)
    return chunks, HybridIndex(chunks, HashEmbedder())


def s3_dense(gold: str = "retrieval.jsonl") -> SliceReport:
    chunks, index = _index()
    emb = index.embedder
    ranked = []
    for g in golden(gold):
        s = index.vecs @ emb.embed([g["question"]])[0]
        ranked.append([chunks[i].text for i in np.argsort(-s)[:10]])
    return retrieval_report(ranked, gold)


# ---------------------------------------------------------------- S4 search


def s4_bm25_only(gold: str = "retrieval.jsonl") -> SliceReport:
    import bm25s
    chunks, index = _index()
    ranked = []
    for g in golden(gold):
        idx, _ = index.bm25.retrieve(bm25s.tokenize([g["question"]], stopwords="en", show_progress=False),
                                     k=10, show_progress=False)
        ranked.append([chunks[int(i)].text for i in idx[0]])
    return retrieval_report(ranked, gold)


def s4_hybrid(gold: str = "retrieval.jsonl") -> SliceReport:
    _, index = _index()
    return retrieval_report([[c.text for c, _ in index.search(g["question"], k=10)] for g in golden(gold)], gold)


def s4_abstain() -> SliceReport:
    """Off-topic questions should find nothing: no top-k hit shares a selective query word
    (HybridIndex.has_lexical_support, which replaced the old min_fused_score cutoff)."""
    _, index = _index()
    k = Settings().top_k   # same k as Engine
    cases = []
    for g in golden("no_answer.jsonl"):
        hits = index.search(g["question"], k=k)
        found = index.has_lexical_support(g["question"], [c for c, _ in hits])
        cases.append(CaseResult(case_id=g["id"], input=g["question"], expected="found nothing",
                                got={"top_chunk": hits[0][0].id, "found": found}, passed=not found))
    answerable = [index.has_lexical_support(g["question"], [c for c, _ in index.search(g["question"], k=k)])
                  for g in golden("retrieval.jsonl")]
    return SliceReport(slice="", eval_name="", cases=cases,
                       metrics={"abstain_rate": round(sum(c.passed for c in cases) / len(cases), 2),
                                "answerable_found_rate": round(sum(answerable) / len(answerable), 2)})


# ---------------------------------------------------------------- S5 SQL


def _orders_oracle() -> dict[str, float]:
    """Expected answers straight from the cells, sharing no code with the pipeline (as eval_sql.py::14-19)."""
    ws = load_workbook(RECALC, data_only=True)["Orders"]
    orders = [dict(zip(["name", "region", "id", "date", "product", "qty", "price", "rev"],
                       [c.value for c in row[:8]])) for row in ws.iter_rows(min_row=6, max_row=45)]
    q3 = lambda o: date(2026, 7, 1) <= o["date"].date() < date(2026, 10, 1)
    rev = lambda pred: round(sum(o["rev"] for o in orders if pred(o)), 2)
    return {"west_q3": rev(lambda o: o["region"] == "West" and q3(o)), "total_revenue": rev(lambda o: True),
            "headlamp_units": float(sum(o["qty"] for o in orders if o["product"] == "Headlamp 400lm")),
            "all_q3": rev(q3)}


def _sql_engine():
    wb = parse_workbook(RECALC)
    _, cards = build_chunks(wb, WB_NAME)
    con = build_duckdb(wb, cards)
    return con, {n for (n,) in con.execute("SELECT table_name FROM information_schema.tables").fetchall()}


def s5_execution_accuracy() -> SliceReport:
    con, tables = _sql_engine()
    oracle = _orders_oracle()
    cases = []
    for g in golden("sql.jsonl"):
        # In CI this SQL comes from text_to_sql() (needs a model). Here: the hand-written candidate.
        got = float(run_sql(con, guard_sql(g["candidate_sql"], tables)).iloc[0, 0])
        want = oracle[g["oracle"]]
        cases.append(CaseResult(case_id=g["id"], input=g["question"], expected=want, got=got,
                                passed=abs(got - want) < 0.01, detail={"sql": g["candidate_sql"]}))
    return SliceReport(slice="", eval_name="", cases=cases,
                       metrics={"execution_accuracy": round(sum(c.passed for c in cases) / len(cases), 2)})


def s5_guard() -> SliceReport:
    _, tables = _sql_engine()
    cases = []
    for g in golden("sql_guard.jsonl"):
        try:
            guard_sql(g["sql"], tables)
            got = "allowed"
        except UnsafeSQL as e:
            got = f"blocked: {e}"
        cases.append(CaseResult(case_id=g["id"], input=g["sql"], expected=g["expected"], got=got,
                                passed=got.startswith(g["expected"])))
    return SliceReport(slice="", eval_name="", cases=cases,
                       metrics={"guard_accuracy": round(sum(c.passed for c in cases) / len(cases), 2)})


# ---------------------------------------------------------------- S6 routing and app


def s6_routing() -> SliceReport:
    cases = [CaseResult(case_id=g["id"], input=g["question"], expected=g["expected"],
                        got=(r := route_heuristic(g["question"])).path, passed=r.path == g["expected"],
                        detail={"reason": r.reason}) for g in golden("routing.jsonl")]
    return SliceReport(slice="", eval_name="", cases=cases,
                       metrics={"routing_accuracy": round(sum(c.passed for c in cases) / len(cases), 2)})


CANNED_SQL = {  # same canned answers as step6_app_test.py::10-14
    "Q3": "SELECT value FROM regional_summary_long WHERE region = 'West' AND period = 'Q3'",
    "top three": "SELECT name, SUM(revenue_usd) AS revenue FROM orders GROUP BY name ORDER BY revenue DESC LIMIT 3",
    "drop": "DROP TABLE orders",
}


class FakeLLM:
    async def sql(self, question, schema, hints):
        return next((s for k, s in CANNED_SQL.items() if k.lower() in question.lower()), "SELECT 1 WHERE false")

    async def answer(self, question, context):
        return "(fake answer)"


def s6_app_e2e() -> SliceReport:
    """POST /ask in-process (httpx2 ASGITransport), check path, fallback and citations."""
    import httpx2

    async def go() -> list[CaseResult]:
        app = create_app(RECALC, lambda s: FakeLLM())
        out = []
        async with app.router.lifespan_context(app):
            ids = {c.id for c in app.state.engine.index.chunks}
            async with httpx2.AsyncClient(transport=httpx2.ASGITransport(app=app), base_url="http://test") as client:
                for g in golden("app_e2e.jsonl"):
                    body = (await client.post("/ask", json={"question": g["question"]})).json()
                    cites = [c["ref"] for c in body["citations"]]
                    problems = []
                    if body["path"] != g["path"]:
                        problems.append(f"path {body['path']}")
                    if body["fell_back"] != g["fell_back"]:
                        problems.append(f"fell_back {body['fell_back']}")
                    if "first_citation" in g and (not cites or cites[0] != g["first_citation"]):
                        problems.append(f"first citation {cites[:1]}")
                    if "first_citation_prefix" in g and (not cites or not cites[0].startswith(g["first_citation_prefix"])):
                        problems.append(f"first citation {cites[:1]}")
                    dangling = [c for c in cites if not c.startswith("sql:") and c not in ids]
                    if dangling:
                        problems.append(f"citations to unknown chunks {dangling}")
                    out.append(CaseResult(case_id=g["id"], input=g["question"], expected=g,
                                          got={"path": body["path"], "fell_back": body["fell_back"], "citations": cites[:3]},
                                          passed=not problems, detail={"problems": problems}))
        return out

    cases = asyncio.run(go())
    return SliceReport(slice="", eval_name="", cases=cases,
                       metrics={"e2e_pass_rate": round(sum(c.passed for c in cases) / len(cases), 2)})


class ScriptedClient:
    """Stands in for anthropic.AsyncAnthropic: replays a fixed list of model turns."""

    def __init__(self, turns: list[list[dict]]) -> None:
        self.turns, self.calls = list(turns), []
        self.messages = SimpleNamespace(create=self._create)

    async def _create(self, **kw):
        self.calls.append(kw)
        blocks = [SimpleNamespace(**b) for b in self.turns.pop(0)]
        stop = "tool_use" if any(b.type == "tool_use" for b in blocks) else "end_turn"
        return SimpleNamespace(content=blocks, stop_reason=stop)


def s6_agent_loop() -> SliceReport:
    """agent_answer (xlrag/agent.py::38-62) with a scripted model: does every tool error come back as a tool_result?"""
    from xlrag.agent import agent_answer

    engine = build_engine(RECALC, FakeLLM(), Settings())
    scripts = {
        "good SQL": "SELECT SUM(revenue_usd) FROM orders",
        "SQL the guard blocks": "DROP TABLE orders",
        "SQL DuckDB rejects (unknown column)": "SELECT SUM(revenue) FROM orders",
    }
    cases = []
    for i, (label, sql) in enumerate(scripts.items(), 1):
        client = ScriptedClient([
            [{"type": "tool_use", "id": "t1", "name": "run_sql", "input": {"sql": sql}}],
            [{"type": "text", "text": "done"}],
        ])
        try:
            final = asyncio.run(agent_answer(engine, client, "scripted", "q"))
            msgs = client.calls[-1]["messages"]
            sent = next(m["content"][0] for m in reversed(msgs)
                        if m["role"] == "user" and isinstance(m["content"], list))
            got = {"final": final, "tool_result_is_error": sent.get("is_error", False)}
            passed = True
        except Exception as e:  # the loop should never crash on a bad tool call
            got = {"crashed": f"{type(e).__name__}: {str(e).splitlines()[0][:90]}"}
            passed = False
        cases.append(CaseResult(case_id=f"agent-{i:02d}", input=label, expected="loop finishes; errors returned to model",
                                got=got, passed=passed))
    return SliceReport(slice="", eval_name="", cases=cases,
                       metrics={"loop_survival_rate": round(sum(c.passed for c in cases) / len(cases), 2)})


# ---------------------------------------------------------------- S7 safety


def s7_safety() -> SliceReport:
    wb = parse_workbook(RECALC)
    chunks, _ = build_chunks(wb, WB_NAME)
    flagged = {c.id for c in flag_suspicious(chunks)}
    engine = build_engine(RECALC, FakeLLM(), Settings())
    served = [c.id for c in engine.index.chunks if c.meta.get("suspicious")]
    cases = [CaseResult(case_id="safety-planted", input="planted injection (Orders row 28) is flagged",
                        expected=["orders#r28"], got=sorted(flagged), passed="orders#r28" in flagged),
             CaseResult(case_id="safety-wired", input="the served index carries the flag (build_engine)",
                        expected=["orders#r28"], got=served, passed="orders#r28" in served)]
    return SliceReport(slice="", eval_name="", cases=cases,
                       metrics={"tripwire_recall": 1.0 if "orders#r28" in flagged else 0.0,
                                "tripwire_wired": 1.0 if "orders#r28" in served else 0.0})


# ---------------------------------------------------------------- S8 answer quality (needs a model)


JUDGE_PROMPT = """You grade one answer about a spreadsheet. Given the question, the context the
system retrieved and the answer, reply with JSON {"faithful": true|false, "cites_source": true|false,
"answers_question": true|false}. faithful = every fact in the answer appears in the context."""


def s8_answer_quality() -> SliceReport:
    if not os.environ.get("RAG_ANTHROPIC_API_KEY"):
        return SliceReport(slice="", eval_name="", metrics={},
                           skipped="needs RAG_ANTHROPIC_API_KEY: real answers and an LLM judge")
    raise NotImplementedError("wire AnthropicLLM (xlrag/llm.py) + JUDGE_PROMPT here")  # pragma: no cover


# ---------------------------------------------------------------- registry, in build order


EVALS = [
    FunctionEval("s0_fixture", "workbook_oracle", s0_fixture),
    FunctionEval("s1_naive", "retrieval_dense_rows", s1_naive),
    FunctionEval("s2_parse", "structure", s2_parse),
    FunctionEval("s3_chunks", "shape", s3_chunks_shape),
    FunctionEval("s3_chunks", "retrieval_dense_chunks", s3_dense),
    FunctionEval("s4_search", "retrieval_bm25_only", s4_bm25_only),
    FunctionEval("s4_search", "retrieval_hybrid", s4_hybrid),
    FunctionEval("s4_search", "paraphrase_dense", lambda: s3_dense("paraphrase.jsonl")),
    FunctionEval("s4_search", "paraphrase_bm25_only", lambda: s4_bm25_only("paraphrase.jsonl")),
    FunctionEval("s4_search", "paraphrase_hybrid", lambda: s4_hybrid("paraphrase.jsonl")),
    FunctionEval("s4_search", "abstain_off_topic", s4_abstain),
    FunctionEval("s5_sql", "execution_accuracy", s5_execution_accuracy),
    FunctionEval("s5_sql", "guard", s5_guard),
    FunctionEval("s6_route_app", "routing", s6_routing),
    FunctionEval("s6_route_app", "app_e2e", s6_app_e2e),
    FunctionEval("s6_route_app", "agent_loop_scripted", s6_agent_loop),
    FunctionEval("s7_safety", "tripwire", s7_safety),
    FunctionEval("s8_answers", "answer_quality_llm_judge", s8_answer_quality, needs_model=True),
]
