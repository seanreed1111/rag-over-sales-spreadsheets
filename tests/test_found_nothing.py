"""Retrieval says "found nothing" for off-topic questions (fix 2, breaking: min_fused_score is gone)."""

import asyncio

import pytest

from xlrag.router import Engine

OFF_TOPIC = ["What is the capital of France?", "How do I reset my VPN password?",
             "What is our parental leave policy?", "Which supplier makes our kayaks?",
             "How many orders did we drop on the floor?", "Which customer orders were delivered by drone?"]
ANSWERABLE = ["Which order had bent tent poles?", "Who reported flickering headlamps?",
              "Who is asking for net-60 payment terms?", "Do large refunds need approval?"]


class EchoLLM:
    async def sql(self, question, schema, hints):
        return "SELECT 1 WHERE false"   # SQL path finds nothing, so only retrieval can answer

    async def answer(self, question, context):
        return "answer"


@pytest.fixture()
def engine(index, con, parsed):
    _, _, cards = parsed
    return Engine(index, con, cards, EchoLLM())


@pytest.mark.parametrize("question", OFF_TOPIC)
def test_off_topic_questions_find_nothing(engine, question):
    assert asyncio.run(engine._via_retrieval(question)) is None


@pytest.mark.parametrize("question", ANSWERABLE)
def test_answerable_questions_still_retrieve(engine, question):
    ans = asyncio.run(engine._via_retrieval(question))
    assert ans is not None and ans.citations


def test_off_topic_question_end_to_end_says_not_found(engine):
    ans = asyncio.run(engine.ask("How many orders did we drop on the floor?"))
    assert ans.answer == "I couldn't find that in the workbook."
    assert ans.fell_back and not ans.citations


def test_min_fused_score_is_removed(index, con, parsed):
    _, _, cards = parsed
    with pytest.raises(TypeError):
        Engine(index, con, cards, EchoLLM(), min_fused_score=0.025)
