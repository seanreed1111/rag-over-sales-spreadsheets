"""Tiny retrieval eval: does the right row show up in the top k?
Same offline embedder for every pipeline, so only parsing/chunking/search differ."""

import numpy as np

import step1_naive as naive
from xlrag.chunks import build_chunks
from xlrag.embed import HashEmbedder
from xlrag.parse import parse_workbook
from xlrag.search import HybridIndex

GOLDEN = [  # (question, substring that only the right chunk contains)
    ("Which order had bent tent poles?", "SO-1015"),
    ("Which shipment was held up by a strike at a European port?", "SO-1010"),
    ("Who reported flickering headlamps?", "SO-1034"),
    ("Which order was for a scout troop?", "SO-1028"),
    ("Which customer needed delivery split across two sites?", "SO-1004"),
    ("Which customer wants to private-label trekking poles?", "private-label"),
    ("Who is asking for net-60 payment terms?", "net-60"),
    ("Which account was disrupted by hurricanes?", "Hurricane"),
    ("Who is interested in a tent buy-back program?", "buy-back"),
    ("Which customer paused orders over a pricing dispute?", "pricing dispute"),
    ("What does reason code DMG mean?", "Damaged in transit"),
    ("Do large refunds need approval?", "finance approval"),
]


def score(ranked_texts: list[list[str]]) -> dict:
    ranks = []
    for (_, needle), texts in zip(GOLDEN, ranked_texts):
        r = next((i + 1 for i, t in enumerate(texts) if needle in t), None)
        ranks.append(r)
    hit = lambda k: np.mean([r is not None and r <= k for r in ranks])
    mrr = np.mean([1 / r if r else 0 for r in ranks])
    return {"hit@1": round(float(hit(1)), 2), "hit@3": round(float(hit(3)), 2), "MRR@10": round(float(mrr), 2)}


emb = HashEmbedder()
rows = naive.load_rows(naive.PATH)
vecs = emb.embed([r["text"] for r in rows])
step1 = [[h["text"] for h in naive.search(q, rows, vecs, emb, k=10)] for q, _ in GOLDEN]

wb = parse_workbook(naive.PATH)
chunks, _ = build_chunks(wb, "northwind_fy2026_sales.xlsx")
index = HybridIndex(chunks, emb)
cvecs = index.vecs
dense_only = []
for q, _ in GOLDEN:
    s = cvecs @ emb.embed([q])[0]
    dense_only.append([chunks[i].text for i in np.argsort(-s)[:10]])
hybrid = [[c.text for c, _ in index.search(q, k=10)] for q, _ in GOLDEN]

print(f"{len(GOLDEN)} questions")
print("step 1  naive rows, dense     ", score(step1))
print("step 3  record chunks, dense  ", score(dense_only))
print("step 4  record chunks, hybrid ", score(hybrid))
