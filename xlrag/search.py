"""Step 4: hybrid search (BM25 + vectors) fused with reciprocal rank fusion,
metadata pre-filters, and an optional reranker."""

from __future__ import annotations

from collections import Counter
from typing import Protocol

import bm25s
import numpy as np

from .chunks import Chunk
from .embed import Embedder


class Reranker(Protocol):
    async def rerank(self, query: str, docs: list[str], top_n: int) -> list[int]: ...


class HybridIndex:
    def __init__(self, chunks: list[Chunk], embedder: Embedder) -> None:
        self.chunks, self.embedder = chunks, embedder
        self.vecs = embedder.embed([c.text for c in chunks])
        self.bm25 = bm25s.BM25()
        self.bm25.index(bm25s.tokenize([c.text for c in chunks], stopwords="en", show_progress=False),
                        show_progress=False)
        # Per-chunk word sets and document frequencies, for the "found nothing" check.
        self._terms = [set(t) for t in _words([c.text for c in chunks])]
        self._doc_freq = Counter(t for terms in self._terms for t in terms)
        self._pos = {id(c): i for i, c in enumerate(chunks)}

    def _allowed(self, where: dict | None, kinds: set[str] | None) -> np.ndarray:
        ok = np.ones(len(self.chunks), dtype=bool)
        for i, c in enumerate(self.chunks):
            if kinds and c.kind not in kinds:
                ok[i] = False
            elif where and any(str(c.meta.get(k, c.model_dump().get(k))) != str(v) for k, v in where.items()):
                ok[i] = False
        return ok

    def search(self, query: str, k: int = 5, where: dict | None = None,
               kinds: set[str] | None = None, rrf_k: int = 60) -> list[tuple[Chunk, float]]:
        ok = self._allowed(where, kinds)
        # dense ranking
        dense = self.vecs @ self.embedder.embed([query])[0]
        dense[~ok] = -np.inf
        dense_rank = [i for i in np.argsort(-dense) if ok[i]]
        # sparse ranking
        idx, _ = self.bm25.retrieve(bm25s.tokenize([query], stopwords="en", show_progress=False),
                                    k=len(self.chunks), show_progress=False)
        sparse_rank = [int(i) for i in idx[0] if ok[int(i)]]
        # reciprocal rank fusion: score = sum 1 / (rrf_k + rank)
        fused: dict[int, float] = {}
        for ranking in (dense_rank, sparse_rank):
            for rank, i in enumerate(ranking[: 4 * k]):
                fused[i] = fused.get(i, 0.0) + 1.0 / (rrf_k + rank + 1)
        best = sorted(fused, key=fused.get, reverse=True)[:k]
        return [(self.chunks[i], fused[i]) for i in best]

    def has_lexical_support(self, query: str, hits: list[Chunk], max_term_share: float = 0.5) -> bool:
        """True when a hit shares a selective word with the query: one found in at most
        max_term_share of all chunks. Fused RRF scores only encode rank, so an off-topic question
        scores like a real one; words such as "orders" or "customer" appear in most chunks and
        prove nothing. With a semantic embedder or a reranker, threshold the reranker score instead."""
        limit = max_term_share * len(self.chunks)
        selective = {t for t in _words([query])[0] if 0 < self._doc_freq[t] <= limit}
        return any(selective & self._terms[self._pos[id(c)]] for c in hits if id(c) in self._pos)


def _words(texts: list[str]) -> list[list[str]]:
    """Lower-cased words without English stopwords, tokenised exactly as the BM25 index is."""
    return bm25s.tokenize(texts, stopwords="en", return_ids=False, show_progress=False)
