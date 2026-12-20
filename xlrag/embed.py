"""Embedders behind one small Protocol.

HashEmbedder is an offline stand-in so every snippet runs without an API key
or a model download. It is lexical (character n-grams), not semantic.
In production, swap in VoyageEmbedder or CohereEmbedder.
"""

from typing import Protocol
import hashlib

import numpy as np


class Embedder(Protocol):
    def embed(self, texts: list[str]) -> np.ndarray: ...  # shape (n, dim), L2-normalised


class HashEmbedder:
    def __init__(self, dim: int = 2048, ngram: tuple[int, int] = (3, 5)) -> None:
        self.dim, self.ngram = dim, ngram

    def _vec(self, text: str) -> np.ndarray:
        v = np.zeros(self.dim, dtype=np.float32)
        t = f" {text.lower()} "
        for n in range(self.ngram[0], self.ngram[1] + 1):
            for i in range(len(t) - n + 1):
                h = int.from_bytes(hashlib.blake2b(t[i:i + n].encode(), digest_size=8).digest(), "little")
                v[h % self.dim] += 1.0
        norm = np.linalg.norm(v)
        return v / norm if norm else v

    def embed(self, texts: list[str]) -> np.ndarray:
        return np.vstack([self._vec(t) for t in texts])
