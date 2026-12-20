"""Production adapters. NOT RUN in the sandbox: no API keys, no network to these hosts.
httpx2 2.18.1 for HTTP (async-first), cohere 7.4.0 for rerank."""

import httpx2
import numpy as np

VOYAGE_URL = "https://api.voyageai.com/v1/embeddings"


class VoyageEmbedder:
    def __init__(self, api_key: str, model: str = "voyage-4") -> None:
        self.model, self.headers = model, {"Authorization": f"Bearer {api_key}"}

    def _norm(self, data: list[dict]) -> np.ndarray:
        v = np.array([d["embedding"] for d in sorted(data, key=lambda d: d["index"])], dtype=np.float32)
        return v / np.linalg.norm(v, axis=1, keepdims=True)

    def embed(self, texts: list[str], input_type: str = "document") -> np.ndarray:
        """Sync, for the offline indexing job. Batches of up to 1,000 inputs per request."""
        out = []
        with httpx2.Client(timeout=60, headers=self.headers) as client:
            for i in range(0, len(texts), 1000):
                r = client.post(VOYAGE_URL, json={"input": texts[i:i + 1000], "model": self.model,
                                                  "input_type": input_type})
                r.raise_for_status()
                out.append(self._norm(r.json()["data"]))
        return np.vstack(out)

    async def aembed_query(self, client: httpx2.AsyncClient, text: str) -> np.ndarray:
        """Async, for the request path. Reuse one AsyncClient for the app's lifetime."""
        r = await client.post(VOYAGE_URL, headers=self.headers,
                              json={"input": [text], "model": self.model, "input_type": "query"})
        r.raise_for_status()
        return self._norm(r.json()["data"])[0]


class CohereReranker:
    def __init__(self, api_key: str, model: str = "rerank-v4.0-fast") -> None:
        import cohere
        self.client, self.model = cohere.AsyncClientV2(api_key=api_key), model

    async def rerank(self, query: str, docs: list[str], top_n: int) -> list[int]:
        res = await self.client.rerank(model=self.model, query=query, documents=docs, top_n=top_n)
        return [r.index for r in res.results]
