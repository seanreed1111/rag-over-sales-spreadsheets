"""Step 1: the simplest thing that works. Every row of every sheet becomes text,
gets embedded, and the top-k rows go to the LLM."""

import numpy as np
import pandas as pd

from xlrag.embed import HashEmbedder

PATH = "data/northwind_fy2026_sales.xlsx"


def load_rows(path: str) -> list[dict]:
    sheets = pd.read_excel(path, sheet_name=None, engine="calamine")  # {sheet_name: DataFrame}
    rows = []
    for sheet, df in sheets.items():
        for i, rec in df.iterrows():
            text = "; ".join(f"{k}: {v}" for k, v in rec.items() if pd.notna(v))
            if text:
                rows.append({"sheet": sheet, "row": i + 2, "text": text})
    return rows


def search(query: str, rows: list[dict], vecs: np.ndarray, emb, k: int = 3) -> list[dict]:
    scores = vecs @ emb.embed([query])[0]
    return [rows[i] | {"score": float(scores[i])} for i in np.argsort(-scores)[:k]]


if __name__ == "__main__":
    emb = HashEmbedder()
    rows = load_rows(PATH)
    vecs = emb.embed([r["text"] for r in rows])
    print(f"{len(rows)} row-chunks\n")
    print("Example chunk:\n ", rows[5]["text"], "\n")
    for q in ["Which order had bent tent poles?", "What was West revenue in Q3?"]:
        print("Q:", q)
        for hit in search(q, rows, vecs, emb):
            print(f"  {hit['score']:.2f} [{hit['sheet']} r{hit['row']}] {hit['text'][:110]}")
        print()
