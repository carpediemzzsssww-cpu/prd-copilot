import json
import sqlite3
from pathlib import Path

import numpy as np
import requests
import faiss

DB_PATH = Path("data/prdgen.sqlite3")
VEC_DIR = Path("data/vector")
VEC_DIR.mkdir(parents=True, exist_ok=True)

FAISS_INDEX_PATH = VEC_DIR / "prd_corpus.faiss"
FAISS_IDMAP_PATH = VEC_DIR / "id_map.json"

OLLAMA_EMBED_URL = "http://localhost:11434/api/embeddings"
EMBED_MODEL = "bge-m3"   # 你现有 id_map 里就是 bge-m3，先保持一致最稳

def embed(text: str):
    r = requests.post(
        OLLAMA_EMBED_URL,
        json={"model": EMBED_MODEL, "prompt": text},
        timeout=120,
        proxies={"http": None, "https": None},
    )
    r.raise_for_status()
    data = r.json() or {}
    v = data.get("embedding")
    if not v:
        raise RuntimeError("Empty embedding from Ollama")
    return np.array(v, dtype="float32")

def main():
    conn = sqlite3.connect(str(DB_PATH))
    conn.row_factory = sqlite3.Row
    cur = conn.cursor()

    rows = cur.execute("""
        SELECT id, content
        FROM prd_corpus
        ORDER BY id ASC
    """).fetchall()

    if not rows:
        raise RuntimeError("No rows in prd_corpus")

    vecs = []
    ids = []
    for r in rows:
        txt = (r["content"] or "").strip()
        if not txt:
            continue
        vecs.append(embed(txt))
        ids.append(int(r["id"]))

    X = np.vstack(vecs).astype("float32")
    faiss.normalize_L2(X)

    dim = X.shape[1]
    index = faiss.IndexFlatIP(dim)
    index.add(X)

    faiss.write_index(index, str(FAISS_INDEX_PATH))
    with open(FAISS_IDMAP_PATH, "w", encoding="utf-8") as f:
        json.dump({"model": EMBED_MODEL, "ids": ids}, f, ensure_ascii=False, indent=2)

    print(f"Done. vectors={len(ids)}, dim={dim}")
    print(f"Saved: {FAISS_INDEX_PATH}")
    print(f"Saved: {FAISS_IDMAP_PATH}")

if __name__ == "__main__":
    main()
