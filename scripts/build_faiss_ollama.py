import os, json, sqlite3, requests, numpy as np, faiss

DB = "/Users/xiaofushan/projects/prd-generator/data/prdgen.sqlite3"
OUT_DIR = "/Users/xiaofushan/projects/prd-generator/data/vector"
OLLAMA_URL = "http://localhost:11434/api/embeddings"
MODEL = "bge-m3"

os.makedirs(OUT_DIR, exist_ok=True)

def embed(text: str):
    r = requests.post(OLLAMA_URL, json={"model": MODEL, "prompt": text}, timeout=120)
    r.raise_for_status()
    return r.json()["embedding"]

conn = sqlite3.connect(DB)
cur = conn.cursor()

rows = cur.execute("""
SELECT id, content
FROM prd_corpus
WHERE content IS NOT NULL AND length(content) > 0
ORDER BY id
""").fetchall()

ids = [r[0] for r in rows]
texts = [r[1] for r in rows]

if not texts:
    raise RuntimeError("prd_corpus is empty")

vecs = []
for i, t in enumerate(texts, 1):
    vecs.append(embed(t))
    if i % 5 == 0 or i == len(texts):
        print(f"embedded {i}/{len(texts)}")

emb = np.array(vecs, dtype="float32")
faiss.normalize_L2(emb)

index = faiss.IndexFlatIP(emb.shape[1])
index.add(emb)

faiss.write_index(index, os.path.join(OUT_DIR, "prd_corpus.faiss"))
with open(os.path.join(OUT_DIR, "id_map.json"), "w", encoding="utf-8") as f:
    json.dump({"model": MODEL, "ids": ids}, f, ensure_ascii=False, indent=2)

print("index built:", len(ids), "dim:", emb.shape[1])
conn.close()
