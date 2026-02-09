import json, sqlite3, requests, numpy as np, faiss

DB = "/Users/xiaofushan/projects/prd-generator/data/prdgen.sqlite3"
IDX = "/Users/xiaofushan/projects/prd-generator/data/vector/prd_corpus.faiss"
MAP = "/Users/xiaofushan/projects/prd-generator/data/vector/id_map.json"
OLLAMA_URL = "http://localhost:11434/api/embeddings"

with open(MAP, "r", encoding="utf-8") as f:
    m = json.load(f)
model = m["model"]
ids = m["ids"]

def embed(q: str):
    r = requests.post(OLLAMA_URL, json={"model": model, "prompt": q}, timeout=120)
    r.raise_for_status()
    return r.json()["embedding"]

query = "大宗订单调度 30分钟过期释放 预约日历不一致处理"
q = np.array([embed(query)], dtype="float32")
faiss.normalize_L2(q)

index = faiss.read_index(IDX)
D, I = index.search(q, 6)

conn = sqlite3.connect(DB)
cur = conn.cursor()

print("Query:", query)
for rank, idx in enumerate(I[0], 1):
    cid = ids[idx]
    sec, preview = cur.execute(
        "SELECT section, substr(content,1,140) FROM prd_corpus WHERE id=?",
        (cid,)
    ).fetchone()
    print(f"{rank}. id={cid} section={sec} score={D[0][rank-1]:.4f}")
    print("   ", preview, "\\n")

conn.close()
