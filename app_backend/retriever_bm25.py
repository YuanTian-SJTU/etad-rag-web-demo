import json
import re
from pathlib import Path
from rank_bm25 import BM25Okapi

ROOT = Path(__file__).resolve().parents[1]
CHUNK_FILE = ROOT / "data" / "text_cache" / "chunks.jsonl"

_word_re = re.compile(r"[A-Za-z0-9]+|[\u4e00-\u9fff]+")
_line_end_num = re.compile(r"\b\d+\s*$")
_dot_leader = re.compile(r"\.{4,}\s*\d+\s*$")  # ..... 12

# 封面/签字/目录常见噪声
NOISE_PATTERNS = [
    r"\bedited\b", r"\breviewed\b", r"\bapproved\b", r"\breleased\b",
    r"\bcontents\b", r"table of contents",
    r"document number", r"issue/revision", r"\bdate:\b",
    r"\besa unclassified\b", r"for official use",
]

# 默认忽略每份PDF的前几页（封面/目录最集中）
IGNORE_FIRST_PAGES = {
    "ETAD_PDD": 3,
    "ETAD_PFS": 4,
    "ETAD_ATBD": 4,
    "ITC_Update": 2,
    "L1_DAD": 4,
}

def tokenize(text: str):
    return _word_re.findall((text or "").lower())

def looks_like_toc(text: str) -> bool:
    """
    目录特征：
    - 多行以数字结尾（页码）
    - 多行出现 dotted leader: ....... 12
    """
    t = (text or "").strip()
    if len(t) < 80:
        return False
    lines = [ln.strip() for ln in t.splitlines() if ln.strip()]
    if len(lines) < 6:
        return False

    endnum = sum(1 for ln in lines if _line_end_num.search(ln))
    dotted = sum(1 for ln in lines if _dot_leader.search(ln))

    # 目录一般 endnum/dotted 占比很高
    if dotted >= 3:
        return True
    if endnum / max(1, len(lines)) >= 0.45:
        return True
    return False

def is_noise(text: str) -> bool:
    t = (text or "").lower()
    if len(t) < 60:
        return True
    if looks_like_toc(text):
        return True
    for p in NOISE_PATTERNS:
        if re.search(p, t):
            return True
    return False

class BM25Retriever:
    def __init__(self):
        self.chunks = []
        self.corpus_tokens = []
        self.bm25 = None

    def load(self):
        if not CHUNK_FILE.exists():
            raise FileNotFoundError(f"Missing {CHUNK_FILE}")

        self.chunks.clear()
        self.corpus_tokens.clear()

        with CHUNK_FILE.open("r", encoding="utf-8") as f:
            for line in f:
                rec = json.loads(line)
                text = rec.get("text", "") or ""
                self.chunks.append(rec)
                self.corpus_tokens.append(tokenize(text))

        self.bm25 = BM25Okapi(self.corpus_tokens)

    def search(self, query: str, k: int = 5):
        if self.bm25 is None:
            self.load()

        q = (query or "").strip().lower()
        q_tokens = tokenize(q)
        scores = self.bm25.get_scores(q_tokens)

        candidate_n = min(len(scores), max(80, k * 30))
        top_idx = sorted(range(len(scores)), key=lambda i: scores[i], reverse=True)[:candidate_n]

        results = []
        for i in top_idx:
            c = self.chunks[i]
            doc = c.get("doc", "UNKNOWN")
            page = int(c.get("page", 0) or 0)
            text = c.get("text", "") or ""

            # 如果用户不是在问“目录/章节”，默认跳过每份PDF前几页
            if ("目录" not in q) and ("contents" not in q) and ("chapter" not in q):
                if page > 0 and page <= IGNORE_FIRST_PAGES.get(doc, 0):
                    continue

            if is_noise(text):
                continue

            results.append({
                "doc": doc,
                "filename": c.get("filename", ""),
                "page": page,
                "chunk_id": c.get("chunk_id", ""),
                "score": float(scores[i]),
                "snippet": (text[:380] + ("..." if len(text) > 380 else ""))
            })
            if len(results) >= k:
                break

        return results

retriever = BM25Retriever()
