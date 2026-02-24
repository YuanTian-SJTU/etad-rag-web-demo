import json
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
IN_FILE = ROOT / "data" / "text_cache" / "pages.jsonl"
OUT_FILE = ROOT / "data" / "text_cache" / "chunks.jsonl"

# 简单切块策略（小白友好）：
# 1) 先按空行/多空格分段
# 2) 再把过长段落按字符长度切开（避免太长）
MAX_CHARS = 900
MIN_CHARS = 120

def split_paragraphs(text: str):
    # 统一换行
    t = text.replace("\r\n", "\n").replace("\r", "\n")
    # 按空行切
    parts = re.split(r"\n\s*\n+", t)
    # 清理
    parts = [p.strip() for p in parts if p.strip()]
    return parts

def split_long(p: str):
    if len(p) <= MAX_CHARS:
        return [p]
    out = []
    start = 0
    while start < len(p):
        out.append(p[start:start+MAX_CHARS].strip())
        start += MAX_CHARS
    return [x for x in out if x]

def main():
    if not IN_FILE.exists():
        raise SystemExit(f"Missing {IN_FILE}")

    n_pages = 0
    n_chunks = 0

    with IN_FILE.open("r", encoding="utf-8") as fin, OUT_FILE.open("w", encoding="utf-8") as fout:
        for line in fin:
            rec = json.loads(line)
            n_pages += 1
            doc = rec["doc"]
            fn = rec["filename"]
            page = rec["page"]
            text = rec["text"] or ""

            paras = split_paragraphs(text)
            # 合并过短段落（减少噪音）
            merged = []
            buf = ""
            for p in paras:
                if len(buf) < MIN_CHARS:
                    buf = (buf + "\n" + p).strip() if buf else p
                else:
                    merged.append(buf)
                    buf = p
            if buf:
                merged.append(buf)

            for idx, para in enumerate(merged, start=1):
                for j, chunk in enumerate(split_long(para), start=1):
                    out = {
                        "doc": doc,
                        "filename": fn,
                        "page": page,
                        "chunk_id": f"p{page:04d}_c{idx:02d}_{j:02d}",
                        "text": chunk
                    }
                    fout.write(json.dumps(out, ensure_ascii=False) + "\n")
                    n_chunks += 1

    print(f"Wrote {OUT_FILE}")
    print(f"Pages: {n_pages}, Chunks: {n_chunks}")

if __name__ == "__main__":
    main()
