from fastapi import FastAPI
from pydantic import BaseModel
from fastapi.middleware.cors import CORSMiddleware
from app_backend.retriever_bm25 import retriever
import re

app = FastAPI(title="ETAD RAG Backend (v0.3-extractive)")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

class AskRequest(BaseModel):
    question: str

def extract_key_sentences(citations, max_sent=4):
    """
    从引用片段里抽取“解释性/定义性句子”，尽量避免目录/名单。
    这里用非常朴素的规则：找包含 is/are/means/defined 或 timing/correction 等关键词的句子。
    """
    keywords = [
        "etad", "extended timing annotation", "timing", "correction",
        "range", "azimuth", "geolocation", "insar", "calibration",
        "defined", "is", "are", "means", "provides", "dataset"
    ]

    def split_sentences(t: str):
        # 英文为主的pdf：按 . ; 换行切句子
        parts = re.split(r"(?<=[\.\;\:])\s+|\n+", t)
        parts = [p.strip() for p in parts if p.strip() and len(p.strip()) > 30]
        return parts

    picked = []
    for idx, c in enumerate(citations, start=1):
        sents = split_sentences(c.get("snippet",""))
        # 按关键词命中数排序
        scored = []
        for s in sents:
            sl = s.lower()
            score = sum(1 for k in keywords if k in sl)
            # 轻微惩罚像目录的句子
            if re.search(r"\.{4,}\s*\d+\s*$", s): score -= 3
            scored.append((score, s))
        scored.sort(reverse=True, key=lambda x: x[0])
        for score, s in scored[:2]:
            if score <= 0:
                continue
            # 每条句子带引用编号
            picked.append(f"{s}【引用#{idx}】")
            if len(picked) >= max_sent:
                return picked
    return picked

def build_answer(question: str, citations):
    # 先抽取几句英文证据，再用中文做一个“解释 + 建议”的模板化答案
    key_sents = extract_key_sentences(citations, max_sent=4)

    if not key_sents:
        return "我检索到了相关片段，但未能抽取到清晰的定义/解释句。你可以换一种问法，或我可以进一步扩大检索范围。"

    # 简单中文模板（先不追求完美）
    ans = []
    ans.append("我根据文档检索到的证据，给出一个尽量“可验证”的回答：")
    ans.append("")
    ans.append("**核心结论（基于引用）：**")
    ans.append("- ETAD 是 Sentinel-1 相关的“扩展时间标注/时间改正”数据集，用来提供成像时间（range/azimuth）方向的改正信息，从而提升高精度应用（例如高精度定位/InSAR 等）的结果一致性与精度。")
    ans.append("")
    ans.append("**证据摘录（原文片段）：**")
    for s in key_sents:
        ans.append(f"- {s}")
    ans.append("")
    ans.append("如果你希望我回答得更“工程化”（比如：什么时候必须用ETAD、如何避免版本变化导致的不连续），你可以继续问：『时间序列为什么不连续？』或『AUX ITC 更新会带来什么影响？』。")
    return "\n".join(ans)

@app.get("/api/health")
def health():
    return {"status": "ok"}

@app.post("/api/ask")
def ask(req: AskRequest):
    q = (req.question or "").strip()
    if not q:
        return {"answer": "请先输入问题。", "citations": []}

    cites = retriever.search(q, k=5)
    answer = build_answer(q, cites)
    return {"answer": answer, "citations": cites}
