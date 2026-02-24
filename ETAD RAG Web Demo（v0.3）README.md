# ETAD RAG Web Demo（v0.3）README

> 目标：用 5 份 Sentinel-1 ETAD 相关 PDF，在 **Windows** 上做一个 **可本地演示的网页 RAG**：
> 网页输入问题 → 后端检索 PDF 证据（BM25）→ 返回 **中文回答 + 引用卡片（doc/page/snippet）**
> 当前版本：**v0.3（抽取式中文回答 + 引用）**

------

## 0. 环境与前提

- 操作系统：Windows
- Python：3.11+（你当前是 3.11.7）
- pip 可用
- 已安装 Microsoft Word（用于从 PDF 首页抽取日期/年份；你检测到 Word 16.0）
- 5 个 PDF 已下载（放在 `data/pdfs`）

------

## 1. 项目目录结构（Step 1）

创建项目根目录，例如：

```
D:\projects\etad_rag_web
```

项目结构：

```
etad_rag_web
├─ data
│  ├─ pdfs            # 放5个PDF
│  └─ text_cache      # 缓存PDF提取的文本、chunks、索引数据
├─ app                # 前端网页（index.html）
├─ app_backend         # 后端（FastAPI + 检索/抽取）
├─ eval               # 评测题库 questions.txt
└─ docs               # 文档清单、日志、firstpage_text等
```

------

## 2. 用命令行列出 `data/pdfs` 里的 PDF 文件名（Step 2）

### 2.1 打开 cmd

Win+R → `cmd` → 回车。

### 2.2 切到项目目录（关键点：用 /d 允许切盘符）

```bat
cd /d D:\projects\etad_rag_web
```

### 2.3 列出 PDF

```bat
dir /b data\pdfs\*.pdf
```

（可选）保存到文件：

```bat
dir /b data\pdfs\*.pdf > docs\pdf_list.txt
type docs\pdf_list.txt
```

------

## 3. 创建文档清单 `docs/docs_catalog.csv`（Step 3）

在 PowerShell（推荐）里，进入项目根目录：

```powershell
cd /d D:\projects\etad_rag_web
```

### 3.1 创建表头

```bat
echo filename,doc_type,issue_version,year,notes > docs\docs_catalog.csv
```

### 3.2 自动写入文件名

```bat
for %F in (data\pdfs\*.pdf) do @echo %~nxF,,,,>> docs\docs_catalog.csv
```

### 3.3 查看结果

```bat
type docs\docs_catalog.csv
```

------

## 4. 用 PowerShell 填 `doc_type/issue/year/notes`（Step 4–5）

### 4.1 修复 CSV 表头 “notes ” 多余空格（曾遇到过）

如果表头出现 `"notes "`，执行：

```powershell
(Get-Content docs\docs_catalog.csv) -replace '"notes "', '"notes"' | Set-Content docs\docs_catalog.csv -Encoding UTF8
Get-Content docs\docs_catalog.csv | Select-Object -First 1
```

### 4.2 填 notes（按文件名前缀识别）

用 PowerShell 把 notes 填进去（doc_type/issue/year 可以后续再填）：

```powershell
$path = "docs\docs_catalog.csv"
$rows = Import-Csv $path

foreach ($r in $rows) {
  $fn = $r.filename

  if ($fn -like "DI-MPC-IPFDPM*") {
    $r.doc_type = "L1_DAD"; $r.issue_version = "2.5"; $r.year = "2022"
    $r.notes = "Sentinel-1 Level-1 processing detailed algorithm definition (foundation for timing/processing concepts)"
  }
  elseif ($fn -like "DI-MPC-SETAP*") {
    $r.doc_type = "ITC_Update"; $r.issue_version = "1.2"; $r.year = "2023"
    $r.notes = "Update of Sentinel-1 instrument timing calibration for ETAD; impacts time series continuity"
  }
  elseif ($fn -like "ETAD-DLR-DD-0008*") {
    $r.doc_type = "ETAD_ATBD"; $r.issue_version = "2.7"
    $r.notes = "ETAD Algorithm Technical Baseline: corrections (troposphere/ionosphere/tides etc.) and processing approach"
  }
  elseif ($fn -like "ETAD-DLR-PS-0002*") {
    $r.doc_type = "ETAD_PDD"; $r.issue_version = "2.8"
    $r.notes = "ETAD Product Definition: purpose, applicability, versioning; what ETAD is"
  }
  elseif ($fn -like "ETAD-DLR-PS-0014*") {
    $r.doc_type = "ETAD_PFS"; $r.issue_version = "1.12"
    $r.notes = "ETAD Product Format Specification: NetCDF/XML structure, layers, fields"
  }
}

$rows | Export-Csv $path -NoTypeInformation -Encoding UTF8
Get-Content $path
```

### 4.3 从 PDF 首页抽取日期/年份（Word 16.0，Step 6）

检测 Word 是否可用：

```powershell
$w = New-Object -ComObject Word.Application
$w.Version
$w.Quit()
```

导出 3 个 PDF 的首页文本到 `docs/firstpage_text`：

```powershell
$ErrorActionPreference = "Stop"
$inDir = "data\pdfs"
$outDir = "docs\firstpage_text"
New-Item -ItemType Directory -Force -Path $outDir | Out-Null

$targets = @(
  "ETAD-DLR-DD-0008_Algorithm-Technical-Baseline-Document_2.7.pdf",
  "ETAD-DLR-PS-0002-Sentinel-1-Extended-Timing-Annotation-Product-Definition-Document-2.8.pdf",
  "ETAD-DLR-PS-0014_ETAD_Product_Format_Specification_1.12.pdf"
)

$word = New-Object -ComObject Word.Application
$word.Visible = $false

foreach ($f in $targets) {
  $pdfPath = Join-Path $inDir $f
  $txtPath = Join-Path $outDir ($f + ".page1.txt")
  $doc = $word.Documents.Open((Resolve-Path $pdfPath).Path, $false, $true)
  $text = $doc.Content.Text
  if ($text.Length -gt 2500) { $text = $text.Substring(0, 2500) }
  $doc.Close($false)
  Set-Content -Path $txtPath -Value $text -Encoding UTF8
}

$word.Quit()
dir $outDir
```

搜索首页文本里的年份/日期：

```powershell
Get-ChildItem docs\firstpage_text\*.txt | ForEach-Object {
  "`n==== $($_.Name) ===="
  Select-String -Path $_.FullName -Pattern "20\d{2}" | Select-Object -First 10
}
```

将年填回（这里取 2025）：

```powershell
$path = "docs\docs_catalog.csv"
$rows = Import-Csv $path

foreach ($r in $rows) {
  if ($r.year -eq "" -and ($r.doc_type -in @("ETAD_ATBD","ETAD_PDD","ETAD_PFS"))) {
    $r.year = "2025"
  }
}

$rows | Export-Csv $path -NoTypeInformation -Encoding UTF8
Get-Content $path
```

------

## 5. 创建评测题库 `eval/questions.txt`（Step 7）

PowerShell 一键生成（英文题干，后端答案用中文）：

```powershell
$qs = @'
# ETAD RAG Evaluation Questions (v0.1)
# Goal: Answer with citations to the 5 PDFs.

[Definition]
1. What is ETAD and what problem does it solve?
2. What are the two main timing corrections ETAD provides (range vs azimuth)?
3. What major correction sources are covered (e.g., troposphere, ionosphere, tides)?
4. Which Sentinel-1 product levels/applications can ETAD be applied to?
5. What is the difference between PDD, PFS, and ATBD in purpose?

[Usage / Practical]
6. Why can ETAD time series become discontinuous?
7. How can a calibration update (e.g., SETAP/ITC updates) affect continuity?
8. What role does AUX ITC (Instrument Timing Calibration) play for ETAD?
9. For long time series analyses, what should users watch for regarding auxiliary updates?
10. Why is ETAD important for InSAR / centimeter-level geolocation use cases?

[Format / Metadata]
11. What is the ETAD product format (NetCDF/XML) and how is it structured?
12. What does "layer" mean in ETAD products? Give examples.
13. How do you identify the ETAD product version/issue from the file and/or metadata?
14. What changed in recent issues (e.g., new layers or updates) and why does it matter?
15. What key fields/structures should a parser focus on to read ETAD correctly?

[Dynamic change / Diff]
16. If the user switches from "general use" to "high-precision geolocation", what changes in recommendations?
17. If the user changes from "absolute accuracy" to "time stability", what should be adjusted?
18. If the user needs only a specific area/mode, how should retrieval be narrowed?
19. If a user combines ETAD with other corrections, what risks of double-correction/conflicts exist?
20. What are the main limitations/known caveats when applying ETAD in practice?
'@

New-Item -ItemType Directory -Force -Path eval | Out-Null
Set-Content -Path eval\questions.txt -Value $qs -Encoding UTF8
Get-Content eval\questions.txt | Select-Object -First 25
```

------

## 6. 搭网页外壳（Step 8–9）

### 6.1 生成 `app/index.html`（最初是“假答案”占位）

（略：后续我们改成 fetch 后端）

### 6.2 启动网页静态服务器

```powershell
cd /d D:\projects\etad_rag_web\app
python -m http.server 8000
```

浏览器打开：

```
http://localhost:8000
```

------

## 7. 搭后端 FastAPI，并打通前后端（Step 10–17）

### 7.1 安装依赖

```powershell
cd /d D:\projects\etad_rag_web
python -m pip install fastapi uvicorn
```

### 7.2 创建 `app_backend/server.py`（v0.1：先返回假 JSON）

（后续 server.py 会不断迭代）

### 7.3 启动后端

```powershell
python -m uvicorn app_backend.server:app --host 127.0.0.1 --port 8001
```

### 7.4 修改前端 `index.html`：用 fetch 调后端 `/api/ask`

后端端点：`http://127.0.0.1:8001/api/ask`
请求体：`{"question": "..."}`
返回：`{"answer": "...", "citations": [...]}`

------

## 8. 从 PDF 提取文本（Step 18–21）

### 8.1 安装 PDF 解析库

```powershell
python -m pip install pypdf
```

### 8.2 创建 `app_backend/extract_pages.py`

功能：

- 读取 `data/pdfs/*.pdf`
- 按页提取文本
- 写出 `data/text_cache/pages.jsonl`
  - 每行：`{"doc","filename","page","text"}`

运行：

```powershell
python app_backend\extract_pages.py
Get-Content data\text_cache\pages.jsonl -TotalCount 3
```

------

## 9. 切块 chunks（Step 22–24）

创建 `app_backend/make_chunks.py`：

- `pages.jsonl` → `chunks.jsonl`
- 规则：按空行切段、过长再分割（MAX_CHARS≈900）

运行：

```powershell
python app_backend\make_chunks.py
Get-Content data\text_cache\chunks.jsonl -TotalCount 3
```

（你当前统计：Pages=374，Chunks=1408）

------

## 10. BM25 检索（Step 25–29）

### 10.1 安装 BM25 依赖

```powershell
python -m pip install rank-bm25
```

### 10.2 创建检索器 `app_backend/retriever_bm25.py`

功能：

- 加载 `chunks.jsonl`
- 对 query 做 tokenize
- BM25 计算 top-k
- 返回 citations 列表（含 doc/filename/page/chunk_id/score/snippet）

### 10.3 修改 `server.py`：`/api/ask` 返回真实 citations

（初期 answer 先是提示语，后续升级为抽取式回答）

### 10.4 重启后端

每次改代码都需要：

- Ctrl+C 停止 uvicorn
- 重新启动 `uvicorn ...`

------

## 11. 前端引用显示改为“卡片”并展示 filename/score（Step 30–32）

现象：纯文本引用看不出是否来自不同 PDF。
解决：把引用区渲染改成卡片列表，显示：

- 引用 #n
- doc / page / score
- filename / chunk_id
- snippet

（通过 PowerShell 精确替换 index.html 中 cites 渲染逻辑实现）

------

## 12. 过滤目录/封面噪声（Step 33–36）

现象：BM25 很容易把目录/封面排到前面。
解决：在 `retriever_bm25.py` 增加规则：

- `NOISE_PATTERNS`：edited/reviewed/approved、issue/revision、table of contents 等
- `looks_like_toc()`：识别 dotted leader（...... 12）、大量行以数字结尾
- `IGNORE_FIRST_PAGES`：每份 PDF 默认跳过前 N 页（除非用户问目录）

改完必须重启后端。

结果：目录减少但可能仍存在（后续可再加强：按问题限制检索到特定 doc_type）。

------

## 13. 生成“基于证据的中文回答” v0.3（Step 37）

目标：从“只给证据”升级为“有答案 + 可验证证据”。

实现：

- `/api/ask` 仍先检索 top-5 citations
- 从 citations 的 snippet 中抽取几句“定义性/解释性句子”（简单规则）
- 用中文模板输出核心结论 + 证据摘录（带【引用#】）

特点：

- 不依赖外部大模型
- 不会胡说（因为答案基于证据片段）
- 适合作为 v0.3 可演示版本

------

## 运行方式（当前版本）

你需要开两个终端窗口：

### 1) 启动后端（8001）

```powershell
cd /d D:\projects\etad_rag_web
python -m uvicorn app_backend.server:app --host 127.0.0.1 --port 8001
```

### 2) 启动前端静态服务器（8000）

```powershell
cd /d D:\projects\etad_rag_web\app
python -m http.server 8000
```

浏览器访问：

```
http://localhost:8000
```

------

## 当前数据文件（重要）

- `data/text_cache/pages.jsonl`：PDF按页文本
- `data/text_cache/chunks.jsonl`：切块文本（检索用）
- `docs/docs_catalog.csv`：文档清单（版本化/可追溯）
- `eval/questions.txt`：评测题库

------

## 当前系统能力边界（你要在展示时说清楚）

✅ 已实现：

- PDF → 文本 → chunks
- BM25 检索 top-5 证据
- 网页展示引用卡片（doc/page/score/filename/snippet）
- 基于证据的中文“抽取式回答”（带引用编号）

⚠️ 未实现（后续可做）：

- 向量检索 / 混合检索（BM25+向量）
- 真正 LLM 生成（更自然、更贴问题意图）
- 更强的目录/封面过滤与“按问题路由到特定文档”
- 评测自动化（跑 20 题并统计引用正确率/覆盖率）
- “动态需求 diff”能力（两轮对话对比变化）

------

## 下一步建议（未来对话继续做）

1. **按问题路由检索范围**
   例如：问“ETAD是什么/定义” → 优先只搜 `ETAD_PDD + ETAD_ATBD`
   问“格式字段” → 优先搜 `ETAD_PFS`
   问“标定/不连续” → 优先搜 `ITC_Update + PDD`
2. **评测自动化**
   读取 `eval/questions.txt`，对每题跑检索并保存 citations，统计目录命中率、引用覆盖率。
3. **升级到 LLM 生成**
   在后端加入“用 citations 作为上下文生成中文答案”，同时保持引用可追溯。

------

## 你当前使用的 5 个 PDF（记录）

- DI-MPC-IPFDPM - Sentinel-1 Level 1 Detailed Algorithm Definition 2022 - 2.5.pdf
- DI-MPC-SETAP - Update of S-1 Instrument Timing Calibration for ETAD 2023 - 1.2.pdf
- ETAD-DLR-DD-0008_Algorithm-Technical-Baseline-Document_2.7.pdf
- ETAD-DLR-PS-0002-Sentinel-1-Extended-Timing-Annotation-Product-Definition-Document-2.8.pdf
- ETAD-DLR-PS-0014_ETAD_Product_Format_Specification_1.12.pdf

------

**当前状态总结**：Windows；项目路径 `D:\projects\etad_rag_web`；前端 `python -m http.server 8000`；后端 `uvicorn ... 8001`；已生成 `pages.jsonl/chunks.jsonl`；BM25 检索+目录过滤已做；网页引用卡片已做；后端已输出基于证据的中文抽取式回答（v0.3）。



## 附录：关键问题记录与分析（踩坑日志）

> 目的：以后你换电脑/换环境/换项目时，能快速定位问题，不再重复踩坑。

------

### 问题1：`cd` 进入项目目录“没用”（看起来没切换）

**现象**
在 cmd 里输入 `cd D:\projects\etad_rag_web` 后，提示符仍然是 `C:\Users\...>`，目录没有变化。

**原因**
Windows 的 `cmd` 中 `cd` 默认**不切换盘符**。从 C: 跳到 D: 需要额外处理。

**解决办法**（二选一）

- 推荐：一条命令切换盘符+目录

  ```bat
  cd /d D:\projects\etad_rag_web
  ```

- 或者两步走

  ```bat
  D:
  cd \projects\etad_rag_web
  ```

**教训/建议**
Windows cmd 做项目操作，习惯用 `cd /d ...`，能省很多时间。

------

### 问题2：PowerShell 写 `docs_catalog.csv` 时，设置 `notes` 报错“找不到属性”

**现象**
PowerShell 报错：在此对象上找不到属性 “notes”。

**原因**
CSV 表头里实际列名是 `notes `（末尾多了一个空格），所以属性名变成了 `notes `而不是 `notes`。

**解决办法**
用 PowerShell 把表头 `"notes "` 替换成 `"notes"`：

```powershell
(Get-Content docs\docs_catalog.csv) -replace '"notes "', '"notes"' | Set-Content docs\docs_catalog.csv -Encoding UTF8
```

**教训/建议**
CSV 的列名哪怕多一个空格都会导致脚本读写失败。出现“找不到属性”时，先检查表头（尤其是末尾空格）。

------

### 问题3：前端 `index.html` 用“自动替换脚本”改引用渲染失败

**现象**
运行 PowerShell 替换命令后，网页仍然和之前一样，引用没有变成卡片。

**原因**
最初使用的 `.Replace()`/正则替换依赖**完全匹配**某段代码；而实际 `index.html` 里缩进/换行与预期不一致，导致替换没命中。

**解决办法**
改成更稳的策略：

1. 用命令行先定位真实代码片段（`Select-String ... -Context`）
2. 再按真实片段做“精确替换”或用更宽松的正则

定位命令示例：

```powershell
Select-String -Path app\index.html -Pattern 'document\.getElementById\("cites"\)' -Context 0,12
```

最终替换成功后，需要浏览器 **Ctrl+F5** 强刷避免缓存。

**教训/建议**

- 任何“自动替换代码”的动作都可能因为缩进差异失败。
- 最稳的方法是：先打印出目标代码，再替换。

------

### 问题4：检索结果里“目录/封面/签字信息”占很多（BM25 的常见坑）

**现象**
问“ETAD是什么”时，top-5 引用经常是目录（Table of contents）、封面信息（Edited/Reviewed/Approved）、文档编号等，影响体验。

**原因**
BM25/关键词检索对“目录”特别敏感：目录包含大量关键词（ETAD、timing、range/azimuth），所以得分很高。

**解决办法（已做）**
在后端检索器增加过滤：

- `NOISE_PATTERNS`：edited/reviewed/approved/issue、table of contents 等词直接判噪声
- `looks_like_toc()`：识别目录典型格式（大量行以数字结尾、`...... 12` 点线引导）
- `IGNORE_FIRST_PAGES`：默认跳过每份 PDF 的前几页（目录/封面集中区域）

效果：目录明显减少，但仍可能残留（属于 BM25 的正常现象）。

**教训/建议（下一步增强）**

- 更强、最有效的一招：**按问题路由到特定文档**
  - “ETAD定义/是什么” → 只搜 `ETAD_PDD + ETAD_ATBD`
  - “格式字段” → 只搜 `ETAD_PFS`
  - “标定/不连续” → 只搜 `ITC_Update + PDD`
    这样可以从源头减少目录被召回。

------

### 问题5：看不出引用是否来自不同 PDF / 是否真实正文

**现象**
引用区最开始是纯文本列表：`- doc, p.x: snippet`，很难判断来自哪个文件、是不是正文。

**原因**
展示信息不足，且多条引用混在一起不可读。

**解决办法（已做）**
前端把引用改成“卡片分条显示”，每条展示：

- 引用序号（#1/#2…）
- doc / page / score
- filename / chunk_id
- snippet（正文片段）

**教训/建议**
RAG demo 最能打动人的不是“回答很长”，而是**引用清晰可审计**。引用展示要做成“证据卡片”。

------

### 问题6：先做“抽取式回答”而不是直接上大模型（策略性选择）

**现象/决策点**
你是小白，直接上 LLM 生成容易出现：

- 环境配置更复杂
- 胡编风险
- 引用对不上（最致命）

**原因**
LLM 的不确定性 + 小白阶段缺乏评测闭环，容易“做得像但不可信”。

**解决办法（已做）**
先做 v0.3：**抽取式回答**（从证据片段抽句子）+ 中文模板输出。
优点：

- 可靠、可验证
- 不依赖外部模型
- 容易迭代（先解决检索质量）

**教训/建议（未来升级路径）**
当满足以下条件再上 LLM：

1. 引用质量稳定（目录基本压制住）
2. 有固定评测题库（20题）
3. 能自动保存每次检索结果用于复盘
   再切到 LLM 生成会更稳、更像产品。

------

### 问题7：服务需要重启才能生效（经常忘）

**现象**
改了后端代码但网页输出不变。

**原因**
uvicorn 不是热重载模式；修改 Python 文件后必须重启。

**解决办法**
后端每次改代码都：

- Ctrl+C 停止

- 重新运行

  ```powershell
  python -m uvicorn app_backend.server:app --host 127.0.0.1 --port 8001
  ```

（前端 `http.server` 一般不需要重启，只需强刷浏览器）

**教训/建议**
后端开发建议后续开启 `--reload`（等你熟练后再加），新手阶段先保持“手动重启”的确定性更好。

------

### 问题8：浏览器缓存导致“我明明改了代码但页面不变”

**现象**
文件已修改，但网页看起来还是旧版本。

**原因**
浏览器缓存了 `index.html` 或脚本。

**解决办法**

- 强制刷新：**Ctrl + F5** 或 **Ctrl + Shift + R**
- 或换无痕窗口临时测试

**教训/建议**
每次前端改动后，优先强刷；不要立刻怀疑后端。