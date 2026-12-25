# docx 解析处理方案（历史版本）

> **已被最终完整方案取代**：本文档是早期仅 DOCX 分支的设计记录，其中“仅 docx 分支”“尽量不改现有代码”“PDF/MinerU 不在范围”等限制已放开并更新。请以同目录下的以下最终文档为准：
> - `docx分支完整方案.docx`（DOCX 分支完整方案，含现有代码改动清单）
> - `pdf分支完整方案.docx`（PDF 分支完整方案，含 pymupdf 统一事实源、门禁、A/B 基线与 MinerU M 路径）
> - `完整处理流程图.docx` / `.png` / `.mmd`（两分支合一的完整流程图）
>
> 本文档仅保留作为历史设计记录；与最终方案冲突之处以最终方案为准。
>
> 原状态：早期 docx 分支方案；日期：2026-12-18；目录：`docx_solver/`，本文档位于 `docx_solver/docs/`。

## 1. 目标与范围

### 1.1 目标

对 `doc_check` 判定存在问题的 `.docx` 文档，按问题位分趟做**元素级局部修补**，形成可跳过、可回滚、可 A/B 的版本链：

```
v0 原文件（只读基线）
  → v1 表格趟（纯 Python，0 模型调用）
  → v2 图片趟（视觉 LLM）
  → v3 标题趟（目录代码定级优先 + 文本级 LLM）
  → 最终产物 = 最后一个实际执行的版本
```

每一趟只消费 `doc_check` 报告的对应问题位，不另起问题判定；每趟结束后用同一套 `doc_check` 复查并写入 manifest。

### 1.2 本轮范围

| 范围 | 说明 |
|---|---|
| 实现 | `.docx` 的检测后处理（版本链全部三趟 + 编排 + 入口 + manifest） |
| 不做 | `.pdf` 按页基线、MinerU M 路径、`.doc/.wps` 链路改造、Excel/PPT/压缩包 |
| 不改（历史限制，已放开） | 早期要求尽量不改现有代码；最终方案已放开该限制，改动清单见 `docx分支完整方案.docx` / `pdf分支完整方案.docx` |
| 入口 | 独立 CLI + 可编程 API；后续可被 `workflow.py` 直接调用，保留开放性 |

### 1.3 核心原则

1. **检测即处理**：`doc_check` 的类别、定位、开关是唯一处理输入。检测关闭 ⇒ 不报 ⇒ 不处理；处理范围 ⊆ 检测范围；处理后再用同一套 `doc_check` 复查闭环。
2. **按元素/区域分派 solver**：3 个能力位 `H`（`heading_as_body`）、`I`（`word_images`/整页扫描图）、`T`（`nested_table` / `cross_page_table`）决定各趟是否运行；无问题的趟跳过且不产出新版本。
3. **作用域隔离 + provenance**：每趟只改自己负责的元素，其余 XML/元素原样继承上一版；后续趟跳过前序趟生成的内容及表格内部文字。
4. **默认关闭、可 A/B、可回滚**：所有能力开关默认关闭，沿用项目既有约定。
5. **纯 Python 修补**：docx 版本链默认使用 zip + 定向 lxml XML 修补，不依赖 WPS/MS Word 渲染；`python-docx` 仅用于读检查与生成全新文档，不用于修补已有 docx。

---

## 2. 约束与依赖边界

### 2.1 运行环境约束

- 不引入新的第三方依赖；不要求安装 VC++ 运行时或系统组件。
- 可用库：标准库 `zipfile` / `lxml`（项目已有）、`python-docx`（只读/新建）、现有 `doc2llm` 的模型调用模块（只读调用）。
- 目标环境包括内网 UOS + Python 3.12，无 `pywin32`。

### 2.2 不依赖 WPS/Office 的能力边界

| 能力 | 依赖 | 缺失时行为 |
|---|---|---|
| docx 局部修补、表格趟、标题趟样式写回、图片插入、扫描图替换 | 纯 Python（zip + lxml + python-docx 只读） | — |
| 标题/图片/扫描图内容理解 | 外部 LLM 服务（现有 `doc2llm` 链路适配） | 记失败原因，不产出该趟新版本（保留上一版） |
| docx `cross_page_table` 检测 | Word/WPS COM 或 LibreOffice 分页 | 检测侧跳过并注明，不处理（沿用 UOS 现状）[^cross] |
| EMF/WMF 图片转 PNG 供 OCR | Pillow/Windows GDI 或可选 LibreOffice | 跳过该图 OCR 并记原因，保留原图 |
| `.doc/.wps` 检测/转换 | COM（现有链路，本轮不变） | 沿用现有链路现状 |
| `html` altChunk 渲染 | Word/WPS 导入 | 不作为交付默认（见 7.1.5） |

[^cross]: 跨页表检测口径需同时升级为"跨页且无重复表头行"（COM `Rows(1).HeadingFormat`），属 `doc_check` 改动，见第 10 节。

### 2.3 安全与完整性

- **加密 docx**：跳过处理并记录原因（不能安全重写）。
- **数字签名 docx**（存在 `_xmlsignatures` 或签名关系）：任何修改都会使签名失效，跳过并记录原因。
- 每个产出/中间版本的 XML 部件必须做解析校验后才能落盘。
- 不改动未涉及部件：解压后字节级原样、保留原 `ZipInfo`（压缩方式、时间戳、顺序）；不修改/删除未引用的既有部件。

---

## 3. 输入契约：检测即处理

### 3.1 输入

```
DocxProcessInput {
  source_docx: Path                 # 原始 docx
  check_result: CheckResult         # doc_check 的输出（JSON/对象，唯一问题与开关来源）
  config: DocxSolverConfig          # 能力开关、模型参数、输出目录
  model_client: ModelClient | None  # LLM 服务适配（图片/标题趟需要）
  renderer: EmfRenderer | None      # 可选：EMF/WMF 转 PNG
}
```

`check_result` 需包含：文件级状态（`ok` / `issues` / `unsupported`）、启用的检查项及开关、每个 issue 的类别与定位（元素级/表格路径/段落索引等）。

### 3.2 本轮消费的问题类别

| 类别 | 能力位 | 处理趟 |
|---|---|---|
| `heading_as_body` | H | v3 标题趟 |
| `word_images` + 整页扫描图路由标记 | I | v2 图片趟 |
| `nested_table` | T | v1 表格趟 |
| `cross_page_table` | T | v1 表格趟 |
| 文档无问题 / 无启用位 | — | 不建新版本，v0 即最终版 |

### 3.3 处理范围约束

- 只有 `check_result` 列出的元素/区域才会被修改；未被列举的元素不产生 mutation。
- 必须写"不处理原因"的情形：问题位启用但依赖缺失（无 COM、无渲染器、模型失败、加密/签名）、寻址歧义、目录/目标不匹配等。
- 最终结果记录每趟前后各问题类型的文档数/出现次数（检测即处理闭环报告）。

### 3.4 检测侧前置项（均属于现有 `doc_check` 改动，待确认后再做）

以下为方案落地所需的检测口径细化；在未获确认前，首版可在**外部适配层**做防御性读取并将缺口记为"跳过+原因"，但不得在 solver 内另起判定：

1. `heading_as_body` / 目录：`doc_check` 需识别目录区域（自动目录 `w:sdt`/`TOC` 域、目录样式 `TOC 1..9` / 本地化 `目录 N`），目录条目不作为 `heading_as_body`；同时提供目录定位（条目文本、层级、锚点/书签、所在区域）。目录目标段落若是正文样式且未命中现有标题线索，也应在检测中作为待修正标题候选上报（保证"已有目录所有标题都出现在最终文档结果中"）。
2. `word_images`：定位细化到逐个图片元素（所在段落/表格单元格路径），标注是否整页扫描图；明确过滤非正文流图片——页眉/页脚、脚注/尾注/批注、文本框内图片、图表/SmartArt/嵌入对象不作为图片问题；正文流 = 正文段落 + 表格单元格内图片；EMF/WMF 仍计入正文图片。
3. 表格：`nested_table` 提供定位到具体表格路径；`cross_page_table` 判定调整为"跨页且无重复表头行"（有分页引擎时；否则跳过并注明）；合并格目前无独立检测项，仅在检测标记的问题表格内做结构等价规范化。
4. 图片复查口径：处理后保留原图并追加摘要，`doc_check` 复查仍会看到图片；检测/报告需区分"已处理（带 provenance 摘要）"与"未处理"图片，或后续细化 `word_images` 口径（需确认）。
5. 若支持 `html` altChunk 输入/输出，`doc_check` 需先能解析 `afchunk-*.html`（非交付默认，见 7.1.5）。

---

## 4. 处理流程图（docx 分支）

```mermaid
flowchart TD
    IN["输入 .docx"] --> DC["doc_check 检测<br/>输出类别/定位/开关"]
    DC --> KIND{"文件状态"}
    KIND -->|"unsupported / 加密 / 签名"| SKIP0["不处理，原样归档<br/>记录原因"]
    KIND -->|"ok（无问题）"| OK0["v0 即最终版本"]
    KIND -->|"issues"| DBITS["派生能力位<br/>H=heading_as_body<br/>I=word_images + 整页扫描标记<br/>T=nested_table / cross_page_table"]

    DBITS --> DV0["v0：原始 docx（只读基线 + sha256 + manifest）"]
    DV0 --> DT{"T 位启用？"}
    DT -->|"否"| DT_SKIP["跳过，不产出新版本"]
    DT -->|"是"| DV1["v1 表格趟（纯 Python，0 模型调用）<br/>嵌套表递归导出为兄弟表+路径标签<br/>跨页表表头行 tblHeader<br/>问题表合并格结构等价规范化<br/>只改目标 w:tbl，保留单元格内图片"]
    DT_SKIP --> DI{"I 位启用？"}
    DV1 --> DI
    DI -->|"否"| DI_SKIP["跳过"]
    DI -->|"是"| DV2["v2 图片趟（视觉 LLM）<br/>原图归档、媒体去重、EMF/WMF 转 PNG<br/>OCR+摘要；原图保留 + 追加带来源标记段落<br/>整页扫描图：内容分类；文字/表格/混合原位替换<br/>照片：保留+摘要"]
    DI_SKIP --> DH{"H 位启用？"}
    DV2 --> DH
    DH -->|"否"| DH_SKIP["跳过"]
    DH -->|"是"| DV3["v3 标题趟（TOC 代码优先 + 文本级 LLM）<br/>仅复核 H 候选并定级<br/>目录锚点/唯一文本匹配优先，其余 LLM<br/>按文档已有层级样式或配置样式写回<br/>跳过表格内文字及前序趟生成段落"]
    DH_SKIP --> DCHK["每趟后 doc_check 复查<br/>写 manifest：变更元素、调用数、问题数变化"]
    DV3 --> DCHK
    DCHK --> DOUT["最终 docx = 最后一个执行的版本<br/>+ manifest + 复查报告"]
```

---

## 5. 版本链与入口设计（保留开放性）

### 5.1 目录规划

当前已创建：

```
docx_solver/
└── docs/
    └── docx解析方案.md
```

后续代码规划（本轮只建文档，代码待确认后写入）：

```
docx_solver/
├── __init__.py              # 对外导出 process_docx / DocxSolverConfig 等
├── cli.py                   # 独立命令行入口（python -m docx_solver ...）
├── models.py                # Issue、PassResult、VersionRecord、Manifest 等数据结构
├── config.py                # 开关与默认值（全部默认关闭）
├── engine.py                # 版本链编排：建 v0、按位调度各趟、复查、汇总、回滚/续跑
├── manifest.py              # element_id / 指纹 / 寻址 / manifest 读写
├── patch.py                 # zip+lxml 局部修补器（含 XML 校验、ZipInfo 保留）
├── adapters/
│   ├── check_result.py      # doc_check 输出适配（读取 issue/开关，只读）
│   └── model_client.py      # 视觉/文本 LLM 适配（复用 doc2llm 现有调用能力）
├── passes/
│   ├── __init__.py          # Pass 协议与注册
│   ├── table_pass.py        # v1
│   ├── image_pass.py        # v2
│   ├── heading_pass.py      # v3
│   └── toc.py               # docx 目录解析（自动/手工目录）
└── docs/
    └── docx解析方案.md
```

### 5.2 对外开放的入口

1. **Python API**

```python
result = process_docx(
    source_docx=...,
    check_result=...,      # 或 path 到 doc_check JSON
    config=DocxSolverConfig(),
    out_dir=...,
    model_client=None,
    renderer=None,
)
# result: final_docx, versions, manifest, recheck_reports, skipped_reasons, stats
```

2. **独立 CLI**

```
python -m docx_solver --input xxx.docx --check-result check.json --out-dir out/
                      [--enable-tables] [--enable-images] [--enable-headings]
                      [--enable-toc-heading-levels] [--table-format native|html_text]
                      [--from-version v1] [--dry-run]
```

3. **可扩展协议（保留开放性）**

- `IssueSource`：把 `check_result` 转成统一的 `Issue` 列表（首版实现 doc_check 适配器；后续可接 PDF 分支或其他来源）。
- `Pass` 协议：`name`、`enabled(issue_set, config)`、`run(version, issues, ctx) -> PassResult`。后续趟可插拔，不改编排核心。
- `ModelClient`：视觉与文本模型抽象；默认适配现有 `doc2llm` 调用链（只读复用），测试可注入假客户端（0 外呼）。
- `Renderer`：EMF/WMF → PNG 渲染抽象；无实现时走"跳过+原因"。
- `DocCheckRechecker`：默认调用现有 `doc_check` 入口；测试可注入。

4. **与 `workflow.py` 的衔接**：后续只在 workflow 中增加对新入口的调用中转，本轮不修改 `workflow.py`。

### 5.3 输出目录约定

```
out_dir/
├── manifest.json                  # 全局：输入信息、配置、版本链、统计
├── versions/
│   ├── v0.docx                    # 原文件副本（只读）
│   ├── v1.docx
│   └── ...
├── assets/
│   ├── images/                    # 原图导出、渲染 PNG
│   └── media_index.json           # 媒体去重与来源映射
├── recheck/
│   ├── v1.check.json              # 每版 doc_check 复查结果
│   └── ...
└── report.json                    # 按问题类型的文档数/出现次数前后对比、跳过原因汇总
```

---

## 6. 公共基础：v0 基线、寻址、manifest、修补器

### 6.1 v0 基线

- 复制原文件为 `v0.docx`（只读，永不修改），记录 sha256、原始文件名、检测时间、配置摘要。
- 若检测结果为 `ok` 或 `unsupported/加密/签名`，v0 即最终版/原样归档并结束。

### 6.2 跨趟寻址

- 在 v0 为元素建立稳定 `element_id`，manifest 记录：
  - `element_id`（跨版本稳定）
  - 结构路径（正文段落序号 / 表格路径 / 单元格内位置；兼容 `w:sdt`、表格单元格等容器内的 `w:p`）
  - 规范化内容与格式指纹
  - 来源/`origin`（`v0` 或前序趟生成）
- `w14:paraId` 仅作辅助：仅当存在、唯一、且指纹匹配时才使用；否则回退到"路径 + 唯一指纹"。
- 定位歧义（多候选/找不到/指纹变化）→ 跳过该元素并写明原因，不猜测修补。
- 前序趟新增元素分配新 `element_id`；不伪造 `w14:paraId`。

### 6.3 zip + lxml 修补器

- 只解压/修改目标 XML 部件（如 `word/document.xml`、`word/styles.xml`、`word/_rels/document.xml.rels`、`[Content_Types].xml` 等必要项）；**未涉及部件保持解压后字节不变**，保留原 `ZipInfo`。
- 写入采用"临时文件 → 校验 → 原子替换"。
- 支持添加新部件（media/新增 style 定义）时同步维护关系和 content-type。
- 每个版本落盘前做 XML 良构校验；校验失败则不落盘该版本、保留上一版并记原因。
- 不使用 `python-docx` 重存已有 docx（会重写多个 XML 部件、丢目录项/未引用部件、改时间戳、且 `Document.paragraphs` 看不到 `w:sdt` 内段落）。
- 跳过加密与数字签名 docx。

### 6.4 manifest 内容（每版一份 + 全局索引）

- `version_id`、父版本、执行趟、时间戳、输入/输出 sha256
- 消费的 issue 列表（类别、定位、element_id）
- mutations：每处变更的元素定位、动作类型、变更前后摘要、provenance 标记
- 模型调用次数/耗时/缓存命中
- 前后 `doc_check` 问题统计（按类型）
- skipped 列表及原因
- 配置快照（开关、模型参数摘要）

### 6.5 断点续跑 / 回滚 / A/B

- 可按 `--from-version` 从任意中间版本续跑（按趟按元素幂等）。
- 任意版本可作为最终输出；回滚即指向更早版本，不删除版本文件。
- A/B 对照：同一输入不同配置产物分别输出目录，用 manifest 与复查报告比较。

---

## 7. 各趟规格

### 7.1 v1 表格趟（纯 Python，0 模型调用）

**触发**：T 位启用且 `doc_check` 报 `nested_table` 或 `cross_page_table`。仅处理被标记的表格；未被报告的表不动。

#### 7.1.1 嵌套表

- 底部向上递归：先处理最内层嵌套表，再处理父表。
- 将嵌套表**提取为父表之后（紧跟）的同级兄弟表**，在其前插入路径标签段落（如"（表 2 内嵌表：第 1 行第 2 列）"），**不做行展平**，保留单元格内图片。
- 新表、新段落分配新 `element_id` 并带 provenance；与原父表路径对应关系写入 manifest。
- 复查目标：原 `nested_table` 不再出现。
- 已落地独立入口 `docx_solver nested-tables`：按最新要求将含嵌套表的表格整表转为 HTML 标签文本段落，保留 `<td><table>...</table></td>` 原层级；普通表及其他部件不动（用法见 `功能使用说明.md` 2.4）。

#### 7.1.2 跨页表头

- 对标记为跨页的表格，给表头行设置 `w:tblHeader`：默认第一行；已有表头行则保留并沿用（不覆盖已有 `tblHeader`）。
- 幂等：已有 `w:tblHeader` 不重复添加。
- 依赖检测口径同步为"跨页且无重复表头行"（见 3.4）；检测关闭或无分页引擎时不做跨页处理。

#### 7.1.3 合并单元格结构规范化（仅限被标记的问题表）

- 仅做结构等价规范化，**绝不填充/拆分/改写单元格内容**：
  - 规范 `gridSpan` / `vMerge`；
  - 旧式 `hMerge` 转为 `gridSpan`；
  - 删除退化 span（span≤1 或无效合并）；
  - 对齐 `tblGrid` 列定义与 span 一致。
- 普通表即使存在合并格也不主动改写（没有对应检测项）。

#### 7.1.4 与 HTML 表格输出的关系

- 表格趟事实定义在 `w:tbl` 上，交付默认原生 `w:tbl`。
- IR / manifest 需保留嵌套父子关系（如单元格 `children` 或 `parent_table_id`），以便 HTML 序列化时可输出 `<td><table>` 原层级；docx 修补产出的兄弟表无法反推出嵌套层级。
- `html_text` 模式仅在需要 HTML 字符串时启用，并保留 `<td><table>`。

#### 7.1.5 表格格式选项

| `table_format` | 用途 | 本轮定位 |
|---|---|---|
| `native`（默认） | 原生 `w:tbl`，RAGFlow `docx_parser` 最确定可读 | docx 交付默认 |
| `html_text` | HTML 字符串作为正文文本；嵌套保留 `<td><table>` | 需要 HTML 字符串时可选 |
| `html`（altChunk） | 插入 `word/afchunk-N.html` | 不作为交付默认（依赖 Word/WPS 渲染，python-docx 系解析器不可见） |

### 7.2 v2 图片趟（视觉 LLM）

**触发**：I 位启用且 `doc_check` 报正文流图片；仅处理检测列出的图片元素。

#### 7.2.1 范围与预处理

- 仅正文流：正文段落 + 表格单元格内图片；页眉/页脚、脚注/尾注/批注、文本框、图表/SmartArt/OLE 不处理（检测已过滤）。
- 原图导出到 `assets/images/`，按内容哈希/关系去重（同一图片只调一次模型）。
- EMF/WMF 保持计入正文图片；有渲染器时转临时 PNG 供 OCR，原图保留；无渲染器则跳过并记原因。
- 内容类型分类（视觉调用输出）：照片/示意图、图表、公式图、表格截图、纯文字截图；整页扫描图另按"文字/表格/混合/照片"分类。

#### 7.2.2 回写规则

- **一般图片**：原图保留，在所属段落之后追加摘要段落；若图片位于表格单元格，则追加在同一单元格内、图片所在段落之后。摘要段落带稳定来源标记（provenance，如 `w:bookmarkStart` 或自定义标记）以便复查与幂等。
- **整页扫描图**（由 doc_check 提供逐图定位+整页标记）：
  - 同一次视觉调用同时完成分类与内容提取；
  - 照片：按一般图片处理（保留 + 摘要）；
  - 文字/表格/混合：**原位替换**为重建的正文段落 / 原生 `w:tbl`（表格走原生 `w:tbl`）；原图保留在不可变 v0 与 `assets/images/` 归档；
  - 标题趟在其后运行，可继续对重建出的标题候选定级。
- 幂等：已带来源标记的元素不重复追加/替换。

#### 7.2.3 HTML 中的表格内图片

- 默认：图片占位 + 稳定标识/相对路径（或独立媒体文件），并配合"原图保留 + 追加 OCR/摘要段落"把语义写入文本。
- base64 内联（`<img src="data:image/...;base64,...">`）仅作为**可选兼容模式**：
  - 大小上限默认 100KB（可配置）；
  - base64 不得进入用于文本切块/embedding 的文本：切块前必须剥离或替换为占位；
  - 现有 altChunk 写入器内联 base64 仅用于 Word 渲染场景，不作为知识库文本输入。

#### 7.2.4 复查口径

- 原图保留 ⇒ 复查仍会统计到图片：报告/manifest 必须区分"已处理（带摘要/provenance）"与"未处理"。若需 `doc_check` 口径细化，按 3.4 视为现有代码改动，先确认。

### 7.3 v3 标题趟（TOC 代码优先 + 文本级 LLM）

**触发**：H 位启用且存在 `heading_as_body` 候选（或目录目标候选）。前序图片趟重建出的标题候选需在本趟被覆盖。

#### 7.3.1 作用域

- **只修改** `doc_check` 上报的 `heading_as_body` 候选段落（以及目录指向的待修正目标）。已正确套用标题样式的段落一律不改，只作为该层级样式模板读取。
- 跳过表格单元格内文字、前序趟生成的摘要/路径标签段落（按 provenance/element_id）。

#### 7.3.2 目录优先的代码定级

- 执行顺序：H 候选 → 代码目录定级（0 模型调用）→ 未命中的候选交文本级 LLM → 套用样式 → 复查。
- 目录形态处理：

| 目录形态 | 判定依据 | 做法 |
|---|---|---|
| Word 自动目录 | `w:sdt` 目录部件或 `TOC \o` 域；条目 `w:hyperlink w:anchor="_Toc..."` | 通过正文 `w:bookmarkStart w:name` 锚点精确定位目标段落；层级取自条目 `TOC 1..9` 样式 / 样式 `outlineLvl`；丢弃页码（不做分页校验） |
| 手工目录 | 正文文本 + 点线 + 页码，无域/书签 | 仅当规范化文本唯一匹配时采用；层级可由条目缩进/编号深度作提示但需唯一匹配；重复条目/顺序冲突→交 LLM 或记原因 |

- 目录区域与目录条目本身不得被当成标题候选（依赖 `doc_check` 标记目录并排除目录条目；处理侧只消费该标记，不自行判目录）。
- 目标不匹配处理：书签失效/段落不存在/条目文本与正文差异超阈值 → 不盲信目录，回退 LLM；目录中指向不存在正文的失效条目记录原因，不凭空补正文。

#### 7.3.3 层级样式写回

- **通用规则（非目录候选）**：按文档中**实际套用过**的层级标题样式判断"文档有没有 L 级标题"（不看 `styles.xml` 里默认存在的样式定义）：
  - 有：套用文档实际使用的 L 级 styleId + outlineLvl（同层多样式取最高频）；清除与之冲突的直接正文格式；保留文字与 runs。
  - 无：保持正文并记录原因。
  - 文档没有任何已套用标题样式：默认不提升（已知限制）；若目录给出层级则走下面目录例外。
- **目录例外（已确认）**：目录中存在 L 级标题但文档没有实际使用 L 级标题样式时，**按配置的 L 级标题样式写回**；若 `styles.xml` 中不存在该样式定义，则在 `styles.xml` 中补建配置样式定义（zip+lxml 局部修改）。保证**已有目录中列出的所有标题最终都以对应层级标题出现**（失效/无正文目标条目除外并记原因）。

#### 7.3.4 LLM 部分

- 文本级调用：输入候选段落文本及文档标题体系上下文（已有标题层级、目录条目作为提示），不重生成整页。
- 批处理与调用上限可配置；命中缓存的条目复用结果。
- 效果不佳时：不采纳新版本、保留处理前版本，调整 prompt/参数重试或记录"未处理原因"；不引入 docx→PDF→MinerU 的标题兜底。

---

## 8. 开关与默认配置（建议）

所有处理开关默认关闭，由 `doc_check` 对应检查项派生，不另设问题判定：

| 配置项 | 默认 | 对应检测/行为 |
|---|---|---|
| `enable_tables` | False | 派生自 `nested_table`/`cross_page_table` 检测开关 |
| `enable_images` | False | 派生自图片检测开关 |
| `enable_headings` | False | 派生自标题检测开关 |
| `enable_toc_heading_levels` | False | 标题趟内目录代码定级子步骤 |
| `table_format` | `native` | `native` / `html_text`（`html` 非交付默认） |
| `html_image_mode` | `placeholder` | `placeholder`（默认）/ `base64`（可选，上限 `base64_max_bytes=102400`） |
| `image_summary_max_calls` | 可配置上限 | 视觉调用预算 |
| `heading_max_calls` | 可配置上限 | 文本调用预算 |
| `recheck_enabled` | True | 每趟后同套 `doc_check` 复查（复查需要 `doc_check` 可用） |

---

## 9. 测试与验收

### 9.1 单元测试

- **修补器**：未涉及部件字节不变；`ZipInfo` 保留；新增部件关系/content-type 正确；XML 校验失败不落盘；加密/签名跳过并记原因。
- **寻址/manifest**：v0 element_id 稳定；路径+指纹定位；`w14:paraId` 仅辅助；歧义跳过；新增元素不伪造 paraId。
- **表格趟**：嵌套表递归提取为兄弟表+路径标签、保留单元格图片；`tblHeader` 幂等；合并格结构等价（`hMerge`→`gridSpan`、不丢内容）；未标记表不修改。
- **图片趟**：一般图片摘要追加位置（段落/单元格）；整页扫描图四类分类分支；图片去重；EMF/WMF 无渲染器跳过+原因；幂等；base64 超限跳过/剥离。
- **标题趟**：目录锚点精确定位；手工目录唯一匹配/歧义回退；目录条目不被当作标题；已有层级样式复用；目录例外套配置样式并补建样式定义；非目录无样式保持正文+原因；跳过表格内文字与前序生成段落；签名/加密跳过。
- **范围不变式**：随机/构造文档验证未上报 issue 的元素 XML 不被修改。

### 9.2 集成测试

- 版本链全跑/跳趟/续跑/回滚/A-B；每趟后复查并写 manifest；最终报告提供各问题类型的文档数/出现次数前后对比与跳过原因。
- 模型调用全部用假客户端，保证测试 0 外呼。
- 样例：至少覆盖 WPS 生成文档 + 合成富文档（含 `w:sdt`、文本框、单元格图片、目录域、手工目录、嵌套表、跨页表、扫描整页图、评论/OLE/签名部件、加密文件）。
- 已知验证缺口：本机仅有 WPS 12.1 COM（无 MS Word），真实 Word 语料验证仍待补；不以 WPS COM 作为生产路径依赖。

---

## 10. 对现有代码的影响清单（需先确认）

遵循"尽量不改现有代码；需要改先告知"：

### 10.1 首版尽量不改即可跑通的部分

- **直接只读复用**：`doc_check` 输出（文件/JSON/函数返回）、`doc2llm` 视觉/文本模型调用、`doc2llm/docx_writer/html_chunk.py` 的 HTML 处理参考（不修改）、`doc2llm/document/headings.py` 的文本匹配思路（`_toc_normalize`/`_toc_score`）、`doc2llm/pdf2img/toc.py` 的目录解析参考。
- **不改**：`workflow.py`、`doc2llm`、`doc2pdf` 的现有行为。
- 新增代码全部落在 `docx_solver/` 下；通过适配层消费现有能力。

### 10.2 必然涉及现有代码改动的事项（待确认后执行）

以下无法只在 `docx_solver/` 内完成（因为受"检测即处理"约束，必须先扩检测口径）：

| 文件 | 建议改动 | 原因 |
|---|---|---|
| `doc_check/word.py` | ① `heading_as_body` 排除目录条目并上报目录定位（目录区域/条目/锚点）及目录目标候选；② `word_images` 逐图定位 + 整页扫描图标记 + 非正文流过滤；③ `_nested_table_issues` 增加表格路径定位；④ `cross_page_table` 口径改为"跨页且无重复表头行" | 满足 3.4 的检测粒度与闭环 |
| `doc_check/checks.py`（如需） | 若新增/细化检测开关项 | 与现有开关体系一致 |
| 复查适配 | 视 `doc_check` 现有入口签名，可能只需在 `docx_solver/adapters` 内部调用，无需改文档检测代码 | — |

> 在所有相关检测改动确认前，首版对"检测未覆盖/粒度不足"的情况采取保守策略：不猜测、不越界修改，记入 skipped/原因。

### 10.3 明确不做的改动

- 不改变 `.pdf`、`.doc/.wps`、Excel、PPT 既有处理链路。
- 不引入新三方依赖、不要求安装系统组件。
- 不改 `python-docx` 用于修补（仅只读/新建）。

---

## 11. 待确认事项

1. 第 10.2 节 `doc_check` 改动是否同意及实施时机。
2. "配置的 L 级标题样式"的来源与配置形式（默认样式表映射 vs 外部配置 JSON）。
3. 目录条目指向不存在正文时的处理口径（当前：记录原因不补正文；另一种是保留为未解决并上报）。
4. `word_images` 复查口径：沿用"保留原图+摘要"并在报告区分已处理/未处理，还是扩展 `doc_check` 细化统计。
5. RAGFlow 对 `<td><table>` 嵌套表与 `data:` URI 的实际行为需在目标版本做一次 spike（当前未取得源码级证据）。
6. 整页扫描图替换为原生 `w:tbl` 时表格样式/宽度策略（沿用原图区域宽度或文档默认表宽）。
7. 真实 Word 语料覆盖（当前仅 WPS 生成样本与合成样本验证）。
