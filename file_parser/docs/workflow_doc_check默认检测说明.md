# workflow.py 默认路线下 doc_check 检测说明

- 适用范围：`workflow.py` 默认路线（未开启 `--docx-solvers`、`--pdf-version-chain` 等 file_parser 处理开关）。这两类开关只影响检测后的问题文件流向，不影响 doc_check 本身的检测逻辑。
- 调用方式：workflow 步骤 1 调用 `doc_check.main(_check_argv(args, outdir))`，检测报告与归档目录直接落在工作流根输出目录 `<outdir>`（默认 `./workflow_output`）。
- 检测开关：workflow 中 `--heading / --image / --table / --table-nested / --table-cross-page / --table-unruled / --scanned / --landscape / --excel-header / --excel-merged / --ppt` 默认全部开启；`--table-exists`（存在表格即判问题）**默认关闭**；Word/WPS COM 默认可用（`--no-word-com` 关闭）。

---

## 1. 通用规则

### 1.1 归档状态与问题级别
- 每个文件产生若干 `Issue`，字段含 `category`、`severity`（默认 `problem`）、`role`、`location`、`detail`、`locator`、`action`。
- 归档只看 `severity == "problem"`：
  - 至少 1 条 problem → 复制到 `issues/`；
  - 无 problem（含仅 info）→ 复制到 `ok/`；
  - 扩展名不支持、加密/损坏/解析失败、必需检测全部失败 → `unsupported/`（记录 `error`）。
- 原文件用 `shutil.copy2` 原样复制，保留相对目录层级，不修改源文件；同名冲突默认追加 `_1`、`_2`（`--overwrite` 覆盖）。
- `role` 来源 `doc_check/registry.py`：多数为 `problem`；`scanned_pdf`、`landscape_pdf` 为 `route`（注意其 `severity` 仍为 `problem`，仍会归档到 `issues/` 并计入问题统计）；`toc` 及特定降级后的标题线索为 `info`（不影响归档与问题统计）。

### 1.2 共用标题线索函数 `heading_text_cue`（`doc_check/headings.py`）
1. 排除：空文本或长度 >80 字；末尾为终止标点（`。；;，,！!？?：:`）；纯数字/符号串；`第N页`/`N页`；目录点线（`.... 12`）；图/表题注（`CAPTION_LEAD_RE`，支持前带编号如 `1.图1`、`表2-1`）。
2. 线索（命中任一或多项）：
   - **编号样式**：`第X章/节/篇/部/编/条`、`一、`、`（一）`、`1.1`（1~5 级点号编号）、`1、`/`1.`、`A.`/`A、`；若整段 >20 字则撤销该线索；若只剩编号样式且 ≤3 字也排除。
   - **常见标题词**：摘要、前言、引言、结论、附录、附件、参考文献等中英文词（含以“附录/附件”开头）。
   - **加粗/大字号/居中**：加粗、或居中、或字号 ≥ 正文字号 + 1pt，且文本 ≤60 字。
3. 正文字号基准：正文样式段落的 run 字号按字数加权取众数（0.5pt 粒度），取不到时默认 10.5pt。

---

## 2. 分文件类型检测内容与方式

### 2.1 Word（`.docx` / `.doc` / `.wps`）

| 问题类别（category） | 中文说明 | 默认开关 | 检测方式与判定条件 |
| --- | --- | --- | --- |
| `heading_as_body` | 标题被标成正文 | `--heading` 开 | **`.docx`**：`python-docx` 打开后调用 `file_parser.docx.toc.scan_heading_structure`（`word.py::_docx_heading_issues`），只扫正文顶层段落（含 `sdt` 内段落，不含表内段落），跳过自动生成段（`generated`）与目录区域（`toc_region`）。两类触发：① `style_kind=="body"` 的段落命中 `heading_text_cue`（`source=heading_cue`）；② 目录条目定位到的目标段落层级缺失或与目录级别不一致（`source=toc_target`）。**注意**：若检测到自动/手动目录，非目录目标的普通标题线索会被降级为 `severity=info, role=info`（不归 `issues/`）；目录目标问题仍为 problem。同时额外产出 1 条 `category="toc"` 的 info 记录（目录类型与条目列表）。<br>**`.doc/.wps`**：COM 直读 `Paragraphs`（跳过表内 `Information(12)` 与空段），`OutlineLevel` 1~9 或标题样式名归为标题；正文样式段落按 `Font.Size`、`Font.Bold`、`Alignment`（居中）跑 `heading_text_cue`，命中即报，不做目录降级。 |
| `word_images` | Word 图片 | `--image` 开 | **`.docx`**：`file_parser.docx.image_scan.scan_body_images` 扫描正文 XML（含正文段落及表格/嵌套表单元格内的 `w:drawing` 图片和 `w:pict` VML 图片，排除文本框、图表、SmartArt、OLE 与外链图片）。全文图片汇总为 1 条 issue，明细写入 `locator.items`；段落内仅 1 张图且无文字、宽 ≥75% 版心宽且高 ≥70% 版心高时标 `whole_page=True`（整页扫描图）。<br>**`.doc/.wps`**：COM 统计 `InlineShapes` 中 Type∈(3,4) 与 `Shapes` 中 Type∈(11,13)；COM 直读失败时回退用临时转换的 `.docx` 统计。 |
| `nested_table` | 嵌套表格 | `--table` + `--table-nested` 开 | `.docx` 用 `python-docx` 递归遍历每个顶层表格单元格的 `cell.tables`（按底层 `_tbl` 去重），存在任意深度嵌套子表即为该顶层表报 1 条 `nested_table`（locator 记顶层表 `table_index` 与文本 sha1 指纹 `table_fingerprint`）。`.doc/.wps` 先通过 COM 临时转 `.docx` 再走同一逻辑。 |
| `cross_page_table` | 跨页表格 | `--table` + `--table-cross-page` 开 | **优先 Word COM**：`Repaginate()` 后读 `Rows.Item(1/末行).Range.Information(3)` 真实页码，首尾页码不同且首行 `HeadingFormat` 为假（未设重复标题行）即报 1 条（遍历 `doc.Tables`）。<br>**回退启发式**（COM 不可用/失败或 `--no-word-com`）：XML 表内出现 `w:lastRenderedPageBreak` 或开启的 `w:pageBreakBefore` 且此前已有内容，且首行未启用 `w:tblHeader`。已设重复标题行的跨页表不报。 |
| `table_exists` | 存在表格 | `--table-exists` **默认关** | 开启后，每个顶层表格直接报 1 条（`.doc/.wps` 同样需转 `.docx`）。 |

- **`.doc` / `.wps` 整体策略**（`word.py::inspect_word`）：
  - 标题、跨页表格、图片优先用 COM 直读原文件：`.wps` 先 `KWps.Application` 失败再 `Word.Application`，`.doc` 顺序相反。
  - 嵌套表格（及开启的 `table_exists`）因 `python-docx` 不支持二进制格式，用 COM `SaveAs2(..., 12)` 转临时 `.docx` 检测。
  - 若直接读取与转换回退均失败（要求的检测全部未拿到结果）→ 抛 `CheckError`，文件归 `unsupported/`。

### 2.2 PDF（`.pdf`）

- **主路径（默认）**：PyMuPDF 可用时调用 `file_parser.pdf.facts.build_pdf_facts(path)` 生成共享 `pdf_facts`（底层 PyMuPDF `find_tables` 分别跑 `lines`（框线表）与 `text`（无框线表）策略），所有 PDF 检查项从该结果派生（`doc_check/pdf.py`）。
- **回退路径**：仅当 PyMuPDF 不可用时回退 `pdfplumber`（`doc_check/pdf.py::_inspect_pdf_legacy`），差异见本小节末。

| 问题类别（category） | 中文说明 | 默认开关 | 检测方式与判定条件（pdf_facts 主路径） |
| --- | --- | --- | --- |
| `scanned_pdf` | PDF 扫描件 | `--scanned` 开 | 单页可提取字符数 `<15` 且含整页图（`full_page_image`）或图片候选 → 记为扫描页；扫描页数 ≥ `max(1, ceil(总页数 × 0.6))` → 全文报 1 条。`role=route`、`severity=problem`（仍归档 `issues/`）。 |
| `landscape_pdf` | PDF 横版页面 | `--landscape` 开 | `width_pt > height_pt` 的横向页数 ≥ `max(1, ceil(总页数 × 0.6))` → 全文报 1 条。`role=route`、`severity=problem`（仍归档 `issues/`）。 |
| `pdf_images` | PDF 图片 | `--image` 开 | 取 `pdf_facts.image_candidates`（位图 + 矢量聚类候选，已过滤页眉页脚装饰图及被文字覆盖的截图等），非空即汇总报 1 条，`locator.items` 记录每张图的 `page/bbox/xref/kind(bitmap或vector)/in_table`。 |
| `heading_as_body` | 标题被标成正文 | `--heading` 开 | 排除目录页（`toc_pages` / `toc_hint`）、页眉页脚区（行中心 y 位于页高上下各 8% 内）及中心点落在表格 bbox 内的行；正文字号为剩余行字号的加权众数。前置门槛：全文至少存在 1 行“命中标题线索且（加粗或字号 > 正文+1pt）”的已排版标题（否则整篇不报）。满足门槛后，对**未加粗且字号 ≤ 正文+1pt** 且线索含「编号样式」或「常见标题词」的行逐行报 1 条。 |
| `nested_table` | 嵌套表格 | `--table` + `--table-nested` 开 | 取 `pdf_facts.nested_pairs`：同页框线表（`lines` 策略）之间 bbox 相互包含的表对，每对报 1 条。 |
| `cross_page_table` | 跨页表格 | `--table` + `--table-cross-page` 开 | 取 `pdf_facts.cross_page_pairs`：相邻两页**框线表**中，上页最底表底边 ≥ 页高 88%、下页最顶表顶边 ≤ 页高 12%，列数相等且 ≥2，横向重叠宽度 / 较窄表宽 ≥ 0.6 → 每对相邻页报 1 条。 |
| `unruled_table` | 无框线/疑似未检出表格 | `--table` + `--table-unruled` 开 | 每页两类来源（可各报多条）：① `source=borderless`：`text` 策略检出且与框线表重叠率 <0.5 的表格（`borderless_table_ids`）；② `source=suspect`：表外及页眉页脚外，连续 ≥3 行文本每行分为 ≥2 段、至少 2 列起始 x 偏差 ≤6pt 且相邻列间距 ≥12pt，判为“疑似未检出表格”（`suspect_undetected_table`）。 |

- **pdfplumber 回退差异**：不检测 `unruled_table`；图片按 `page.images` 计数；扫描页要求文字 <15 且（有图片或图片覆盖面积 >20% 页面）；嵌套按任意检出表 bbox 包含；跨页按同样的 88% / 12% / 等列数 / 0.6 重叠规则；标题不做“排除表内/页眉页脚行”过滤但要求同样存在 `styled_heading_exists` 门槛。

### 2.3 Excel（`.xlsx` / `.xlsm` / `.xls`）

纯代码读取，不依赖 Office COM（`doc_check/excel.py`）。遍历所有工作表（含隐藏表，`workbook.worksheets` / `book.sheets()`），任一表有问题则文件归 `issues/`。

- **读取方式与范围**：
  - `.xlsx` / `.xlsm`：`openpyxl.load_workbook(data_only=True, read_only=False)`；表头判定取前 `min(max_row, 200)` 行 × `min(max_column, 100)` 列的值；合并单元格直接读 `sheet.merged_cells.ranges`（全表范围，不受 200×100 限制）。
  - `.xls`：`xlrd.open_workbook(formatting_info=True)`（若失败回退不带格式读取，此时无法读合并单元格）；前 200 行 × 100 列值。

| 问题类别（category） | 中文说明 | 默认开关 | 检测方式与判定条件 |
| --- | --- | --- | --- |
| `merged_cells` | 合并单元格 | `--excel-merged` 开 | 当前工作表存在合并单元格区域（`.xls` 过滤掉面积 ≤1 的单格区域）即报 1 条，detail 给出区域总数与前 10 个区域引用（如 `A1:B1`）。`locator` 为空，位置记在 `location="工作表 <表名>"`。 |
| `header_not_first_row` | 表头/列名不在首行 | `--excel-header` 开 | 启发式找表头行 `_detect_header_row`（`scan_limit=40`）：先找第一个非空行 `first`，从 `first` 起向后最多扫 40 行，返回首个满足全部条件的行索引：`①` 非空单元格 ≥2 个；`②` 字符串单元格数 ≥ `max(2, int(非空数×0.6))`；`③` 字符串 strip 后均非空、互不重复、单格长度 ≤40 字；`④` 该行下方（200 行读取范围内）还存在非空数据行。若找到的行索引 `header` 非空且 `header != 0`（不在第 1 行，含首行空白导致 `first>0` 的情况）→ 报 1 条，`detail` 写明“疑似位于第 N 行”；找不到表头或表头就在第 1 行则不报。 |

### 2.4 图片文件
- 扩展名（17 种）：`.png` `.jpg` `.jpeg` `.jpe` `.jfif` `.tif` `.tiff` `.bmp` `.gif` `.webp` `.ico` `.heic` `.heif` `.avif` `.svg` `.emf` `.wmf`。
- 不做内容检测：`--image` 开启时直接产生 `image_file`（problem，`location="文件"`）→ 归 `issues/`；`--no-image` 时不报问题 → 归 `ok/`。

### 2.5 PPT 文件
- 扩展名：`.ppt` `.pptx`。
- 不做内容检测：`--ppt` 开启时直接产生 `ppt_file`（problem）→ 归 `issues/`；`--no-ppt` 时归 `ok/`。

### 2.6 压缩包
- 支持后缀：`.zip` `.tar` `.tar.gz` `.tgz` `.tar.bz2` `.tbz2` `.tar.xz` `.txz`（按文件名后缀判断，tar 系用 `tarfile "r:*"` 打开）。
- 解压到 `<outdir>/zipfile/<压缩包相对路径>`（保留不删除），逐个文件成员复用上述对应类型检测器。
- 安全与上限：单包成员 ≤20000 个、解压总字节 ≤4 GiB；拒绝路径穿越、绝对路径、Windows 设备名与 ADS 冒号；跳过 `__MACOSX`、`.DS_Store`、`Thumbs.db`、`._*` 及 tar 链接；ZIP 中文名做 CP437→UTF-8/GBK 等重解码修复。嵌套压缩包解压到其父目录下 `<成员名>__unpacked`，最多递归 3 层（超深层记为 `unsupported`）。加密/损坏导致解压失败 → 压缩包整体 `unsupported`。
- 压缩包自身状态：任一成员 `status=="issues"` → 压缩包 `issues`；否则为 `ok`（即使部分成员 `unsupported`）。压缩包本体也会按自身状态复制进 `issues/` 或 `ok/`，成员明细写在报告的 `members` 中（自身 `issues` 数组为空）。

### 2.7 其他不支持的文件
- 不在上述白名单内的扩展名（如 `.txt` 等）不解析，直接 `status=unsupported`（`error="不支持的格式：..."`），复制到 `unsupported/`。

---

## 3. 得到的文件结构

### 3.1 目录结构
默认完整跑完 workflow（`--step all`，未开启 file_parser 版本链开关）时 `<outdir>` 下的结构（其中 `ok/ issues/ unsupported/ zipfile/` 与两个检测报告在 doc_check 阶段产出，后续步骤只读它们并回填 xlsx）：

```text
<outdir>/                                  （默认 ./workflow_output）
├── ok/                                    # doc_check：无 problem 问题的原文件副本（保持相对目录结构）
├── issues/                                # doc_check：含 problem 问题的原文件副本（含压缩包本体、图片、PPT）
├── unsupported/                           # doc_check：不支持/损坏/加密/解析失败文件的副本
├── zipfile/                               # doc_check：压缩包解压目录（保留，不删除）
│   └── <压缩包相对路径>/                   # 解压内容；嵌套包在同级以 <成员名>__unpacked 展开
├── inspection_report.json                 # doc_check：完整机器可读检测报告（workflow 后续步骤的输入依据）
├── inspection_report.xlsx                 # doc_check 生成；workflow 回填处理列并追加“问题统计”表
├── workflow_state.json                    # workflow：各步骤状态、输入与检测开关指纹（供 --resume 续跑）
├── doc2pdf_input/                         # workflow：从 issues/ 与 zipfile/ 中抽取的问题文件（不含压缩包本体，保持相对层级）
├── doc2pdf_output/                        # workflow：doc2pdf（--mode llm）转换输出的 PDF
├── doc2llm_output/                        # workflow：doc2llm 输出（word/ 为 PDF 转 Word，excel/ 为 Excel 清理结果）
├── doc2llm_work/                          # workflow：doc2llm 页级 JSON、batch_summary.json 等运行产物
└── final_output/                          # workflow：按原始目录结构整理的最终目录
    └── ...                                # ok/unsupported 原样复制；问题文件放处理结果（失败回退原件）；
                                           # 有问题压缩包展开为 <压缩包名>/<成员路径>，正常压缩包整体复制
```

- doc_check 归档目录（`ok/ issues/ unsupported/ zipfile/`）内部均保持输入的相对层级；单个文件或压缩包副本同名冲突时追加 `_1` 等后缀（`--overwrite` 覆盖）。
- `--step check` 只执行 doc_check 检测并写入 `workflow_state.json`（即树中前 7 项），不生成后面的 `doc2pdf_*`、`doc2llm_*`、`final_output` 目录。

### 3.2 `inspection_report.json` 结构

顶层字段：

```json
{
  "tool": "doc-check",
  "version": "1.2.0",
  "generated_at": "ISO8601 时间",
  "outdir": "输出目录绝对路径",
  "inputs": ["输入路径绝对路径"],
  "checks": {"headings": true, "images": true, "...": "开关快照"},
  "counts": {"total": 0, "ok": 0, "issues": 0, "unsupported": 0},
  "member_counts": {"total": 0, "ok": 0, "issues": 0, "unsupported": 0},
  "problem_categories": {"category 名": "problem 级 issue 出现次数（含压缩包成员）"},
  "files": [FileResult]
}
```

- `counts` 只统计顶层文件（压缩包算 1 个文件）；`member_counts` 只统计压缩包内成员（含嵌套成员，按 `_walk_results` 递归展开）。
- `problem_categories` 统计所有节点中 `severity=="problem"` 的 issue 条数（不含 info，含 route 角色的 `scanned_pdf`/`landscape_pdf`）。

`FileResult`（`files[]` 元素及嵌套成员）：

| 字段 | 说明 |
| --- | --- |
| `source` | 源文件路径（成员为解压后的路径；顶层为原始绝对路径） |
| `relative` | 相对路径（顶层相对输入根；成员为压缩包内相对路径） |
| `kind` | `word` / `pdf` / `excel` / `ppt` / `image` / `archive`（不支持类型为扩展名或 `unknown`） |
| `status` | `ok` / `issues` / `unsupported` |
| `error` | 失败或不支持原因（正常为空串） |
| `notes` | 备注（如“detector: pymupdf (pdf_facts …)”、COM 失败回退说明等） |
| `issues` | 当前文件自身的 `Issue` 列表（压缩包节点自身为空数组） |
| `extracted` | 仅压缩包或成员有：解压目录路径（压缩包）或成员落盘路径（成员） |
| `member_of` | 仅压缩包成员有：所属顶层压缩包的源路径 |
| `members` | 仅压缩包有：成员 `FileResult` 列表（嵌套压缩包继续嵌套） |

`Issue` 结构：

```json
{
  "category": "问题类别",
  "severity": "problem | info",
  "location": "人类可读位置（如 第 12 段 / 第 3 页 / 表格 2 / 工作表 Sheet1）",
  "detail": "人类可读描述",
  "locator": {"kind": "...", "...": "结构化定位信息"},
  "role": "problem | route | info",
  "action": "registry 中登记的处理动作说明"
}
```

主要 `locator` 形式（供下游按页/bbox/段落/表格索引定位）：

| 来源 | `kind` | 关键字段 |
| --- | --- | --- |
| `.docx` 标题问题 | `paragraph` | `part="document"`, `in_table=false`, `index`（段落序号，0 基）, `text_hash`, `para_id`（若有）, `source`（`heading_cue`/`toc_target`）, `reasons`, `toc_level`/`toc_anchor`/`current_level`（目录相关时） |
| `.docx` 目录记录（info） | `toc` | `toc_kind`（`auto`/`manual`）, `entries`（含 `text/level/anchor/bookmark/target_paragraph/level_source`）, `region_paragraphs` |
| Word `.docx` 图片（含 `.doc/.wps` 转换回退） | `images` | `items`：`paragraph_index/run_index/container/rel_id/media_part/cell_path/top_table_index/whole_page` 等（`.doc/.wps` COM 直读图片无 `locator`） |
| Word 表格类（`nested_table`/`cross_page_table`/`table_exists`） | `table` | `part="document"`, `table_index`（顶层表 0 基索引）, `cell_path=[]`, `table_fingerprint`（去空白文本 sha1，部分路径有） |
| PDF 标题问题 | `line` | `page`（1 基）, `bbox`（显示坐标）, `text`, `text_hash`, `font_size`, `bold`, `reasons`, `source="pdf_facts"`（pdfplumber 回退无 bbox/font_size/bold） |
| PDF `pdf_images` | `images` | `pages`, `page_counts[{page,count}]`, `total`, `items[{page,image_id,bbox,xref,kind,in_table}]` |
| PDF 表格类 | `table` | `page`, `table_id`, `bbox`/`bboxes`；跨页另有 `pages=[p1,p2]`、`col_count`、`overlap_ratio`；`unruled_table` 另有 `ruled=false`、`source`（`borderless`/`suspect`）、`strategy` |
| PDF 扫描/横版 | `document` | `pages`（问题页码列表）, `total_pages`, `page_details` |
| Excel / PPT / 图片文件 | — | `locator` 为 `{}`，位置信息在 `location` 与 `detail` 中 |

### 3.3 `inspection_report.xlsx` 结构

- **初始 3 个工作表**（doc_check 写入，按 `FileResult.status` 分桶，压缩包成员按各自 `status` 归入对应表，与压缩包本体所在表无关）：
  - `有问题的`（issues）、`没有问题的`（ok）、`不支持类型的`（unsupported）。
  - 同一文件有 N 条 issue 则在该表占 N 行（一行对应一条 issue）；无 issue 的文件占 1 行（问题列为空）。
  - 固定 13 列：
    `源文件 | 相对路径 | 类型 | 状态 | 问题类别 | 问题位置 | 问题描述 | 备注 | 错误 | 所属压缩包 | 解压路径 | 角色 | 处理动作`
- **workflow 默认路线跑完后**：
  - `有问题的` 表追加 7 列：`doc2pdf状态 | doc2pdf输出 | doc2pdf错误 | doc2llm状态 | doc2llm输出 | doc2llm错误 | 最终路径`（按 `源文件` 匹配回填）。
  - 另外 2 个工作表只追加 `最终路径` 列。
  - 新增第 4 个工作表 `问题统计`：
    - 上半部分总体指标：检测文件数（含压缩包成员，含压缩包节点本身）、有问题文档数、问题总数、问题类型数（均只统计 `severity=="problem"`）；
    - 下半部分按问题类别统计：`问题类型 | 问题说明 | 涉及文档数 | 问题数量 | 处理后文档数 | 处理后问题数 | 已修复文档数 | 已修复问题数 | 已处置问题数 | 剩余问题数`。
    - 未开启 file_parser 版本链时无复查数据，`处理后` 各列等于处理前数值，`已修复` 与 `已处置` 为 0，`剩余` 等于 `问题数量`。
