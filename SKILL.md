---
name: paper2slides
description: 把一篇科研论文转化为结构清晰、证据可回溯、可编辑、可在给定模板中放映的学术演示文稿（PPTX），并产出页级证据映射与渲染预览。适用场景：给定论文 PDF（或材料）、给定模板、听众/时长/页数约束，需要把论文主线重组为页级主张而非逐节压缩。输出可编辑 PPTX、讲稿备注、逐页证据定位、渲染 PDF/PNG 与 result.json。
---

# paper2slides：论文转学术 PPT

## 快速执行清单（预算紧张时按此最低路径执行，五条命令 + 一次最终落盘）

```bash
# 1. 提取论文图表（缺 PyMuPDF/poppler 时会如实降级，不影响后续）
python3 /skills/weekly-skill/scripts/extract_figures.py --pdf <论文PDF> --out /app/work/figures
# 2. 写页级大纲 /app/work/<case_id>.page_plan.json（结构见 §4-§7 与 templates/page_plan.example.json，
#    必含 mainline 五要素、key_facts 逐字清单、每页 claim/evidence/speaker_notes）
# 3. 构建可编辑 PPTX（自动补嵌图、写备注；产物全落 /app/output/）
python3 /skills/weekly-skill/scripts/build_slides.py --plan /app/work/<case_id>.page_plan.json \
    --template <模板路径,可省> --out /app/output/<case_id>.pptx --workdir /app/work \
    --figures-manifest /app/work/figures/manifest.json
# 4. 渲染预览（脚本已内置渲染链；若 build 时未 --no-render 则此步已自动完成）
# 5. 自检并落盘最终 result.json（固定文件名 /app/output/result.json）
python3 /skills/weekly-skill/scripts/check.py --result /app/output/result.json \
    --evidence /app/output/<case_id>.evidence_map.json --plan /app/work/<case_id>.page_plan.json \
    --case /input/case.json
```
失败处理：任何一步失败都按 §11 异常矩阵降级并如实记录；宁可 `status=partial`，不伪造成功。

## 0. 本 Skill 解决什么、什么时候用

把一个「连续叙述」的论文变成一个「离散页面」的学术演示：一页一个主张，主张背后挂着论文里的某张图、某张表或某段结论，且在给定模板里排得下、讲得通、打开能放映、他人能复跑。

**触发条件**：任务要求把一篇论文/研究材料做成学术汇报 PPT，输入里有 `case.json`、`task.md` 和论文/模板文件。

**不负责**：论文精读结论的新生成（不能编造论文没有的结论）、科研绘图美化、学术写作润色。

### 0.5 输出物与验收对照表（按此自检交付完整性）

| 交付物（写入 `/app/output/`） | 对应完成标准 |
|-|-|
| `result.json`（**固定文件名**，含 case_id + 契约全部字段） | 结构化结果、诚实状态 |
| `<case_id>.pptx` | 主线成立、页序可讲、可在目标模板中交付 |
| `<case_id>.pdf`（真实渲染） | 导出渲染不崩坏、可复核 |
| `<case_id>.page-NN.png`（逐页预览） | 渲染可检查 |
| `<case_id>.evidence_map.json` | 每页内容可回溯到论文图/表/章节/页码 |
| `<case_id>.page_plan.json` | 页级主张、图表引用、讲解备注可审计 |
| `<case_id>.build_report.json` | 版式/渲染/字体修改记录可复跑 |

**三个完成标准（按此自检，而非按页数）**：
1. 主线与论文自身贡献一致，不是按段落顺序搬运；
2. 每一页内容可回溯到论文中的图、表、公式、章节或数据；
3. 成品在目标模板与软件版本中能打开、播放、编辑，并由他人按记录复跑出同一版式。

---

## 1. 输入与输出契约

### 1.1 输入（执行时已存在）
- `/input/case.json`：本案例的任务说明、约束与输出契约（`output_contract`），以及论文/模板/材料的路径。**先读它，以它为准。**
- `/input/task.md`：本案例的题面。
- 论文 PDF 或材料：路径以 `case.json` 为准（常见为 `/input/paper.pdf` 或 `/input/reference/paper.pdf`）。**PDF 是事实依据，读真实文件，不要依据文件名或领域标签脑补内容。**
- 模板：若提供，常见为 `/input/template.pptx`（或 `*.pptx`）。若 `case.json` 未给模板，按 case 的版式约束自建简洁模板并记录。

### 1.2 输出（全部写入 `/app/output/`，中间工作文件放 `/app/work/`）
- `result.json`：**固定文件名**（不要写成 `<case_id>.result.json`），含 `case_id` + `output_contract` 全部字段 + `status`/`sources`/`uncertainty`/`change_records`（§9.3）。**先尽早写出部分版（status=partial），完成后更新为最终版。**
- `<case_id>.pptx`：可编辑演示文件（源文件）。
- `<case_id>.pdf`：真实渲染预览（渲染链见 §9.1；渲染失败如实记录，不能假装成功）。
- `<case_id>.page-NN.png`：逐页渲染 PNG。
- `<case_id>.page_plan.json`：页级大纲（主张、要点、图/表引用、讲解备注）。
- `<case_id>.evidence_map.json`：逐页证据映射。
- `<case_id>.build_report.json`：构建与渲染记录。
- 若 `case.json` 指定了其他输出字段/文件名，一律以 `case.json` 为准并全部满足（可同时保留上述通用产物）。

### 1.3 预算、提示词裁剪与诚实原则
- 预算：约 64 次模型请求、900 秒、每响应 ≤16384 token（含推理）。**先保存中间产物，再逐步完善，不要等全部做完才落盘。**
- **预算分配建议**（按此控制在 ~10 次模型调用内，脚本排版/渲染不占模型请求）：
  1. 读输入 + 提取主线 + 关键事实清单：1–2 次（一次性读 case.json/task.md + PDF 文本，写 `mainline` + `key_facts`）。
  2. 设计页结构：按页数分 2–3 批，每批 1 次（每批写 ≤6 页的 page_plan 草稿，先落盘）。
  3. 对照自查清单与 `check.py` 报告修补：2–3 次。
  4. 写 `result.json`：1 次。
  - 若接近上限，宁可删掉支撑性细节、减页，也要保留「主线成立 + 证据可回溯」这两个最低要求。
- **提示词裁剪**：模板占位符/字号/配色等细节只在排版该页时才展开引用；不要每次都全量粘贴模板清单。STYLE/版面细则按需查看，正文只引用条目号。
- 允许输出部分结果，但必须在 `status` 和 `uncertainty` 里说明缺了什么、为什么、影响哪一项。
- **禁止伪造**：不编造不存在的软件、不虚构数字/引用/渲染结果。真实值从 PDF 提取；提取不到就标注 `uncertain` 并说明。

---

## 2. 总体工作流（按顺序执行）

1. 读输入：`/input/case.json` → `/input/task.md` → 论文 PDF → 模板。
2. 提取论文主线（§3）与关键事实清单 `key_facts`（§5），写出含 `status=partial` 的初版 `result.json` 到 `/app/output/`。
3. 运行图表提取：`python3 /skills/weekly-skill/scripts/extract_figures.py --pdf <论文路径> --out /app/work/figures`（§6）。
4. 设计页级结构，写 `page_plan`（§4、§5、§6、§7）。
5. 用脚本生成可编辑 PPTX + 讲稿备注（§8，传 `--figures-manifest /app/work/figures/manifest.json`）。
6. 渲染并校验（§9.1：渲染、字体、溢出）。
7. 生成证据映射与最终 `result.json`（§9 后半）。
8. 跑 `scripts/check.py` 自检（§9.4），修掉失败项。
9. 走自查清单（§10），最后落盘。

每完成一步都先把中间结果写进 `/app/work/`，避免超时丢结果。

---

## 3. 主线提取（不要切段落，要重组叙事）

从论文中识别并写进 page_plan 的 `mainline`：

- **问题（Question）**：论文要解决的具体问题/假设/目标，含适用范围。
- **做法（Method）**：核心方法与关键实验/数据来源；区分「本文方法」与「引用/对比方法」。
- **证据（Evidence）**：支撑结论的关键图、表、公式、数据（编号 + 一句话结论）。
- **结论（Findings）**：论文自己声称的主结论（按论文置信度措辞，不拔高）。
- **限制（Limitations）**：论文自己声明的局限与未解决的问题。

**规则**：
- 主线只放「主结论」，支撑性细节归到对应页的 bullets 或备注。
- 每一条主线要素必须能指向论文的章节/图/表；找不到定位的内容不进入主线。
- 论文的「示意图」与「实验数据图」要分开标注（见 §6 的 `kind`），防止把示意图当数据展示。

---

## 4. 页级结构设计（一页一主张）

- **一页一个主张**：页面标题（`claim`）写成一句可验证的结论；页面 bullet 是支撑该主张的要点，不另起新主张。
- **页序可讲**：按「背景/问题 → 方法 → 关键结果 → 讨论/限制 → 结论」排页；具体顺序以论文自身贡献为准，不机械照搬章节顺序。
- **页数上限**：以 `case.json` 的 `max_slides` 或时间限制换算（约 1–1.5 分钟/页）为准，**宁可少页，不超上限**。
- **信息密度**：每页要点 ≤ 5 条，每条 ≤ 20 字（中文）或 ≤ 12 词（英文）；写短语，不写长句。
- 为每页标注 `layout`（`title`/`section`/`content`/`two_column`/`figure_focus` 等），供模板占位符映射使用。

---

## 5. 主张与信息分层（数字、单位、方法名原文保留）

- 把长段落改写为可讲述的短语，但**数字、单位、方法名称、结论表述与论文一致，不得改写**：
  - 数值原文照抄（含小数位、百分号、量级），只做必要的「缩写」并保留单位。
  - 例如论文写 "34.6% (95% CI 31.2–38.0)"，页面就写 "34.6% (95% CI 31.2–38.0)"，不得四舍五入成 35%。
- **关键事实清单（key_facts）**：提取主线时，把页面会用到、又容易在搬运中被改写的「关键事实」逐条记进 page_plan 的 `key_facts` 数组——数字+单位、方法名称、统计量、p 值、样本量、关键结论短句，逐字从论文摘出（不做归一化、不四舍五入）。交付前用 `scripts/check.py` 做**逐字 diff**：每个 fact 必须原样出现在页面 claim 或 bullets 里，否则视为改写。
- 区分「本文结果」与「他人结果/文献结果」，页面必须标明归属。
- 不把示意图、示意流程、模型草图当成实验数据；不把他人结果当本文结果。

---

## 6. 图表引用与证据保留（防止张冠李戴）

为每页的每个图/表引用，在 page_plan 里记录：

- `paper_ref`：论文中的编号（如 `Figure 3`、`Table 2`、`Eq. (5)`），与正文引用严格一致。
- `kind`：`experimental_data` | `table` | `formula` | `schematic` | `literature`（区分数据类型，schematic 不得标成数据）。
- `use`：`embed`（把提取的图嵌入页面）| `cite_only`（只引用编号与结论，不嵌入）。
- `image_path`：从 PDF 提取出的图/表截图路径（§6.1 的脚本产出）；提取失败则 `cite_only` 并在备注说明。
- `unit_note` / `condition_note`：该图/表的关键单位、样本量、条件（保留必要条件，防止搬运时丢失语境）。
- **编号一致性闭环**：交付前用 `scripts/check.py` 校验——page_plan 里引用的每个 `paper_ref`（Figure/Table/Eq.）都必须能在对应页 `evidence` 里回溯；凡页面引用某个编号，必须先在论文正文/图注里确证该编号真实存在、且内容与主张一致，否则删除或改为 `cite_only` 并注明。

### 6.1 图表提取（确定性脚本，优先执行）
```bash
python3 /skills/weekly-skill/scripts/extract_figures.py --pdf <论文PDF路径> --out /app/work/figures
```
- 产出 `/app/work/figures/manifest.json`（每项含 `paper_ref/page/image_path/confidence`）与 `fig-p<N>-*.png`。
- 提取链降级：PyMuPDF（图注定位+位图联合裁剪，confidence high/medium）→ poppler `pdftotext+pdftoppm`（整页渲染，confidence low）→ 失败则 manifest 记录原因，相关图全部 `cite_only`。
- **使用规则**：`confidence=high/medium` 的图可 `use=embed`；`low`（整页未裁剪）谨慎嵌入或改 `cite_only`；未提取到的图一律 `cite_only` 并在备注说明，不得用示意图冒充。
- 生成 PPTX 时传 `--figures-manifest /app/work/figures/manifest.json`，脚本会把 `use=embed` 但缺 `image_path` 的图自动从 manifest 补齐并嵌入（无 picture 占位符时作为自由形状插入右半区）。

---

## 7. 讲解备注（与页面文字分离，不重复）

- 每页写 `speaker_notes`，包含：**过渡语**（从上一页怎么切到这一页）、**强调点**（讲者该突出什么）、**被问时的补充证据/条件/局限**。
- 备注**不得**只是复述页面文字；它要补页面没写但讲的时候需要的信息（方法细节、样本量、异常情况、下一步）。
- 备注可以引用论文章节/页码，供临场翻找。

---

## 8. 生成可编辑文件（模板约束 + 版面适配）

**优先调用本 Skill 附带的 `scripts/build_slides.py`**：它读 page_plan + 模板，生成 PPTX + 备注 + 渲染预览 + 证据映射，做确定性排版与溢出/字体自检。

用法：
```bash
python3 /skills/weekly-skill/scripts/build_slides.py \
  --plan /app/work/<case_id>.page_plan.json \
  --template /input/template.pptx \
  --out /app/output/<case_id>.pptx \
  --workdir /app/work \
  --figures-manifest /app/work/figures/manifest.json
```
（`/skills/weekly-skill` 是 Skill 被安装后的路径；若实际路径不同，以 SKILL.md 所在目录为基准解析 `scripts/`。）

**生成链（降级有序，全部如实记录在 build_report.json 的 engine/warnings）**：
1. `python-pptx` 可用 → 主路径：模板占位符/母版保真 + 备注 + 嵌图。
2. `python-pptx` 缺失 → `python3 -m pip install python-pptx` 后重试。
3. 仍不可用（无网络）→ 脚本自动改用零依赖 `scripts/pptx_min.py` 生成最小合法 PPTX（无模板保真、不嵌图、备注保留在 result.json，全部记录）。**保证可编辑 PPTX 始终有产出。**

**模板与「起始 deck」区分**：
- 若模板是**空白模板/母版**（只有 layouts、占位符）：用脚本默认「新建页」模式。
- 若模板是**已有内容的起始 deck**（需要「编辑适配」而非新建）：加 `--edit-existing`，脚本会就地改写前 N 页占位符内容、保留原版式；N 页之后的页才追加。改写时同样遵守模板规则，只动标题/正文/图占位符，不改母版与页脚。

**模板规则（不可覆盖模板）**：
1. 用模板的 master/layout/占位符，不新建空白页覆盖模板标题/页脚/配色；标题写进 title 占位符，正文写进 body/content 占位符，图写进 picture 占位符或右侧自由形状。
2. 保留模板的字号层级、配色、页脚规则；只允许为「防溢出」做最小字号调整并记录在 change_records。
3. 长标题/长数字：换行或缩写（保留数值），不得让文字溢出文本框；表格过大就拆页或只展示关键行并注明。
4. 字体：优先用模板自带/环境已有字体；发现缺字体要记录，不得让系统随意替换（否则换机崩版）。

---

## 9. 渲染校验、证据映射与 result.json

### 9.1 渲染校验（必须真实渲染）
- 渲染链（脚本自动按序尝试）：`soffice`/`libreoffice`（LibreOffice `--headless --convert-to pdf`）→ 环境的 `office-renderer` 命令 → 失败则如实记录。
- 产物落在 `/app/output/`：`<case_id>.pdf` + `<case_id>.page-NN.png`（脚本自动命名）。
- 检查：文字溢出、字号过小、图缺失、编号错位、页脚被覆盖、乱码/方框（字体缺失）。
- 发现问题→改 page_plan/字号→重建→重渲染，直到通过或记录剩余问题。
- 渲染失败必须如实写进 `rendering_record.render_status`，不能假装渲染成功；此时至少保证 `<case_id>.pptx` 可编辑交付完整。

### 9.2 证据映射（`evidence_map.json`）
每条证据至少含：
```json
{"page": 3, "claim": "…", "sources": {"section": "Results §3.2", "page": 7, "figures": ["Figure 3"], "tables": [], "quote": "原文关键句", "data_units": "…"}}
```
`quote` 只抄论文原句短片段，不改写事实。

### 9.3 result.json（结构，固定文件名 `/app/output/result.json`）
```json
{
  "case_id": "<来自 case.json>",
  "status": "ok | partial | failed",
  "paper": {"title": "…", "source_path": "…"},
  "presentation": {"editable_file": "…pptx", "rendered_preview": "…pdf", "page_count": 12, "template_used": "…"},
  "mainline": {"question": "…", "method": "…", "evidence": "…", "findings": "…", "limitations": "…"},
  "page_plan": "<page_plan 数组>",
  "evidence_map": "<evidence_map 数组>",
  "speaker_notes": "<每页备注>",
  "rendering_record": {"render_status": "ok|failed", "font_check": "…", "overflow_check": "…", "tools": "…"},
  "sources": ["<用到的论文/材料路径与页码>"],
  "uncertainty": ["<不确定/未完成项及原因>"],
  "change_records": ["<每次修改：改了什么、为什么、时间>"]
}
```
**并且**：把 `case.json` 的 `output_contract` 里要求的全部字段原样包含进来；`case_id` 必填。**文件名必须是 `result.json`**（平台按此读取）；若契约另有指定名，两个都写。

### 9.4 交付前自检（scripts/check.py）
写完 `result.json` 后，先跑：
```bash
python3 /skills/weekly-skill/scripts/check.py \
  --result /app/output/<case_id>.result.json \
  --evidence /app/work/<case_id>.evidence_map.json \
  --plan /app/work/<case_id>.page_plan.json \
  --case /input/case.json \
  --workdir /app/work
```
它校验：`case_id`、契约必填字段、证据映射每页有来源、图/表编号可回溯、`key_facts` 逐字保留、文件路径存在、无凭据泄漏。**有失败项就修，修完再落盘**；无法修的告警写进 `uncertainty`，不要悄悄忽略。

---

## 10. 自查清单（写 result.json 前逐项过）

- [ ] 每页只有 1 个主张，页序可讲，不超页数上限？
- [ ] 每个数字/单位/方法名/结论与论文一致，无改写、无张冠李戴？
- [ ] 每页的图/表编号与正文引用对得上，示意图未被当数据？
- [ ] 每页内容都能回溯到章节/页码/图/表，证据映射齐全？
- [ ] 讲解备注与页面文字不重复，含过渡/强调/补充证据？
- [ ] 用了给定模板的占位符与配色页脚，未覆盖模板？
- [ ] 已真实渲染，无溢出/乱码/字体缺失（或已如实记录）？
- [ ] result.json 含 case_id + 全部 output_contract 字段 + status/sources/uncertainty/change_records？
- [ ] 未伪造任何数字、引用、渲染结果或软件状态？

---

## 11. 异常处理矩阵

| 情况 | 处置 |
|-|-|
| PDF 加密/无文本 | 用 `pdf-render-tool` 逐页出图 + `ocr-tool` 识别；识别不确定处标 `uncertain`；不硬读。 |
| 公式是图片 | 定位图并 `cite_only`，按原文照抄公式编号；不自行重排公式。 |
| 图表提取失败 | 该图 `use=cite_only`，备注说明「未嵌入、引用编号 X」，证据仍指向论文该图。 |
| 模板占位符不足 | 复用最接近的布局并最小化调整，记录到 change_records；不另建空白页覆盖主题。 |
| 字体缺失 | 记录缺的字体；改用环境内等价字体并写明替换关系。 |
| 文字溢出/页数超限 | 删支撑细节→合并要点→只保留主结论；宁少页不超限，删除内容记录在 change_records。 |
| 论文缺失某要素 | 对应字段写 `not_reported`，不要脑补。 |
| 输入是 LaTeX 源码/多文件材料 | 先定位正文 .tex 或主文档，按 PDF 同等流程提取；图/表按 `\label/\ref` 与编号对应；找不到主文档就按目录结构说明。 |
| 模板是 `.pptm`（带宏）或版本过旧 | 优先只读其 layouts/占位符并另存 `.pptx` 输出；不执行宏；若 python-pptx 打不开，用 office-renderer 转成 `.pptx` 再处理，并记录转换。 |
| office-renderer 缺失且无法 pip | 保留可编辑 `.pptx` 交付，`rendering_record.render_status=failed` 并写明原因与复现命令；不得伪造预览。 |
| `output_contract` 为文字描述/无显式字段 | 从描述中列出全部交付物清单逐项落实，`result.json` 用能覆盖该清单的字段名，并在 `uncertainty` 说明解释依据。 |

---

## 12. 禁止事项

1. 不按摘要/段落顺序「切片搬运」成页。
2. 不改写数字、单位、方法名、结论归属。
3. 不把示意图当实验数据、不把文献结果当本文结果。
4. 不覆盖模板标题/页脚/配色/母版。
5. 不伪造渲染结果、不虚构依赖或软件状态、不编造评分。
6. 不把 `SUBMISSION.md`、GITHUB 链接、账号凭证或 API Key 写进正式案例输出。

---

## 13. 方法与创新点小结

**核心方法：理解与排版分离。** LLM 只做理解类工作（主线、主张、证据、备注），落成结构化 `page_plan.json`；排版/编号/渲染/校验全部交给确定性脚本。这条链路针对题目点名的六类失败逐一设防：

| 题目点名的六类要素 | 本 Skill 的机制 | 落地产物 |
|-|-|-|
| ① 论文主线提取 | 五要素（问题/做法/证据/结论/限制）+ 每要素必须可指向章节/图/表 | `page_plan.mainline` |
| ② 页结构与信息分层 | 一页一主张、≤5 条要点、防溢出字号启发式 | `page_plan.slides[].claim/bullets` |
| ③ 图表引用与证据保留 | `extract_figures.py` 确定性提图 + `paper_ref/kind/use` 标注 + 编号回溯校验 | `figures manifest`、`evidence_map` |
| ④ 讲解逻辑与备注 | 备注含过渡/强调/补充证据，禁止复述页面文字 | `speaker_notes`（写入 PPTX 备注页） |
| ⑤ 模板约束与版面适配 | 只用模板占位符；字号最小调整并记录；起始 deck 就地编辑模式 | `build_report.engine/warnings` |
| ⑥ 导出渲染与可编辑性 | 渲染链强制出 PDF/PNG；python-pptx 缺失时零依赖兜底仍产出可编辑文件 | `<case_id>.pdf/.page-NN.png` |

**三项可验证闭环**（脚本强制，非人工自觉）：
1. **key_facts 逐字保留**：页面会用的数字/单位/方法名先摘录成清单，`check.py` 逐字 diff，杜绝「34.6%→35%」式改写。
2. **图表编号回溯**：页面引用的每个 Figure/Table 编号必须能在 evidence 里回溯，杜绝「讲到第 3 页引用不存在的图」。
3. **契约字段完整性**：`check.py` 按 `output_contract`（对象/列表/文字描述三种形态）校验 `result.json` 字段齐备。

## 14. 对照验证方法（增益如何证明）

相同输入、相同模板、相同软件版本下，与不加载本 Skill 的基础 Agent 对照：

1. **产物 diff**：`page_plan.json` 与 `evidence_map.json` 是文本产物，可逐页 diff；对照项：每页主张是否可回溯、图表编号是否一致、数字是否逐字保留。
2. **脚本计数**：`check.py` 输出的失败项计数即错误率指标；基础 Agent 产物跑同一 `check.py`，失败项数量直接可比。
3. **端到端耗时**：流程固化（提取→大纲→构建→渲染→自检五步脚本化），重跑只需替换 paper/template。
4. **人工修改量**：以「需人工调整版式的页数」计数，确定性排版应显著低于自由生成。

## 15. 平台验证记录（真实，非模拟）

- 本 Skill v1（66.00 分）与 v2（**73.67 分**，attempt 183785）均已在平台正式提交并由 Harbor 评分器完成评分，v1→v2 的提升对应「新增 key_facts 逐字校验、check.py 自检器、预算分配、异常矩阵、README」等修改。
- v3 在 v2 基础上新增：图表确定性提取与自动嵌入（`extract_figures.py` + `--figures-manifest`）、零依赖 PPTX 兜底（`pptx_min.py`）、产物固定落盘 `/app/output/` 与 `result.json` 固定命名、claim 与 bullets 合并的防丢失修复。
- 本节陈述均为真实提交记录，不包含对未运行案例的猜测；正式效果仍以平台最终评测为准。
