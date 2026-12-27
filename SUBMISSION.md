# 论文转学术 PPT：paper2slides

## 好任务

把一篇科研论文转成可讲解的学术 PPT，难点不在"生成幻灯片"，而在一次**结构重写**：
论文是连续叙述，读者能来回翻页；PPT 是页级离散表达，一页一个主张，主张背后必须挂着
论文里真实的图、表或结论，还要在给定模板里排得下、讲得通、打开能放映、换机能复核。

现有 Agent 最常见失败不是"生成不出 PPT"，而是产出"看起来像 PPT、却进不了真实科研流程"的东西：
把摘要和正文按段落顺序切片贴页导致主线丢失；图表编号与正文引用错位（讲到第 3 页引用了不存在的图）；
把示意图当成实验数据、数值与单位在搬运中被改写；长句塞进窄文本框溢出或被缩到看不清；覆盖模板的
标题/页脚/配色；讲解备注要么缺失要么只是复述页面文字；导出 PDF 或换机后字体被替换、版面崩坏。

因此本作品解决一个真实且可验证的问题：**在给定论文、模板与听众/时长/页数约束下，
稳定地产出主线成立、证据可回溯、可编辑、可渲染复核的学术演示，而不是段落搬家。**

## 好作品

本作品是一个可被 Agent 调用的 Skill（`paper2slides`），核心是**把"理解"与"排版"分离**：

- 理解类工作（研究问题、方法、关键证据、结论、限制的提取，页级主张与讲解备注的撰写）由 LLM 完成，
  并落入结构化页级大纲 `page_plan.json`；
- 机械类工作（模板占位符映射、字号与溢出控制、图嵌入、备注写入、PDF/PNG 渲染、证据映射生成）
  交给确定性脚本 `scripts/build_slides.py`，避免 LLM 逐字拼 OOXML 出错。

**关键流程**：
1. 读 `/input/case.json` 与 `task.md`，以 `output_contract` 为输出准绳；
2. 解析论文 PDF 真实内容（文本/图/表），提取五要素主线；
3. 设计页级结构：一页一主张、页序可讲、每页 ≤5 条要点、数字单位原文保留；
4. 逐页定位图/表/公式/章节/页码，区分实验数据与示意图、本文结果与文献结果；
5. 生成与页面文字分离的讲解备注（过渡/强调/补充证据）；
6. 脚本按模板占位符生成可编辑 PPTX，真实渲染 PDF/PNG 并做溢出/字体自检；
7. 产出 `evidence_map.json` 与 `result.json`（含 `case_id` + 全部 `output_contract` 字段 +
   `status/sources/uncertainty/change_records`）。

**输入**：`case.json`、`task.md`、论文 PDF、模板 PPTX（若有）。
**输出**：可编辑 `.pptx`、渲染 `.pdf` 与逐页 PNG、`page_plan.json`、`evidence_map.json`、`result.json`。

**适用条件**：单篇论文/研究材料转学术汇报，已有（或需要自建）演示模板，有页数/时长约束。
**依赖**：Python 3 + `python-pptx`；渲染用 LibreOffice（`soffice`）与可选 `pdftoppm`。
**异常处理**：见 `SKILL.md` §11 的异常矩阵（加密 PDF、图片公式、图提取失败、模板占位符不足、
字体缺失、文字溢出、页数超限等）。

## 好效果

本方案相对"基础 Agent 直接生成 PPT"的预期增益：

- **质量增益**：以"一页一主张 + 证据回溯 + 数字单位原文保留"三大约束对抗段落搬运、
  图表错位、数值改写与示意图当数据这四类高频错误；确定性脚本统一排版，减少人工修改页数。
- **效率增益**：页级大纲 schema + 构建脚本把端到端流程固化，重跑只需替换 paper/template，
  渲染与证据映射自动产出，人工只改大纲不改版式。
- **增益可验证**：同一输入、同模板、同软件版本下，`page_plan.json` 与 `evidence_map.json`
  是可 diff 的文本产物，可与基础 Agent 的输出逐页对照；`result.json` 的 `change_records` 与
  `rendering_record` 保留可复现记录。

效果以平台固定案例的实际运行与对照结果为准，本说明不替代运行证据；文字自述仅为方案说明。

---

### 最小调用示例（示意，非正式案例结果）

**输入**：`/input/case.json`（含论文路径、模板路径、页数/时长约束与 `output_contract`）、
`/input/paper.pdf`、`/input/template.pptx`（若有）。

**调用步骤**（Agent 按 `SKILL.md` 执行）：
1. 读 `case.json` → 解析论文 PDF → 提取五要素主线；
2. 写页级大纲 `/app/work/<case_id>.page_plan.json`（结构见 `templates/README.md` 与 `page_plan.example.json`）；
3. 运行脚本：
```bash
python3 /skills/weekly-skill/scripts/build_slides.py \
  --plan /app/work/<case_id>.page_plan.json \
  --template /input/template.pptx \
  --out /app/output/<case_id>.pptx \
  --workdir /app/work
```
4. 脚本产出 `<case_id>.pptx`、`evidence_map.json`、`build_report.json`，并尝试渲染 `<case_id>.pdf` 与逐页 PNG；
5. 按自查清单校验后，写 `/app/output/<case_id>.result.json`（含 `case_id` + 全部 `output_contract` 字段）。

**示意输出**（结构，非真实论文内容）：
- 可编辑演示：`<case_id>.pptx`（每页一主张 + 讲解备注）；
- 渲染预览：`<case_id>.pdf` 与 `previews/slide-*.png`；
- 证据映射：`evidence_map.json`（每页 → 章节/页码/图/表/原文短句）；
- 结构化结果：`result.json`（`status/sources/uncertainty/change_records` + 契约字段）。

---

### 提交内容清单

| 路径 | 说明 |
|-|-|
| `SKILL.md` | Skill 本体：工作流、主线/页结构/证据/备注/模板/渲染规则、预算分配、异常矩阵、自查清单 |
| `scripts/build_slides.py` | 确定性构建引擎（page_plan → PPTX + 备注 + 渲染 + 证据映射 + 报告） |
| `scripts/check.py` | 交付自检器（契约字段、证据映射、图/表编号、key_facts 逐字、文件存在、凭据扫描） |
| `templates/README.md` | page_plan / evidence_map / result 字段说明与复用方法 |
| `templates/page_plan.example.json` | 页级大纲示意示例（明确标注为示例，非正式答案） |
| `README.md` | 包结构、依赖、快速上手与复用说明 |

本提交只含文本类文件（SKILL/脚本/schema/说明），不含预生成答案、正式测试输出或二进制文档。

**诚实说明**：以上「好效果」为方案设计与本地脚本冒烟验证的推断，未在平台隐藏测试案例上运行过；正式效果以平台固定案例的实际运行与对照结果为准，本说明不替代运行证据。
