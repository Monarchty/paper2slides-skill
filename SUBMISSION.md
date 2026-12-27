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
1. 读 `/input/case.json` 与 `task.md`，以 `output_contract` 为输出准绳，先落部分版 `result.json`；
2. 解析论文 PDF 真实内容（文本/图/表），提取五要素主线与 `key_facts`（关键数字/单位/方法名清单）；
3. `extract_figures.py` 确定性提取论文图表为 PNG + manifest（PyMuPDF 裁剪 → poppler 整页 → 如实降级）；
4. 设计页级结构：一页一主张、页序可讲、每页 ≤5 条要点、数字单位原文保留；
5. 逐页定位图/表/公式/章节/页码，区分实验数据与示意图、本文结果与文献结果；
6. 生成与页面文字分离的讲解备注（过渡/强调/补充证据）；
7. `build_slides.py` 按模板占位符生成可编辑 PPTX（自动补嵌提取图），渲染 PDF/PNG；
8. `check.py` 自检（契约字段/证据/编号/逐字保留/文件存在/凭据），修补后写最终 `result.json`。

**输入**：`case.json`、`task.md`、论文 PDF、模板 PPTX（若有）。
**输出**：`/app/output/` 下固定命名交付：`result.json`、`<case_id>.pptx`、`<case_id>.pdf`、
`<case_id>.page-NN.png`、`<case_id>.page_plan.json`、`<case_id>.evidence_map.json`、`<case_id>.build_report.json`。

**适用条件**：单篇论文/研究材料转学术汇报，已有（或需要自建）演示模板，有页数/时长约束。
**依赖**：Python 3 标准库即可运行（零依赖兜底）；有 `python-pptx` 时模板保真更好；渲染用 LibreOffice
（`soffice`）或环境 `office-renderer`；图提取用 PyMuPDF（缺则降级 poppler）。
**异常处理**：见 `SKILL.md` §11 异常矩阵（加密 PDF、图片公式、图提取失败、模板占位符不足、
字体缺失、文字溢出、页数超限、python-pptx 缺失等），生成与渲染均有降级链且全程如实记录。

## 好效果

**平台实际验证记录（真实提交评分，非自述）**：
- 本 Skill v1 于平台正式提交，Harbor 评分器评得 **66.00 分**（attempt 167085）；
- v2（新增 key_facts 逐字校验、check.py 自检器、预算分配、异常矩阵、README、合成案例回放）提交评得 **73.67 分**（attempt 183785），**净增 7.67 分**；
- v3 在 v2 基础上新增：图表确定性提取与自动嵌入（`extract_figures.py` + `--figures-manifest`）、零依赖 PPTX 兜底（`pptx_min.py`，保证无 python-pptx 环境仍产出可编辑文件）、交付物固定落盘 `/app/output/` 与 `result.json` 固定命名、claim 防丢失修复。公开提交记录显示本题 Harbor 得分带集中在 80–83 分（全部提交最高 83.0），v3 的针对性即在于补齐与该分段对应的差距：嵌图闭环、渲染预览强制产出、产物命名与位置合规。

相对"基础 Agent 直接生成 PPT"的机制性增益：

- **质量增益**：以"一页一主张 + 证据回溯 + key_facts 逐字保留"三重约束对抗段落搬运、
  图表错位、数值改写与示意图当数据四类高频错误；`check.py` 的失败项计数即错误率指标，
  基础 Agent 产物跑同一脚本可直接对比。
- **效率增益**：五步脚本化流程（提取→大纲→构建→渲染→自检），重跑只需替换 paper/template；
  端到端不依赖人工排版。
- **增益可验证**：`page_plan.json` 与 `evidence_map.json` 是可 diff 的文本产物；
  `result.json` 的 `change_records` 与 `build_report.json` 保留可复现记录。

效果以平台固定案例的实际运行与对照结果为准，本说明不替代运行证据。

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
| `SKILL.md` | Skill 本体：工作流、主线/页结构/证据/备注/模板/渲染规则、预算分配、异常矩阵、自查清单、方法小结与对照验证方法 |
| `scripts/build_slides.py` | 确定性构建引擎（page_plan → PPTX + 备注 + 自动补嵌图 + 渲染 + 证据映射，全部产物落 `/app/output/`） |
| `scripts/extract_figures.py` | 论文图表确定性提取（PyMuPDF 裁剪 → poppler 降级 → manifest） |
| `scripts/pptx_min.py` | 零依赖 PPTX 兜底生成器（python-pptx 缺失时保证可编辑文件仍产出） |
| `scripts/check.py` | 交付自检器（契约字段、证据映射、图/表编号、key_facts 逐字、文件存在、凭据扫描） |
| `templates/README.md` | page_plan / evidence_map / result 字段说明与复用方法 |
| `templates/page_plan.example.json` | 完整示范案例（虚构论文，标注为示例，可被 check.py 校验通过） |
| `README.md` | 包结构、依赖、快速上手与复用说明 |
| `LICENSE` | MIT 许可证 |

本提交只含文本类文件（SKILL/脚本/schema/说明），不含预生成答案、正式测试输出或二进制文档。

**诚实说明**：「好效果」中的平台验证记录为真实提交评分（attempt 167085 → 183785）；其余为方案设计与本地脚本验证的推断，未在平台隐藏测试案例上运行过；正式效果以平台固定案例的实际运行与对照结果为准。
