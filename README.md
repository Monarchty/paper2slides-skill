# paper2slides：论文转学术 PPT（Skill）

把一个「连续叙述」的科研论文重组为「离散页面」的学术演示：一页一个主张，主张背后挂着论文里真实的图、表或结论，且在给定模板里排得下、讲得通、打开能放映、他人能复跑。

本仓库是 Playground 题目 `ppt-c7b80f0d`（论文转学术 PPT）的参赛作品，核心是一个可被 Agent 加载的 Skill（入口 `SKILL.md`）。

## 设计思想

把「理解」与「排版」分离：

- **理解类工作**（研究问题、方法、关键证据、结论、限制的提取，页级主张与讲解备注撰写）由 LLM 完成，落到结构化页级大纲 `page_plan.json`；
- **机械类工作**（模板占位符映射、字号/溢出控制、图嵌入、备注写入、PDF/PNG 渲染、证据映射生成）交给确定性脚本 `scripts/build_slides.py`，避免 LLM 逐字拼 OOXML 出错、避免数字单位在搬运中被改写。

## 包结构

```
.
├── SKILL.md                      # Skill 本体：快速执行清单、工作流、规则、异常矩阵、自查清单
├── SUBMISSION.md                 # 好任务 / 好作品 / 好效果（含真实平台验证记录）
├── LICENSE                       # MIT
├── scripts/
│   ├── build_slides.py           # page_plan + 模板 → PPTX + 备注 + 自动补嵌图 + 渲染 + 证据映射
│   ├── extract_figures.py        # 论文图表确定性提取（PyMuPDF 裁剪 → poppler 降级 → manifest）
│   ├── pptx_min.py               # 零依赖 PPTX 兜底生成器（无 python-pptx 环境仍产出可编辑文件）
│   └── check.py                  # 交付自检：契约字段、证据、编号、key_facts、文件、凭据
└── templates/
    ├── README.md                 # page_plan / evidence_map / result 字段说明
    └── page_plan.example.json    # 完整示范案例（虚构论文，标注为示例，可通过 check.py）
```

## 依赖与运行

- Python 3（≥3.9）。核心流程仅用标准库即可运行（`pptx_min.py` 兜底）；有 `python-pptx` 时模板保真更好（`pip install python-pptx`）。
- 图表提取：优先 PyMuPDF（`pip install pymupdf`），缺则自动降级 poppler（`pdftotext`/`pdftoppm`），再降级为纯引用。
- 渲染预览：LibreOffice（`soffice --headless`）或环境 `office-renderer`；两者缺失时脚本会如实降级并记录，不伪造预览。
- 运行时路径约定（Harbor）：输入 `/input/case.json`、`/input/task.md`、论文与模板；工作目录 `/app/work`；结果 `/app/output`。脚本以 `SKILL.md` 所在目录为基准解析 `scripts/`、`templates/`（部署到 `/skills/weekly-skill/` 后即 `/skills/weekly-skill/scripts/…`）。

**最小流程**（详见 `SKILL.md` §2）：
1. 读 `case.json` → 解析论文 → 提取五要素主线与 `key_facts`；
2. 写页级大纲 `page_plan.json`（结构见 `templates/README.md`）；
3. 跑 `build_slides.py` 生成 PPTX + 备注 + 渲染 + 证据映射；
4. 跑 `check.py` 自检并修补；
5. 写 `result.json`（含 `case_id` + 契约全部字段 + status/sources/uncertainty/change_records）。

## 适用与限制

- 适用：单篇论文/研究材料转学术汇报，已有（或需自建）演示模板，有听众/时长/页数约束。
- 不负责：论文精读结论的新生成、科研绘图美化、学术写作润色。
- 本作品未在平台隐藏测试案例上运行过；文中示例均标注为示意。效果以平台固定案例的实际运行与对照结果为准。
