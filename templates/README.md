# page_plan / evidence_map / result 结构说明

本文件说明 `paper2slides` 使用的三份结构化中间产物的字段，供 Agent 正确生成，
也供他人复用。字段均以 `/input/case.json` 的 `output_contract` 为准，此处是通用骨架。

## 1. page_plan.json（页级大纲，LLM 产出 → 脚本消费）

| 字段 | 类型 | 必填 | 说明 |
|-|-|-|-|
| `case_id` | string | 是 | 来自 `case.json` |
| `paper.title` | string | 是 | 论文标题 |
| `paper.source_path` | string | 是 | 论文 PDF 真实路径 |
| `mainline` | object | 是 | `question`/`method`/`evidence`/`findings`/`limitations` 五要素 |
| `presentation` | object | 是 | `audience`/`time_limit_minutes`/`max_slides`/`template_path`/`language` |
| `key_facts[]` | string[] | 建议 | 关键事实清单：页面会用到、易被改写的数字+单位/方法名/统计量/p 值/样本量，逐字摘录；交付前由 check.py 逐字比对 |
| `slides[]` | array | 是 | 每页结构，见下 |
| `uncertainties[]` | array | 否 | 全局不确定项 |
| `change_records[]` | array | 否 | 修改记录 |

### slides[] 字段

| 字段 | 类型 | 必填 | 说明 |
|-|-|-|-|
| `index` | int | 是 | 页码，从 1 开始 |
| `layout` | string | 是 | `title`/`section`/`content`/`two_column`/`figure_focus` |
| `claim` | string | 是 | 页级主张：一句可验证结论 |
| `title` | string | 是 | 页面短标题 |
| `bullets[]` | string[] | 否 | 支撑要点（短语，≤5 条，数字/单位原文） |
| `figures[]` | object[] | 否 | 图表引用，见下 |
| `tables[]` | object[] | 否 | 表格引用 |
| `evidence` | object | 是 | 本页证据定位，见下 |
| `speaker_notes` | string | 是 | 讲解备注（不复述页面文字） |

### figures[] 字段

| 字段 | 说明 |
|-|-|
| `paper_ref` | 论文图编号，如 `Figure 3` |
| `kind` | `experimental_data`/`table`/`formula`/`schematic`/`literature` |
| `use` | `embed`（嵌入提取图）或 `cite_only`（只引用编号） |
| `image_path` | 提取图路径；未提取填 `null` 并 `cite_only` |
| `caption_note` / `unit_note` / `condition_note` | 图注、单位、必要条件 |

### evidence 字段

| 字段 | 说明 |
|-|-|
| `section` | 论文章节，如 `Results §3.2` |
| `page` | 论文页码（int 或 null） |
| `figures` / `tables` | 引用的图/表编号 |
| `quote` | 论文原句短片段（不改写） |
| `data_units` | 关键数字与单位 |

## 2. evidence_map.json（逐页证据映射，脚本自动生成）

数组，每项：`page`、`claim`、`sources{section,page,figures,tables,quote,data_units}`。
脚本会从 page_plan 的 `slides[].evidence` 与 `slides[].figures/tables` 合并生成。

## 3. result.json（正式输出）

```json
{
  "case_id": "…",
  "status": "ok | partial | failed",
  "paper": {"title": "…", "source_path": "…"},
  "presentation": {"editable_file": "…pptx", "rendered_preview": "…pdf", "page_count": 12, "template_used": "…"},
  "mainline": {"question": "…", "method": "…", "evidence": "…", "findings": "…", "limitations": "…"},
  "page_plan": [],
  "evidence_map": [],
  "speaker_notes": [],
  "rendering_record": {"render_status": "ok|failed", "font_check": "…", "overflow_check": "…", "tools": "…"},
  "sources": [],
  "uncertainty": [],
  "change_records": []
}
```

**硬性要求**：`result.json` 必须包含 `case.json` 里 `output_contract` 声明的全部字段，
并带 `case_id`。`status=partial/failed` 时必须在 `uncertainty` 说明缺项与原因。

## 4. 交付自检（scripts/check.py）

```bash
python3 scripts/check.py \
  --result result.json --evidence evidence_map.json \
  --plan page_plan.json [--case case.json]
```
校验：case_id、契约必填字段、证据映射每页来源、图/表编号可回溯、key_facts 逐字保留、文件存在、无凭据。
退出码 0=通过，1=有失败项。详见脚本 docstring。

## 5. 复用说明

- `page_plan.example.json` 是基于**虚构论文**的完整示范案例（5 页：标题/背景/方法/结果/结论），用于展示方法与字段用法，不是任何正式案例答案；正式运行禁止照抄示例内容。该示例可通过 `check.py` 全部校验，可作为格式自测基准。
- 脚本 `scripts/build_slides.py`（排版）、`scripts/extract_figures.py`（提图）、`scripts/check.py`（自检）、`scripts/pptx_min.py`（零依赖兜底）配套，可用任意论文 + 模板复跑。
- 依赖：Python 3 标准库即可运行；有 `python-pptx` 时模板保真（`pip install python-pptx`）；图提取优先 PyMuPDF（`pip install pymupdf`），缺则降级 poppler（`pdftotext`/`pdftoppm`）；渲染需 LibreOffice（`soffice`）或环境 `office-renderer`。
