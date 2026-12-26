# 学术 PPT 模板与格式适配 Skill

一个面向真实科研工作流的本地 Skill：把**实际论文、补充材料和/或起始演示稿**适配到**指定学术 PPT 模板**，交付可编辑 PPTX、真实导出的 PDF/PNG、逐页证据映射、讲稿备注与完整审计记录。它不是“把文字塞进新主题”，也不会用截图、假 PDF 或缩小到不可读的字号制造完成假象。

## 适用场景

- 给定论文 PDF + 目标模板，生成固定页数、固定受众/时长的学术汇报（`generate` 路线）；
- 给定起始演示稿 + 目标模板，保留原有页序、关键数字、图表和备注，重新套入目标模板母版/版式（`adapt` 路线）；
- 给定现有演示稿，只修改任务点名的页面/文字/备注，其他页 XML 与模板关系保持原样（`edit` 路线）；
- 需要批量核对模板继承、版式映射、字体颜色、图表比例、文本边界、数字可追溯性与真实渲染的任务。

不适用：需要虚构数据、绕过来源核验、或没有真实模板/材料却要求冒充指定案例的场合。

## 快速开始

在平台运行时（输入在 `/input`、工作区 `/app/work`、输出 `/app/output`、Skill 在 `/skills/weekly-skill`）：

```bash
python /skills/weekly-skill/scripts/run.py --version

# 1) 自动发现输入并生成可编辑草稿计划
python /skills/weekly-skill/scripts/run.py prepare \
  --case /input/case.json --input-dir /input \
  --workdir /app/work --output-dir /app/output

# 2) 由 Agent 阅读 source_digest.md / case_brief.md，修订 /app/work/deck_plan.json
#    （edit 路线则创建 /app/work/edit_ops.json，而不是改正文）

# 3) 构建、真实渲染、审计并写出 result.json
python /skills/weekly-skill/scripts/run.py deliver \
  --case /input/case.json --workdir /app/work --output-dir /app/output \
  --engine auto

# 4) 只读检查状态（不重建）
python /skills/weekly-skill/scripts/run.py check \
  --case /input/case.json --workdir /app/work --output-dir /app/output --strict
```

`prepare` 的产物：

- `/app/work/deck_plan.json`：**唯一构建输入**，包含每页标题、claim、body、图片/表格/图表、notes、sources、evidence、uncertainties；
- `/app/work/outline.json`：人类可读摘要，不参与构建；
- `/app/work/source_digest.md`：精简证据摘要（逐字引文 + 页码/图/表定位），避免把整篇论文读入上下文；
- `/app/work/case_brief.md`、`input_inventory.json`、`materials_index.json`、`template_manifest.json`；
- 输出目录立即有结构骨架 `result.json`。

`deliver` 的产物（均在 `/app/output`）：

- `presentation.pptx`（可编辑、使用目标模板真实 master/layout/theme）；
- `presentation.pdf`（实际导出）；
- `rendered/slide-XX.png`（144 dpi 逐页 PNG）、`rendered/contact_sheet.png`；
- `evidence_map.json`、`speaker_notes.md`（同时嵌入 PPTX 备注）；
- `template_manifest.json`、`template_inheritance.json`、`layout_mapping.json`；
- `validation_report.json`、`render_report.json`、`page_audit.json`、`requirements.json`、`coverage.json`、`font_audit.json`、`consistency_scan.json`、`gain_report.json`；
- `change_log.json`、`version_records.json`、`run_manifest.json`、`deck_plan.json`、`outline.json`、`source_digest.md`；
- `result.json`、`result_full.json`（`result.json` 优先，且包含原始 `output_contract` 全部字段）。

## 三条路线

### `generate`：论文 → 主题模板

`prepare` 识别 PDF/文本材料与目标模板，自动抽取标题、候选句子、图表题注与页面定位，生成 `deck_plan.json` 草稿。Agent 依据 `source_digest.md` 修订关键页：标题写成可辩护的主张、关键数字回到原文、限制写清楚、图表放在讨论它的页面。最终 `deliver` 只以目标模板的原生母版/版式构建。

### `adapt`：起始 deck → 目标模板

保留起始 deck 的页序、标题、正文、关键数字、原备注、图片/表格/图表；用目标模板重新排版。模板主题字体/颜色、master/layout 字节级保留；若目标模板缺少所需占位符，代码使用可编辑 textbox/图片区域 fallback 并在 `run_manifest.json`、`layout_mapping.json` 记录，不偷换母版。起始 deck 的图片与表格按比例/数据保留，不会因为“适配模板”变成一张整页截图。

### `edit`：现有 deck 定点修改

`prepare` 会生成 `edit_ops.template.json`。复制为 `edit_ops.json` 并只填写任务要求的操作：

```json
{
  "operations": [
    {"op": "set_title", "slide": 4, "text": "新的页标题"},
    {"op": "set_notes", "slide": 7, "text": "补充讲述行业周期的备注"},
    {"op": "replace_text", "slide": 2, "find": "旧数字", "replace": "新数字"}
  ]
}
```

支持 `set_title`、`set_body`、`replace_text`、`set_notes`、`delete_slide`、`reorder`、`add_slide`。未指定页面保持原始 slide XML、关系、master/layout/theme 不变；`edit_report.json` 记录 `preserved_slides` 与 `modified_slides`。`deliver` 会把已应用操作同步到计划/审计，因此修改后的标题/备注不会误报为渲染不一致。

## 设计要点

1. **证据计划优先于排版**：每页的 `claim`、`body`、图片/表格/图表、`notes` 都由 `sources` 和 `evidence` 约束；`result.json` 中保留逐页 `acceptance` 六要素（主线、页结构、图表引用、讲解逻辑、模板约束、导出渲染）。
2. **真实模板继承**：`pptx_adapt.py` 从目标 PPTX/POTX 打开，删除示例页关系但保留全部 master/layout/theme/tableStyles；每页使用真实 layout；构建后比较模板部件哈希与主题字体/颜色，验证 `template_preserved`。`edit` 路线则以起始 deck 为 base，未改页关系保持。
3. **确定性排版与降级**：`layout` 为空时按内容类型评分选择原生 layout；标题按占位框自动选择可读字号（标题下限 20 pt，正文下限 16 pt，表格 ≥12 pt）；图片 `contain` 保持比例；表格为原生可编辑表格；图表为原生 chart 数据；题注、页脚来源定位完整保留。
4. **真实导出的闭环**：Linux 优先 LibreOffice；Windows 依次尝试 LibreOffice、PowerPoint COM（pywin32，缺失时 PowerShell COM）；PDF 审计优先 PyMuPDF，无 PyMuPDF 时使用 poppler 的 `pdftoppm`/`pdftotext`。任何一步不可用都会保留真实错误与 `partial/failed`，不创建占位预览。
5. **契约与状态**：`audit_result.py` 解析 JSON Schema/字段表/列表/键值对等多种 `output_contract` 结构，并映射常见别名（包括中文字段名）；无法映射的字段保留 `null`、自动降级 `partial`。`complete` 只由真实产物、模板继承、渲染和契约共同支持。
6. **可恢复**：`prepare` 立即写结果骨架；`deliver` 将旧产物归档到 `/app/work/output_archive/<时间戳>/`；每次构建写输入/输出哈希、耗时、fallback 与修改记录；重复运行不会覆盖丢失上一版证据。

## 常见失败处理

| 现象 | 处置 |
|---|---|
| 模板缺失/打不开 | 记录真实错误，`partial`；不能用默认模板冒充指定模板。 |
| 缺少所需 layout/占位符 | 选最接近原生 layout；使用可编辑 textbox/图片区域 fallback 并记录。 |
| 文本估计溢出 | 拆分页面、精炼文字、合理使用 `body_rect`；不得低于字号下限或隐藏文本。 |
| 图片坏链/拉伸 | 从源 PDF/起始 deck 重新提取；`contain` 保比例；无法修复则删除并记入 `uncertainties`。 |
| PDF 无文本层 | 对实际页面做 OCR，保留 OCR 不确定性；关键数字回看页面图像。 |
| 字体缺失/被替换 | 读 `font_audit.json` 与渲染报告中的实际字体；优先主题继承，显式替换须记录并重渲染。 |
| 渲染器不可用/超时 | 保留 PPTX、证据与报告，状态 `partial/failed`，写明未完成的检查，不造 PDF/PNG。 |
| 契约字段不识别 | 保留 `null` 并 `partial`；查看 `result_full.json`、`validation_report.json`，不复制假值。 |
| 来源冲突 | 并列记录值、定位和不确定性，不擅自选择“方便”的值。 |

## 依赖与环境

- Python 3.10+（本地实测 3.15.2）；
- `python-pptx`、`Pillow`（必需）；
- `PyMuPDF`（推荐；缺失时 PDF 审计回退 poppler）；
- LibreOffice（Linux 推荐，命令 `soffice`/`libreoffice`），或 Windows PowerPoint + `pywin32`（可选 PowerShell COM 备选）；
- poppler `pdftoppm`/`pdftotext`（PyMuPDF 不可用时必需；评测资源中的 pdf-render-tool/pdf-text-tool 即此用途）。

安装依赖：

```bash
python -m pip install -r /skills/weekly-skill/requirements.txt
```

可用环境变量 `LIBREOFFICE_BIN` / `SOFFICE_BIN` / `OFFICE_RENDERER_BIN` 指定非 PATH 的渲染器路径。

## 文件结构

```text
.
├── SKILL.md                         # Skill 主入口与 Agent 操作协议
├── README.md                        # 本说明
├── SUBMISSION.md                    # 好任务 / 好作品 / 好效果说明
├── TESTING.md                       # 本地测试记录、命令与边界
├── GITHUB_URL.txt                   # 公开仓库地址（第一行）
├── requirements.txt
├── scripts/
│   ├── run.py                       # prepare / deliver / finalize / check
│   ├── auto_plan.py                 # 输入发现、材料提取、摘要与草稿计划
│   ├── pptx_adapt.py                # 模板审计、原生重建、验证
│   ├── pptx_edit.py                 # 对象级编辑
│   ├── pdf_materials.py             # PDF 页面/文本/图表裁剪
│   ├── render_deck.py               # 真实导出、PDF/PNG 审计
│   ├── audit_result.py              # 最终逐页审计与契约映射
│   └── self_test.py                 # 合成接口与负向测试
├── references/
│   └── deck_plan.schema.json
└── examples/
    ├── case.example.json
    ├── deck_plan.example.json
    └── result.example.json
```

## 验证与边界

本地测试使用**动态生成的合成材料**和一个真实年度报告/起始 deck 的模拟适配用例，覆盖：`generate`/`adapt`/`edit` 三路线、真实 PowerPoint COM 导出、逐页 PNG/联系表、契约字段别名、模板继承、数字与证据、重复运行、缺图/小字号负向拒绝、无 PyMuPDF 的 poppler 回退。详见 `TESTING.md`。

这些是工程与可靠性证据，不代表隐藏案例的官方评分；使用效果需在平台相同输入与渲染环境的标准对照中检验。本提交不预造平台 benchmark、评分或“优于基础 Agent”的差异数字。正式评分以 `playground submit` 后的平台结果为准。

## 版本

- Skill / scripts：`2.0.0`（`run.py --version`、`pptx_adapt.py --version`）。
- 提交内容全部为文本文件（SKILL/README/文档、Python 脚本、JSON schema/示例），不含二进制 Office/PDF 产物或预生成正式答案。
