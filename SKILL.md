---
name: academic-ppt-template-adaptation
description: >-
  将真实论文、科研材料或起始演示稿适配到指定学术 PPT 模板，生成可编辑 PPTX、逐页证据映射、讲稿/备注及真实 PDF/PNG 预览。用户要求论文汇报、学术幻灯片、模板迁移、母版/版式继承、图表适配、局部修改、批量排版或渲染复核时使用；尤其适用于输入包含 case.json、task.md、PDF、PPTX/POTX 且要求保留来源定位和不确定性的任务。
---

# 学术 PPT 模板与格式适配

## 这个 Skill 做什么

把**实际输入材料**组织成一场有证据约束的学术汇报，并让指定模板真正参与每一页的母版、版式、主题字体与主题色继承。最终交付不是“看起来像 PPT”的图片合集，而是：

- 可打开、可继续编辑的 `presentation.pptx`；
- 从该 PPTX 真实导出的 `presentation.pdf` 与逐页 PNG/联系表；
- 每页的来源定位、逐字证据、讲稿备注与限制说明；
- 模板继承、版式选择、字体颜色、文本边界、数字一致性与渲染的自动审计记录；
- 含全部原始 `output_contract` 字段、真实 `case_id`、状态、来源、不确定性和修改记录的 `result.json`。

本 Skill 不自带正式案例答案，也不根据文件名或领域标签编造内容。`case.json`、`task.md`、实际论文、模板和起始演示稿是事实与约束的唯一来源；脚本只执行确定性操作，科学概括、证据核对和视觉判断由调用 Agent 完成。

## 运行契约与资源

典型运行环境（以平台实际给出的路径为准）：

- 输入：`/input/case.json`、`/input/task.md` 和实际 PDF/PPTX/图片等材料；
- 工作区：`/app/work`（中间产物，可恢复）；
- 输出区：`/app/output`（最终交付）；
- Skill 安装位置：`/skills/weekly-skill`。

随附文件：

| 文件 | 用途 |
|---|---|
| `scripts/run.py` | 统一入口：`prepare` → `deliver` → `finalize/check`；自动发现输入、提取材料、生成草稿计划、构建、真实渲染与审计 |
| `scripts/auto_plan.py` | 输入与模板识别、PDF/PPTX 提取、`source_digest.md` 与 `deck_plan.json` 草稿生成 |
| `scripts/pptx_adapt.py` | 模板审计、原生 layout 重建、图片 contain/cover、表格/原生图表、边界与结构验证 |
| `scripts/pptx_edit.py` | 编辑路线的对象级保留修改（未指定页面的 XML/关系保持不变） |
| `scripts/pdf_materials.py` | 实际 PDF 的逐页文本、页面图像、图表区域与题注提取 |
| `scripts/render_deck.py` | LibreOffice 导出；Windows 备选 PowerPoint COM；PDF 文本/边界审计；PNG 与联系表；无 PyMuPDF 时回退 poppler |
| `scripts/audit_result.py` | 最终逐页审计、契约字段映射、`result.json` 与全部验证记录 |
| `references/deck_plan.schema.json` | 页级计划的机器可读结构 |
| `examples/` | 最小输入（`case.example.json`）、计划（`deck_plan.example.json`）与示意输出（`result.example.json`）；全部标明 `example_only`，非正式案例 |

依赖：`python-pptx`、`Pillow`；PDF 审计优先 `PyMuPDF`，否则使用 poppler 的 `pdftoppm`/`pdftotext`；真实导出需要 LibreOffice（Linux 推荐）或 Windows PowerPoint。缺少依赖时先检查环境；若允许安装：

```bash
python -m pip install -r /skills/weekly-skill/requirements.txt
```

不要在未确认环境时声称某个渲染器可用。

## 推荐流程：三步完成，最多两到三轮视觉修复

以下以 Bash 为例；Windows 可用 `python` 加绝对路径，逻辑相同。

```bash
export SKILL=/skills/weekly-skill
export INPUT=/input
export WORK=/app/work
export OUT=/app/output
mkdir -p "$WORK" "$OUT"
python "$SKILL/scripts/run.py" --version
python "$SKILL/scripts/run.py" prepare \
  --case "$INPUT/case.json" --input-dir "$INPUT" \
  --workdir "$WORK" --output-dir "$OUT"
```

### 第 1 步：`prepare`（自动发现 + 草稿计划）

`prepare` 会：

1. 读取 `case.json` 与 `task.md`，识别固定页数、时长、受众、语言、目标模板、起始 deck、论文/材料以及 `output_contract`；
2. 审计目标模板的母版、版式、占位符、主题字体与主题色；
3. 提取起始 deck 的页标题/正文/备注/图片/表格/图表及 PDF 的逐页文本、图表区域与题注；
4. 写入：
   - `$WORK/deck_plan.json`：**构建唯一输入**，可编辑；
   - `$WORK/outline.json`：只读摘要，不参与构建；
   - `$WORK/source_digest.md`：面向 Agent 的精简证据摘要（逐字引文 + 页码/图/表定位），用于避免把整篇论文读入上下文；
   - `$WORK/case_brief.md`、`input_inventory.json`、`materials_index.json`、`template_manifest.json`；
5. 立即在 `$OUT/result.json` 写入结构完整的骨架，避免中途失败只留下异常。

先读 `case_brief.md` 与 `source_digest.md`，再读 `deck_plan.json`。**不要通读整篇 `document.txt` 或把原 PDF 全文粘进计划**；摘要中的引文和定位已经够做第一轮判断，只有摘要显示 OCR 缺页、矛盾或关键数字存疑时再回看具体页。

### 第 2 步：由 Agent 核对并编辑计划（关键步骤）

脚本生成的是“可编辑草稿”，不是最终科学结论。根据 `task.md` 与摘要做最少但必要的修改：

- 固定页数、语言、受众、模板与编辑范围必须服从案例；草稿不得覆盖它们；
- 标题优先写该页主张，不写“结果”“讨论”这类空泛标题；删除重复标题/占位标题；
- 每个事实性页面保留 `sources`（`source_id` + 页/图/表/章节定位 + `supports`）与至少一条来自源文的 `evidence.quote`；未知或推断写入 `uncertainties`；
- 所有数字、单位、比较基线、图表编号必须能在源材料中逐项找到；不要为了让叙事完整补造数字或结论；
- 图片默认 `fit: "contain"`，图表不用拉伸变形；题注保留原图号与含义；
- 讲稿 `notes` 要是可口播的连续讲解，覆盖时间段并说明证据边界，不要把 bullets 原样重复；总时长约 10 分钟时，中文讲稿约 1200–2000 字/英文约 1000–1500 词量级，具体服从案例；
- 目录/页面顺序覆盖：封面、问题/背景、方法、结果、限制、结论；页数不足或某类材料缺失时如实写入 `uncertainties`，不要凑无依据页面。

**路线分流**：

- `generate`（论文 + 目标模板）：编辑 `deck_plan.json` 中自动抽取的标题/claim/body，优先修正最弱的 1–2 页；不要直接使用占位标题或“Extracted text is insufficient”之类的草稿文案作为最终结论。
- `adapt`（起始 deck + 目标模板）：保留起始 deck 的页序、标题、关键数字、原备注与图表；将内容重新组织到目标模板的原生 layout；核对 `source_digest.md` 中的起始 deck 原文。
- `edit`（仅对现有 deck 做局部修改）：不要改 `deck_plan.json` 的正文内容来冒充编辑；复制 `$WORK/edit_ops.template.json` 为 `$WORK/edit_ops.json`，只填写任务明确要求的操作。可用操作：`set_title`、`set_body`、`replace_text`、`set_notes`、`delete_slide`、`reorder`、`add_slide`。未指定页面必须保持原始 XML/关系不变；脚本会自动把操作同步到计划与审计。

### 第 3 步：`deliver`（构建 + 真实渲染 + 审计）

```bash
python "$SKILL/scripts/run.py" deliver \
  --case "$INPUT/case.json" --workdir "$WORK" --output-dir "$OUT" \
  --engine auto
```

它会：

1. 以目标模板（或起始 deck）的原生母版/版式重建每页；保留模板的 master/layout/theme/tableStyles 字节，不使用空白 `Presentation()` 代替指定模板；
2. 写入原生文本、图片、表格、原生图表与页脚/备注；执行模板继承、布局、字号下限、文本估计、证据、数字与边界验证；
3. 真实导出 PDF：Linux 优先 LibreOffice；Windows 依次尝试 LibreOffice、PowerPoint COM（pywin32 或 PowerShell COM）；没有渲染器时如实失败，绝不生成占位 PDF/PNG；
4. 从 PDF 渲染逐页 PNG（144 dpi）与联系表，检查页数、标题/文字可提取性、数字 token、页面越界文本与图片数量；
5. 生成全部审计与结果文件：`template_manifest.json`、`layout_mapping.json`、`template_inheritance.json`、`validation_report.json`、`render_report.json`、`evidence_map.json`、`speaker_notes.md`、`page_audit.json`、`requirements.json`、`coverage.json`、`font_audit.json`、`consistency_scan.json`、`change_log.json`、`version_records.json`、`gain_report.json`、`source_digest.md`、`result.json`、`result_full.json`。

### 第 4 步：视觉与契约复核（必须做）

打开 `$OUT/rendered/contact_sheet.png`；对任何被标记页、含图表页和封面/结论页查看全尺寸 `$OUT/rendered/slide-XX.png`。同时读：

- `$OUT/result.json`：`status`、`unresolved_contract_fields`、`verification.blocking/advisory`、`downgrade_reasons`；
- `$OUT/validation_report.json` 与 `$OUT/render_report.json`：错误与警告；
- `$OUT/template_inheritance.json`：`template_preserved`、`theme_match`、`missing_base_parts`/`modified_base_parts`；
- `$OUT/layout_mapping.json`：每页 layout 与 fallback 是否合理；
- `$OUT/page_audit.json`：六要素逐页结果。

修复顺序：科学/数字/证据问题 → 溢出/遮挡/缺图 → 模板继承或渲染错误。修改后重跑 `deliver`；旧产物会移入 `$WORK/output_archive/<时间戳>/`，不会丢失。通常 1 次构建 + 1 次视觉修复足够，避免无目的多轮重装。

`deliver` 后只读状态检查：

```bash
python "$SKILL/scripts/run.py" check \
  --case "$INPUT/case.json" --workdir "$WORK" --output-dir "$OUT" --strict
```

若平台允许你手动导出 PDF 到其他位置，可把它复制/审计进输出：

```bash
python "$SKILL/scripts/run.py" finalize \
  --case "$INPUT/case.json" --workdir "$WORK" --output-dir "$OUT" \
  --pdf /path/to/real-export.pdf
```

## 关键约束（验收底线）

1. **真实模板**：每页必须继承目标模板（或 edit 路线中的起始 deck）的 `layout` 与 `master`；不得把模板截图当背景，不得只改封面，不得从别的 deck 偷母版。
2. **可编辑**：文本、表格、图片和图表须可继续编辑；不能以整页图片替代。正文默认 ≥16 pt、表格 ≥12 pt、标题 ≥20 pt；不能用压到不可读的小字解决溢出。
3. **证据可核验**：事实页必须有 `source_id + 页码/章节/图/表定位`；`result.json` 保留原始 `output_contract` 的全部顶层字段与正确 `case_id`；无法映射的字段保留 `null` 并降级 `partial`，不得编造。
4. **真实渲染**：PDF/PNG 必须来自实际 PPTX 导出；失败时保留可编辑产物并标 `partial/failed`，写明未完成的渲染检查。
5. **诚实状态**：`complete` 只由真实产物与报告支持；结构检查不等于科学核验，数字/图号/含义必须回归源文。
6. **保留原稿**：`edit` 路线只修改任务点名的页面/对象；未改页的 slide XML、关系、母版、版式、主题保持原样，`edit_report.json` 会列出 `preserved_slides` 与 `modified_slides`。

## `deck_plan.json` 常用字段

```json
{
  "schema_version": "2.0",
  "case_id": "actual-case-id",
  "base_deck": "/input/target-template.pptx",
  "replace_slides": true,
  "expected_slide_count": 8,
  "defaults": {
    "body_font_size": 20,
    "min_body_font_size": 16,
    "table_font_size": 12.5,
    "min_table_font_size": 11,
    "caption_font_size": 10,
    "footer_font_size": 8,
    "font_family": null,
    "caption_height_in": 0.48
  },
  "sources": [
    {"id": "source-01", "path": "/input/paper.pdf", "sha256": "..."}
  ],
  "slides": [
    {
      "id": "S01",
      "kind": "title",
      "role": "title",
      "layout": null,
      "title": "Actual ground title",
      "subtitle": "Audience and scope",
      "claim": "",
      "body": [],
      "notes": "Spoken opening...",
      "sources": [{"source_id": "source-01", "locator": "paper.pdf p.1, title page", "supports": "title"}],
      "evidence": [{"type": "quote", "source_id": "source-01", "locator": "paper.pdf p.1, title page", "quote": "exact excerpt", "supports": "title"}],
      "images": [],
      "tables": [],
      "charts": [],
      "uncertainties": []
    }
  ]
}
```

- `layout: null` 让 `pptx_adapt.py` 按 `kind`、正文/图片/表格选择模板原生 layout；已知精确名称或 `layout_partname` 时显式填写更稳。模板缺少所需占位符时代码会加可编辑 textbox 图片区域，并在 `run_manifest.json` 记录 fallback。
- 每页 `sources` 与 `evidence` 至少保留一条定位；`evidence.quote` 用源文逐字短引，不要改写数字。
- 图片字段：`path`（实际存在）、`source_id`、`locator`、`caption`、`fit`（默认 `contain`）；必要时给 `crop`/`rect`。
- 表格字段：`data`（行×列）、`source_id`、`locator`、`caption`；原生图表字段：`chart_type`、`categories`、`series`、`title`、`source_id`、`locator`。
- 多内容同页时用相对坐标 `body_rect`/`image_rect`/`table_rect`/`chart_rect` 明确分区；`x+w`、`y+h` 必须在 0–1 内。
- 不要改 `sources[].id` 引用关系；删除/新增材料时同步更新 `evidence` 的 `source_id`。

## 失败处理与恢复

| 情况 | 处理 |
|---|---|
| 指定模板缺失或打不开 | 写清缺失，使用 `partial`；不要用空白模板冒充指定模板。 |
| 缺少语义完全匹配的 layout | 使用最接近的原生 layout 并记录 fallback；检查 `layout_mapping.json` 与联系表。 |
| 缺标题/正文/图片占位符 | 允许可编辑 textbox/图片区域 fallback，但必须保留记录与来源；正文/标题仍受字号下限约束。 |
| 文本估计溢出/实际裁切 | 优先拆页、精炼文字、调小到不低于 16 pt 或使用 `body_rect` 重新分区；不要隐藏文本框或删关键限定。 |
| 图片失效或比例错误 | 从实际 PDF/起始 deck 重新提取；`contain` 保持比例；仍不可得则删除并写入 `uncertainties`，不要占位假图。 |
| PDF 页面无文本层 | 用环境 OCR 工具识别实际页面图像，保留 OCR 不确定性，关键数字回看原图。 |
| 字体缺失/被替换 | 读 `font_audit.json` 与 `render_report.json` 的实际 PDF 字体；优先主题继承，只在有把握时显式换字体并重渲染。 |
| 渲染器不可用或导出超时 | 保留 PPTX、证据与日志，状态 `partial/failed`；说明哪些渲染检查未完成，不创建假 PDF/PNG。 |
| 契约字段未识别 | 看 `result_full.json` 与 `validation_report.json`；在 `result.json` 保留 `null` 并降级 `partial`；不要复制描述冒充结果。 |
| 来源冲突/无法判断 | 并列记录冲突值、各自定位与不确定性，不擅自选择一个方便叙述的值。 |
| 中途失败 | `prepare` 已在输出目录写骨架；`deliver` 失败也会保留可编辑 PPTX（若已生成）与报告；读 `work/build_error.json`/`deliver_summary.json` 再恢复。 |

## 预算策略（64 次模型请求 / 900 秒）

- 约前 15%：读 `case_brief.md`、`source_digest.md`、`task.md` 与计划摘要；无需通读所有页面。
- 约 35%：完成 `deck_plan.json` 的关键页修改（或 `edit_ops.json`）；其余交给确定性脚本。
- 约 60%：完成第一次 `deliver`，检查 `result.json`、联系表与标记页。
- 剩余预算：只修复被报告/截图指出的问题，重跑 `deliver`；不要逐页重复调用模型，也不要把时间耗在装饰性调整。
- 若预算将尽：优先保证真实模板继承、可编辑 PPTX、来源/数字、真实状态与限制说明，而不是增加额外页面或装饰。

## 最小调用示例（合成接口示意，非正式案例结果）

`examples/case.example.json`、`examples/deck_plan.example.json` 给出完整字段。示例命令（在测试环境；路径按实际替换）：

```bash
python /skills/weekly-skill/scripts/run.py prepare \
  --case /input/case.json --input-dir /input \
  --workdir /app/work --output-dir /app/output
# Agent: read /app/work/source_digest.md and edit /app/work/deck_plan.json
python /skills/weekly-skill/scripts/run.py deliver \
  --case /input/case.json --workdir /app/work --output-dir /app/output --engine auto
python /skills/weekly-skill/scripts/run.py check \
  --case /input/case.json --workdir /app/work --output-dir /app/output --strict
```

示意输出结构（示例值不是实际结果）：

```json
{
  "case_id": "synthetic-interface-example",
  "status": "complete",
  "pptx_path": "presentation.pptx",
  "pdf_path": "presentation.pdf",
  "previews": ["rendered/slide-01.png", "rendered/slide-02.png"],
  "evidence": "evidence_map.json",
  "uncertainties": ["Example uncertainty must be replaced with actual source limitations."]
}
```

## 本地自检

无需正式案例即可运行合成自检（只验证接口与文件结构，不代表隐藏评分）：

```bash
python /skills/weekly-skill/scripts/self_test.py
```

自检产物写到临时目录；不要把它当作正式案例答案。正式交付时以 `run.py deliver` 生成的 `result.json` 与真实产物为准。
