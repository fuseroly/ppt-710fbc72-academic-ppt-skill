# 本地测试记录与边界

测试日期：2026-12-26（Asia/Shanghai）。测试环境：Windows 11 10.0.26300、Python 3.15.2、python-pptx 1.0.2、PyMuPDF/Pillow、Microsoft PowerPoint 16.0、poppler `pdftoppm`/`pdftotext`。本地没有 LibreOffice；Linux 评测环境预期由平台提供 LibreOffice（`office-renderer`），脚本同一入口 `--engine auto`，没有针对本地环境硬编码。

所有测试材料均为**动态生成的合成夹具**或公开工作区中的非正式材料，用于工程验证；不是官方隐藏案例、预生成答案或平台评分证据。测试产物位于工作目录 `tests/` 与 `work/`，不放入提交包（提交包仅文本，无二进制 Office/PDF）。

## 1. 合成端到端自检（含真实渲染）

```bash
python submission/scripts/self_test.py \
  --workdir tests/selftest-render --render
```

观察结果：

- `self_test.py` 动态生成一个 3 页模板、单页 PDF（含 Figure A 矢量线图）和三页 `deck_plan.json`；
- 缺图 plan 与 10 pt 正文 plan 的构建均按预期失败（负向用例）；
- 构建 3 页 PPTX，结构验证 `status=pass`、错误 0、警告 0；
- 旧渲染报告在重建后触发 `consistency_errors` 并降级 `partial`；重新真实导出后恢复 `complete`；
- 真实导出 PDF 3 页、逐页 PNG 3 张、联系表；契约字段 8 项全部解析（包括易混淆的 `presentation_pdf_path`、`slides_evidence`、`slides_notes`）；
- 最终输出 `{"self_test": "PASS", "rendered": true, "status": "complete"}`。

不渲染负向路径：

```bash
python submission/scripts/self_test.py --workdir tests/selftest-run
```

观察结果：`{"self_test": "PASS", "rendered": false, "status": "partial"}`；`presentation_pdf_path` 在 `unresolved_contract_fields` 中，未被伪造为完成状态。

## 2. 真实材料模拟：`adapt`（起始 deck → 目标模板）

输入：工作区中一份 9 页中文起始演示稿（东芯股份年度报告路演稿）+ 248 页年度报告 PDF + 一个 4:3 目标模板（11 个原生 layout）；`case.json` 要求 9 页、10 分钟、中文投资者受众、6 个契约字段（`pptx_path`/`pdf_path`/`previews`/`evidence`/`status`/`uncertainties`）。

```bash
python submission/scripts/run.py prepare \
  --case tests/adapt-e2e/input/case.json --input-dir tests/adapt-e2e/input \
  --workdir tests/adapt-e2e/work --output-dir tests/adapt-e2e/output
python submission/scripts/run.py deliver \
  --case tests/adapt-e2e/input/case.json \
  --workdir tests/adapt-e2e/work --output-dir tests/adapt-e2e/output --engine auto
```

观察结果：

- 自动识别路线 `adapt`、模板、起始 deck 与 248 页 PDF；生成 `source_digest.md`（20 KB 量级，含逐字引文/页码定位）与 9 页 `deck_plan.json`；
- 保留起始 deck 的 9 页标题/正文/原备注，修复了自由文本起始稿“页码当标题”的提取问题；
- 构建验证 `status=pass`、错误 0、警告 0；
- 真实导出 PDF 9 页、逐页 PNG 9 张、联系表；`render_report.json` `status=pass`、错误 0、警告 0；
- `template_inheritance.json`：`template_preserved=true`、`theme_match=true`；9 页全部 `layout_in_base=true`，封面使用 `Title Slide`，内容页使用 `Title and Content`；
- `result.json`：`status=complete`、`slide_count=9`、`unresolved_contract_fields=[]`、`blocking=0`、`advisory=1`（文本型源 deck 的结果页无视觉素材，逐页审计如实给出 warn，未伪造图片）；
- 人工查看 `rendered/slide-01.png` 与 `contact_sheet.png`：封面居中标题/副标题清晰，无模板残留示例日期 `1/27/13`，无文本重叠；正文页可读；
- `run.py check` 复跑无变化；重复 `deliver` 会把旧产物移入 `work/output_archive/<时间戳>/` 后重建。

已知限制：该起始 deck 本身为纯文本，结果页没有真实图表/图片，因此逐页审计的 `visual_citations` 为 warn；模板的灰色副标题样式按原模板保留。

## 3. 自由文本起始稿：`edit`

输入：上述 9 页自由文本起始 deck（无标题占位符）；`case.json` 要求只改第 4 页标题（研发投入 2.16 亿元/占营收 23.43%）和第 7 页备注，其他 7 页和模板关系不变。`work/edit_ops.json` 两条操作：`set_title`（slide 4）、`set_notes`（slide 7）。

```bash
python submission/scripts/run.py deliver \
  --case tests/edit-e2e/input/case.json \
  --workdir tests/edit-e2e/work --output-dir tests/edit-e2e/output --engine auto
```

观察结果：

- 路线识别为 `edit`；自动定位自由文本标题/正文，不依赖占位符；
- `edit_report.json`：`preserved_slides=[1,2,3,5,6,7,8,9]`、`modified_slides=[4]`、`errors=[]`；第 7 页备注改动位于 notes 部件，不改变 slide XML；
- 同步操作后，构建/审计使用新标题与新备注；真实导出 PDF 9 页、PNG 9 张；
- `result.json`：`status=complete`、`unresolved_contract_fields=[]`、`blocking=0`；`template_inheritance.template_preserved=true`、`edit_preservation.unmodified_slide_relationships_preserved=true`；`edit_log` 与 `change_log.json` 记录改动；
- 若不同步计划，旧审计逻辑会把第 4 页新标题误报为 `render.missing_title`；本提交已修复并复测通过。

已知限制：`set_title` 仅替换既有标题形状文本，原字体样式保留；若任务要求改变字号/颜色，应改用 `adapt` 或扩展计划，而不是在本路线中暗中修改其他页。

## 4. 合成科学论文：`generate`

输入：动态生成的 5 页英文合成 PDF（含 Figure 1 矢量折线图与 Table 1 合成表格；明确标注“synthetic test fixture, not a real publication”）+ 4:3 模板；`case.json` 要求 8 页、10 分钟、英文方法研讨会受众。

```bash
python submission/scripts/run.py prepare \
  --case tests/generate-e2e/input/case.json --input-dir tests/generate-e2e/input \
  --workdir tests/generate-e2e/work --output-dir tests/generate-e2e/output
python submission/scripts/run.py deliver \
  --case tests/generate-e2e/input/case.json \
  --workdir tests/generate-e2e/work --output-dir tests/generate-e2e/output --engine auto
```

观察结果：

- 正确忽略 PDF 元数据中的 `(anonymous)`，从首页首行恢复长标题；角色分配/句子抽取用表格行过滤与角色保留规则，避免把表格 dump 当正文；
- 生成 8 页计划；Figure 1 自动放置到内容页（`images=1`），不拉伸；题注与来源定位保留；
- 构建验证 `status=pass`、错误 0、警告 0；真实导出 PDF 8 页；
- `result.json`：`status=complete`、`unresolved_contract_fields=[]`、`blocking=0`、`advisory=1`；逐页审计 4 pass/4 warn（结果页无视觉素材或测试 PDF 本身限制）；
- 标题自适应字号后，标题/正文/题注/页脚估计溢出警告为 0；
- 注意：自动抽取只产生**草稿**；隐藏真实论文需要 Agent 按 `SKILL.md` 用 `source_digest.md` 修订关键主张/数字/限制，本测试不把自动草稿等同于科学结论。

已知限制：合成 PDF 的 Table 1 未形成可用的行列结构（自动表提取为 0），因此没有伪造原生表格；若真实论文有清晰表格，`pdf_materials.py`/计划中的 `tables` 字段可原生构建并审计。

## 5. 契约别名与回退

### 5.1 契约字段别名

在已有产物上使用 11 项别名契约运行 `run.py check`：`case_id`、`deck_file`、`rendered_pdf`、`slide_previews`、`evidence_mapping`、`template_inheritance`、`slide_count`、`validation_summary`、`edit_history`、`status`、`uncertainties`。

观察结果：`status=complete`、`unresolved_contract_fields=[]`、`contract_coverage=11/11`；`deck_file` 映射到 `presentation.pptx`，`validation_summary` 映射到逐页/要求验证摘要，`edit_history` 映射到改动记录。

### 5.2 无 PyMuPDF 的 poppler 回退

对 9 页 `adapt` 产物直接调用 `audit_pdf_poppler`（强制 poppler 后端）：

- `pdftoppm -png -r 144` 生成 9 张页面 PNG；`pdftotext -f/-l` 成功提取每页文本；
- `status=pass`、错误 0、警告 0、`pdf_pages=9`、`render_backend=poppler`；
- 说明脚本不假设评测环境一定安装 PyMuPDF；若 poppler 也不可用，则真实报错并降级 `partial`。

### 5.3 无渲染器

本地显式 `--engine libreoffice` 且无 `soffice` 时会得到 `render.export_failed`，`result.json` 保留可编辑 PPTX、`status=partial` 与未解析的 PDF 字段；不会写占位 PDF。合成 `self_test` 的无渲染分支已断言该行为。

## 6. 已知边界

- **不能替代科学判断**：自动提取只能给候选句子/定位/图表；哪些主张能被证据支持、哪些是推断或限制，必须由 Agent 回到原文确认。
- **OCR 不内置模型**：`pdf_materials.py` 检测无文本层页面并写入 `pages_without_text`，但 OCR 依赖平台提供的 `ocr-tool`；未 OCR 的页面不会凭空生成内容。
- **字体依赖运行环境**：模板主题字体保留，但实际 PDF 字形由导出机字体决定；字体缺失时读 `font_audit.json`/渲染报告处理。
- **复杂版式**：多母版/多栏/大量图表可能触发 fallback 或需 Agent 显式 `layout`/`*_rect`；`layout_mapping.json` 与联系表是检查入口。
- **本提交不包含二进制产物**：所有测试 PPTX/PDF/PNG 均在本地运行生成，不进入提交目录；平台评分需在官方隐藏案例上执行。
