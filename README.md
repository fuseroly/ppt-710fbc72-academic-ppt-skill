# Academic PPT Template & Layout Adaptation Skill

一个面向 Agent 的文本型 Skill：将真实论文、科研材料或起始演示稿组织为**模板原生、证据可追溯、可编辑、可渲染复核**的学术汇报。作品本体不包含任何正式测试案例、预生成答案或二进制文档。

## 1. 适用条件

- 输入包含实际科研材料，以及指定的 `.pptx` / `.pptm` / `.potx` / `.potm` 模板或起始 deck。
- 需要保留固定页数、受众、时长、语言、输出契约、页级来源和不确定性。
- 运行环境提供 Python 3.10+，并可安装或已安装 `requirements.txt` 中的依赖。
- 完整 PDF/PNG 交付需要 LibreOffice；Windows 也支持本机 Microsoft PowerPoint + pywin32 备选。

不适用于：要求伪造缺失材料、只输出不可编辑页面截图、或在未提供指定模板时声称已继承该模板。模板或渲染器缺失时必须交付诚实的部分结果。

## 2. 安装与快速检查

```bash
python -m pip install -r requirements.txt
python scripts/pptx_adapt.py --help
python scripts/pdf_materials.py --help
python scripts/render_deck.py --help
```

依赖：

| 组件 | 用途 | 版本范围 |
|---|---|---|
| `python-pptx` | 原生 layout/master、可编辑文本/表格、图片、备注 | `>=1.0,<2` |
| `PyMuPDF` | PDF 文本、裁剪、PDF 检查与 PNG 渲染 | `>=1.24,<2` |
| `Pillow` | 图像裁切与联系表 | `>=10,<14` |
| LibreOffice | 首选真实 Office PDF 渲染器 | 使用运行环境提供版本 |
| `pywin32`（可选） | Windows PowerPoint COM 备选 | `>=306`，仅本地备选 |

所有运行时二进制产物写入工作/输出目录，不会进入文本型 Skill 包。

## 3. 一次完整调用

以下路径以平台契约为例；实际文件名必须从 `/input` 和 `case.json` 确认。

```bash
# 1) 实际输入、output_contract、模板母版和起始 deck
python scripts/pptx_adapt.py inspect-case \
  --case /input/case.json --input-dir /input \
  --out /app/work/input_inventory.json
python scripts/pptx_adapt.py inspect-template \
  --base /input/template.pptx --out /app/work/template_audit.json
python scripts/pptx_adapt.py extract-pptx \
  --base /input/starting-deck.pptx --outdir /app/work/starting-deck

# 2) 实际论文全文、页面图和原始图表
python scripts/pdf_materials.py extract \
  --pdf /input/paper.pdf --outdir /app/work/paper --render
python scripts/pdf_materials.py crop \
  --pdf /input/paper.pdf --page 5 --rect 60 210 500 490 \
  --out /app/work/figure-2.png --dpi 220

# 3) 先创建空计划；Agent 阅读全文后填写科学内容与来源
python scripts/pptx_adapt.py init-plan \
  --case /input/case.json --base /input/template.pptx \
  --slides 8 --out /app/work/deck_plan.json

# 4) 模板原生重建及结构检查
python scripts/pptx_adapt.py build \
  --plan /app/work/deck_plan.json --out /app/output/presentation.pptx

# 5) 真实 PDF 与逐页 PNG
python scripts/render_deck.py \
  --pptx /app/output/presentation.pptx --plan /app/work/deck_plan.json \
  --pdf /app/output/presentation.pdf --rendered-dir /app/output/rendered \
  --report /app/output/render_report.json --engine auto --strict

# 6) 按原始 output_contract 生成结果
python scripts/pptx_adapt.py finalize \
  --case /input/case.json --plan /app/work/deck_plan.json \
  --output-dir /app/output --status complete
```

`init-plan` 只生成空接口，不会生成论文答案。第 3 步后必须阅读并编辑 `deck_plan.json`；计划 schema 为 [`references/deck_plan.schema.json`](references/deck_plan.schema.json)。

## 4. 页级计划接口

每个 `slides[]` 条目包含：

| 字段 | 含义与要求 |
|---|---|
| `id`, `kind` | 稳定页 ID；`title/section/content/conclusion` 类型 |
| `layout` | `template_audit.json` 中的真实 layout 名称或索引；`null` 使用确定性评分选择 |
| `title`, `claim` | 页级主张及其证据有界概括；不把推断写成观察 |
| `body` | 可编辑短项目；支持层级、bullet、粗体、字号和段后距 |
| `images` | 实际图像路径、原始图号/页码、题注、`contain/cover` 与可选裁剪 |
| `tables` | 可编辑二维单元格数据及来源定位 |
| `sources` | `source_id`、页/章节/图/表定位、支撑对象、可选短原文 |
| `notes` | 实际讲稿及过渡，同时写入 PPTX 备注和 Markdown |
| `uncertainties` | 该页的不确定性、来源冲突或推断边界 |
| `*_rect` | 可选相对页面分区 `[x,y,w,h]`，避免多元素重叠 |

默认 `font_family: null` 保留主题字体。正文下限 16 pt、表格下限 12 pt；低于下限时构建失败。图片默认等比 `contain`，`cover` 和 `crop` 均生成有记录的派生素材，不拉伸原图。

## 5. 输出与证据

标准 `/app/output`：

```text
presentation.pptx          可编辑演示，所有页继承 base deck 的原生 layout/master
presentation.pdf           从该 PPTX 真实导出
rendered/slide-*.png       从 PDF 逐页渲染
rendered/contact_sheet.png 整册视觉检查入口
deck_plan.json             最终页级计划的文本副本，支撑复跑
evidence_map.json          实际页码—主张—图表—来源—不确定性映射
speaker_notes.md           与内嵌备注一致的讲稿
run_manifest.json          输入/输出 SHA-256、版本、实际耗时、layout/fallback/修改
validation_report.json     结构、继承、来源、边界、图片比例、文本估计检查
render_report.json         渲染器、PDF 页数/字体、标题/数字/空白页/越界检查
result.json                case_id、全部 output_contract 字段、真实状态与限制
```

结构和渲染脚本不能证明科学陈述正确；科学正确性来自 Agent 对 `fact_table.json`、原文和图表的逐项核对。文本提取警告也必须结合 PNG 视觉检查处理。

## 6. `output_contract` 与状态

`finalize` 支持以下常见 contract 形式：顶层字段字典、`fields`、`properties`、`required` 列表，或含 `name/key/id` 的字段列表。常见字段名会映射到实际产物；特殊字段通过 `--overrides /app/work/result_overrides.json` 提供。

状态规则：

- `complete`：必需产物存在、结构/渲染无错误、契约字段均有真实值，且 PPTX、PDF、计划、manifest、报告和预览的哈希/页数属于同一版本。
- `partial`：部分产物可用，但缺失、验证错误或未解析字段仍存在；`downgrade_reasons` 和 `unresolved_contract_fields` 明示原因。
- `failed`：无法形成主要结果；仍应保留可用日志和不确定性说明。

即使用户请求 `complete`，脚本也会在条件不足时降级。不要用 overrides 伪造状态、哈希、软件版本或检查结果。

## 7. 自测与复验

```bash
# 结构测试；缺渲染时必须得到 partial
python scripts/self_test.py --workdir /tmp/ppt-skill-structural

# 有 LibreOffice 的环境
python scripts/self_test.py --workdir /tmp/ppt-skill-render --render --engine libreoffice

# Windows 本机 PowerPoint 备选（需 pywin32）
python scripts/self_test.py --workdir C:\Temp\ppt-skill-render --render --engine powerpoint
```

自测动态生成合成模板、单页 PDF 和三页计划，覆盖标题、图文、表格、内嵌备注、来源映射、图片比例、真实渲染和契约字段；另含缺失图片与低于字号下限的负向测试。所有科学文字均为合成测试夹具，不是正式案例或研究结果。

## 8. 限制与维护

- `python-pptx` 不能认证学术内容，也不能保证每种第三方模板的特殊 SmartArt/动画/字体度量；复杂元素须保留原生 layout 并视觉复核。
- 文本溢出估计不是排版引擎；真实 PDF/PNG 与人工视觉检查是必要环节。
- PowerPoint COM 备选无法强制超时，报告中会明确标记；正式 Linux 环境优先 LibreOffice。
- 多图与表格混排需要显式相对分区，避免不可靠的自动堆叠。
- 构建器只支持模板原生重建，不支持伪装成追加页的对象保留型原地编辑；案例若要求保留复杂原对象，须采用可验证的案例专用方法或报告限制。
- 修改脚本后须同时更新版本记录、README 和自测；不得提交运行时生成的 Office/PDF/PNG 文件。
