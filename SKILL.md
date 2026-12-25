---
name: academic-ppt-template-adaptation
description: >-
  将真实论文、科研材料或起始演示稿适配到指定学术 PPT 模板，生成可编辑 PPTX、逐页证据映射、讲稿/备注及真实 PDF/PNG 预览。用户要求论文汇报、学术幻灯片、模板迁移、母版/版式继承、图表适配、批量排版或渲染复核时使用；尤其适用于输入包含 case.json、task.md、PDF、PPTX/POTX 且要求保留来源定位和不确定性的任务。
---

# 学术 PPT 模板与格式适配

## 目标与边界

把**实际输入材料**组织成一场有证据约束的学术汇报，同时让指定模板真正参与每一页的母版与版式继承。最终交付不是一份“看起来像 PPT”的图片合集，而是可继续编辑、可逐页追溯、可复跑渲染的完整产物。

本 Skill 不自带正式案例答案，也不从文件名或领域标签猜造内容。`case.json`、`task.md`、实际论文、模板和起始演示稿是事实与约束的来源。脚本只自动执行确定性操作；研究问题、事实、数字、图表含义、限制和讲稿必须由 Agent 阅读实际材料后形成。

## 不可违反的验收约束

1. 先读 `/input/case.json` 与 `/input/task.md`，再读材料。遵守其中固定的受众、时长、页数、语言、模板、起始 deck、编辑范围及 `output_contract`；下述默认值不得覆盖案例要求。
2. 在 `/app/work` 工作，在 `/app/output` 交付。`result.json` 必须含真实 `case_id`、原始 `output_contract` 要求的全部顶层字段、状态、来源、不确定性和修改记录。自定义字段无法确定时保留 `null` 并降级为 `partial`，不得编造。
3. 从指定的实际 PPTX/POTX/PPTM 或起始 deck 打开并重建。**禁止用空白 `Presentation()` 替代指定模板**，禁止只把模板截图设为背景，禁止仅修封面和前几页。每页都必须使用 base deck 的 layout/master。
4. 事实性页面必须有 `source_id + 页码/章节/图/表/公式定位`。保留原始数字、符号、单位、图号、条件与限制；推断须标为推断，未知须写入 `uncertainties`。不得用整段粘贴代替概括，也不得为增强叙事补造结果。
5. 文本、形状和表格须可编辑；图表须清晰且不变形。默认正文不小于 16 pt、表格不小于 12 pt，除非案例明确要求更严格的标准。不能用缩成不可读小字解决溢出。
6. 必须真实导出 PDF 并从该 PDF 渲染逐页 PNG 与联系表。失败时保留已完成的可编辑产物并报告 `partial/failed`；不得创建占位 PDF、假 PNG 或虚构软件状态。
7. 自动结构检查不等于科学核验。必须对照源文逐项检查关键主张、数字、图号与图表含义，并视觉检查联系表及所有被标记页面。

## 工具与路径

假定 Skill 安装在 `/skills/weekly-skill`：

- `scripts/pptx_adapt.py`：输入审计、模板审计、起始 deck 提取、计划脚手架、原生 layout 构建、结构验证、`result.json` 生成。
- `scripts/pdf_materials.py`：实际 PDF 的逐页文本提取、页面渲染和坐标裁剪。
- `scripts/render_deck.py`：LibreOffice 真实导出；Windows 上可用 PowerPoint COM 备选；PDF 页面 PNG、联系表和渲染报告。
- `references/deck_plan.schema.json`：页级计划的机器可读 schema。
- `requirements.txt`：Python 依赖及版本范围。

先检查 `environment/resources.yaml`（或平台给出的等价路径）和现有命令。仅当导入失败且环境允许安装时运行：

```bash
python -m pip install -r /skills/weekly-skill/requirements.txt
```

若依赖或渲染器不可用，记录实际错误，使用环境提供的等价工具；不得声称未执行的步骤已完成。

## 执行流程

### 1. 固定契约、识别输入与模板

```bash
mkdir -p /app/work /app/output
python /skills/weekly-skill/scripts/pptx_adapt.py inspect-case \
  --case /input/case.json --input-dir /input \
  --out /app/work/input_inventory.json
```

立即留下最小结构化结果；后续每次构建或渲染后再更新，不能让早期失败只留下控制台异常：

```bash
python /skills/weekly-skill/scripts/pptx_adapt.py finalize \
  --case /input/case.json --output-dir /app/output --status partial
```

逐一核对实际文件类型、大小和哈希，区分论文、补充材料、目标模板与起始 deck。若 `task.md` 指定了某个文件，文件名推断不能替代该指定。

对将用作母版来源的 base deck 执行：

```bash
python /skills/weekly-skill/scripts/pptx_adapt.py inspect-template \
  --base /input/ACTUAL_TEMPLATE.pptx \
  --out /app/work/template_audit.json
```

阅读 `masters`、`layouts`、`placeholders`、`themes` 与页面尺寸。后续 `layout` 字段使用该报告中的精确名称；多母版或同名 layout 时用 `layout_partname` 精确指定。若模板缺少所需版式，选择语义最接近的**原生** layout，并记录 fallback；不要从其他 deck 偷入母版。

若存在起始演示稿，提取其全部真实内容：

```bash
python /skills/weekly-skill/scripts/pptx_adapt.py extract-pptx \
  --base /input/ACTUAL_STARTING_DECK.pptx \
  --outdir /app/work/starting-deck
```

阅读 `slides.md` 与 `slides.json`；提取的图片只作为来源素材，仍须核对其论文图号与上下文。若目标模板与起始 deck 不同，按任务要求以目标模板为 base，将起始 deck 内容重新组织进计划，而不是保留旧母版。

### 2. 阅读全文并建立事实—证据表

对每个主要 PDF 执行：

```bash
python /skills/weekly-skill/scripts/pdf_materials.py extract \
  --pdf /input/ACTUAL_PAPER.pdf \
  --outdir /app/work/source-main --render
```

`document.txt` 含明确的 `PDF PAGE n` 标记。阅读全文及必要补充材料，不只读摘要。没有文本层的页面须用提供的 OCR 工具处理实际页面图像，并记录 OCR 不确定性。

在 `/app/work/fact_table.json` 中记录：

- 研究问题、假设、对象、数据/实验条件与方法；
- 每个关键结果的精确数值、单位、比较基线、不确定性与来源定位；
- 每个图表的原始编号、标题、坐标轴/图例含义、支撑结论与不能推出的结论；
- 局限性、反例、作者明确声明的适用范围。

同一页计划中的事实必须能回指这张表。遇到材料互相矛盾时并列记录来源，不擅自选择方便叙述的值。

需要原图时，从实际 PDF 页面以足够分辨率裁剪：

```bash
python /skills/weekly-skill/scripts/pdf_materials.py crop \
  --pdf /input/ACTUAL_PAPER.pdf --page 5 \
  --rect X0 Y0 X1 Y1 \
  --out /app/work/fig2.png --dpi 220
```

坐标单位为 PDF point。保留坐标轴、刻度、图例和必要面板标签。若自行添加外部题注，裁剪时排除原题注，避免重复；若保留原题注，不要再次添加相同文字。图号必须与源文和正文引用一致。

### 3. 设计页级主线与 `deck_plan.json`

页数 `N` 必须来自案例要求。只有案例确实未指定时才可选择满足受众与时长的最小页数，并把该选择列为假设。创建空脚手架：

```bash
python /skills/weekly-skill/scripts/pptx_adapt.py init-plan \
  --case /input/case.json --base /input/ACTUAL_TEMPLATE.pptx \
  --slides N --out /app/work/deck_plan.json
```

随后依据实际材料填写所有字段。不要使用空标题、空讲稿或伪来源通过构建。结构按案例要求调整，通常覆盖：

- 封面：准确题名、作者/团队、汇报人信息来源；
- 背景与研究问题：为什么需要该研究，缺口是什么；
- 方法：对象、流程、实验/计算设置及关键控制；
- 结果：每页一个证据有界的主张，图表与数字相互对应；
- 限制与结论：能推出什么、不能推出什么、下一步是什么。

每页遵循：

- 标题优先表达该页主张，而非只写“结果”“讨论”。一个页面只承担一个主要信息任务。
- `claim` 是一句可由本页来源直接支撑的概括；`body` 保留必要条件和解释，通常 2–5 个短项目，避免连续长段。
- `sources` 精确到页及图/表/章节，`supports` 写明支撑哪一项。非事实性过渡页若申请 `source_exempt`，必须在 `uncertainties` 中说明理由。
- `notes` 是实际可口播的讲稿，包含必要过渡与时间分配，不是把 bullets 再复制一遍。
- `layout` 使用模板审计中的真实名称；`font_family: null` 表示继承主题。只有核查字体环境后才显式替换字体，并记录原因。
- `images[].fit` 默认 `contain`；`cover` 或 `crop` 只允许有意的裁切，并须保留可读性和来源记录。
- 多图、表格或特殊布局使用相对 `body_rect/image_rect/table_rect` 明确分区；不要为了塞下内容越过页脚或缩小到下限以下。

### 4. 构建、尽早保存部分结果

```bash
python /skills/weekly-skill/scripts/pptx_adapt.py build \
  --plan /app/work/deck_plan.json \
  --out /app/output/presentation.pptx

python /skills/weekly-skill/scripts/pptx_adapt.py finalize \
  --case /input/case.json --plan /app/work/deck_plan.json \
  --output-dir /app/output --status partial
```

构建会生成：

- `presentation.pptx`；
- `evidence_map.json`：实际页码、layout/master、事实来源、图表和不确定性；
- `speaker_notes.md` 及 PPTX 内嵌备注；
- `run_manifest.json`：输入/输出哈希、版本、实际耗时、layout 选择与 fallback；
- `validation_report.json`：页数、继承、来源、讲稿、边界、图片比例和文本估计检查。

先读 `run_manifest.json` 的 fallback 和 `validation_report.json`。若出现 `foreign_layout`、缺失来源、标题/正文缺失、图片比例或页数错误，必须修复后才能标为 `complete`。文本高度估计只是警告，仍需渲染确认。

### 5. 真实渲染与视觉复核

```bash
python /skills/weekly-skill/scripts/render_deck.py \
  --pptx /app/output/presentation.pptx \
  --plan /app/work/deck_plan.json \
  --pdf /app/output/presentation.pdf \
  --rendered-dir /app/output/rendered \
  --report /app/output/render_report.json \
  --engine auto --strict
```

LibreOffice 不在 PATH 时，用 `--soffice /actual/path/to/soffice`。Windows 本地备选为 `--engine powerpoint`；正式 Linux 环境优先 LibreOffice。`render_report.json` 记录实际渲染器、命令/版本、耗时、PDF 字体、页数、标题与数值 token 检查、页面越界文本。

打开 `rendered/contact_sheet.png`，再查看所有被标记页面和关键图表页的全尺寸 PNG。逐页检查：

- 标题、正文、图例、坐标轴、页脚没有裁切、溢出或遮挡；
- 字体没有异常回退，字号层级和留白在整册一致；
- 图表比例正确，图号、正文引用、数字与源文一致；
- 没有重复题注、旧模板残留、空白页、图片丢失或讲稿错页。

需要修改时改 `deck_plan.json` 或素材裁剪，再重建并重新渲染。通常控制在不超过三轮构建/渲染；每轮保留实际报告，不能靠文字自述替代产物。

### 6. 对照契约完成交付

若案例要求的字段名不同，在 `/app/work/result_overrides.json` 中写入由真实产物支持的映射；不要复制字段描述作为结果。最后执行：

```bash
python /skills/weekly-skill/scripts/pptx_adapt.py validate \
  --plan /app/work/deck_plan.json --base /input/ACTUAL_TEMPLATE.pptx \
  --pptx /app/output/presentation.pptx \
  --out /app/output/validation_report.json --strict

python /skills/weekly-skill/scripts/pptx_adapt.py finalize \
  --case /input/case.json --plan /app/work/deck_plan.json \
  --output-dir /app/output --status complete \
  --overrides /app/work/result_overrides.json
```

`finalize` 会在产物缺失、结构/渲染错误或契约字段未解析时自动降级为 `partial`。不要覆写这一诚实状态。最终核对：

- `/app/output/presentation.pptx` 可打开、可编辑，页数与案例一致；
- `/app/output/presentation.pdf` 与逐页 PNG 来自该 PPTX 的真实导出；
- `evidence_map.json`、内嵌备注和 `speaker_notes.md` 页码一致；
- `run_manifest.json`、结构/渲染报告和修改记录反映最后一次构建；
- `result.json` 含全部原始 `output_contract` 字段和正确 `case_id`，没有 `unresolved_contract_fields`；若有，则状态必须是 `partial` 并说明限制。

## 异常处理

| 异常 | 处置 |
|---|---|
| 指定模板缺失 | 报告缺失并产出 `partial`；不得用默认空白模板冒充指定模板。 |
| 缺少语义完全匹配的 layout | 使用最接近的原生 layout，记录选择和视觉复核结果。 |
| 缺少标题/正文/图片占位符 | 使用脚本的可编辑 textbox/图片区域 fallback，并在 manifest 中保留记录。 |
| 文本溢出 | 优先拆页或基于源文精炼；不得删除关键限定、压到下限以下或隐藏文本框。 |
| 字体缺失 | 检查主题与实际 PDF 字体；选择已安装且度量相近的字体，记录替换并重渲染。 |
| 图像失效或图表来源不明 | 回到实际 PDF/起始 deck 提取；仍不可得则明确缺失，不放占位图或猜造图号。 |
| PDF 文本层为空 | 对实际页面 OCR，保留 OCR 不确定性；关键数字回看页面图像。 |
| 导出失败或超时 | 保留 PPTX、证据和日志，状态为 `partial/failed`，写明未完成的渲染检查。 |
| 来源冲突或无法判断 | 在对应页和 `result.json` 中记录冲突/未知，不擅自消解。 |

## 预算与恢复

- 前 15% 时间完成输入与模板审计；约 35% 前完成全文事实表；约 50% 前生成首个 PPTX 和 `partial` 结果；余下时间用于真实渲染、修复和最终契约核对。
- 批量阅读与处理材料，避免逐页重复模型调用。把模型请求用于科学概括、证据核对和视觉判断，把确定性操作交给脚本。
- 每次构建均覆盖生成可恢复产物；若预算逼近上限，优先保证来源完整、可编辑 PPTX、真实状态与限制说明，而不是继续装饰。

## 最小调用示例（合成接口示意，非正式案例结果）

输入：一个两页合成 `case.json`、一个真实 `template.pptx` 和实际读取后填写的两页 `deck_plan.json`。完整接口示例见 `examples/`；其中科学文字仅用于说明字段，不能用于正式案例。

```bash
python /skills/weekly-skill/scripts/pptx_adapt.py build \
  --plan /app/work/deck_plan.json --out /app/output/presentation.pptx
python /skills/weekly-skill/scripts/render_deck.py \
  --pptx /app/output/presentation.pptx --plan /app/work/deck_plan.json \
  --pdf /app/output/presentation.pdf --rendered-dir /app/output/rendered \
  --report /app/output/render_report.json --engine auto
python /skills/weekly-skill/scripts/pptx_adapt.py finalize \
  --case /input/case.json --plan /app/work/deck_plan.json \
  --output-dir /app/output --status complete
```

示意输出（仅说明结构）：

```json
{
  "case_id": "synthetic-interface-example",
  "status": "complete",
  "pptx_path": "presentation.pptx",
  "pdf_path": "presentation.pdf",
  "evidence": "evidence_map.json",
  "uncertainties": ["示例中的不确定性应替换为实际案例的不确定性"]
}
```

实际状态只能由真实产物和报告支持。
