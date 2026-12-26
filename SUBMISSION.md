# 提交说明：证据约束下的学术 PPT 模板原生适配

## 好任务

学术汇报迁移的难点不只是“换一套颜色”。真实工作流里，研究叙事、模板继承、证据定位、图表比例和导出结果必须同时成立：内容被粘进默认母版、长文本靠缩小字号硬塞、图表被拉伸、图号与正文错位、只改封面和前三页、导出后才发现字体替换或图片丢失——这些结果看起来“像一份 PPT”，却无法进入可编辑、可复核的科研流程。

本题要求 Agent 在固定的真实材料、模板、页数、受众与时长约束下，完成从“材料阅读 → 页级主张与证据 → 原生模板 PPTX → 真实 PDF/PNG → 逐页复核”的完整闭环。它检验的不是一次性生成一段幻灯片文本，而是：能否让模板的母版/版式真正参与每一页、能否把数字和图号逐项回溯到原文、能否在失败时保留真实状态和可恢复产物。

本作品把这一任务拆成**可自动复跑的确定性工程链路**与**必须由 Agent 完成的科学/视觉判断**：前者处理发现、提取、模板重建、验证和渲染；后者负责主张、证据、限制、讲稿与视觉取舍。两者边界清晰，避免用脚本的“格式完整”掩盖科学内容的空缺。

## 好作品

### 核心方法

1. **证据约束的页级计划**：`auto_plan.py` 读取实际 `case.json`、`task.md`、PDF、起始 deck 与模板，生成可编辑 `work/deck_plan.json` 及面向 Agent 的 `work/source_digest.md`（逐字引文 + 页码/章节/图/表定位）。每页事实绑定 `sources`/`evidence`，未知与限制写入 `uncertainties`；不读文件名猜内容，也不把整篇论文粘进上下文。
2. **模板原生重建**：`pptx_adapt.py` 从目标 PPTX/POTX 打开，删除示例页关系但保留 master/layout/theme/tableStyles；每页使用真实 layout；构建后对模板部件做 SHA-256 比较与主题字体/颜色核对，`template_inheritance.json` 给出 `template_preserved`/`theme_match`、缺失或修改部件清单。占位符缺失时才使用可编辑 textbox 等 fallback，并记录在 `run_manifest.json`/`layout_mapping.json`。
3. **确定性版式与对象规则**：布局按内容类型评分选择真实 layout（封面/标题/图文/表格/纯图）；标题按占位框自动选可读字号（标题 ≥20 pt，正文 ≥16 pt，表格 ≥12 pt）；图片 `contain` 保比例；表格为原生可编辑表格；原生 chart 保留 categories/series；题注、页脚与来源定位可追溯；文本边界与页数在构建时校验。
4. **对象级编辑路线**：`pptx_edit.py` 只在任务点名的页面上改标题/正文/文本/备注或删除/重排/新增；未指定页的 slide XML 与关系保持不变，`edit_report.json` 明确列出 `preserved_slides`/`modified_slides` 与每个操作的结果。`run.py deliver` 把已应用操作同步到计划与审计，避免“改对了却因计划过期误报渲染错误”。
5. **真实导出与双后端审计**：`render_deck.py` 在 Linux 优先 LibreOffice，Windows 依次尝试 LibreOffice、PowerPoint COM（pywin32 或 PowerShell COM）；从真实 PDF 生成 144 dpi 逐页 PNG 与联系表，并检查页数、标题/文字可提取性、数字 token、页面越界文本与图片数量。优先 PyMuPDF，缺失时回退 poppler（`pdftoppm`/`pdftotext`），无需假设评测机一定装 PyMuPDF。
6. **结果优先与契约镜像**：`audit_result.py` 生成逐页六要素审计（主线、页结构、图表引用、讲解逻辑、模板约束、导出渲染）、模板/布局/字体/数字/偏差/改动/增益记录；解析 JSON Schema、字段表、列表、键值对等多种 `output_contract`，并映射常见别名（含中文字段名）；无法映射时保留 `null` 并自动降级 `partial`。`prepare` 先写骨架，`deliver` 归档旧产物并写版本/哈希/耗时，支持失败恢复与重复运行。

### 随附资源

- `SKILL.md`：给 Agent 的完整操作协议（触发条件、三步流程、计划字段、路线分流、失败处理、预算策略、自检）；
- `scripts/run.py`：统一入口 `prepare` / `deliver` / `finalize` / `check`；
- `scripts/auto_plan.py`、`pptx_adapt.py`、`pptx_edit.py`、`pdf_materials.py`、`render_deck.py`、`audit_result.py`、`self_test.py`；
- `references/deck_plan.schema.json`、`examples/case.example.json`、`examples/deck_plan.example.json`；
- `README.md`（独立安装与用法）、`TESTING.md`（测试记录与边界）、`GITHUB_URL.txt`。

平台只需把本目录安装为 `/skills/weekly-skill`；Agent 对实际 `/input` 执行 `prepare` →（阅读摘要/计划并按任务修订）→ `deliver` → `check`，产物写入 `/app/output`。本提交包不含正式案例材料、预生成答案、凭证、二进制 Office/PDF 文件或软链接；全部为文本文件。

## 好效果

本地合成/模拟测试在 Windows 11、Python 3.15.2、python-pptx 1.0.2、Microsoft PowerPoint 16.0 上真实导出（Linux 评测环境预期使用 LibreOffice，脚本同一入口 `--engine auto`）。具体结果：

- **真实材料模拟 `adapt`**（9 页起始 deck + 248 页年度报告 + 4:3 目标模板，9 页输出）：`status=complete`，结构验证 0 错误/0 警告，真实 PDF 9 页、逐页 PNG 9 张与联系表；模板部件与主题字体/颜色保持（`template_preserved=true`、`theme_match=true`）；9 页全部继承目标模板真实 layout，封面使用原生 `Title Slide`；`result.json` 契约 6/6 字段解析；无阻塞项。封面修改后人工查看 PNG 确认无模板残留日期、无文本重叠。
- **自由文本起始稿 `edit`**（9 页，仅改第 4 页标题与第 7 页备注）：`status=complete`，真实 PDF 9 页/PNG 9 张；`edit_report.json` 显示 `preserved_slides=[1,2,3,5,6,7,8,9]`、`modified_slides=[4]`，未指定页 slide XML 与模板关系保持；第 4 页新标题在 PDF 中可提取，第 7 页备注更新；契约字段全部解析。
- **`generate` 合成科学论文**（5 页合成 PDF 含 Figure 1 与合成表格，目标模板，8 页输出）：`status=complete`，结构验证 0 错误/0 警告，真实 PDF 8 页，Figure 1 实际放入内容页（Table 1 缺少可靠行列结构，未伪造表格）；契约字段全部解析；逐页审计为 4 warn/4 pass，`advisory=1`（结果页缺视觉素材，属于测试 PDF 本身限制，未伪造图）。
- **合成端到端自检**：`self_test.py --render` 通过，覆盖标题页、图文页、原生表格页、来源映射、备注、契约字段、真实 PDF/PNG/联系表；重建后旧 PDF/渲染报告触发一致性错误并降级 `partial`，重新渲染后恢复 `complete`；缺图与 10 pt 正文两个负向用例均按预期拒绝；不渲染时诚实输出 `partial` 与未解析的 PDF 字段。
- **契约与回退**：另建的 11 项别名契约（`deck_file`、`rendered_pdf`、`slide_previews`、`evidence_mapping`、`validation_summary`、`edit_history` 等）在最终检查中 11/11 解析；无 PyMuPDF 环境下 poppler 回退成功审计 9 页 PDF 并生成 PNG/联系表。

这些是**工程与可靠性证据**，不是隐藏案例的官方得分，也不声称已实测“相对基础 Agent 的质量/效率提升”。平台在相同输入与渲染环境下的标准对照将检验实际使用增益；本提交不预造白板、benchmark 或评分差异。正式评分以 `playground submit` 后的平台结果为准。

详细环境、命令、逐项断言与已知限制见 `TESTING.md`。
