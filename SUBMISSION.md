# SUBMISSION — 学术 PPT 模板与格式适配

## 好任务

科研人员经常需要把论文、研究材料或已有汇报稿转成指定模板下的可编辑学术 PPT。真实痛点不是“生成几页幻灯片”，而是：

- 模板只是背景图，母版/版式/主题/页脚页码没有真正继承；
- 论文整段粘贴，页内主张与原文页码、图号、表值对不上；
- 图表被拉伸、文字溢出后压到不可读字号，后几页退回旧模板；
- 导出 PDF 后字体替换、图片丢失、备注错位，无法逐页复核；
- 改一页时把整册重建，未修改页的对象和关系丢失。

本题要求交付一个可被 Agent 调用的 Skill，在固定科研案例上稳定完成“论文/起始稿 + 模板 → 可编辑 PPTX + PDF/PNG 预览 + 逐页证据与复核记录”。它把模板适配从外观模仿推进到可复核的结构继承和证据链，值得作为科研汇报的可复用基础设施。

## 好作品

本作品是一个文本型 Skill 包（`SKILL.md` + 脚本 + 文档/示例；无预制答案、无二进制模板），安装到 `/skills/weekly-skill` 后由 Agent 按五步使用：

1. **读实际输入**：`run.py prepare` 发现模板、起始稿、PDF/MD/TXT/DOCX/CSV/JSON 材料，抽取 PDF 文本/图题/图裁片/表格、起始稿页对象、母版/版式/主题与 chrome，生成 `outline.json`、`deck_plan.json`、`case_brief.md` 与来源清单。
2. **按证据审稿**：Agent 用目标语言改写标题/主张/要点/讲稿，保留逐字证据引文、页码/图号/表号定位；不编造材料外数值；无文本页/OCR 缺口、缺失图表、未提供模板等都会显式记录。
3. **路由化生成**：
   - `generate`：在目标模板真实版式上移除示例页、保留母版/版式/主题，写可编辑文本、原生表格、原生图表、等比图片与图注；
   - `adapt`：把起始稿逐页迁移到目标模板，保留页数、标题/正文、备注、图片、原生表格和图表数据，记录 `start.pptx slide N` 定位与前后对照；
   - `edit`：不重建整册，按 `edit_ops.json` 原地修改指定页/对象，支持 `set_title`、`set_body`、`replace_text`、`set_notes`、`delete_slide`、`add_slide`、`reorder`，保留未修改页 XML/关系，记录 `slide_identity`、保留/修改/新增/删除清单。
4. **真实构建与渲染**：`run.py deliver` 生成 `presentation.pptx`，用 LibreOffice/ soffice（或 Windows PowerPoint COM 回退）导出真实 `presentation.pdf` 和逐页 PNG；渲染失败不会伪造预览，而是明确降级为 `partial` 并写入错误。
5. **结果优先审计**：`result.json` 顶层同时给出契约字段（含 `output_contract` 镜像），并包含逐页 `template_rule_map`（`template_original → applied → rationale → inheritance`）、`font_color_layout_mapping`、`font_audit`、`template_manifest`、`layout_mapping`、`template_inheritance`、`consistency_scan`、`page_audit`（六要素）、`page_deviations`、`numeric_traceability`、`changes`、`uncertainty`、`speaker_notes` 等；完整数据另存 JSON 与 `result_full.json`。契约字段可为内联对象或相对/绝对 JSON 文件引用；未知字段保持未解析并置 `partial`。

核心方法/创新点：

- **结构级模板继承证据**：不是只复制视觉，而是基于实际模板 part 哈希、版式/占位符几何、主题字体/颜色和 chrome 占位符克隆生成逐页映射与继承检查。
- **证据与数字可追溯**：每页来源/证据/图注/表值/图表数据带定位，数字 token 与源材料比对，页面偏差与不确定性显式记录。
- **可读性约束与失败透明**：默认字号阶梯（标题 28、正文 18/最低 16、表格 12.5/最低 11、图注 10、页脚 8），溢出/缺版式/缺图/缺文本/缺渲染器都有明确处理与记录。
- **单命令、离线、可复跑**：`prepare → deliver → check` 不依赖网络/LLM API；同一输入可重复运行，输出仅保留一份 `presentation.pptx`，基线与缓存留在 work 目录。

适用条件：平台或本地有 Python + `python-pptx`/`PyMuPDF`/`Pillow`/`lxml`；要得到 `complete` 需有可用的 LibreOffice 或 Windows PowerPoint 渲染器。没有 OCR 引擎时，纯图片 PDF 页会被标记为缺文本而不是猜内容。

## 好效果

正式成绩以 Playground 平台评分为准；本提交不伪造任何官方分数或排行榜数据。以下为本地**合成、非官方**自测结果（fixtures 全部为自造文本/图形，不代表任何真实论文或隐藏案例）：

- 英文论文 PDF + 16:9 模板，8 页生成：`status=complete`，8/8 页有证据与讲稿，0 blocking；原生表格/图片/图表全部保留，模板继承/规则图/字色版式映射/六要素页审计/一致性扫描齐全（仅剩合理的时间估计提示）。
- 中文论文 PDF + 模板，5 页生成：中文标题/正文/讲稿正常提取与渲染，`complete`，0 blocking。
- 起始演示稿（6 页，含中文文本、2 张图、原生表格、原生柱状图、讲稿）迁移到 16:9 模板：`complete`，0 blocking；6 页结构、图/表/图表/讲稿与源定位全部保留，页脚/日期/页码 chrome 继承。
- 编辑路由（改标题/备注）：`complete`，未修改页/母版/版式/主题保留，`edit_log` 记录保留/修改；结构编辑（删页、重排、加页、改标题）：`complete`，输出 6 页，`slide_identity` 与保留/修改/新增/删除清单正确。
- 异常与诚实降级：空白无可抽取文本 PDF 生成显式 `source_exempt` 占位与不确定性（不编造数据）；无模板时使用默认模板并写入继承无法匹配的 uncertainty；强制不可用渲染器时输出 `partial` 并保留 `render.export_failed` 证据，不生成假 PDF/PNG；未知契约字段保持 unresolved 并置 `partial`。
- 契约形态覆盖：12 字段 organizer-style 列表、dict/object 字段、旧式 6 字段、相对路径 `output_contract` 文件引用均能解析（未知字段诚实保留）。

相对“把论文塞进默认模板”的朴素做法，本作品把模板继承、页级证据、原生图表/表格、渲染确认和偏差记录变成可检查的工件；相对“只修封面/前几页”，它整册一致地应用规则并给出逐页映射。上述为本地合成自测，不同模板/字体/渲染环境下的正式效果仍以平台三案例评分为准。

## 文件与链接

- 公开仓库：见 `GITHUB_URL.txt`（本目录根）
- Skill 入口：`SKILL.md`
- 使用与方法说明：`README.md`, `TESTING.md`
- 脚本：`scripts/`
- 参考规范：`references/`
- 文本示例：`examples/`（明确标注 synthetic）
