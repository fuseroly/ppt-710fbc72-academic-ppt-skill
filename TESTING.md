# 验证记录

## 范围

本文件记录提交前对**合成接口夹具**执行的本地工程测试。测试不包含组织方隐藏案例，不是正式测评，不报告或推测平台分数。运行生成的 PPTX/PDF/PNG 保存在任务工作目录，不进入文本型 Skill 提交包或公开仓库。

## 可复跑命令

```bash
# 结构与异常路径；缺少 PDF/PNG 时应诚实降级为 partial
python scripts/self_test.py --workdir /tmp/ppt-skill-structural

# 完整真实渲染；按环境选择 libreoffice 或 powerpoint
python scripts/self_test.py --workdir /tmp/ppt-skill-render --render --engine libreoffice
```

Windows 本地 PowerPoint 备选需先安装可选依赖 `pywin32`，然后使用 `--engine powerpoint`。`pip --target` 安装的 pywin32 需要其标准 `pywin32_bootstrap` 初始化；渲染器已处理该情况。

## 本地环境

| 项目 | 实际值 |
|---|---|
| OS | Windows 11 10.0.26300 |
| Python | 3.15.2 |
| python-pptx | 1.0.2 |
| PyMuPDF | 1.28.2 |
| Pillow | 13.0.0 |
| 真实渲染器 | Microsoft PowerPoint 16.0，COM `SaveAs(..., ppSaveAsPDF)` |
| LibreOffice | 本机未安装，因此 LibreOffice 分支未在本机实测 |

## 测试覆盖与结果

| 检查 | 结果 |
|---|---|
| 4 个 Python 脚本 AST 语法解析 | 通过 |
| `inspect-case`：实际文件清单、SHA-256、约束字段、output_contract | 通过 |
| `inspect-template`：1 个 master、11 个 layouts、示例页与主题审计 | 通过 |
| `extract-pptx`：起始 deck 的文本、形状和备注接口 | 通过 |
| `pdf_materials extract`：1 页实际 PDF 文本与页码标记 | 通过，无无文本页 |
| `pdf_materials crop`：220 dpi 原始图区域裁剪及来源哈希 | 通过 |
| 缺失图片负向用例 | 按预期 `FileNotFoundError`，拒绝构建 |
| 10 pt 正文负向用例（下限 16 pt） | 按预期 `ValueError`，拒绝构建 |
| 三页 PPTX 构建 | 通过；覆盖标题、图文并排、文字+原生表格 |
| 原生 layout/master 继承 | 3/3 页通过 |
| 来源、讲稿、标题/正文、页边界、图片比例结构检查 | 0 错误、0 警告 |
| PowerPoint PDF 导出 | 通过；最终第二轮导出实测 10.075 秒 |
| PDF/PNG 渲染检查总耗时 | 最终第二轮 11.121 秒；仅为该阶段实测，不是全流程耗时 |
| PDF 与 PPTX 页数 | 3 = 3 |
| 标题、全部正文/表格/题注、数值 token、空白页、越界文本检查 | 0 错误、0 警告 |
| 实际 PDF 字体 | Calibri、Calibri-Bold 的嵌入子集 |
| 最终 output_contract | 8 个示例字段全部解析，无 unresolved 字段；覆盖易混淆的 PDF/证据/讲稿/页数字段 |
| 版本绑定 | 重建后旧渲染报告触发 2 个一致性错误并降级；重新渲染后 0 一致性错误 |
| 构建前最小结果 | 无计划、无产物时仍生成含正确 case_id 的 `partial` result.json |
| 最终状态 | `complete` |
| 无渲染分支 | `partial`；`presentation_pdf_path` 保持未解析，缺失项与降级原因明确 |
| 联系表人工视觉复核 | 无遮挡、无图表拉伸、无重复题注、文字与表格可读 |

## 视觉复核记录

查看真实 PowerPoint 导出后的 `rendered/contact_sheet.png` 和关键页面：

- 标题页标题与副标题完整，来源页脚未越界。
- 图文页标题、主张、两条项目、原始线图和单个外部题注均可见；线图保持原始比例。
- 表格页文字、两行数据与单位可读；表格仍是 PPTX 原生单元格，而非截图。
- 整册无旧示例页残留、无空白页、无图注重复。

## 不能由该测试推出的结论

- 合成夹具不能证明隐藏论文上的科学正确性或相对基础 Agent 的增益。
- 本地 PowerPoint 渲染成功不能证明 LibreOffice 在所有字体/模板下完全一致；正式环境必须重新导出并读取实际 `render_report.json`。
- 结构检查、文本提取和页面边界检查不能替代原文事实核对及逐页视觉检查。
- 动画、SmartArt、特殊第三方主题和复杂矢量对象不在合成测试覆盖范围内；遇到这些元素应保留原生对象并明确检查或记录限制。
