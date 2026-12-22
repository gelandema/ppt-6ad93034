# 失败处理、状态判定与已知边界

## 1. 状态判定

`result.json.status` 只由产物和检查结果决定，不由文字描述决定：

| 状态 | 条件 | 应采取的后续动作 |
| --- | --- | --- |
| `in_progress` | 已写结果骨架但尚未完成构建/检查 | 运行中状态；正常结束后会被 `complete`/`partial`/`failed` 替换 |
| `complete` | 可编辑 PPTX 存在、PDF 存在、`checks.passed=true` | 可直接提交；再人工浏览预览 |
| `partial` | PPTX 存在，但 PDF 缺失或 `checks.passed=false` | 查看 `checks.errors`/`warnings`、`run.log`；修正后重跑 `check`/`finalize` |
| `failed` | PPTX 未生成 | 检查输入、依赖、渲染器；读取 `run.log` 与 stderr |

`checks.warnings` 不导致 `partial`，但会写入 `uncertainty`。例如模板期望字体在 PDF 中未出现、图片比例警告、渲染耗时过长等。

## 2. 常见失败情形

### 输入缺失或不可解析

- 无论文文件：`prepare` 生成 `SOURCE_INSUFFICIENT` 占位计划，不编造结果；`result.json` 标注缺论文。
- PDF 文本层为空：尝试 OCR；若 OCR 不可用或质量不足，记录 `ocr_used`/`uncertainty`，数字必须人工复核。
- 论文/模板路径在 `case.json` 中声明但实际不存在：`discover_input` 会报告实际文件列表；不要把声明路径当成已读取内容。
- 输出契约要求的字段无法映射到文件：`result.json` 保留全部原始字段，但只在存在对应产物时复制；未知字段不伪造。

### 模板与起始稿

- 无模板：`default_template.pptx` 16:9 回退；`template_generated=true` 并写入 `uncertainty`。
- 模板占位符不足（无标题/正文槽）：`_add_textbox` 在版心生成文本框，仍保留母版/主题；记录占位符回退。
- 起始稿页数少于/多于计划：自动增加/删除页面；`removed_slides` 写入 build report。
- 起始稿含旧的大图：移除大图但保留小 logo/背景；旧的大段正文若在占位符中会被清空，若在自由文本框中需要人工检查（这是适配模式已知边界）。
- 模板母版/主题/版式被修改：`check` 报完整性错误；回到模板重新构建，不要用 `--skip` 绕过。

### 图表与数据

- 图注未找到/裁剪区域缺失：该页不插入图，记录 `figures` 空与警告；不生成占位图。
- 位图图表：只裁剪原图，`data_extracted=false`；不把读数转成数据表，不声称重绘。
- 显式数据文件缺失、列名缺失、数值列不足：`charts.py` 返回警告并保留原图/文本；需在 `plan.json` 修正或补充数据文件。
- XLSX 但无 pandas：`ImportError` 记录为构建警告/错误；改用 CSV/TSV/JSON 或安装 pandas。

### 数字与证据

- 页面数字在引用证据中找不到：`check` 报 `Numeric token not found in cited evidence...`；不要自动四舍五入/替换数字，回到 `plan.json` 补正确 quote 或删除无依据数字。
- 局部编辑新增数字但未更新 evidence：同上；用 `--evidence-file` 补充原文引用。
- 证据 quote 与页面文字不完全相同：`_condense` 只截取原文片段；若人工改写导致事实变化，需在 `evidence.quote` 保留原句并在 `bullets` 中只做不改变事实的压缩。
- 数字被单位/量纲改写：检查会比较 token；新单位必须能在证据中找到。

### 字体与导出

- 期望字体不在 PDF 字体列表中：`warnings` 记录字体名；检查预览页可读性。模板字体名保留在 PPTX 中，目标机器打开时再决定是否替换。
- LibreOffice 未找到：`render_ok=false`、`status=partial`；设置 `LIBREOFFICE_BIN` 后重跑 `render`/`check`/`finalize`。
- PDF 导出成功但图片/文本框越界：`check` 报 `Rendered ... outside page bounds`；缩小字体、缩短文案或调整占位符后重跑 `build`。
- 空白页：`check` 报 `Blank rendered page(s)`；检查标题页占位符是否被误删或文字颜色与背景相同。
- 渲染超时：默认单次 180 秒；大型 PPTX 可设置环境变量 `LIBREOFFICE_TIMEOUT`（如需要）或增加超时；先检查日志。

### 版本与编辑

- `edit` 报告 `other_slides_unchanged=false`：编辑影响到了其他页；命令拒绝提升，检查修改是否误用了整稿保存/母版修改。
- `rollback --version N` 找不到版本：检查 `work/versions/index.json`；版本号从 1 开始，回退本身也会生成新版本。
- 多轮编辑后 `plan.json` 与 PPTX 不一致：不要直接手改 PPTX；用 `edit` 修改或重新 `build`。

## 3. 已知边界

1. **不重新计算实验**：数字检查只验证页面数字出现在引用证据/对应页文本中，不验证实验设计、统计显著性或结论正确性。
2. **不做位图取数**：论文图中的曲线/柱高不会被数字化；只有显式数据文件才重绘。
3. **不做论文写作/综述**：本 Skill 只做从材料到幻灯片及局部编辑，不生成新的文献综述、不补参考文献。
4. **模板样式继承有边界**：如果模板用大量自由文本框（非占位符）承载正文，适配模式只替换占位符并清理旧的大图，自由文本框中的旧文案可能需要人工删除；可在 `plan.json` 中改为模板新建模式（`--mode template`）。
5. **字体可用性依赖环境**：不嵌入商业字体；字体缺失时警告并保留字体名，PDF 可能使用替代字体。
6. **语言对齐**：默认保留原文句子以避免翻译改变事实；若目标语言与原文不同，`uncertainty` 会提示需要本地化，人工/Agent 可在 `plan.json` 中改写，但必须保持数字与证据引用一致。
7. **渲染检查不是审美评审**：它检查空白、越界、页数与字体可见性；配色、对齐、叙事节奏仍需看 PNG 预览。
8. **OCR 不确定性**：扫描页的符号、上下标、单位可能识别错误；`uncertainty` 标注 OCR 页，演示前需对照原 PDF。
9. **官方案例**：本提交包不包含组织方 3 个固定案例的预生成答案；正式结果由平台运行产生，创作者不伪造分数或白板。
10. **资源限制**：Skill 资源只包含文本文件（脚本/文档/示例）；运行时生成的 PPTX/PDF/PNG 留在工作/输出目录，不放进提交包。

## 4. 复核清单

- [ ] `result.json.status` 与 `checks.passed` 一致；
- [ ] `case_id` 与输入一致；
- [ ] `output_contract` 全部字段保留，契约命名文件存在；
- [ ] 页数、页序、每页 role/claim/bullets/notes 完整；
- [ ] 每页 evidence 的 page/section/anchor/quote 与原文对得上；
- [ ] 所有数字 token 在证据或原文页中能找到；
- [ ] 模板 master/layout/theme 未变（或明确标注回退模板）；
- [ ] 图片未被拉伸/裁掉，图注编号与页码正确；
- [ ] PDF 可打开、PNG 预览逐页存在、无空白/越界；
- [ ] 单页编辑后 `other_slides_unchanged=true`；
- [ ] 版本记录包含每次修改原因和回退点；
- [ ] 提交包内无凭证、无二进制测试输出。
