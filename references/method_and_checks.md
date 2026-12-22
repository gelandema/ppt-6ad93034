# 方法与检查规则

## 1. 输入解析

`inputs.py` 读取 `case.json`、`task.md` 和目录内文件，解析：

- 页数目标、允许范围、受众、时长、语言（中/英/双语）；
- `output_contract` 字段及其中声明的输出文件名；
- 论文、模板、起始稿、显式数据文件、图片和示例文件；
- 原始 `case_id`、`input_id` 与任务文本。

当 `case.json` 缺失或字段不完整时，按文件名（如 `template`、`模板`、`start`、`draft`）和扩展名发现资源；不能据此补造正文或实验数据。

## 2. 论文抽取与证据单元

`extract.py` 对 PDF：

1. 用 PyMuPDF 读取页级文本、字体大小、标题/图注块与章节标题；
2. 识别 Abstract、Introduction、Methods、Results、Discussion、Conclusion、Limitations、References 等章节；
3. 标题优先取第一页最大字号块，若 PDF 元数据标题更可靠则使用元数据；
4. 按图注正则定位 Figure/Table 区域并裁剪为 PNG，保持 `page`、`label`、`caption`、`crop_px`；
5. 尝试 `find_tables()` 抽取表格；若得到结构化表格，可保存 CSV 作为显式数据；位图图表不取数；
6. 若页面文本不足且存在 OCR 工具，可按页 OCR，并记录 `ocr_used`/`ocr_pages` 与不确定性。

每个抽取句子的证据单元包含：

```text
id, text, quote, page, section, anchor, numbers, tags, score
```

`anchor` 在 PDF 中可为空，此时仍保留页码与章节；句子必须能在该页/章节找到。引用保留原文，`_condense` 只在必要时截取原文片段，不改写数字、单位或否定词。

## 3. 页序与选句

`plan.py` 默认页序包含：

```text
title → background → question → approach → methods → results → discussion → limitations → conclusion
```

按目标页数裁减或合并；若页数少于 5，保留标题、方法/结果、局限、结论等核心角色。选句规则：

- 标题页：论文标题 + 作者/受众；标题页 `claim` 取摘要首句，但不重复放入正文要点；
- 背景：优先 Introduction/Abstract 的背景句，过滤 objective/method 句；
- 问题：优先 gap 句（排除 limitation/objective 句），不足时用 objective 句补足；
- 目标/方法：objective 句优先，方法句按 Methods 章节优先；
- 结果：Results/Abstract 句优先，优先选择带数字句子作为 `claim`；若候选要点与 claim 数字重复，跳过该要点，再从同角色定性结果句补一条；
- 讨论/结论：Conclusion/Discussion 优先；结论页不再强制以数字结果句作为 claim；
- 局限：Limitations/Discussion 句优先；若原文未单列局限，加入“原文未报告更多局限，本页只说明已报告范围与证据边界”的派生边界说明，并在 `uncertainty` 标注；
- 元数据（Keywords、参考文献）标为 `metadata`，不进入内容池；
- 同页 claim 与 bullets 不重复同一组数字；每条 bullet 保留自己的证据定位。

`validate_plan(plan, paper, requirements)` 检查页数、必需角色、claim/bullets/notes 缺项、每个数字是否出现在引用的 evidence quotes 或对应页文本中，以及是否有证据映射。

## 4. 模板与槽位

`template.py` 分析：

- 幻灯片宽高（英寸）；
- 每个 layout 的名称、占位符类型/索引/位置/尺寸、是否标题/副标题/图片/正文；
- 主题大字体/小字体、东亚字体、主题配色、样例字号、页脚与页码文本；
- 按“标题页/正文页/图表页/章节页”对 layout 打分，选择最接近的版式（优先标题+正文槽位，图表页优先有图片和足够正文区的大槽位，避免把“Picture with Caption”的图注槽当正文区）。

`deck.py` 的模板保留策略：

- 从模板/起始稿加载母版与版式，不替换主题、不重画母版；
- 新增页使用选定 layout，继承母版背景、字体、配色、页脚；
- 占位符几何为 0×0 时从母版对应占位符回填；
- 标题与正文占位符重叠时，正文下移并在左栏保持宽度；
- 图表页优先使用模板图片占位符；没有时，才把正文区分为左文右图；两张 exhibit 时宽区域并排、窄区域上下排列；
- 删除未使用的空占位符，但保留标题、正文、占位图片等被使用的槽位；
- 保留模板 footer/date/slide number 占位符（如果模板使用）；证据页脚与页码作为独立文本框叠加，不修改母版。

## 5. 页面渲染

`deck.py` 在页面中写入：

- 标题（沿用模板标题槽位）；
- 页级 `claim`：标题下方的强调文本条，确保主张可见（模板页脚仍保留）；
- 正文要点：填充模板正文槽或生成文本框；按字符/宽度估算行数并自动缩小字号，最小字号约 11–12pt；
- 图表：原图/表裁剪保持比例，不拉伸；图注完整显示；
- 证据页脚：`Source: p.3, 4 · Results` 或 `来源：第 3, 4 页 · Results`；派生边界显示 `scope`；
- 页码：右下角 `n / total`（模板已有页码时仍叠加，文档可在 custom layout 中关闭）；
- 演讲备注：写入 PPTX notes slide，同时导出 `speaker_notes.md`；
- 每页返回 `build_report`：layout、标题字号、正文适配结果、图片放置信息与警告。

## 6. 数字与证据检查

`check_deck` 检查：

1. **页数与要求**：页数是否在目标范围内，是否缺少叙事角色；
2. **每页内容**：标题、claim、bullets、notes 是否为空；
3. **证据映射**：每页至少一条 evidence，且每条有 quote 与 page/section/anchor 中至少一个定位；
4. **数字一致性**：从每页 claim/bullets/notes 提取数字 token，检查是否出现在该页证据 quotes 或所引用页的全文；派生边界/证据不足页采用显式 `SOURCE_INSUFFICIENT` 或 `derived_boundary` 识别；
5. **模板完整性**：比较输入模板与输出 PPTX 的主题、母版、版式 XML 哈希（若使用了起始稿，同时比较原模板）；
6. **图片比例**：核对 PPTX 中图片宽高比与原文件；
7. **渲染**：PDF 页数、逐页 PNG、空白页、文本/图片越界、字体可见性。越界按 `bbox` 与页面尺寸比较；空白页按文本字符数与图片数判断。

所有检查结果写入 `checks.json`；`passed = not errors`。警告不阻塞 `complete`，但写入 `result.json` 的 `uncertainty`。

在原始 checks 之上，`quality.py` 生成供验收的结果层：

- `page_audit`：逐页六要素（主线、页结构、图表引用、讲解逻辑、模板约束、导出渲染）及 `evidence_count`/`exhibit_count`/`native_table_count`/`notes_chars`/`number_mismatches`；`overall` 只有全部通过/无阻断时才为 `pass`；
- `template_rule_map`：逐页实际 layout 名称/索引、placeholder 角色与几何、模板规则；
- `font_color_layout_mapping`：模板主题/选中版式的字体、配色、字号映射，以及 `build_report` 的实际应用值；
- `verification`：把 `checks.errors/warnings` 分成 `blocking` 与 `consultative` 两层；
- `edit_log`：把版本记录中的局部编辑事件、被修改页、保持不变的页、来源保持结论汇总；
- `gain`：同一运行内相对于“仅输入材料”的确定性结构代理（页数、要点数、证据数、exhibit 数、原生表、重绘图表、讲稿字符数、渲染检查）；字段 `kind="same_run_structural_proxy"`、`official=false`，并显式列出 `not_claimed`，不冒充官方基础 Agent 对照或平台得分。

## 7. 图表数据绑定

`charts.py` 只接受显式数据文件：

- CSV/TSV：首行表头，数值列自动识别；
- JSON：支持 `rows`、`data` 或列对象；
- XLSX：用 pandas 读取（可选依赖）；
- 记录 `data_file`、`data_sha256`、列名、行数；
- `plan["slides"][i]["figures"]` 支持原图、`kind="table"` 原生表和 `kind="chart"` 重绘图表；每个结果页最多放置 2 个 exhibit；
- 原生表由 `data_csv` 逐单元格写入 PowerPoint table，保留表头/斑马纹/图注，行列上限与截断数记入 build report；
- case 中显式提供的 CSV/TSV/JSON/XLSX 会在 `draft_plan` 自动生成 chart 候选并分配给结果页；没有显式数据文件时不会从位图读数；
- 对位图图注中的数值不自动转成数据表，不声称“重绘”了原图；
- `figure` 条目可包含 `data_extracted=false`、`source_type=original_pdf_crop`、`note`。

渲染图中的坐标轴、图例、单位、图注从数据文件列名与计划 caption 生成；若缺少列名或数据不足，返回警告并保留原图/文本说明，不生成假曲线。

## 8. 局部编辑与版本

`edit_single_slide`：

1. 打开当前 PPTX，定位第 N 页；
2. 只修改该页的标题/正文/claim/备注/图片/证据页脚；
3. 对编辑前后所有页做 `deck_fingerprints`（每页 shape 文本、关系、图片哈希、母版/版式引用等）；
4. 对比结果：`changed` 列出变化字段，`other_slides_unchanged` 必须为 `true`，否则拒绝提升；
5. 更新 `plan.json`、`evidence_map.json`、`speaker_notes.md`，重新渲染、检查、保存版本；
6. `rollback` 复制指定版本并生成新的版本记录，保留历史。

局部编辑不保证语义上“只改了一个词”就无需复核：如果改了 claim/bullets 的数字，必须更新 evidence，否则数字检查会阻塞。

## 9. 自测覆盖范围

`selftest.py` 生成：

- 英文合成论文 PDF（含摘要、引言、方法、结果、讨论、结论、图注与嵌入图）；
- 16:9 合成模板 PPTX；
- 8 页英文案例，验证方法/结果/局限/结论选句、图表、页脚、PDF/PNG、局部编辑与回滚。

另外在开发环境用手工合成中文 PDF/中文模板验证了 6 页中文案例、中文标题/主张/图注、CJK 空格归并、图注标签与字体嵌入。以上均为合成自测，不是官方固定案例，也不构成平台分数。
