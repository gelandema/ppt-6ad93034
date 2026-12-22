---
name: academic-slides-evidence-first
description: Create, edit, and validate evidence-anchored academic slide decks from papers or research materials. Use when an input contains a paper/PDF plus a PPTX template or starting deck and asks for a group meeting, seminar, thesis/proposal, or conference talk, with page-level claims, speaker notes, template preservation, figure insertion, PDF/PNG export, evidence mapping, or local slide revisions. Do not use for paper writing, literature review, or plotting-algorithm design without a slide deliverable.
---

# Evidence-Anchored Academic Slides

## 0. Mandatory execution protocol (read first; higher priority than the detailed workflow)

1. **Read the real contract.** Read `/input/case.json` and `/input/task.md` first. Copy every `output_contract` key and `case_id` exactly; do not infer content from a filename or domain label.
2. **Write the result skeleton immediately.** After reading the contract, create `/app/output/result.json` with `case_id`, the complete original `output_contract` object, all scalar contract fields at top level, `status="in_progress"`, and empty `slides`/`sources`/`uncertainty`. Update it as work completes. A valid JSON file must exist even if the run later times out or fails.
3. **Use one command by default.** Run `python3 /skills/weekly-skill/scripts/academic_slides.py run --input /input --work /app/work --output /app/output` once. Only use `prepare` + a manual edit of `/app/work/plan.json` + `build` when the source genuinely needs human-style rewriting; do not run `render`, `check`, and `finalize` one by one in the normal path. Get the full chain (PPTX → PDF → PNG → checks → result) landed before polishing any single page.
4. **Respect the budget.** The harness allows 64 model requests / 900 seconds / 16384 tokens per response. Self-fuse at 48 requests or 700 seconds: stop new work, finalize the current valid result, and list what was skipped.
5. **Validate JSON before every write.** Run a JSON parse check before saving `result.json`; an invalid result can lose the entire run. Re-read the contract before finalizing and keep every original field.
6. **Be honest about status.** `in_progress` = skeleton only; `complete` = editable deck + real PDF + checks pass + contract fields present; `partial` = usable deck but missing/failed some checks; `failed` = no usable deck. Never fabricate a render, number, citation, or score.

## 何时使用

当任务要求把论文、研究材料或提纲整理成学术汇报幻灯片，并且满足以下任一条件时使用本 Skill：

- 需要按给定 PPTX 模板的母版、版式、主题字体/配色和页脚生成可编辑演示稿；
- 需要在已有起始稿上改编或做单页局部修改，并保证其他页不变；
- 需要为每页主张、要点、图表保留论文页码/章节/原句定位；
- 需要导出 PDF、逐页 PNG 预览，并检查数字、模板完整性和版心越界；
- 需要在多轮修改中记录版本、说明改了什么，并支持回退。

不适用：只写论文/综述、只做数据可视化算法、只改图片风格而不产出幻灯片的请求。

## 核心约束

1. 先读实际输入。读取 `/input/case.json`、`/input/task.md` 以及案例实际提供的论文、模板、起始稿和数据文件；不要根据文件名或领域标签猜内容。
2. 证据先于文案。每页的 `claim` 和每条 `bullets` 必须绑定原文 `quote` 以及 `page`/`section`/`anchor`。数字只能来自引用证据或对应原文页，不按印象取整，不补造实验或文献数据。
3. 不覆盖模板。保留母版的主题字体、配色、版式与页脚；只填写现有占位符或添加必要的正文/图注/页码文本。不要用新母版替换给定模板。
4. 位图不取数。论文中的位图图表只做原图裁剪与引用；只有输入里存在显式 CSV/TSV/JSON/XLSX 数据文件时，才允许按数据文件重绘，并记录数据文件 sha256。
5. 输出必须可编辑、可渲染、可复核。交付可编辑 PPTX、真实导出的 PDF、逐页 PNG 预览、`evidence_map.json`、`speaker_notes.md`、`result.json`，并保留版本记录。
6. 失败要诚实。缺论文、缺图、OCR 不确定、模板槽位不足、字体替换、渲染失败或检查不通过时，在 `result.json` 的 `status`、`uncertainty`、`limitations` 和 `checks` 中写明；`partial` 不得写成 `complete`。

## 快速开始

输入位于 `/input`（包含 `case.json` 与 `task.md`），工作目录为 `/app/work`，最终产物写入 `/app/output`。**默认只执行一条命令**：

```bash
python3 /skills/weekly-skill/scripts/academic_slides.py run \
  --input /input --work /app/work --output /app/output
```

若 `python3` 不可用，改用 `python`。成功时退出码为 `0`，`result.json.status` 为 `complete`；检查未通过但已生成部分产物时为 `partial`，退出码为 `2`；无法生成可打开产物时为 `failed`，退出码为 `1`。不要用 `set -e` 阻止读取 `partial` 结果；先看 `result.json` 和 `checks.errors`。

### 分步执行（仅在需要人工改写计划时）

```bash
# 1. 抽取论文证据、分析模板、生成 plan.json
python3 /skills/weekly-skill/scripts/academic_slides.py prepare \
  --input /input --work /app/work --output /app/output

# 2. 按需要修改 /app/work/plan.json：
#    slides[i].title / claim / bullets / evidence / figures / notes
#    修改后保持 evidence 与页面内容一致。

# 3. 从计划构建并自动渲染、检查
python3 /skills/weekly-skill/scripts/academic_slides.py build \
  --input /input --work /app/work --output /app/output

# 4. 重新渲染 / 检查 / 汇总
python3 /skills/weekly-skill/scripts/academic_slides.py render \
  --input /input --work /app/work --output /app/output
python3 /skills/weekly-skill/scripts/academic_slides.py check \
  --input /input --work /app/work --output /app/output
python3 /skills/weekly-skill/scripts/academic_slides.py finalize \
  --input /input --work /app/work --output /app/output
```

`run` 适合大多数案例；需要改写页标题、压缩要点、换受众或换语言时，先 `prepare`，再编辑 `plan.json`，然后 `build`/`check`/`finalize`。不要在 `build` 之后直接手改 PPTX 而不更新 `plan.json` 和 `evidence_map.json`。

## 单页编辑与回退

### 修改一页

用 `edit` 只改指定页，脚本会验证其他页指纹未变，并自动重新渲染、检查、记录版本：

```bash
python3 /skills/weekly-skill/scripts/academic_slides.py edit \
  --input /input --work /app/work --output /app/output \
  --slide 3 \
  --title "更聚焦的标题" \
  --bullet "保留原文数字的要点一" \
  --bullet "保留原文数字的要点二" \
  --reason "按审阅意见压缩第 3 页"
```

也可以把修改写进 JSON 文件，适合批量提交：

```json
{
  "title": "更聚焦的标题",
  "claim": "保留原文数字的页级主张。",
  "bullets": ["要点一", "要点二"],
  "notes": "讲稿或讲解提示。",
  "evidence": [
    {
      "source": "paper",
      "page": 3,
      "section": "Results",
      "anchor": "paragraph 2",
      "quote": "原文中的完整句子。",
      "supports": "claim"
    }
  ]
}
```

```bash
python3 /skills/weekly-skill/scripts/academic_slides.py edit \
  --input /input --work /app/work --output /app/output \
  --slide 3 --patch-file /app/work/patch_slide3.json \
  --reason "按审稿意见改写"
```

如果新文案引入了数字，必须同时在 `evidence` 或 `--evidence-file` 中给出包含该数字的原句；否则 `check` 会报数字无依据，`result.json` 变为 `partial`。不要修改 `evidence` 的页码/章节来“绕过”检查。

### 回退

```bash
python3 /skills/weekly-skill/scripts/academic_slides.py rollback \
  --input /input --work /app/work --output /app/output --version 1
```

版本快照保存在 `/app/work/versions/version_XXX/`，`/app/work/versions/index.json` 记录每次构建/编辑/回退的 deck 哈希、页数、检查结果与变更摘要。`result.json.change_log` 汇总这些记录。

## 输入与输出契约

### 输入

- `/input/case.json`：案例标识、要求、`output_contract`、论文/模板/起始稿/数据文件路径等。`output_contract` 的字段名可能是 `editable_deck`、`pdf_export`、`evidence_map`、`result_json`、`speaker_notes` 等；脚本会读取文件名并在 `result.json` 中保留原字段。
- `/input/task.md`：任务说明，用于提取页数、受众、时长、语言和额外要求。
- 论文/材料：PDF、DOCX、Markdown 或 TXT；PDF 优先读取文本层，扫描页可尝试 OCR。
- 模板/起始稿：PPTX。若同时提供，默认使用起始稿改编并保留其母版/版式；加 `--mode template` 可强制只按模板新建，`--mode edit` 强制适配起始稿。
- 数据文件：显式 CSV/TSV/JSON/XLSX，可用于重绘图表；不会从位图图表取数。

### 输出

`/app/output/result.json` 必须存在，并包含：

- `case_id`、`input_id`、`status`（`in_progress`/`complete`/`partial`/`failed`）；
- `output_contract`（原始对象）及其顶层字段；
- `primary_result`：实际 PPTX、PDF、PNG 预览目录、证据映射、讲稿、页数、检查与渲染状态；
- `slides`：逐页 `no`/`role`/`layout`/`title`/`claim`/`bullets`/`evidence`/`figures`/`tables`/`charts`/`visuals`/`exhibits`/`template_rule`/`acceptance`/`notes`/`uncertainty`；
- `template_rule_map`、`font_color_layout_mapping`：逐页模板版式、占位符、字体/配色/字号模板值→应用值；
- `page_audit`：逐页六要素检查（主线、页结构、图表引用、讲解逻辑、模板约束、导出渲染）及 `elements` 明细；
- `verification`：`blocking`/`advisory`/`information` 阻断与咨询分层；
- `edit_log`：局部编辑事件、preserved/edited/created 页、touched parts、versions/diff、来源保持结论；
- `gain`：同运行确定性结构代理（`kind="same_run_structural_proxy"`、`official=false`，非平台基础 Agent 对照）；
- `requirements`、`coverage`、`constraint_audit`、`contract_coverage`、`page_gold_standard`、`consistency_scan`、`status_reasons`；
- `sources`：输入文件角色、路径与 sha256；
- `template`、`render`、`checks`、`build`、`versions`、`change_log`、`changelog`、`uncertainty`、`limitations`。

除 `result.json` 外，按 `output_contract` 文件名输出：可编辑 PPTX、PDF、逐页 PNG 预览、`evidence_map.json`、`speaker_notes.md`；同时生成 `result_full.json`（调试面）、`gain_report.json`、`page_gold_standard.json`、`consistency_scan.json`、`verification.json`。如契约未指定名称，使用 `deck.pptx`/`deck.pdf` 等默认名。

## 页面与叙事规则

默认页序按页数自动选择，覆盖：标题、背景与问题、目标/方法、结果、讨论、局限、结论。核心规则：

- 每页只承担一个主张；标题用短名词短语，`claim` 用完整句并显示在页面上；
- `background` 先给一般背景再给缺口；`question` 先选 gap 句，再用 objective 补足；
- `methods` 从 Methods 章节选句；`results` 从 Results/Abstract 选句并优先保留数字；
- `limitations` 只从局限/讨论句选，不把局限句塞进结果页；若原文未单列局限，显式写明“原文未报告更多局限，本页只说明已报告范围与证据边界”；
- `conclusion` 从 Conclusion 选句，不把结果数字句硬当结论；
- 同一页不在 claim 和 bullet 中重复同一组数字；`Keywords`、参考文献等元数据不参与内容选句；
- 源文支持时，内容页尽量给出 2–4 条要点和 2–4 条逐字证据；结果页尽量使用 2–4 个 exhibit（原图、原生表、显式数据图表），不要把源文已有图表闲置；
- 讲稿按“承上—本页证据/边界—可能追问”组织，40–600 字/页；中文场景建议约 200–450 字，英文约 250–500 字，不复制要点；
- 默认 8–10 页；若案例固定页数，以契约为准。上述丰度是规划目标，不是硬失败门槛；源文没有材料时不编造。

`plan.json` 的 `layout_hint` 为 `title`/`content`/`figure`；`build` 会按模板可用版式选择标题页、正文页和图表页。页脚显示来源页码/章节，右下角显示页码，演讲备注写入每页的 notes。

## 图表与数据

- 论文原始图/表：从 PDF 按图注区域裁剪，保持原比例插入到图片占位符或正文分栏，保留完整图注；`data_extracted` 为 `false` 时只作为原图引用，不把图中读数当数据。
- 可编辑原生表：PDF 文本层表格网格可提取时，`kind="table"` 会渲染为 PowerPoint 原生表格，保留 `data_csv`、行列数与图注；它是可编辑结构，不是图片。合并单元格需人工复核。
- 可重绘图表：case 中显式提供的 CSV/TSV/JSON/XLSX 会自动生成图表候选并绑定到结果页；`charts.py` 记录 `data_file`、`data_sha256`、列名与行数。仅当显式数据存在时重绘，绝不把位图读数转成 CSV。
- 每个结果页可放至多 2 个 exhibit（原图/原生表/图表），宽区域自动并排、窄区域上下排列；剩余 exhibit 继续分配到其他结果页，避免闲置。
- 没有图或图片缺失：不生成占位图或假曲线；在 `uncertainty` 中记录并在相应页使用文字/边界说明。

## 模板、字体与渲染

- 模板分析记录幻灯片尺寸、母版/版式占位符几何、主题字体/配色、样例字号、页脚与页码样式；成稿保留母版与主题 XML，并比较哈希。
- 占位符继承 0×0 几何时，从母版回填；标题与正文重叠时，将正文下移并保留宽度；图表页优先使用模板图片占位符，找不到时才分栏。
- LibreOffice 用于真实导出 PDF；PyMuPDF 逐页渲染 PNG 并提取文本/图片边界，检查空白页、越界、字体名称与页数。
- 字体缺失会产生警告而不是伪造字体：模板主题/东亚字体在目标环境不可用时，保留原字体名并记录 `warnings`，同时检查预览页的可读性。需要指定 LibreOffice 时设置 `LIBREOFFICE_BIN`（或 `SOFFICE_BIN`）以及 `LIBREOFFICE_HOME`。

## 异常处理与限制

| 情况 | 行为 |
| --- | --- |
| 缺论文或无法解析 | 生成 `SOURCE_INSUFFICIENT` 占位页并在 `uncertainty` 说明；状态 `partial`，不编造内容 |
| 扫描/低文本 PDF | 尝试 OCR；在 `uncertainty` 标明 OCR 页，数字仍需人工复核 |
| 缺模板 | 生成 16:9 回退模板并记录 `template_generated`；不声称使用了组织方模板 |
| 起始稿缺页/多页 | 按计划补齐或删除页面；保留母版/版式；记录 `removed_slides` |
| 图片缺失/无法裁剪 | 不放置假图；记录 `warnings`/`uncertainty` |
| 数字在证据中找不到 | `check` 报错；不自动改写数字；状态 `partial`，回到 `plan.json` 修正证据 |
| 模板母版/主题变化 | `check` 报模板完整性错误；不要交付为 `complete` |
| 渲染/导出失败 | `render_ok=false`；保留已生成的 PPTX 并写 `partial`，查看 `run.log` |
| 页数超限/不足 | 按 `plan.json` 截断或补边界页；不伪造结果页 |

已知边界：本 Skill 不重新执行论文实验，不把图表位图数字化，不做文献综述或论文写作，也不替代研究者的科学判断。`result.json` 的检查只证明结构、证据引用、数字出现与渲染层面的一致性，不证明论文结论本身正确。

## 依赖与环境

运行需要 Python 3.10+，以及：`python-pptx`、`PyMuPDF`（`pymupdf`/`fitz`）、`Pillow`、`lxml`、`matplotlib`；可选 `pandas`（XLSX 重绘）、`python-docx`（DOCX 论文）、`tesseract`（OCR）、LibreOffice（PDF 导出）。依赖缺失时先检查：

```bash
python3 -c "import pptx, fitz, PIL, lxml, matplotlib; print('ok')"
```

本 Skill 不在运行时安装系统软件，也不写入任何账号凭证。模板、版式、图表数据和原始论文的 sha256 记录在 `result.json.sources` 与 `evidence_map.json` 中。

## 资源导航

- `references/usage.md`：完整命令、参数、退出码、环境变量与契约示例；
- `references/method_and_checks.md`：证据抽取、选句、模板槽位、图表绑定、局部编辑与检查规则；
- `references/failure_and_limits.md`：失败情形、状态判定、已知限制与复核清单；
- `examples/minimal_case/`：纯文本最小输入示例（合成示例，不是正式案例）；
- `examples/example_output.md`：示意输出与运行说明（明确标注为示例）；
- `scripts/academic_slides.py`：CLI 入口；`scripts/academic_slides/selftest.py` 可生成合成英文案例并跑完整自测。
