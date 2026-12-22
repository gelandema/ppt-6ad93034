# 提交说明：证据锚定的学术幻灯片生成与局部编辑 Skill

## 好任务

学术汇报不是把论文段落搬进 PPT。研究者需要把论文压缩成一条可讲述的主线，决定每页承担什么角色，保留图表的原始编号和单位，并在多轮修改中维持模板、证据与版本的一致性。现有工具常见三类问题：整段复制导致页面过载；关键数字脱离原文或按印象取整；模板字体、配色、页脚和版式在生成或编辑中被覆盖。

本作品把这个问题处理成一个可复跑的 Skill：输入论文/研究材料和模板或起始稿，输出可编辑 PPTX、真实 PDF、逐页 PNG 预览、页级证据映射、讲稿和版本记录，并支持只修改一页且验证其他页未变。它不替代论文写作或科学判断，而是把“页面主张必须能回到原文”变成可检查的工程约束。

## 好作品

### 怎么用

输入为 `/input/case.json` 与 `/input/task.md`，材料可包含 PDF/DOCX/Markdown/TXT 论文、PPTX 模板、起始稿和显式数据文件。加载 Skill 后一条命令完成全链路：

```bash
python3 /skills/weekly-skill/scripts/academic_slides.py run \
  --input /input --work /app/work --output /app/output
```

需要人工改写计划时，先 `prepare`，修改 `/app/work/plan.json` 的页标题、主张、要点、证据或图表，再 `build`/`check`/`finalize`。局部修改用：

```bash
python3 /skills/weekly-skill/scripts/academic_slides.py edit \
  --input /input --work /app/work --output /app/output \
  --slide 3 --patch-file /app/work/patch_slide3.json \
  --reason "按审阅意见压缩第 3 页"

python3 /skills/weekly-skill/scripts/academic_slides.py rollback \
  --input /input --work /app/work --output /app/output --version 1
```

### 关键流程

1. **结果先行**：读取真实 `case.json`/`task.md` 后立即写 `status="in_progress"` 的 `result.json` 骨架，保留 `case_id` 与全部 `output_contract` 字段；任何中断点交付目录里都有合法 JSON。
2. **证据抽取**：从 PDF 文本层/章节/图注或 Markdown/DOCX 中抽取句子、页码/章节和图像裁剪；位图图表只引用原图，不取数；文本层表格可保留 `data_csv` 并渲染为原生 PowerPoint 表格。
3. **页序与角色规划**：按标题、背景、问题、目标/方法、结果、讨论、局限、结论组织页序；每页有唯一 `claim`，选句按章节与叙事角色约束，并避免数字重复和无依据结论；内容页优先补足 2–4 条要点/证据，结果页最多承载 2 个 exhibit。
4. **模板槽位填充**：读取模板的母版、版式、主题字体/配色、页脚和字号；从母版回填继承几何，修正标题/正文重叠；图表页优先使用模板图片占位符，保留比例与图注；输出逐页 `template_rule_map`、`font_color_layout_mapping`。
5. **证据映射与数字核对**：每页 `claim` 与每条 `bullets` 绑定原文 `quote`、页码或章节；检查数字是否出现在引用证据或对应原文页；输出 `page_audit` 六要素、`verification` 阻断/咨询分层。
6. **渲染与检查**：LibreOffice 真实导出 PDF，PyMuPDF 逐页渲染 PNG，检查页数、空白页、越界、字体可见性、图片比例和模板完整性；单命令默认完成 `prepare→build→render→check→finalize`。
7. **局部编辑与版本**：`edit` 只改指定页，比较编辑前后所有页指纹，要求 `other_slides_unchanged=true`；版本快照、修改原因、preserved/edited 页和回退记录进入 `result.json.edit_log` 与 `change_log`。
8. **结果审计与增益**：`result.json` 内嵌每页标题/主张/要点/讲稿/证据/图表/模板规则/验收；`result_full.json` 保存调试面，`gain_report.json` 给出同运行确定性结构代理（明确不是平台基础 Agent 对照或官方分）。

### 输入输出与适用条件

- 输出契约：`/app/output/result.json` 保留 `case_id`、原始 `output_contract` 及字段、`status`（`in_progress`/`complete`/`partial`/`failed`）、主产物路径、证据映射、来源 sha256、检查结果、版本记录、`uncertainty` 与 `limitations`；同时按契约文件名生成可编辑 PPTX、PDF、逐页 PNG、`evidence_map.json`、`speaker_notes.md`，并附带 `result_full.json`、`gain_report.json`、`page_gold_standard.json`、`consistency_scan.json`。
- 适用：有论文/材料与明确页数/受众/语言要求的组会、seminar、开题/中期、答辩、项目评审汇报；提供模板或起始稿时按模板/起始稿适配。
- 不适用：只写论文/综述、只做科研绘图算法、只修改图片风格而不产出幻灯片的任务。
- 已知边界：不重新计算实验；不把位图数字化；目标语言与原文不同时默认保留原文句子并在 `uncertainty` 提示本地化；模板以自由文本框承载正文的起始稿可能需要人工清理旧文案；字体缺失给出警告并保留字体名。

### 文件导航

- `SKILL.md`：加载入口、调用方式、核心约束、输出契约与异常处理；
- `references/usage.md`：命令、参数、环境变量、退出码、补丁格式与复核清单；
- `references/method_and_checks.md`：抽取、选句、模板槽位、图表绑定、检查与版本方法；
- `references/failure_and_limits.md`：失败情形、状态判定与已知限制；
- `examples/minimal_case/` 与 `examples/example_output.md`：纯文本最小输入与**示意输出**（合成示例，不是正式案例）；
- `scripts/`：Skill 的运行代码与合成自测；不包含预制案例答案或二进制测试输出。

## 好效果

平台固定 3 个案例的正式对照与评分由评估器运行；本提交不包含组织方案例的预生成答案，也不报告或编造平台得分。以下是本机可复现的合成自测证据，均明确标注为自测：

1. **英文 8 页合成案例**：生成 8 页可编辑 PPTX、8 页 PDF/PNG 预览，`checks.passed=true`，`page_audit` 与 `template_rule_map` 覆盖 8/8 页，`gain` 显示 8 条主张、15 条要点、24 条证据、4,625 字讲稿；对第 3 页做标题局部编辑，`other_slides_unchanged=true`，`edit_log` 记录 edited/preserved 页，检查通过；回退到版本 1 后检查通过（见 `scripts/academic_slides/selftest.py`）。
2. **中文 6 页合成案例**：中文标题页、背景/目标/结果/局限/结论页、中文图注与图表均生成；`checks.passed=true`，无空白页/越界；6/6 页 `page_audit` 通过，生成 10 条要点、17 条证据、1 个 exhibit、1,344 字讲稿；验证了中文句子过滤、CJK 空格归并、中文图注标签和 CJK 字体嵌入。
3. **起始稿改编**：把 3 页起始稿改编为 8 页成稿，旧文案被替换，母版/版式保留，`checks.passed=true`；再执行 CLI 单页编辑与回滚，`other_slides_unchanged=true`，`edit_log` 记录版本 2 修改第 3 页、版本 3 回退版本 1，检查通过。
4. **纯文本最小示例**：无模板的 5 页 Markdown 论文案例成功生成回退 16:9 模板、PPTX/PDF/PNG 与证据映射，`checks.passed=true`。
5. **显式数据/富图表合成检查**：给 8 页合成案例补充两个显式 CSV 后，`draft_plan` 自动生成并绑定 2 个 chart；结果页出现原图 + chart 双 exhibit，`data_sha256` 与 `data_file` 写入 `slides[].charts/exhibits`，`checks.passed=true`。另构造一个原生表 plan 条目，PPTX 中生成可编辑 `TABLE` shape（非图片），`native_tables=1`，`checks.passed=true`。

这些自测说明本 Skill 能稳定完成“抽取—规划—填充—渲染—检查—局部编辑—回退”的闭环，并能在无模板、中文、起始稿和纯文本输入下运行；它们不等价于平台固定案例的正式成绩。正式提交结果与可用性由平台在 3 个固定案例上按相同条件运行后判定。

## GitHub 公开作品链接

见根目录 `GITHUB_URL.txt`；提交前已用未携带 GitHub 认证的 HTTP 请求核验仓库页面返回 HTTP 200，并用 `gh repo view` 确认仓库可见性为 `PUBLIC`。
