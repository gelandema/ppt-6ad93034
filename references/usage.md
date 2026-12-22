# 使用与接口说明

本文件是 `SKILL.md` 的展开版，面向需要独立调用、集成或复核的 Agent/研究者。

## 1. 运行环境与安装

Skill 目录结构（安装后位于 `/skills/weekly-skill`）：

```text
SKILL.md
scripts/academic_slides.py
scripts/academic_slides/{cli,inputs,extract,plan,template,charts,deck,render,selftest,util}.py
references/
examples/minimal_case/
```

运行依赖：

- Python 3.10+（Linux 使用 `python3`，Windows 使用 `python`）；
- `python-pptx>=1.0`、`PyMuPDF`（`pymupdf` 或 `fitz`）、`Pillow`、`lxml`、`matplotlib`；
- 可选：`pandas`（读取 XLSX 重绘数据）、`python-docx`（DOCX 输入）、`tesseract`（OCR）、LibreOffice（PPTX→PDF）。

本 Skill 不安装系统软件。LibreOffice 按以下顺序查找：

1. 环境变量 `LIBREOFFICE_BIN` / `SOFFICE_BIN` 指向可执行文件；
2. 环境变量 `LIBREOFFICE_HOME` / `LIBREOFFICE_PATH` 下的 `program/soffice` 等；
3. `PATH` 中的 `soffice` / `libreoffice`；
4. 各平台标准安装位置（`/usr/bin`、`/opt/libreoffice/program`、`/Applications/LibreOffice.app`、Windows `Program Files`）。

Linux 示例：

```bash
export LIBREOFFICE_BIN=/usr/bin/libreoffice
python3 /skills/weekly-skill/scripts/academic_slides.py run \
  --input /input --work /app/work --output /app/output
```

## 2. 命令速查

所有子命令都接受：

```text
--input PATH   # 输入目录或 case.json；默认 /input（不存在时 ./input）
--work PATH    # 工作目录；默认 /app/work（不存在时 ./work）
--output PATH  # 最终输出目录；默认 /app/output（不存在时 ./output）
```

| 命令 | 作用 | 主要产物 |
| --- | --- | --- |
| `inspect` | 发现输入、识别论文/模板/起始稿/契约 | 标准输出 JSON |
| `prepare` | 抽取论文证据、分析模板、生成计划与讲稿 | `paper.json`、`analysis.json`、`template_profile.json`、`plan.json`、`evidence_map.json`、`speaker_notes.md` |
| `build` | 按计划构建 PPTX，默认同时渲染与检查 | `current/deck.pptx`、`current/deck.pdf`、`current/previews/`、`checks.json` |
| `render` | 对当前 PPTX 重新导出 PDF/PNG | `render_report.json` |
| `check` | 独立检查页数、讲稿、证据、数字、模板、渲染 | `checks.json` |
| `finalize` | 复制契约命名的产物并写 `result.json` | `output/result.json` 等 |
| `run` | `prepare → build → render → check → finalize` | 完整交付包 |
| `edit` | 局部编辑一页并验证其他页不变 | 新版本、更新后的 `plan.json`/`result.json` |
| `rollback` | 回退到某个版本并重新检查 | 新版本 |
| `selftest` | 生成合成英文案例并跑全链路、局部编辑、回滚 | `work/selftest_*`、`output/selftest_output/` |

### 常用参数

```text
build --plan PATH          指定 plan.json
build --mode auto|template|edit
build --no-render          仅构建，不导出 PDF/PNG
render --pptx PATH --pdf-name NAME
check --plan PATH --pptx PATH
run --plan PATH --mode auto|template|edit
edit --slide N
edit --title TEXT --subtitle TEXT --claim TEXT --bullet TEXT --notes TEXT
edit --patch-file JSON --evidence-file JSON --figure-json JSON --reason TEXT
rollback --version N
```

`--mode auto` 的判定：输入存在 `starting_deck` 时适配起始稿；否则从 `template` 新建；两者都无时使用回退 16:9 模板。`--mode template` 忽略起始稿，`--mode edit` 强制适配起始稿。

### 退出码

| 退出码 | 含义 |
| --- | --- |
| `0` | 命令完成；对 `run`/`check`/`edit`/`rollback` 表示 `checks.passed=true` 且 `status=complete` |
| `1` | 未捕获异常（缺少文件、依赖缺失、无法保存等）；看 `work/run.log` 与 stderr |
| `2` | 部分结果：已生成可打开产物，但 `checks.passed=false` 或 `status=partial`；查看 `checks.errors`/`warnings` |

## 3. 输入契约

### `/input/case.json`

最小字段：

```json
{
  "case_id": "case-001",
  "title": "Paper title or task title",
  "requirements": {
    "slide_count": 8,
    "audience": "group meeting",
    "duration_min": 8,
    "language": "zh"
  },
  "output_contract": {
    "editable_deck": "slides.pptx",
    "pdf_export": "slides.pdf",
    "evidence_map": "evidence_map.json",
    "result_json": "result.json",
    "speaker_notes": "speaker_notes.md"
  },
  "paper": "paper.pdf",
  "template": "template.pptx",
  "starting_deck": "starting_deck.pptx"
}
```

字段说明：

- `paper`/`template`/`starting_deck` 可以是字符串、相对路径、对象或列表；脚本会解析并在目录内查找。没有 `case.json` 时会根据文件名和目录内容发现论文/模板/起始稿。
- `requirements` 可从 `requirements`、`constraints`、`output_constraints` 或 `task` 对象读取；`slide_count` 由 case 字段或 `task.md` 中“N 页/N slides”提取。
- `output_contract` 原样写入 `result.json.output_contract`，其顶层字段也展开到 `result.json` 顶层；可识别的 `.pptx`/`.pdf`/`.json`/`.md` 文件名会用于最终产物命名。
- `data_files`/`data` 可列出显式 CSV/TSV/JSON/XLSX；图表重绘必须引用这些文件。

### 输入文件角色

| 角色 | 支持格式 | 处理 |
| --- | --- | --- |
| 论文/材料 | PDF、DOCX、Markdown、TXT、TeX、RTF、HTML | PDF 读文本层与图注，必要时 OCR；Markdown/TXT 按标题分节 |
| 模板 | PPTX | 读取母版、版式、占位符、主题字体/配色、页脚 |
| 起始稿 | PPTX | 保留母版/版式，替换占位符内容，移除旧的大图与旧证据页脚 |
| 数据 | CSV、TSV、JSON、XLSX | 仅在计划显式绑定 `data_file` 时重绘；记录 sha256 |

## 4. 输出契约

最终 `/app/output`（或 `--output`）包含：

```text
result.json                  # 必需；结构化结果
result_full.json             # 调试面：含 build/render/checks/analysis 细节
gain_report.json             # 与 result.gain 相同的独立聚合
page_gold_standard.json      # 逐页验收/审计基准摘要
consistency_scan.json        # 跨页一致性扫描摘要
verification.json            # 阻断/咨询分层结果
slides.pptx                  # 契约指定的可编辑演示稿（默认 deck.pptx）
slides.pdf                   # 真实导出 PDF（默认 deck.pdf）
previews/slide_01.png ...    # 逐页渲染预览
evidence_map.json            # 逐页证据映射
speaker_notes.md             # 逐页讲稿/备注
```

`do_run` 和 `do_prepare` 会先写一个 `status="in_progress"` 的合法骨架，再执行较重的构建/渲染；即使中途因预算中断，`result.json` 仍可解析。正常结束后骨架会被 `complete`/`partial`/`failed` 替换。

`result.json` 关键字段：

```json
{
  "schema_version": "academic-slides-result/2.0",
  "case_id": "case-001",
  "status": "complete",
  "primary_result": {
    "editable_deck": "/app/output/slides.pptx",
    "pdf_export": "/app/output/slides.pdf",
    "previews_dir": "/app/output/previews",
    "preview_count": 8,
    "evidence_map": "/app/output/evidence_map.json",
    "speaker_notes": "/app/output/speaker_notes.md",
    "slide_count": 8,
    "checks_passed": true,
    "render_ok": true
  },
  "output_contract": { "...": "与输入一致" },
  "slides": [
    {
      "index": 5,
      "role": "results",
      "title": "...",
      "claim": "...",
      "bullets": ["..."],
      "evidence": [{"page": 3, "quote": "...", "supports": "claim"}],
      "figures": [],
      "exhibits": [
        {"kind": "figure", "source_type": "original_pdf_crop", "data_extracted": false},
        {"kind": "chart", "source_type": "redrawn_from_explicit_data_table", "data_file": "...csv", "data_sha256": "..."}
      ],
      "template_rule": {"slide": 5, "layout": "..."},
      "page_audit_overall": "pass",
      "acceptance": {"mainline": "pass", "page_structure": "pass", "chart_reference": "pass", "explanation_logic": "pass", "template_constraint": "pass", "export_render": "pass"},
      "notes": "...",
      "uncertainty": []
    }
  ],
  "template_rule_map": [{"slide": 1, "layout": "Title Slide", "placeholders": []}],
  "font_color_layout_mapping": {"theme": {}, "applied": {}},
  "page_audit": [{"slide": 1, "overall": "pass"}],
  "verification": {"blocking": [], "consultative": []},
  "sources": [{"role": "paper", "path": "...", "sha256": "..."}],
  "template": {"slide_width_in": 13.333, "chosen_layouts": {}},
  "render": {"ok": true, "pdf": "...", "pages": 8, "previews": []},
  "checks": {"passed": true, "errors": [], "warnings": []},
  "versions": [],
  "change_log": [],
  "edit_log": {"available": false, "events": [], "edited_slides": [], "preserved_slides": []},
  "gain": {"skill": {"pages": 8, "claims": 8, "bullets": 15, "evidence": 24, "exhibits": 1}, "delta": {}},
  "uncertainty": [],
  "limitations": []
}
```

`status` 判定：

- `in_progress`：结果骨架已写入，构建尚未结束；
- `complete`：PPTX 存在、PDF 存在、`checks.passed=true`；
- `partial`：PPTX 存在，但 PDF 缺失或检查失败/有错误；
- `failed`：PPTX 未生成。

`partial` 不等于失败不可用：已生成的 PPTX/PDF 仍保留供人工修正；先处理 `checks.errors`，再重新 `check`/`finalize`。

## 5. 局部编辑补丁格式

`--patch-file` 是 JSON 对象，可包含：

```json
{
  "title": "string",
  "subtitle": "string",
  "claim": "string",
  "bullets": ["string", "..."],
  "notes": "string",
  "role": "background|approach|methods|results|limitations|conclusion",
  "evidence": [
    {
      "source": "paper",
      "page": 3,
      "section": "Results",
      "anchor": "paragraph 2",
      "quote": "verbatim source sentence",
      "supports": "claim"
    }
  ],
  "figures": [
    {
      "id": "fig1",
      "label": "Figure 1",
      "caption": "Figure 1. ...",
      "page": 3,
      "crop_path": "/app/work/figures/fig_01.png",
      "data_extracted": false,
      "source_type": "original_pdf_crop"
    }
  ]
}
```

规则：

- `bullets` 替换整页要点，不是追加；需要保留的旧要点要一起写入。
- 不传 `evidence` 时保留旧证据；如果新文案改了数字，`check` 很可能报“数字无依据”，此时必须补新证据，不能忽略错误。
- `figures` 的 `crop_path` 必须存在；位图图表的 `data_extracted` 应为 `false`。
- 改一页时 `edit` 会比较编辑前后除目标页外的 `deck_fingerprints`，输出 `other_slides_unchanged`；若为 `false` 会拒绝提升。

## 6. 版本与回退

`/app/work/versions/index.json` 结构：

```json
{
  "schema_version": "academic-slides-versions/1.0",
  "versions": [
    {
      "version": 1,
      "label": "run_full",
      "timestamp": "2026-...Z",
      "change_note": "...",
      "deck_sha256": "...",
      "slide_count": 8,
      "checks_passed": true,
      "change_summary": {}
    }
  ]
}
```

每个版本保存 `deck.pptx`、`deck.pdf`、`previews/`、`plan.json`、`evidence_map.json`、`speaker_notes.md`、`checks.json`、`version.json`。`rollback --version N` 复制该版本并生成一个新版本记录，而不是删除后续版本。

## 7. 自测与复核

```bash
python3 /skills/weekly-skill/scripts/academic_slides.py selftest \
  --work /app/work --output /app/output
```

自测在 `work/selftest_input/` 生成合成英文论文 PDF 与模板，在 `work/selftest_work/` 跑完整链路，再执行单页编辑和回滚；输出位于 `output/selftest_output/`。自测通过标准：8 页、8 张 PNG、PDF 可打开、`checks.passed=true`、`other_slides_unchanged=true`、回滚检查通过。自测不是官方固定案例，不能当作正式测试结果提交。

人工复核建议：

1. 打开 `result.json`，确认 `status`、`case_id`、`output_contract` 和 `checks.errors`；
2. 打开 `previews/slide_*.png` 逐页看版式、标题、主张条、图注是否重叠/截断；
3. 抽查每条 `slides[].evidence[].quote` 与原文页码；
4. 检查 `sources[].sha256` 是否与输入文件一致；
5. 若改过版，查看 `change_log` 与 `versions/index.json`。
