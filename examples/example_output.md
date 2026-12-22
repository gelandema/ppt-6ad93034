# 最小调用示例（示意输出，非正式案例）

> **说明**：本目录下的 `minimal_case/` 是合成的纯文本输入，用于展示 Skill 的接口与完整流程；下面的结果来自该合成输入的实际运行，仅作**示意**，不是组织方固定案例答案，也不是平台评分结果。

## 1. 输入

```text
examples/minimal_case/
├── case.json     # 5 页英文组会汇报；输出 slides.pptx / slides.pdf / evidence_map.json / result.json / speaker_notes.md
├── task.md       # 任务说明
└── paper.md      # 合成论文，含 Abstract/Introduction/Methods/Results/Discussion/Conclusion
```

没有提供 PPTX 模板，Skill 会生成一个 16:9 回退模板，并在 `uncertainty` 中记录 `template_generated`；正式案例通常提供模板或起始稿。

## 2. 调用

```bash
python3 /skills/weekly-skill/scripts/academic_slides.py run \
  --input /skills/weekly-skill/examples/minimal_case \
  --work /app/work/minimal_example \
  --output /app/output/minimal_example
```

## 3. 示意输出（节选）

```json
{
  "case_id": "example-minimal-5-slide",
  "status": "complete",
  "primary_result": {
    "editable_deck": "/app/output/minimal_example/slides.pptx",
    "pdf_export": "/app/output/minimal_example/slides.pdf",
    "previews_dir": "/app/output/minimal_example/previews",
    "preview_count": 5,
    "evidence_map": "/app/output/minimal_example/evidence_map.json",
    "speaker_notes": "/app/output/minimal_example/speaker_notes.md",
    "slide_count": 5,
    "checks_passed": true,
    "render_ok": true
  },
  "output_contract": {
    "editable_deck": "slides.pptx",
    "pdf_export": "slides.pdf",
    "evidence_map": "evidence_map.json",
    "result_json": "result.json",
    "speaker_notes": "speaker_notes.md",
    "slide_count": 5
  },
  "slides": [
    {
      "index": 1,
      "role": "title",
      "title": "Evidence-Anchored Slides from a Short Markdown Paper",
      "claim": "Academic talks often lose the link between a slide claim and the paper page that supports it.",
      "bullets": [],
      "evidence": [
        {
          "source": "paper",
          "page": null,
          "section": "Title/Abstract",
          "anchor": null,
          "quote": "Academic talks often lose the link between a slide claim and the paper page that supports it.",
          "supports": "title"
        }
      ]
    },
    {
      "index": 4,
      "role": "results",
      "title": "Key result",
      "claim": "In a synthetic check with 40 papers, the workflow retained 92.5% of numeric statements in the cited source compared with 78.0% for a paragraph-copy baseline.",
      "bullets": [
        "The median number of manual slide edits decreased from 5 to 2."
      ],
      "evidence": [
        {
          "source": "paper",
          "page": null,
          "section": "Abstract",
          "anchor": null,
          "quote": "In a synthetic check with 40 papers, the workflow retained 92.5% of numeric statements in the cited source compared with 78.0% for a paragraph-copy baseline.",
          "supports": "claim"
        }
      ]
    }
  ],
  "checks": {
    "passed": true,
    "errors": [],
    "warnings": [
      "Some expected fonts were not visible by name in the exported PDF: ['SimHei']. Inspect previews and font embedding."
    ]
  }
}
```

`page` 为 `null` 是纯 Markdown 输入的正常情况：该来源没有 PDF 页码，证据仍保留 `section` 与 `quote`；PDF 输入会给出页码。

## 4. 预期产物

```text
/app/output/minimal_example/
├── slides.pptx
├── slides.pdf
├── result.json
├── evidence_map.json
├── speaker_notes.md
└── previews/slide_01.png ... slide_05.png
```

在本地合成自测中，该示例的 `checks.passed` 为 `true`，5 页均生成 PPTX 与 PDF 预览；`result.json` 中 `template_generated` 会提示未使用组织方模板。正式案例请以平台输入和实际 `result.json` 为准。
