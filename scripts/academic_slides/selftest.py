"""Synthetic self-test for the academic slide pipeline (no prepared case answers)."""

from __future__ import annotations

import json
import shutil
from pathlib import Path
from types import SimpleNamespace
from typing import Any

from .util import ensure_dir, normalize_ws, write_json, write_text, sha256_file


def _make_figure(path: Path) -> None:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    methods = ["Baseline", "Ablation", "Proposed"]
    coverage = [72.4, 79.8, 85.1]
    fig, ax = plt.subplots(figsize=(6.4, 3.8), dpi=180)
    bars = ax.bar(methods, coverage, color=["#8EA9C1", "#4F81BD", "#1F4E79"])
    ax.set_ylabel("Evidence coverage (%)")
    ax.set_ylim(60, 90)
    ax.set_title("Evidence coverage on 120 papers")
    for b, v in zip(bars, coverage):
        ax.text(b.get_x() + b.get_width() / 2, v + 0.7, f"{v:.1f}%", ha="center", fontsize=9)
    for spine in ("top", "right"):
        ax.spines[spine].set_visible(False)
    fig.tight_layout()
    fig.savefig(path, dpi=180, facecolor="white")
    plt.close(fig)


def _make_pdf(path: Path, fig_path: Path) -> None:
    import pymupdf as fitz

    doc = fitz.open()
    # Page 1: title, authors, abstract.
    p = doc.new_page(width=612, height=792)
    y = 72
    p.insert_text((70, y), "Evidence-Anchored Academic Slide Generation: A Controlled Study", fontsize=18, fontname="helv", color=(0, 0, 0))
    y += 26
    p.insert_text((70, y), "A. Researcher, B. Author", fontsize=10, fontname="helv")
    y += 40
    p.insert_text((70, y), "Abstract", fontsize=13, fontname="hebo")
    y += 22
    abstract = (
        "We address the limited reproducibility of academic slide generation. "
        "We propose an evidence-anchored pipeline that maps each slide claim to a source page. "
        "In a controlled study with 120 papers, the pipeline achieved 85.1% evidence coverage compared with 72.4% for the baseline. "
        "The median number of manual slide edits decreased from 6 to 2."
    )
    p.insert_textbox(fitz.Rect(70, y, 540, y + 150), abstract, fontsize=10.5, fontname="helv", lineheight=1.35)
    y += 180
    p.insert_text((70, y), "Keywords: academic presentations; evidence mapping; template constraints; reproducibility", fontsize=9, fontname="helv")

    # Page 2: introduction and methods.
    p = doc.new_page(width=612, height=792)
    y = 72
    p.insert_text((70, y), "1 Introduction", fontsize=14, fontname="hebo")
    y += 22
    intro = (
        "Academic presentations are a frequent translation of a paper into slides. "
        "However, existing tools often fill slides with copied paragraphs and lose traceability. "
        "Numeric claims can drift from the source, and exported layouts may break the supplied template. "
        "Here we develop an evidence-first pipeline that separates page planning, template filling, and export checks."
    )
    p.insert_textbox(fitz.Rect(70, y, 540, y + 140), intro, fontsize=10.5, fontname="helv", lineheight=1.35)
    y += 170
    p.insert_text((70, y), "2 Methods", fontsize=14, fontname="hebo")
    y += 22
    methods = (
        "We extract sentences and figure captions from the PDF text layer. "
        "We retain page numbers and section headings for every extracted item. "
        "We crop original figures without digitizing bitmap values. "
        "We clone the supplied master and layouts and fill only editable placeholders."
    )
    p.insert_textbox(fitz.Rect(70, y, 540, y + 130), methods, fontsize=10.5, fontname="helv", lineheight=1.35)

    # Page 3: results and figure.
    p = doc.new_page(width=612, height=792)
    y = 72
    p.insert_text((70, y), "3 Results", fontsize=14, fontname="hebo")
    y += 22
    results = (
        "Across 120 papers, evidence coverage increased from 72.4% to 85.1%. "
        "The median number of manual slide edits decreased from 6 to 2. "
        "Template violations decreased from 14 to 3. "
        "These gains were observed for experimental, review, and theoretical papers."
    )
    p.insert_textbox(fitz.Rect(70, y, 540, y + 100), results, fontsize=10.5, fontname="helv", lineheight=1.35)
    # Figure above its caption.
    p.insert_image(fitz.Rect(120, 250, 492, 470), filename=str(fig_path))
    p.insert_textbox(fitz.Rect(100, 480, 512, 520), "Figure 1. Evidence coverage increases from 72.4% to 85.1% with the proposed method (n = 120).", fontsize=9, fontname="helv")

    # Page 4: discussion, conclusion, references.
    p = doc.new_page(width=612, height=792)
    y = 72
    p.insert_text((70, y), "4 Discussion", fontsize=14, fontname="hebo")
    y += 22
    disc = (
        "These results suggest that explicit evidence anchors reduce unsupported numeric claims. "
        "The approach is limited to materials with extractable text or available OCR. "
        "Future work should evaluate human editing time in a larger user study."
    )
    p.insert_textbox(fitz.Rect(70, y, 540, y + 100), disc, fontsize=10.5, fontname="helv", lineheight=1.35)
    y += 125
    p.insert_text((70, y), "5 Conclusion", fontsize=14, fontname="hebo")
    y += 22
    concl = (
        "An evidence-anchored workflow improves both traceability and editing efficiency. "
        "The reported gains depend on source quality and template availability."
    )
    p.insert_textbox(fitz.Rect(70, y, 540, y + 70), concl, fontsize=10.5, fontname="helv", lineheight=1.35)
    y += 100
    p.insert_text((70, y), "References", fontsize=13, fontname="hebo")
    y += 20
    p.insert_textbox(fitz.Rect(70, y, 540, y + 50), "[1] Demo, A. Example reference for the synthetic self-test. 2024.", fontsize=8.5, fontname="helv")

    doc.set_metadata({"title": "Evidence-Anchored Academic Slide Generation: A Controlled Study", "author": "A. Researcher, B. Author"})
    doc.save(str(path))
    doc.close()


def _make_template(path: Path) -> None:
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.util import Inches, Pt

    prs = Presentation()
    old_w = float(prs.slide_width)
    new_w = 13.333 * 914400
    new_h = 7.5 * 914400
    prs.slide_width = int(new_w)
    prs.slide_height = int(new_h)
    sx = new_w / old_w
    sy = new_h / (7.5 * 914400)
    for layout in prs.slide_layouts:
        for ph in layout.placeholders:
            try:
                if ph.left is not None:
                    ph.left = int(float(ph.left) * sx)
                if ph.width is not None:
                    ph.width = int(float(ph.width) * sx)
                if ph.top is not None:
                    ph.top = int(float(ph.top) * sy)
                if ph.height is not None:
                    ph.height = int(float(ph.height) * sy)
            except Exception:
                pass
    # A small master footer tests footer preservation/detection.
    try:
        box = prs.slide_master.shapes.add_textbox(Inches(0.55), Inches(7.12), Inches(7.0), Inches(0.22))
        tf = box.text_frame
        tf.clear()
        p = tf.paragraphs[0]
        run = p.add_run()
        run.text = "ACADEMIC SEMINAR · SYNTHETIC TEMPLATE"
        run.font.size = Pt(8)
        run.font.color.rgb = RGBColor(0x7F, 0x7F, 0x7F)
    except Exception:
        pass
    prs.save(str(path))


def make_demo_case(case_dir: str | Path) -> Path:
    root = ensure_dir(case_dir)
    fig = root / "source_figure.png"
    _make_figure(fig)
    paper = root / "paper.pdf"
    _make_pdf(paper, fig)
    template = root / "template.pptx"
    _make_template(template)
    # Keep the fixture figure only under the input directory; the hero workflow uses the PDF crop.
    case = {
        "case_id": "selftest-synthetic-demo",
        "input_id": "selftest-synthetic-demo",
        "title": "Synthetic self-test for evidence-anchored academic slides",
        "requirements": {
            "slide_count": 8,
            "audience": "group meeting",
            "duration_min": 8,
            "language": "en",
        },
        "output_contract": {
            "editable_deck": "slides.pptx",
            "pdf_export": "slides.pdf",
            "evidence_map": "evidence_map.json",
            "result_json": "result.json",
            "speaker_notes": "speaker_notes.md",
            "slide_count": 8,
        },
        "paper": "paper.pdf",
        "template": "template.pptx",
    }
    write_json(root / "case.json", case)
    task = (
        "# Synthetic self-test task\n\n"
        "Create an 8-slide English group-meeting presentation from paper.pdf using template.pptx. "
        "Preserve the template's master/layout, keep speaker notes, map each slide claim to a page, "
        "and export an editable PPTX plus PDF preview. This case is a synthetic pipeline test, not an official case.\n"
    )
    write_text(root / "task.md", task)
    return root


def run_selftest(input_path: str | Path, work: str | Path, out: str | Path, logger: Any, case_dir: str | Path | None = None) -> dict[str, Any]:
    from .cli import do_run, do_edit, do_rollback

    work = ensure_dir(work)
    out = ensure_dir(out)
    # Use a dedicated fixture subtree rather than overwriting user inputs.
    fixture_root = Path(case_dir) if case_dir else (work / "selftest_input")
    if fixture_root.exists() and (fixture_root / "case.json").exists():
        case_path = fixture_root
    else:
        case_path = make_demo_case(fixture_root)
    logger.log("selftest_fixture", "Synthetic self-test case generated", path=str(case_path))

    # Use clean selftest work/output dirs to avoid contaminating real runs.
    st_work = ensure_dir(work / "selftest_work")
    st_out = ensure_dir(out / "selftest_output")
    # Snapshot pre-existing names, then run.
    run_res = do_run(case_path, st_work, st_out, logger, mode="auto")
    result = run_res["result"]
    primary = result.get("primary_result", {})
    checks = result.get("checks", {})
    slide_count = primary.get("slide_count")
    preview_count = primary.get("preview_count")

    edit_ok = False
    rollback_ok = False
    edit_error = None
    try:
        args = SimpleNamespace(
            deck=None, slide=3, patch_file=None, title="Updated result title from local edit",
            subtitle=None, claim=None, bullet=None, notes=None, role=None,
            evidence_file=None, figure_json=None, reason="Self-test local edit; only slide 3 should change.",
        )
        edit_res = do_edit(args, case_path, st_work, st_out, logger)
        edit_ok = bool(edit_res["edit"]["diff"].get("other_slides_unchanged")) and bool(edit_res["result"]["checks"].get("passed"))
        rollback_res = do_rollback(SimpleNamespace(version=1), case_path, st_work, st_out, logger)
        rollback_ok = bool(rollback_res["result"]["checks"].get("passed")) and rollback_res["result"]["primary_result"].get("slide_count") == slide_count
    except Exception as exc:
        edit_error = f"{type(exc).__name__}: {exc}"

    ok = bool(
        result.get("status") == "complete"
        and checks.get("passed")
        and slide_count == 8
        and preview_count == 8
        and result.get("page_audit")
        and result.get("template_rule_map")
        and result.get("gain")
        and (st_out / "slides.pptx").exists()
        and (st_out / "slides.pdf").exists()
        and (st_out / "result.json").exists()
    )
    return {
        "ok": ok,
        "status": result.get("status"),
        "checks_passed": checks.get("passed"),
        "slide_count": slide_count,
        "preview_count": preview_count,
        "edit_ok": edit_ok,
        "rollback_ok": rollback_ok,
        "edit_error": edit_error,
        "audit_slides": len(result.get("page_audit") or []),
        "template_rules": len(result.get("template_rule_map") or []),
        "gain_delta": (result.get("gain") or {}).get("delta"),
        "errors": checks.get("errors", []),
        "warnings": checks.get("warnings", [])[:12],
        "outputs": {
            "pptx": str(st_out / "slides.pptx"),
            "pdf": str(st_out / "slides.pdf"),
            "result": str(st_out / "result.json"),
            "previews": str(st_out / "previews"),
        },
        "versions": len((run_res["result"].get("versions") or [])),
    }
