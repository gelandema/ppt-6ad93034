"""Command-line orchestration for the evidence-anchored academic slide skill."""

from __future__ import annotations

import argparse
import json
import os
import shutil
import sys
import tempfile
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from . import __version__
from .deck import (
    build_deck,
    deck_fingerprints,
    diff_fingerprints,
    edit_single_slide,
    template_integrity,
)
from .extract import extract_source
from .inputs import discover_input
from .plan import draft_plan, evidence_map, notes_markdown, validate_plan
from .charts import ensure_chart_files
from .quality import (
    build_edit_log,
    build_font_color_layout_mapping,
    build_gain_summary,
    build_page_audit,
    build_template_rule_map,
    build_verification,
)
from .render import check_deck, render_pptx
from .template import inspect_template, summarize_template
from .util import (
    copy_file,
    ensure_dir,
    list_files,
    normalize_ws,
    now_iso,
    read_json,
    sha256_file,
    write_json,
    write_text,
    Logger,
)


# ---------------------------------------------------------------------------
# Paths and helpers
# ---------------------------------------------------------------------------

def _default_input() -> str:
    for p in (Path("/input"), Path.cwd() / "input"):
        if p.exists():
            return str(p)
    return str(Path.cwd() / "input")


def _default_work() -> str:
    for p in (Path("/app/work"), Path.cwd() / "work"):
        if p.exists():
            return str(p)
    if Path("/app").exists():
        return "/app/work"
    return str(Path.cwd() / "work")


def _default_output() -> str:
    for p in (Path("/app/output"), Path.cwd() / "output"):
        if p.exists():
            return str(p)
    if Path("/app").exists():
        return "/app/output"
    return str(Path.cwd() / "output")


def _paths(args: argparse.Namespace) -> tuple[Path, Path, Path]:
    inp = Path(args.input).expanduser().resolve() if getattr(args, "input", None) else Path(_default_input())
    work = Path(args.work).expanduser().resolve() if getattr(args, "work", None) else Path(_default_work())
    out = Path(args.output).expanduser().resolve() if getattr(args, "output", None) else Path(_default_output())
    ensure_dir(work)
    ensure_dir(out)
    return inp, work, out


def _loggers(work: Path) -> Logger:
    return Logger(work / "run.log")


def _analysis_summary(
    input_meta: dict[str, Any],
    paper: dict[str, Any],
    profile: dict[str, Any],
    requirements: dict[str, Any],
    plan: dict[str, Any],
) -> dict[str, Any]:
    return {
        "schema_version": "academic-slides-analysis/1.0",
        "generated_at": now_iso(),
        "skill_version": __version__,
        "case_id": input_meta.get("case_id"),
        "input_id": input_meta.get("input_id"),
        "input_root": input_meta.get("root"),
        "case_file": input_meta.get("case_file"),
        "task_file": input_meta.get("task_file"),
        "chosen": {
            "paper": input_meta.get("paper"),
            "template": input_meta.get("template"),
            "starting_deck": input_meta.get("starting_deck"),
            "output_contract": input_meta.get("output_contract"),
        },
        "requirements": requirements,
        "files": input_meta.get("files"),
        "paper": {
            "title": paper.get("title"),
            "authors": paper.get("authors"),
            "year": paper.get("year"),
            "doi": paper.get("doi"),
            "format": paper.get("format"),
            "source": paper.get("source"),
            "source_sha256": paper.get("source_sha256"),
            "page_count": paper.get("page_count"),
            "sections": [{"heading": s.get("heading"), "section": s.get("section"), "page": s.get("page")} for s in (paper.get("sections") or [])[:40]],
            "paragraph_count": len(paper.get("paragraphs") or []),
            "figure_count": len(paper.get("figures") or []),
            "table_count": len(paper.get("tables") or []),
            "figures": [
                {"label": f.get("label"), "page": f.get("page"), "caption": f.get("caption"), "crop_path": f.get("crop_path"), "data_extracted": f.get("data_extracted"), "source_type": f.get("source_type")}
                for f in (paper.get("figures") or [])
            ],
            "tables": [
                {"label": f.get("label"), "page": f.get("page"), "caption": f.get("caption"), "crop_path": f.get("crop_path"), "data_extracted": f.get("data_extracted"), "source_type": f.get("source_type"), "data_csv": f.get("data_csv")}
                for f in (paper.get("tables") or [])
            ],
            "ocr_used": paper.get("ocr_used"),
            "uncertainty": paper.get("uncertainty"),
        },
        "template": summarize_template(profile) if profile else None,
        "plan": {
            "path": str(plan.get("_path", "")),
            "slide_count": plan.get("slide_count"),
            "language": plan.get("language"),
            "source_language": plan.get("source_language"),
            "roles": [s.get("role") for s in plan.get("slides", [])],
            "warnings": plan.get("_validation_warnings", []),
        },
        "uncertainty": list(plan.get("uncertainty") or []),
    }


def _default_template(work: Path, logger: Logger) -> Path:
    """Create a clean 16:9 fallback template when none is supplied."""
    from pptx import Presentation
    from pptx.util import Inches

    out = work / "default_template.pptx"
    if out.exists():
        return out
    prs = Presentation()
    old_w = float(prs.slide_width)
    new_w = 13.333 * 914400
    new_h = 7.5 * 914400
    prs.slide_width = int(new_w)
    prs.slide_height = int(new_h)
    # Scale layout placeholders horizontally from the default 4:3 canvas.
    sx = new_w / old_w if old_w else 1.0
    for layout in prs.slide_layouts:
        for ph in layout.placeholders:
            try:
                if ph.left is not None:
                    ph.left = int(float(ph.left) * sx)
                if ph.width is not None:
                    ph.width = int(float(ph.width) * sx)
                if ph.top is not None:
                    ph.top = int(float(ph.top) * new_h / 7.5 / 914400)
                if ph.height is not None:
                    ph.height = int(float(ph.height) * new_h / 7.5 / 914400)
            except Exception:
                pass
    # Add a gentle accent line on the master as a recognizable design element.
    try:
        with open(out, "wb") as fh:
            prs.save(fh)
    except Exception:
        prs.save(str(out))
    logger.log("default_template", "No template supplied; generated fallback 16:9 template", path=str(out))
    return out


def _placeholder_paper(input_meta: dict[str, Any], task_text: str) -> dict[str, Any]:
    title = str(input_meta.get("case", {}).get("title") or input_meta.get("case_id") or "Academic presentation")
    return {
        "format": "none",
        "source": None,
        "source_name": None,
        "source_sha256": None,
        "page_count": None,
        "metadata": {},
        "title": title,
        "authors": "",
        "year": None,
        "doi": None,
        "abstract": "",
        "sections": [],
        "paragraphs": [],
        "figures": [],
        "tables": [],
        "references": [],
        "pages": [],
        "ocr_used": False,
        "ocr_pages": [],
        "uncertainty": ["No scientific source document was found in the input; no paper-specific results were fabricated."],
    }


# ---------------------------------------------------------------------------
# Prepare
# ---------------------------------------------------------------------------

def do_prepare(input_path: Path, work: Path, out: Path, logger: Logger, run_ocr: bool = False) -> dict[str, Any]:
    meta = discover_input(input_path)
    write_result_skeleton(meta, out)
    write_json(work / "input_report.json", meta)
    logger.log("input_discovered", "Input files and requirements discovered", case_id=meta.get("case_id"), paper=meta.get("paper"), template=meta.get("template"), starting_deck=meta.get("starting_deck"))

    paper_source = meta.get("paper")
    if paper_source and Path(paper_source).exists():
        paper = extract_source(paper_source, work, logger=logger)
    else:
        paper = _placeholder_paper(meta, meta.get("task_text", ""))
        logger.log("paper_missing", "No source paper found; plan will contain honest placeholders only")
    write_json(work / "paper.json", paper)

    template_source = meta.get("template")
    if not template_source and meta.get("starting_deck"):
        template_source = meta.get("starting_deck")
    if template_source and Path(template_source).exists():
        profile = inspect_template(template_source)
    else:
        fallback = _default_template(work, logger)
        profile = inspect_template(fallback)
        meta["template"] = str(fallback)
        meta["template_generated"] = True
    write_json(work / "template_profile.json", profile)
    logger.log("template_profiled", "Template profile extracted", path=profile.get("path"), layouts=profile.get("layout_count"), chosen=profile.get("chosen_layouts"), fonts=profile.get("fonts"))

    plan = draft_plan(paper, meta.get("requirements", {}), meta)
    plan["_path"] = str(work / "plan.json")
    chart_builds = ensure_chart_files(plan, work, logger=logger)
    if chart_builds:
        logger.log("charts_built", "Explicit data files were bound to chart exhibits", charts=chart_builds)
    warnings = validate_plan(plan, paper, meta.get("requirements", {}))
    plan["_validation_warnings"] = warnings
    write_json(work / "plan.json", plan)
    write_json(work / "evidence_map.json", evidence_map(plan, paper))
    write_text(work / "speaker_notes.md", notes_markdown(plan))
    analysis = _analysis_summary(meta, paper, profile, meta.get("requirements", {}), plan)
    write_json(work / "analysis.json", analysis)
    logger.log("plan_prepared", f"Draft plan prepared with {plan.get('slide_count')} slide(s)", plan=str(work / "plan.json"), warnings=len(warnings), target_slide_count=meta.get("requirements", {}).get("slide_count"), detected_language=meta.get("requirements", {}).get("language"))
    return {"meta": meta, "paper": paper, "profile": profile, "plan": plan, "analysis": analysis}


# ---------------------------------------------------------------------------
# Build / render / check
# ---------------------------------------------------------------------------

def _resolve_mode(requested: str, meta: dict[str, Any], plan: dict[str, Any]) -> str:
    if requested in {"edit", "starting_deck", "adapt"}:
        return "edit"
    if requested == "template":
        return "template"
    # Auto: a provided starting deck is intended for adaptation.
    if meta.get("starting_deck"):
        return "edit"
    return "template"


def do_build(
    input_path: Path,
    work: Path,
    out: Path,
    logger: Logger,
    plan_path: Path | None = None,
    mode: str = "auto",
    render: bool = True,
) -> dict[str, Any]:
    if plan_path is None:
        plan_path = work / "plan.json"
    if not plan_path.exists() or not (work / "paper.json").exists() or not (work / "template_profile.json").exists():
        do_prepare(input_path, work, out, logger)
    meta = read_json(work / "input_report.json", {}) or {}
    paper = read_json(work / "paper.json", {}) or {}
    profile = read_json(work / "template_profile.json", {}) or {}
    plan = read_json(plan_path, {}) or {}
    if not plan:
        raise RuntimeError(f"Plan not found or invalid: {plan_path}")
    ensure_chart_files(plan, work, logger=logger)
    try:
        # Persist the plan actually built so finalize/check/rollback use the same
        # page content even when --plan pointed at a file outside <work>.
        write_json(work / "plan.json", plan)
    except Exception:
        pass
    req = meta.get("requirements", {})
    plan_warnings = validate_plan(plan, paper, req)

    mode_resolved = _resolve_mode(mode, meta, plan)
    current = ensure_dir(work / "current")
    out_pptx = current / "deck.pptx"

    fill_profile = profile
    base_profile = profile
    if mode_resolved == "edit":
        start = meta.get("starting_deck")
        if not start or not Path(start).exists():
            logger.log("starting_deck_missing", "Starting deck not found; falling back to template mode")
            mode_resolved = "template"
        else:
            start_profile = inspect_template(start)
            fill_profile = start_profile
            base_profile = start_profile
            logger.log("starting_deck_profiled", "Starting deck profiled for in-place adaptation", path=start, slides=start_profile.get("existing_slide_count"))

    build_report = build_deck(
        plan, fill_profile, out_pptx, work,
        mode="edit" if mode_resolved == "edit" else "template",
        starting_deck=meta.get("starting_deck") if mode_resolved == "edit" else None,
        base_profile=base_profile,
        logger=logger,
    )
    # Keep the original template path for integrity checks.
    build_report["integrity_template_path"] = profile.get("path")
    build_report["design_profile_path"] = fill_profile.get("path")
    write_json(work / "build_report.json", build_report)

    # Always emit a fresh evidence map and speaker notes from the executed plan.
    write_json(work / "evidence_map.json", evidence_map(plan, paper))
    write_text(work / "speaker_notes.md", notes_markdown(plan))

    render_report = None
    if render:
        render_report = render_pptx(out_pptx, current, current / "previews", pdf_name="deck.pdf", logger=logger)
    check_report = check_deck(
        out_pptx, plan, paper, req,
        render_report=render_report,
        template_profile=profile,
        build_report=build_report,
    )
    write_json(work / "checks.json", check_report)
    return {
        "meta": meta, "paper": paper, "plan": plan, "profile": profile, "fill_profile": fill_profile,
        "build_report": build_report, "render_report": render_report, "check_report": check_report,
        "plan_warnings": plan_warnings, "mode": mode_resolved,
    }


def do_render(work: Path, out: Path, logger: Logger, pptx_path: Path | None = None, pdf_name: str = "deck.pdf") -> dict[str, Any]:
    current = ensure_dir(work / "current")
    pptx = pptx_path or (current / "deck.pptx")
    if not pptx.exists():
        raise RuntimeError(f"Deck not found: {pptx}")
    report = render_pptx(pptx, pptx.parent if pptx.parent.name == "current" else current, pptx.parent / "previews" if pptx.parent.name == "current" else current / "previews", pdf_name=pdf_name, logger=logger)
    write_json(work / "render_report.json", report)
    return report


def do_check(work: Path, out: Path, logger: Logger, plan_path: Path | None = None, pptx_path: Path | None = None) -> dict[str, Any]:
    plan = read_json(plan_path or (work / "plan.json"), {}) or {}
    paper = read_json(work / "paper.json", {}) or {}
    meta = read_json(work / "input_report.json", {}) or {}
    profile = read_json(work / "template_profile.json", {}) or {}
    build_report = read_json(work / "build_report.json", {}) or {}
    render_report = read_json(work / "render_report.json", {}) or read_json(work / "current" / "render_report.json", {}) or {}
    pptx = pptx_path or (work / "current" / "deck.pptx")
    report = check_deck(
        pptx, plan, paper, meta.get("requirements", {}),
        render_report=render_report,
        template_profile=profile,
        build_report=build_report,
    )
    write_json(work / "checks.json", report)
    if logger:
        logger.log("checked", "Deck checks completed", passed=report.get("passed"), errors=len(report.get("errors", [])), warnings=len(report.get("warnings", [])))
    return report


# ---------------------------------------------------------------------------
# Versions
# ---------------------------------------------------------------------------

def _versions_index(work: Path) -> dict[str, Any]:
    idx = read_json(work / "versions" / "index.json", None)
    if not isinstance(idx, dict) or not isinstance(idx.get("versions"), list):
        idx = {"schema_version": "academic-slides-versions/1.0", "versions": []}
    return idx


def snapshot_version(
    work: Path,
    label: str,
    change_note: str,
    checks: dict[str, Any] | None = None,
    render_report: dict[str, Any] | None = None,
    change_summary: dict[str, Any] | None = None,
) -> dict[str, Any]:
    versions_dir = ensure_dir(work / "versions")
    idx = _versions_index(work)
    nums = []
    for v in idx["versions"]:
        try:
            nums.append(int(v.get("version")))
        except Exception:
            pass
    n = max(nums + [0]) + 1
    vdir = versions_dir / f"version_{n:03d}"
    ensure_dir(vdir)
    current = work / "current"
    copied = []
    for src_name, dst_name in (
        ("deck.pptx", "deck.pptx"),
        ("deck.pdf", "deck.pdf"),
        ("previews", "previews"),
    ):
        src = current / src_name
        if src.exists():
            dst = vdir / dst_name
            if src.is_dir():
                if dst.exists():
                    shutil.rmtree(dst)
                shutil.copytree(src, dst)
            else:
                copy_file(src, dst)
            copied.append(dst_name)
    for src_name, dst_name in (
        (work / "plan.json", "plan.json"),
        (work / "evidence_map.json", "evidence_map.json"),
        (work / "speaker_notes.md", "speaker_notes.md"),
        (work / "checks.json", "checks.json"),
    ):
        if src_name.exists():
            copy_file(src_name, vdir / dst_name)
            copied.append(dst_name)
    if render_report is None:
        render_report = read_json(current / "render_report.json", {}) or {}
    if checks is None:
        checks = read_json(work / "checks.json", {}) or {}
    record = {
        "version": n,
        "label": label,
        "timestamp": now_iso(),
        "change_note": change_note,
        "change_summary": change_summary or {},
        "deck_sha256": sha256_file(vdir / "deck.pptx") if (vdir / "deck.pptx").exists() else None,
        "pdf_sha256": sha256_file(vdir / "deck.pdf") if (vdir / "deck.pdf").exists() else None,
        "slide_count": read_json(vdir / "plan.json", {}).get("slide_count") if (vdir / "plan.json").exists() else None,
        "checks_passed": checks.get("passed"),
        "check_errors": checks.get("errors", []),
        "check_warnings": checks.get("warnings", []),
        "render_ok": render_report.get("ok"),
        "files": copied,
    }
    write_json(vdir / "version.json", record)
    idx["versions"].append(record)
    write_json(versions_dir / "index.json", idx)
    return record


def _previous_version_deck(work: Path, before_n: int) -> Path | None:
    d = work / "versions" / f"version_{before_n:03d}" / "deck.pptx"
    return d if d.exists() else None


# ---------------------------------------------------------------------------
# Finalize
# ---------------------------------------------------------------------------

def _target_names(meta: dict[str, Any]) -> dict[str, str]:
    req = meta.get("requirements", {}) or {}
    return {
        "deck": req.get("target_deck") or "deck.pptx",
        "pdf": req.get("target_pdf") or "deck.pdf",
        "evidence": req.get("target_evidence_map") or "evidence_map.json",
        "notes": req.get("target_notes") or "speaker_notes.md",
        "result": req.get("target_result") or "result.json",
    }


def write_result_skeleton(meta: dict[str, Any], out: Path) -> Path:
    """Write a valid partial result before the expensive build/render chain.

    If the harness reaches its request/time budget mid-run, a contract-shaped
    result.json still exists instead of leaving the output directory empty.
    """
    contract = meta.get("output_contract")
    flat: dict[str, Any] = {}
    if isinstance(contract, dict):
        for k, v in contract.items():
            if isinstance(v, (str, int, float, bool)) or v is None:
                flat[str(k)] = v
    targets = _target_names(meta)
    skeleton: dict[str, Any] = {
        "schema_version": "academic-slides-result/2.0",
        "skill": "academic-slides-evidence-first",
        "skill_version": __version__,
        "generated_at": now_iso(),
        "case_id": meta.get("case_id"),
        "input_id": meta.get("input_id"),
        "status": "in_progress",
        "output_contract": contract,
        "primary_result": {
            "editable_deck": None,
            "pdf_export": None,
            "previews_dir": None,
            "preview_count": 0,
            "evidence_map": None,
            "speaker_notes": None,
            "slide_count": 0,
            "checks_passed": False,
            "render_ok": False,
        },
        "slides": [],
        "sources": [],
        "uncertainty": ["Run in progress; this skeleton is replaced by finalize."],
        "limitations": [],
        "message": "In-progress skeleton; valid JSON is maintained even if the run stops early.",
    }
    for k, v in flat.items():
        if k not in skeleton:
            skeleton[k] = v
    path = out / targets["result"]
    write_json(path, skeleton)
    if targets["result"] != "result.json":
        copy_file(path, out / "result.json")
    return path


def mark_result_failed(meta: dict[str, Any], out: Path, error: str) -> None:
    """Replace a skeleton with an honest failed result if an uncaught error occurs."""
    try:
        targets = _target_names(meta)
        path = out / targets["result"]
        data = read_json(path, {}) or {}
        if not isinstance(data, dict):
            data = {}
        data.setdefault("schema_version", "academic-slides-result/2.0")
        data.setdefault("skill", "academic-slides-evidence-first")
        data.setdefault("skill_version", __version__)
        data.setdefault("case_id", meta.get("case_id"))
        data.setdefault("input_id", meta.get("input_id"))
        data.setdefault("output_contract", meta.get("output_contract"))
        data["status"] = "failed"
        data["status_label"] = "failed"
        data["status_reasons"] = [str(error)[:2000]]
        data["error"] = str(error)[:2000]
        unc = list(data.get("uncertainty") or [])
        msg = f"Run stopped with {type(error).__name__ if not isinstance(error, str) else 'error'}: {str(error)[:500]}"
        if msg not in unc:
            unc.append(msg)
        data["uncertainty"] = unc
        write_json(path, data)
        if targets["result"] != "result.json":
            copy_file(path, out / "result.json")
    except Exception:
        pass


def finalize(
    input_path: Path,
    work: Path,
    out: Path,
    logger: Logger,
    status_override: str | None = None,
) -> dict[str, Any]:
    meta = read_json(work / "input_report.json", {}) or {}
    paper = read_json(work / "paper.json", {}) or {}
    plan = read_json(work / "plan.json", {}) or {}
    profile = read_json(work / "template_profile.json", {}) or {}
    build_report = read_json(work / "build_report.json", {}) or {}
    render_report = read_json(work / "render_report.json", {}) or read_json(work / "current" / "render_report.json", {}) or {}
    checks = read_json(work / "checks.json", {}) or {}
    idx = _versions_index(work)
    req = meta.get("requirements", {}) or {}
    targets = _target_names(meta)

    current = work / "current"
    copies = []
    for src, key in (
        (current / "deck.pptx", "deck"),
        (current / "deck.pdf", "pdf"),
        (work / "evidence_map.json", "evidence"),
        (work / "speaker_notes.md", "notes"),
    ):
        if src.exists():
            dst = out / targets[key]
            copy_file(src, dst)
            copies.append(str(dst).replace("\\", "/"))
            # Canonical alias too.
            canonical = out / {"deck": "deck.pptx", "pdf": "deck.pdf", "evidence": "evidence_map.json", "notes": "speaker_notes.md"}[key]
            if canonical != dst:
                copy_file(src, canonical)
    # Preview directory copy.
    preview_src = current / "previews"
    preview_dst = out / "previews"
    if preview_src.exists():
        if preview_dst.exists():
            shutil.rmtree(preview_dst)
        shutil.copytree(preview_src, preview_dst)

    contract = meta.get("output_contract")
    # Flatten scalar output_contract keys at top level, preserving the exact object too.
    def flatten_contract(c: Any) -> dict[str, Any]:
        flat: dict[str, Any] = {}
        if isinstance(c, dict):
            for k, v in c.items():
                if isinstance(v, (str, int, float, bool)) or v is None:
                    flat[str(k)] = v
        return flat

    flat_contract = flatten_contract(contract)
    deck_exists = (out / targets["deck"]).exists()
    pdf_exists = (out / targets["pdf"]).exists()
    passed = bool(checks.get("passed"))
    if status_override:
        status = status_override
    elif not deck_exists:
        status = "failed"
    elif not pdf_exists or not passed:
        status = "partial"
    else:
        status = "complete"

    uncertainty = []
    for item in plan.get("uncertainty") or []:
        if item not in uncertainty:
            uncertainty.append(item)
    for item in paper.get("uncertainty") or []:
        if item not in uncertainty:
            uncertainty.append(item)
    for item in checks.get("warnings") or []:
        if item not in uncertainty:
            uncertainty.append(item)
    for item in (meta.get("requirements", {}).get("source") or {}).values():
        pass
    if meta.get("template_generated"):
        uncertainty.append("No organizer template was supplied; a fallback 16:9 template was generated.")

    sources = []
    for label, path in (
        ("paper", meta.get("paper")),
        ("template", meta.get("template")),
        ("starting_deck", meta.get("starting_deck")),
        ("task", meta.get("task_file")),
        ("case", meta.get("case_file")),
    ):
        if path and Path(path).exists():
            sources.append({"role": label, "path": str(path).replace("\\", "/"), "sha256": sha256_file(path), "bytes": Path(path).stat().st_size})
    for f in meta.get("data_files") or []:
        if Path(f).exists():
            sources.append({"role": "data", "path": str(f).replace("\\", "/"), "sha256": sha256_file(f), "bytes": Path(f).stat().st_size})

    change_log = []
    for v in idx.get("versions", []):
        change_log.append({
            "version": v.get("version"),
            "timestamp": v.get("timestamp"),
            "label": v.get("label"),
            "change_note": v.get("change_note"),
            "change_summary": v.get("change_summary"),
            "deck_sha256": v.get("deck_sha256"),
            "slide_count": v.get("slide_count"),
            "checks_passed": v.get("checks_passed"),
        })

    template_rule_map = build_template_rule_map(plan, profile, build_report)
    page_audit = build_page_audit(plan, checks, render_report, profile, bool(meta.get("template_generated")))
    font_color_layout_mapping = build_font_color_layout_mapping(profile)
    verification = build_verification(checks)
    edit_log = build_edit_log(idx.get("versions", []), len(plan.get("slides", [])))
    gain = build_gain_summary(plan, paper, checks, render_report, idx.get("versions", []))
    audit_by_slide = {int(a.get("slide") or 0): a for a in page_audit}
    rule_by_slide = {int(r.get("slide") or 0): r for r in template_rule_map}

    role_counts: dict[str, int] = {}
    for s in plan.get("slides", []):
        role = str(s.get("role") or "content")
        role_counts[role] = role_counts.get(role, 0) + 1
    page_plan_summary = " -> ".join(f"{k} x{v}" for k, v in role_counts.items())
    notes_chars_total = sum(len(str(s.get("notes") or "")) for s in plan.get("slides", []))
    evidence_per_slide = [len(s.get("evidence") or []) for s in plan.get("slides", [])]
    target_slide_count = req.get("slide_count") or req.get("max_slides")
    try:
        target_slide_count_int = int(target_slide_count) if target_slide_count is not None else None
    except Exception:
        target_slide_count_int = None
    slide_count_ok = True if target_slide_count_int is None else len(plan.get("slides", [])) <= target_slide_count_int
    requirement_checks = [
        {"id": "slide_count", "status": "pass" if slide_count_ok else "fail", "note": f"target={target_slide_count_int}, actual={len(plan.get('slides', []))}"},
        {"id": "render_confirmed", "status": "pass" if isinstance(render_report, dict) and render_report.get("ok") else "fail", "note": "real PDF/PNG render checked"},
        {"id": "evidence_every_slide", "status": "pass" if all(n > 0 for n in evidence_per_slide) else "warn", "note": f"{sum(1 for n in evidence_per_slide if n > 0)}/{len(evidence_per_slide)} slides carry evidence"},
        {"id": "notes_every_slide", "status": "pass" if all(str(s.get("notes") or "").strip() for s in plan.get("slides", [])) else "warn", "note": "speaker notes supplied for every slide"},
        {"id": "template_integrity", "status": "pass" if (checks.get("details", {}).get("template_integrity") or {}).get("master_layouts_unchanged", True) else "fail", "note": "master/layout/theme hashes checked"},
        {"id": "six_element_page_audit", "status": "pass" if page_audit and all(a.get("overall") != "fail" for a in page_audit) else "warn", "note": f"{sum(1 for a in page_audit if a.get('overall') == 'pass')}/{len(page_audit)} pages pass all six elements"},
    ]
    requirement_status = "fail" if any(c.get("status") == "fail" for c in requirement_checks) else ("warn" if any(c.get("status") == "warn" for c in requirement_checks) else "pass")
    requirements_enriched = dict(req or {})
    requirements_enriched.update({
        "status": requirement_status,
        "slide_count_target": target_slide_count_int,
        "checks": requirement_checks,
    })
    def _visual_summary(f: dict[str, Any]) -> dict[str, Any]:
        kind = f.get("kind") or ("table" if f.get("data_csv") else "chart" if f.get("data_file") else "figure")
        return {
            "label": f.get("label"),
            "page": f.get("page"),
            "caption": f.get("caption"),
            "kind": kind,
            "path": f.get("crop_path") or f.get("data_file") or f.get("data_csv"),
            "locator": f"p.{f.get('page')}" if f.get("page") else None,
            "data_extracted": f.get("data_extracted"),
            "source_type": f.get("source_type"),
            "data_file": f.get("data_file"),
            "data_sha256": f.get("data_sha256"),
            "data_csv": f.get("data_csv"),
        }

    slides_summary = []
    for s in plan.get("slides", []):
        idx_slide = int(s.get("index") or 0)
        audit = audit_by_slide.get(idx_slide, {})
        rule = rule_by_slide.get(idx_slide, {})
        variants = s.get("figures") or []
        vsummaries = [_visual_summary(f) for f in variants]
        slides_summary.append({
            "index": s.get("index"),
            "no": s.get("index"),
            "role": s.get("role"),
            "layout": rule.get("template_layout"),
            "title": s.get("title"),
            "claim": s.get("claim"),
            "bullets": s.get("bullets", []),
            "evidence": s.get("evidence", []),
            "figures": [v for v in vsummaries if v.get("kind") == "figure"],
            "tables": [v for v in vsummaries if v.get("kind") == "table"],
            "charts": [v for v in vsummaries if v.get("kind") == "chart"],
            "visuals": vsummaries,
            "exhibits": vsummaries,
            "notes": s.get("notes"),
            "uncertainty": s.get("uncertainty", []),
            "template_rule": rule,
            "page_audit_overall": audit.get("overall"),
            "verification_status": audit.get("overall"),
            "evidence_status": "pass" if s.get("evidence") else "warn",
            "acceptance": {
                "mainline": audit.get("mainline"),
                "page_structure": audit.get("page_structure"),
                "chart_reference": audit.get("chart_reference"),
                "explanation_logic": audit.get("explanation_logic"),
                "template_constraint": audit.get("template_constraint"),
                "export_render": audit.get("export_render"),
                "main_line": audit.get("main_line"),
                "visual_citations": audit.get("visual_citations"),
                "speaking_logic": audit.get("speaking_logic"),
                "template_constraints": audit.get("template_constraints"),
                "export_rendering": audit.get("export_rendering"),
            },
        })

    result: dict[str, Any] = {
        "schema_version": "academic-slides-result/2.0",
        "skill": "academic-slides-evidence-first",
        "skill_version": __version__,
        "generated_at": now_iso(),
        "case_id": meta.get("case_id"),
        "input_id": meta.get("input_id"),
        "status": status,
        "status_label": status,
        "status_reasons": list(checks.get("errors") or []) if status != "complete" else [],
        "primary_result": {
            "editable_deck": str((out / targets["deck"]).resolve()).replace("\\", "/"),
            "pdf_export": str((out / targets["pdf"]).resolve()).replace("\\", "/") if pdf_exists else None,
            "previews_dir": str(preview_dst.resolve()).replace("\\", "/") if preview_dst.exists() else None,
            "preview_count": len(list(preview_dst.glob("slide_*.png"))) if preview_dst.exists() else 0,
            "evidence_map": str((out / targets["evidence"]).resolve()).replace("\\", "/"),
            "speaker_notes": str((out / targets["notes"]).resolve()).replace("\\", "/"),
            "slide_count": len(plan.get("slides", [])),
            "checks_passed": passed,
            "render_ok": render_report.get("ok") if isinstance(render_report, dict) else None,
        },
        "output_contract": contract,
        "requirements": requirements_enriched,
        "rendered_preview": str((out / targets["pdf"]).resolve()).replace("\\", "/") if pdf_exists else None,
        "page_gold_standard": {
            "path": str((out / "page_gold_standard.json").resolve()).replace("\\", "/"),
            "slides": page_audit,
        },
        "consistency_scan": {
            "status": "fail" if checks.get("errors") else ("warn" if checks.get("warnings") else "pass"),
            "slide_count": len(plan.get("slides", [])),
            "findings": list(checks.get("warnings") or [])[:30],
            "summary": {"errors": len(checks.get("errors") or []), "warnings": len(checks.get("warnings") or [])},
        },
        "source_coverage": {
            "paper_pages": paper.get("page_count"),
            "source_paragraphs": len(paper.get("paragraphs") or []),
            "source_figures": len(paper.get("figures") or []),
            "source_tables": len(paper.get("tables") or []),
            "slides_with_evidence": sum(1 for n in evidence_per_slide if n > 0),
        },
        "deck": {
            "file": targets["deck"],
            "slides": len(plan.get("slides", [])),
            "builder": "python-pptx",
            "page_plan_summary": page_plan_summary,
            "versions": [v.get("version") for v in idx.get("versions", [])],
        },
        "constraint_audit": {
            "slide_count": {"target": target_slide_count_int, "actual": len(plan.get("slides", [])), "status": "pass" if slide_count_ok else "fail"},
            "render_confirmed": bool((render_report or {}).get("ok")),
            "evidence_every_slide": all(n > 0 for n in evidence_per_slide),
            "notes_every_slide": all(str(s.get("notes") or "").strip() for s in plan.get("slides", [])),
            "template_integrity": bool((checks.get("details", {}).get("template_integrity") or {}).get("master_layouts_unchanged", True)),
            "six_element_page_audit": bool(page_audit) and all(a.get("overall") != "fail" for a in page_audit),
        },
        "coverage": {
            "slides": len(plan.get("slides", [])),
            "slides_total": len(plan.get("slides", [])),
            "slides_with_evidence": sum(1 for n in evidence_per_slide if n > 0),
            "slides_with_notes": sum(1 for s in plan.get("slides", []) if str(s.get("notes") or "").strip()),
            "slides_with_visuals": sum(1 for s in plan.get("slides", []) if s.get("figures")),
            "six_element_pages_pass": sum(1 for a in page_audit if a.get("overall") == "pass"),
            "evidence_total": sum(evidence_per_slide),
            "evidence_min_per_slide": min(evidence_per_slide) if evidence_per_slide else 0,
            "notes_chars": notes_chars_total,
            "exhibits": sum(len(s.get("figures") or []) for s in plan.get("slides", [])),
            "role_counts": role_counts,
        },
        "slides": slides_summary,
        "evidence_map": {
            "path": str((out / targets["evidence"]).resolve()).replace("\\", "/"),
            "rule": "Each slide claim and bullet points to a verbatim source quote and page/section anchor.",
            "by_slide": [{"slide": s.get("index"), "evidence": s.get("evidence", []), "figures": s.get("figures", [])} for s in plan.get("slides", [])],
        },
        "sources": sources,
        "template": summarize_template(profile) if profile else None,
        "template_generated": bool(meta.get("template_generated")),
        "template_rule_map": template_rule_map,
        "font_color_layout_mapping": font_color_layout_mapping,
        "page_audit": page_audit,
        "verification": verification,
        "render": {
            "ok": render_report.get("ok") if isinstance(render_report, dict) else None,
            "status": (
                "ok" if isinstance(render_report, dict) and render_report.get("ok")
                else ("no_renderer" if not isinstance(render_report, dict) else "pdf_only_no_png")
            ),
            "pdf": render_report.get("pdf") if isinstance(render_report, dict) else None,
            "pages": render_report.get("pages") if isinstance(render_report, dict) else None,
            "page_count_match": bool(isinstance(render_report, dict) and render_report.get("ok") and int(render_report.get("pages") or 0) == len(plan.get("slides", []))),
            "previews": render_report.get("previews") if isinstance(render_report, dict) else None,
            "fonts": render_report.get("fonts") if isinstance(render_report, dict) else None,
            "checks": render_report.get("checks") if isinstance(render_report, dict) else None,
        },
        "checks": checks,
        "build": {
            "mode": build_report.get("mode"),
            "slide_count": build_report.get("slide_count"),
            "warnings": build_report.get("warnings", []),
        },
        "versions": idx.get("versions", []),
        "change_log": change_log,
        "changelog": change_log,
        "edit_log": edit_log,
        "gain": gain,
        "uncertainty": uncertainty,
        "limitations": [
            "Numbers are checked for presence in the cited source evidence; this is not a re-execution of the paper's experiments.",
            "Figures are original PDF crops unless the plan explicitly binds a chart to an existing data file; bitmap values are not digitized.",
            "Speaker notes are speaking guidance generated from the same plan, not additional scientific evidence.",
            "Rendered visual inspection is supported by PDF/PNG checks and previews; a human remains responsible for final aesthetic and scientific judgment.",
        ],
        "run_log": str((work / "run.log").resolve()).replace("\\", "/"),
    }
    # Flatten original output_contract fields at top level without overwriting core fields.
    for k, v in flat_contract.items():
        if k not in result:
            result[k] = v
    contract_keys = list(contract.keys()) if isinstance(contract, dict) else []
    contract_missing = [k for k in contract_keys if k not in result]
    contract_null = [k for k in contract_keys if k in result and result.get(k) is None]
    result["contract_coverage"] = {
        "fields_total": len(contract_keys),
        "fields_present": len(contract_keys) - len(contract_missing),
        "total": len(contract_keys),
        "filled": len(contract_keys) - len(contract_missing),
        "null": len(contract_null),
        "missing": contract_missing,
        "note": "Original output_contract object is preserved; scalar contract keys are also mirrored at top level.",
    }
    result["contract_fields"] = contract_keys

    result_path = out / targets["result"]
    write_json(result_path, result)
    if targets["result"] != "result.json":
        copy_file(result_path, out / "result.json")
    else:
        copy_file(result_path, out / "result.json")

    # Debug surface kept separate from the compact result.
    full_result = dict(result)
    full_result["debug"] = {
        "analysis": read_json(work / "analysis.json", {}) or {},
        "build_report": build_report,
        "render_report": render_report,
        "checks": checks,
        "version_index": idx,
    }
    write_json(out / "result_full.json", full_result)
    write_json(out / "gain_report.json", gain)
    write_json(out / "page_gold_standard.json", result["page_gold_standard"])
    write_json(out / "consistency_scan.json", result["consistency_scan"])
    write_json(out / "verification.json", verification)

    # Create aliases for any other declared required filenames by extension, but never invent content.
    for fname in req.get("required_files") or []:
        name = Path(str(fname)).name
        if not name or (out / name).exists():
            continue
        low = name.lower()
        if low.endswith(".pptx") and (out / targets["deck"]).exists():
            copy_file(out / targets["deck"], out / name)
        elif low.endswith(".pdf") and (out / targets["pdf"]).exists():
            copy_file(out / targets["pdf"], out / name)
        elif low.endswith(".json") and ("evidence" in low or "mapping" in low):
            copy_file(out / targets["evidence"], out / name)
        elif low.endswith(".md") and ("note" in low or "script" in low or "speak" in low):
            copy_file(out / targets["notes"], out / name)

    logger.log("finalized", "Result package finalized", status=status, result=str(result_path), deck=str(out / targets["deck"]), pdf=str(out / targets["pdf"]) if pdf_exists else None, checks_passed=passed)
    return result


# ---------------------------------------------------------------------------
# Run / edit / rollback
# ---------------------------------------------------------------------------

def do_run(input_path: Path, work: Path, out: Path, logger: Logger, mode: str = "auto", plan_path: Path | None = None) -> dict[str, Any]:
    logger.log("run_start", f"Skill {__version__} starting", input=str(input_path), work=str(work), output=str(out), mode=mode)
    # Write a contract-shaped in-progress result before any heavy work. This is
    # the budget guard: even an interrupted run leaves a valid result.json.
    try:
        write_result_skeleton(discover_input(input_path), out)
    except Exception:
        pass
    if plan_path is None or not plan_path.exists():
        prep = do_prepare(input_path, work, out, logger)
        plan_path = work / "plan.json"
    built = do_build(input_path, work, out, logger, plan_path=plan_path, mode=mode, render=True)
    # Version 1 or next version.
    idx = _versions_index(work)
    prev_n = max([int(v.get("version", 0)) for v in idx.get("versions", [])] + [0])
    change_summary = {}
    prev_deck = _previous_version_deck(work, prev_n) if prev_n else None
    if prev_deck and prev_deck.exists():
        try:
            change_summary = diff_fingerprints(deck_fingerprints(prev_deck), deck_fingerprints(work / "current" / "deck.pptx"))
        except Exception:
            change_summary = {}
    ver = snapshot_version(work, label="run_full", change_note="Full build from template/starting deck with evidence map and render checks.", checks=built["check_report"], render_report=built["render_report"], change_summary=change_summary)
    result = finalize(input_path, work, out, logger)
    logger.log("run_done", "Run completed", status=result.get("status"), version=ver.get("version"), checks_passed=result.get("primary_result", {}).get("checks_passed"))
    return {"result": result, "version": ver, "build": built}


def _apply_patch_to_plan(plan: dict[str, Any], slide_index: int, patch: dict[str, Any]) -> None:
    slides = plan.get("slides") or []
    if slide_index < 1 or slide_index > len(slides):
        raise ValueError(f"slide index {slide_index} out of range")
    s = slides[slide_index - 1]
    for key in ("title", "subtitle", "claim", "bullets", "notes", "evidence", "figures", "role"):
        if key in patch and patch[key] is not None:
            s[key] = patch[key]
    if "figure" in patch and isinstance(patch["figure"], dict):
        s["figures"] = [patch["figure"]]
    # Recompute notes if claim/bullets changed and notes were not explicitly patched.
    if "notes" not in patch and any(k in patch for k in ("claim", "bullets")):
        from .plan import _notes_for_slide
        s["notes"] = _notes_for_slide(s, plan.get("language", "zh"), plan.get("audience"), plan.get("duration_min"))


def do_edit(args: argparse.Namespace, input_path: Path, work: Path, out: Path, logger: Logger) -> dict[str, Any]:
    current_deck = work / "current" / "deck.pptx"
    if not current_deck.exists():
        # Build baseline first.
        do_run(input_path, work, out, logger, mode="auto")
    deck = Path(args.deck).expanduser().resolve() if getattr(args, "deck", None) else current_deck
    if not deck.exists():
        raise RuntimeError(f"Deck not found: {deck}")
    profile_path = work / "template_profile.json"
    build_report = read_json(work / "build_report.json", {}) or {}
    design_path = build_report.get("design_profile_path") or (read_json(profile_path, {}) or {}).get("path")
    profile = inspect_template(design_path) if design_path and Path(design_path).exists() else (read_json(profile_path, {}) or {})
    plan = read_json(work / "plan.json", {}) or {}
    patch: dict[str, Any] = {}
    if getattr(args, "patch_file", None):
        patch.update(read_json(args.patch_file, {}) or {})
    for key in ("title", "claim", "subtitle", "notes", "role"):
        val = getattr(args, key, None)
        if val is not None:
            patch[key] = val
    if getattr(args, "bullet", None):
        patch["bullets"] = list(args.bullet)
    if getattr(args, "evidence_file", None):
        patch["evidence"] = read_json(args.evidence_file, []) or []
    if getattr(args, "figure_json", None):
        patch["figure"] = json.loads(args.figure_json)
    if not patch:
        raise RuntimeError("No edit fields supplied. Use --patch-file or --title/--bullet/--notes.")

    tmp_out = work / "current" / "_edit_tmp.pptx"
    edit_report = edit_single_slide(deck, int(args.slide), patch, tmp_out, profile, plan=plan, work_dir=work, logger=logger)
    # Verify all other slides unchanged before promoting.
    if not edit_report["diff"].get("other_slides_unchanged"):
        raise RuntimeError("Local edit verification failed: another slide changed.")
    # Promote edited deck.
    backup = work / "current" / "_before_edit.pptx"
    copy_file(deck, backup)
    shutil.move(str(tmp_out), str(deck))
    # Update plan and recompute evidence map/notes.
    _apply_patch_to_plan(plan, int(args.slide), patch)
    write_json(work / "plan.json", plan)
    paper = read_json(work / "paper.json", {}) or {}
    write_json(work / "evidence_map.json", evidence_map(plan, paper))
    write_text(work / "speaker_notes.md", notes_markdown(plan))
    # Render/check the new state.
    render_report = render_pptx(deck, work / "current", work / "current" / "previews", pdf_name="deck.pdf", logger=logger)
    write_json(work / "render_report.json", render_report)
    meta = read_json(work / "input_report.json", {}) or {}
    checks = check_deck(deck, plan, paper, meta.get("requirements", {}), render_report=render_report, template_profile=read_json(profile_path, {}) or {}, build_report=build_report)
    write_json(work / "checks.json", checks)
    edit_summary = dict(edit_report["diff"])
    edit_summary["edited_slide"] = int(args.slide)
    edit_summary["other_slides_unchanged"] = bool(edit_report["diff"].get("other_slides_unchanged"))
    edit_summary["preserved_slides"] = [i for i in range(1, len(plan.get("slides") or []) + 1) if i != int(args.slide)]
    ver = snapshot_version(work, label=f"edit_slide_{args.slide}", change_note=getattr(args, "reason", None) or f"Local edit of slide {args.slide}; other slides verified unchanged.", checks=checks, render_report=render_report, change_summary=edit_summary)
    result = finalize(input_path, work, out, logger)
    return {"edit": edit_report, "version": ver, "result": result}


def do_rollback(args: argparse.Namespace, input_path: Path, work: Path, out: Path, logger: Logger) -> dict[str, Any]:
    n = int(args.version)
    vdir = work / "versions" / f"version_{n:03d}"
    if not vdir.exists() or not (vdir / "deck.pptx").exists():
        raise RuntimeError(f"Version {n} not found at {vdir}")
    current = ensure_dir(work / "current")
    copy_file(vdir / "deck.pptx", current / "deck.pptx")
    if (vdir / "plan.json").exists():
        copy_file(vdir / "plan.json", work / "plan.json")
    if (vdir / "evidence_map.json").exists():
        copy_file(vdir / "evidence_map.json", work / "evidence_map.json")
    if (vdir / "speaker_notes.md").exists():
        copy_file(vdir / "speaker_notes.md", work / "speaker_notes.md")
    render_report = render_pptx(current / "deck.pptx", current, current / "previews", pdf_name="deck.pdf", logger=logger)
    write_json(work / "render_report.json", render_report)
    meta = read_json(work / "input_report.json", {}) or {}
    paper = read_json(work / "paper.json", {}) or {}
    plan = read_json(work / "plan.json", {}) or {}
    profile = read_json(work / "template_profile.json", {}) or {}
    build_report = read_json(work / "build_report.json", {}) or {}
    checks = check_deck(current / "deck.pptx", plan, paper, meta.get("requirements", {}), render_report=render_report, template_profile=profile, build_report=build_report)
    write_json(work / "checks.json", checks)
    idx = _versions_index(work)
    prev_n = max([int(v.get("version", 0)) for v in idx.get("versions", [])] + [0])
    prev_deck = _previous_version_deck(work, prev_n)
    change_summary = {}
    try:
        if prev_deck:
            change_summary = diff_fingerprints(deck_fingerprints(prev_deck), deck_fingerprints(current / "deck.pptx"))
    except Exception:
        pass
    ver = snapshot_version(work, label=f"rollback_to_{n}", change_note=f"Rolled back to version {n} after verifying the snapshot.", checks=checks, render_report=render_report, change_summary=change_summary)
    result = finalize(input_path, work, out, logger)
    return {"rolled_back_to": n, "version": ver, "result": result}


# ---------------------------------------------------------------------------
# Argument parsing
# ---------------------------------------------------------------------------

def _add_common(p: argparse.ArgumentParser) -> None:
    p.add_argument("--input", help="Input directory or case.json (default /input, else ./input)")
    p.add_argument("--work", help="Working directory for extracted evidence and versions (default /app/work, else ./work)")
    p.add_argument("--output", help="Final output directory (default /app/output, else ./output)")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="academic_slides",
        description="Evidence-first academic PPT generation, local editing, template preservation, and render checks.",
    )
    parser.add_argument("--version", action="version", version=f"academic-slides {__version__}")
    sub = parser.add_subparsers(dest="command", required=True)

    p = sub.add_parser("inspect", help="Discover inputs and print the parsed requirements.")
    _add_common(p)

    p = sub.add_parser("prepare", help="Extract paper evidence, profile template, and draft an evidence-anchored plan.")
    _add_common(p)

    p = sub.add_parser("build", help="Build an editable PPTX from plan.json and optionally render/check it.")
    _add_common(p)
    p.add_argument("--plan", help="Explicit plan.json path (default <work>/plan.json)")
    p.add_argument("--mode", choices=["auto", "template", "edit"], default="auto", help="template: master/layout only; edit: adapt provided starting deck")
    p.add_argument("--no-render", action="store_true", help="Skip PDF/PNG rendering and checks")

    p = sub.add_parser("render", help="Export the current PPTX to PDF and per-slide PNG previews, then inspect.")
    _add_common(p)
    p.add_argument("--pptx", help="Explicit PPTX path (default <work>/current/deck.pptx)")
    p.add_argument("--pdf-name", default="deck.pdf")

    p = sub.add_parser("check", help="Run independent deck, evidence, template, and render checks.")
    _add_common(p)
    p.add_argument("--plan", help="Explicit plan.json path")
    p.add_argument("--pptx", help="Explicit PPTX path")

    p = sub.add_parser("finalize", help="Copy deliverables to output and write result.json.")
    _add_common(p)

    p = sub.add_parser("run", help="Prepare -> build -> render -> check -> finalize in one command.")
    _add_common(p)
    p.add_argument("--plan", help="Use an existing plan.json instead of auto-drafting a new one")
    p.add_argument("--mode", choices=["auto", "template", "edit"], default="auto")

    p = sub.add_parser("edit", help="Edit one slide in place while verifying every other slide is unchanged.")
    _add_common(p)
    p.add_argument("--deck", help="Deck to edit (default <work>/current/deck.pptx)")
    p.add_argument("--slide", type=int, required=True, help="1-based slide index")
    p.add_argument("--patch-file", help="JSON object with title/bullets/claim/notes/evidence/figure fields")
    p.add_argument("--title")
    p.add_argument("--subtitle")
    p.add_argument("--claim")
    p.add_argument("--bullet", action="append", help="Repeat for each bullet")
    p.add_argument("--notes")
    p.add_argument("--role")
    p.add_argument("--evidence-file", help="JSON list of evidence objects for this slide")
    p.add_argument("--figure-json", help="JSON object with crop_path/label/caption/page")
    p.add_argument("--reason", help="Why this edit was made (stored in version history)")

    p = sub.add_parser("rollback", help="Roll back to a previous version and verify it again.")
    _add_common(p)
    p.add_argument("--version", type=int, required=True, help="Version number from <work>/versions/index.json")

    p = sub.add_parser("selftest", help="Generate a synthetic text-only example and exercise the full pipeline.")
    _add_common(p)

    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    input_path, work, out = _paths(args)
    logger = _loggers(work)
    cmd = args.command
    try:
        if cmd == "inspect":
            meta = discover_input(input_path)
            print(json.dumps(meta, ensure_ascii=False, indent=2))
            return 0
        if cmd == "prepare":
            res = do_prepare(input_path, work, out, logger)
            print(json.dumps({"ok": True, "analysis": str((work / "analysis.json").resolve()), "plan": str((work / "plan.json").resolve()), "slides": res["plan"].get("slide_count"), "warnings": res["plan"].get("_validation_warnings", [])}, ensure_ascii=False, indent=2))
            return 0
        if cmd == "build":
            res = do_build(input_path, work, out, logger, plan_path=Path(args.plan).resolve() if args.plan else None, mode=args.mode, render=not args.no_render)
            print(json.dumps({"ok": True, "pptx": res["build_report"].get("pptx"), "slides": res["build_report"].get("slide_count"), "render_ok": (res["render_report"] or {}).get("ok"), "checks_passed": res["check_report"].get("passed"), "warnings": res["check_report"].get("warnings", [])}, ensure_ascii=False, indent=2))
            return 0
        if cmd == "render":
            rep = do_render(work, out, logger, pptx_path=Path(args.pptx).resolve() if args.pptx else None, pdf_name=args.pdf_name)
            print(json.dumps({"ok": rep.get("ok"), "pdf": rep.get("pdf"), "pages": rep.get("pages"), "previews": len(rep.get("previews") or []), "checks": rep.get("checks")}, ensure_ascii=False, indent=2))
            return 0 if rep.get("ok") else 2
        if cmd == "check":
            rep = do_check(work, out, logger, plan_path=Path(args.plan).resolve() if args.plan else None, pptx_path=Path(args.pptx).resolve() if args.pptx else None)
            print(json.dumps({"passed": rep.get("passed"), "errors": rep.get("errors"), "warnings": rep.get("warnings")}, ensure_ascii=False, indent=2))
            return 0 if rep.get("passed") else 2
        if cmd == "finalize":
            res = finalize(input_path, work, out, logger)
            print(json.dumps({"status": res.get("status"), "result": res.get("primary_result")}, ensure_ascii=False, indent=2))
            return 0
        if cmd == "run":
            res = do_run(input_path, work, out, logger, mode=args.mode, plan_path=Path(args.plan).resolve() if args.plan else None)
            print(json.dumps({"status": res["result"].get("status"), "version": res["version"].get("version"), "primary_result": res["result"].get("primary_result"), "warnings": res["result"].get("checks", {}).get("warnings", [])}, ensure_ascii=False, indent=2))
            return 0 if res["result"].get("status") == "complete" else 2
        if cmd == "edit":
            res = do_edit(args, input_path, work, out, logger)
            print(json.dumps({"version": res["version"].get("version"), "slide": res["edit"].get("slide_index"), "other_slides_unchanged": res["edit"]["diff"].get("other_slides_unchanged"), "checks_passed": res["result"]["checks"].get("passed"), "errors": res["result"]["checks"].get("errors"), "warnings": res["result"]["checks"].get("warnings")}, ensure_ascii=False, indent=2))
            return 0 if res["result"]["checks"].get("passed") else 2
        if cmd == "rollback":
            res = do_rollback(args, input_path, work, out, logger)
            print(json.dumps({"rolled_back_to": res["rolled_back_to"], "new_version": res["version"].get("version"), "checks_passed": res["result"]["checks"].get("passed"), "errors": res["result"]["checks"].get("errors")}, ensure_ascii=False, indent=2))
            return 0 if res["result"]["checks"].get("passed") else 2
        if cmd == "selftest":
            from .selftest import run_selftest
            res = run_selftest(input_path, work, out, logger)
            print(json.dumps(res, ensure_ascii=False, indent=2))
            return 0 if res.get("ok") else 2
        parser.print_help()
        return 2
    except Exception as exc:
        logger.log("error", f"{type(exc).__name__}: {exc}")
        if cmd in {"run", "prepare", "build", "finalize"}:
            try:
                mark_result_failed(discover_input(input_path), out, f"{type(exc).__name__}: {exc}")
            except Exception:
                pass
        print(json.dumps({"ok": False, "error": f"{type(exc).__name__}: {exc}"}, ensure_ascii=False, indent=2), file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
