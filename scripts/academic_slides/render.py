"""PPTX -> PDF/PNG rendering and independent preflight/evidence checks."""

from __future__ import annotations

import math
import os
import re
import shutil
import tempfile
import time
from pathlib import Path
from typing import Any

from .util import (
    copy_file,
    ensure_dir,
    extract_number_tokens,
    find_executable,
    normalize_number_token,
    normalize_ws,
    number_present,
    run_command,
    sha256_file,
    write_json,
)

try:
    import pymupdf as fitz  # type: ignore
except Exception:  # pragma: no cover
    import fitz  # type: ignore


def _soffice_candidates() -> list[str]:
    out = []
    for env_name in ("LIBREOFFICE_BIN", "SOFFICE_BIN"):
        v = os.environ.get(env_name)
        if v:
            p = Path(v).expanduser()
            if p.exists():
                out.append(str(p))
    for env_name in ("LIBREOFFICE_HOME", "LIBREOFFICE_PATH"):
        v = os.environ.get(env_name)
        if v:
            for rel in ("program/soffice", "program/soffice.bin", "program/soffice.exe", "program/soffice.com", "soffice", "soffice.exe"):
                p = Path(v).expanduser() / rel
                if p.exists():
                    out.append(str(p))
    for name in ("soffice", "libreoffice", "soffice.com", "libreoffice.com"):
        p = find_executable(name)
        if p:
            out.append(p)
    # Platform-standard locations (no author-specific paths).
    for p in (
        "/usr/bin/soffice",
        "/usr/bin/libreoffice",
        "/usr/local/bin/soffice",
        "/opt/libreoffice/program/soffice",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ):
        if Path(p).exists():
            out.append(p)
    if os.name == "nt":
        bases = [
            os.environ.get("ProgramFiles", r"C:\Program Files"),
            os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"),
        ]
        for base in bases:
            if base:
                for rel in ("LibreOffice/program/soffice.exe", "LibreOffice/program/soffice.com", "program/soffice.exe", "program/soffice.com"):
                    p = Path(base) / rel
                    if p.exists():
                        out.append(str(p))
    # De-duplicate while preserving order.
    seen = set()
    res = []
    for p in out:
        if p not in seen:
            seen.add(p)
            res.append(p)
    return res


def render_pptx(
    pptx_path: str | os.PathLike[str],
    out_dir: str | os.PathLike[str],
    previews_dir: str | os.PathLike[str] | None = None,
    pdf_name: str | None = None,
    dpi: int = 140,
    logger: Any = None,
) -> dict[str, Any]:
    pptx = Path(pptx_path)
    out = ensure_dir(out_dir)
    previews = ensure_dir(previews_dir or (out / "previews"))
    started = time.time()
    stem_pdf = out / (pptx.stem + ".pdf")
    if stem_pdf.exists():
        try:
            stem_pdf.unlink()
        except Exception:
            pass

    exe = None
    cmd = None
    res = None
    profile_dir = Path(tempfile.gettempdir()) / f"academic_slides_lo_{os.getpid()}_{int(time.time())}"
    profile_dir.mkdir(parents=True, exist_ok=True)
    profile_uri = profile_dir.resolve().as_uri()
    for cand in _soffice_candidates():
        exe = cand
        cmd = [
            cand, "--headless", "--norestore", "--nologo", "--nodefault",
            f"-env:UserInstallation={profile_uri}",
            "--convert-to", "pdf", "--outdir", str(out), str(pptx),
        ]
        try:
            timeout_s = int(os.environ.get("LIBREOFFICE_TIMEOUT", "240") or "240")
        except Exception:
            timeout_s = 240
        res = run_command(cmd, timeout=timeout_s)
        if res["ok"] and stem_pdf.exists():
            break
    if not exe:
        report = {
            "ok": False,
            "error": "LibreOffice/soffice not found; PDF export unavailable.",
            "pptx": str(pptx).replace("\\", "/"),
            "pdf": None,
            "previews": [],
            "pages": 0,
        }
        write_json(out / "render_report.json", report)
        if logger:
            logger.log("render_failed", report["error"], pptx=str(pptx))
        return report

    if not stem_pdf.exists():
        report = {
            "ok": False,
            "error": "LibreOffice did not produce a PDF" + (f": {res.get('stderr') or res.get('stdout')}" if res else ""),
            "command": cmd,
            "returncode": res.get("returncode") if res else None,
            "pptx": str(pptx).replace("\\", "/"),
            "pdf": None,
            "previews": [],
            "pages": 0,
        }
        write_json(out / "render_report.json", report)
        if logger:
            logger.log("render_failed", report["error"], pptx=str(pptx))
        return report

    target_pdf = out / pdf_name if pdf_name else stem_pdf
    if target_pdf != stem_pdf:
        if target_pdf.exists():
            try:
                target_pdf.unlink()
            except Exception:
                pass
        shutil.copy2(stem_pdf, target_pdf)

    # Render page previews and inspect the PDF.
    try:
        doc = fitz.open(str(target_pdf))
        page_count = doc.page_count
        pages = []
        previews_list = []
        all_fonts: dict[str, dict[str, Any]] = {}
        out_of_bounds = []
        blank_pages = []
        image_bounds = []

        for old in previews.glob("slide_*.png"):
            try:
                old.unlink()
            except Exception:
                pass

        for i in range(page_count):
            page = doc[i]
            rect = page.rect
            text = page.get_text("text") or ""
            blocks = page.get_text("blocks") or []
            images = page.get_image_info() or []
            # Text blocks outside the page.
            for b in blocks:
                try:
                    x0, y0, x1, y1 = [float(v) for v in b[:4]]
                except Exception:
                    continue
                if x0 < -1 or y0 < -1 or x1 > rect.width + 1 or y1 > rect.height + 1:
                    out_of_bounds.append({"page": i + 1, "type": "text", "bbox": [round(x0, 1), round(y0, 1), round(x1, 1), round(y1, 1)], "page_size": [round(rect.width, 1), round(rect.height, 1)], "excerpt": normalize_ws(str(b[4]))[:80]})
            for im in images:
                bb = im.get("bbox")
                if not bb:
                    continue
                x0, y0, x1, y1 = [float(v) for v in bb]
                if x0 < -1 or y0 < -1 or x1 > rect.width + 1 or y1 > rect.height + 1:
                    image_bounds.append({"page": i + 1, "bbox": [round(x0, 1), round(y0, 1), round(x1, 1), round(y1, 1)], "page_size": [round(rect.width, 1), round(rect.height, 1)]})
            if len(text.strip()) < 2 and not images:
                blank_pages.append(i + 1)

            fonts_page = []
            try:
                for f in page.get_fonts(full=True):
                    # (xref, ext, type, basefont, name, encoding, referencer)
                    basefont = str(f[3] or f[4] or "")
                    ext = str(f[1] or "")
                    key = basefont or f"font_{f[0]}"
                    rec = all_fonts.setdefault(key, {"basefont": basefont, "ext": ext, "type": str(f[2]), "pages": []})
                    if i + 1 not in rec["pages"]:
                        rec["pages"].append(i + 1)
                    fonts_page.append(basefont)
            except Exception:
                pass

            png = previews / f"slide_{i + 1:02d}.png"
            try:
                pix = page.get_pixmap(matrix=fitz.Matrix(dpi / 72.0, dpi / 72.0), alpha=False)
                pix.save(str(png))
                previews_list.append({"page": i + 1, "path": str(png).replace("\\", "/"), "width_px": pix.width, "height_px": pix.height})
            except Exception as exc:
                previews_list.append({"page": i + 1, "error": str(exc)})

            pages.append({
                "page": i + 1,
                "width_pt": round(rect.width, 1),
                "height_pt": round(rect.height, 1),
                "text_chars": len(text.strip()),
                "text_excerpt": normalize_ws(text)[:180],
                "image_count": len(images),
                "fonts": sorted(set(fonts_page)),
            })
        doc.close()
    except Exception as exc:
        report = {
            "ok": False,
            "error": f"PDF inspection failed: {exc}",
            "pptx": str(pptx).replace("\\", "/"),
            "pdf": str(target_pdf).replace("\\", "/"),
            "previews": [],
            "pages": 0,
        }
        write_json(out / "render_report.json", report)
        if logger:
            logger.log("render_failed", report["error"], pptx=str(pptx))
        return report

    report = {
        "ok": True,
        "pptx": str(pptx).replace("\\", "/"),
        "pptx_sha256": sha256_file(pptx),
        "pdf": str(target_pdf).replace("\\", "/"),
        "pdf_sha256": sha256_file(target_pdf),
        "pdf_bytes": target_pdf.stat().st_size,
        "previews": previews_list,
        "preview_dir": str(previews).replace("\\", "/"),
        "pages": page_count,
        "page_details": pages,
        "fonts": sorted(all_fonts.values(), key=lambda f: f["basefont"]),
        "text_out_of_bounds": out_of_bounds,
        "image_out_of_bounds": image_bounds,
        "blank_pages": blank_pages,
        "renderer": exe,
        "elapsed_s": round(time.time() - started, 2),
        "checks": {
            "pdf_opened": True,
            "no_text_out_of_bounds": len(out_of_bounds) == 0,
            "no_image_out_of_bounds": len(image_bounds) == 0,
            "no_blank_pages": len(blank_pages) == 0,
        },
    }
    write_json(out / "render_report.json", report)
    if logger:
        logger.log("rendered", f"Rendered {page_count} page(s)", pdf=report["pdf"], preview_dir=report["preview_dir"], out_of_bounds=len(out_of_bounds) + len(image_bounds), blank=len(blank_pages))
    return report


# ---------------------------------------------------------------------------
# Deck and evidence checks
# ---------------------------------------------------------------------------

def _paper_corpus_by_page(paper: dict[str, Any]) -> tuple[dict[str, str], str]:
    by_page: dict[str, str] = {}
    for p in paper.get("paragraphs", []):
        key = "none" if p.get("page") is None else str(p["page"])
        by_page[key] = (by_page.get(key, "") + " " + str(p.get("text", ""))).strip()
    for f in (paper.get("figures") or []) + (paper.get("tables") or []):
        key = "none" if f.get("page") is None else str(f["page"])
        by_page[key] = (by_page.get(key, "") + " " + str(f.get("caption", ""))).strip()
    all_text = " ".join(by_page.values()) + " " + str(paper.get("title") or "") + " " + str(paper.get("abstract") or "")
    return by_page, all_text


def _iter_text_blocks(slide: Any) -> list[str]:
    out = []
    for shp in slide.shapes:
        if getattr(shp, "has_text_frame", False):
            t = normalize_ws(shp.text_frame.text)
            if t:
                out.append(t)
    return out


def check_deck(
    pptx_path: str | os.PathLike[str],
    plan: dict[str, Any],
    paper: dict[str, Any],
    requirements: dict[str, Any],
    render_report: dict[str, Any] | None = None,
    template_profile: dict[str, Any] | None = None,
    build_report: dict[str, Any] | None = None,
) -> dict[str, Any]:
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    from .deck import deck_fingerprints, template_integrity

    errors: list[str] = []
    warnings: list[str] = []
    details: dict[str, Any] = {}
    pptx = Path(pptx_path)
    if not pptx.exists():
        return {"passed": False, "errors": ["PPTX file does not exist."], "warnings": [], "details": {}}

    try:
        prs = Presentation(str(pptx))
    except Exception as exc:
        return {"passed": False, "errors": [f"PPTX cannot be opened: {exc}"], "warnings": [], "details": {}}

    slides = list(prs.slides)
    slide_specs = plan.get("slides") or []
    details["slide_count"] = {"actual": len(slides), "plan": len(slide_specs), "required": requirements.get("slide_count")}
    target_n = requirements.get("slide_count")
    if target_n is not None and len(slides) != int(target_n):
        errors.append(f"Slide count {len(slides)} does not match required {target_n}.")
    if len(slides) != len(slide_specs):
        errors.append(f"Slide count {len(slides)} does not match plan ({len(slide_specs)}).")
    if requirements.get("min_slides") and len(slides) < int(requirements["min_slides"]):
        errors.append(f"Slide count {len(slides)} is below minimum {requirements['min_slides']}.")
    if requirements.get("max_slides") and len(slides) > int(requirements["max_slides"]):
        errors.append(f"Slide count {len(slides)} exceeds maximum {requirements['max_slides']}.")

    by_page, all_text = _paper_corpus_by_page(paper)
    title_corpus = str(paper.get("title") or "") + " " + all_text

    slide_checks = []
    notes_missing = []
    evidence_missing = []
    number_mismatches = []
    figure_missing = []
    cropped_images = []

    for i, slide in enumerate(slides, start=1):
        spec = slide_specs[i - 1] if i - 1 < len(slide_specs) else {}
        texts = _iter_text_blocks(slide)
        all_slide_text = normalize_ws(" ".join(texts))
        try:
            notes = normalize_ws(slide.notes_slide.notes_text_frame.text)
        except Exception:
            notes = ""
        if not notes:
            notes_missing.append(i)
        if not spec.get("evidence"):
            evidence_missing.append(i)

        # Every numeric token in slide title/claim/bullets must appear in the cited evidence
        # or the corresponding source page. Page numbers in footers are not checked.
        claim_bits = [str(spec.get("title") or ""), str(spec.get("bullets") or ""), str(spec.get("claim") or "")]
        claim_text = " ".join(claim_bits)
        evidence_quotes = " ".join(str(e.get("quote", "")) for e in spec.get("evidence") or [])
        evidence_pages = [str(e.get("page")) for e in spec.get("evidence") or [] if e.get("page") is not None]
        source_hits = " ".join(by_page.get(pg, "") for pg in evidence_pages)
        corpus_for_slide = evidence_quotes + " " + source_hits
        if spec.get("role") == "title":
            corpus_for_slide += " " + title_corpus
        tokens = extract_number_tokens(claim_text)
        bad = []
        for tok in tokens:
            # Ignore figure/table label ordinals and years that are part of the title.
            if re.fullmatch(r"(?:19|20)\d{2}", tok) and tok in title_corpus:
                continue
            if not number_present(tok, corpus_for_slide):
                bad.append(tok)
        if bad:
            number_mismatches.append({"slide": i, "tokens": bad, "evidence_pages": evidence_pages})

        # Check figures and aspect ratios (no accidental crop/stretch).
        figs = spec.get("figures") or []
        for fig in figs:
            cp = fig.get("crop_path")
            if cp and not Path(cp).exists():
                figure_missing.append({"slide": i, "figure": fig.get("label"), "reason": "crop file missing"})
        pics = [shp for shp in slide.shapes if shp.shape_type == MSO_SHAPE_TYPE.PICTURE]
        for shp in pics:
            try:
                iw, ih = shp.image.size
                sw = float(shp.width or 0)
                sh = float(shp.height or 0)
                if iw and ih and sw and sh:
                    img_aspect = iw / ih
                    shape_aspect = sw / sh
                    if abs(shape_aspect / img_aspect - 1.0) > 0.035:
                        cropped_images.append({"slide": i, "image_size": [iw, ih], "shape_aspect": round(shape_aspect, 3), "image_aspect": round(img_aspect, 3)})
            except Exception:
                pass

        slide_checks.append({
            "slide": i,
            "role": spec.get("role"),
            "title": spec.get("title"),
            "text_chars": len(all_slide_text),
            "notes_chars": len(notes),
            "evidence_count": len(spec.get("evidence") or []),
            "figure_count": len(figs),
            "number_tokens": len(tokens),
            "number_mismatches": len(bad),
        })

    if notes_missing:
        errors.append(f"Speaker notes missing on slide(s): {notes_missing}.")
    if evidence_missing:
        errors.append(f"Evidence mapping missing on slide(s): {evidence_missing}.")
    if number_mismatches:
        errors.append(f"Numeric tokens not found in cited evidence/source pages: {number_mismatches}.")
    if figure_missing:
        errors.append(f"Referenced figure crops missing: {figure_missing}.")
    if cropped_images:
        warnings.append(f"Picture aspect ratio differs from source by >3.5% (possible crop/stretch): {cropped_images}.")
    details["slides"] = slide_checks
    details["number_mismatches"] = number_mismatches
    details["cropped_images"] = cropped_images
    details["notes_missing"] = notes_missing
    details["evidence_missing"] = evidence_missing

    # Template integrity.
    template_path = (template_profile or {}).get("path") or (build_report or {}).get("template_path")
    if template_path and Path(template_path).exists():
        integ = template_integrity(template_path, pptx)
        details["template_integrity"] = integ
        if not integ.get("master_layouts_unchanged"):
            errors.append(f"Template master/layout/theme parts changed: {integ.get('changed_parts')} (only template: {integ.get('only_in_template')}).")
        else:
            details["template_integrity"]["verdict"] = "master/layout/theme XML unchanged"
    else:
        warnings.append("No template path available for master/layout integrity comparison.")

    # Font substitution warnings.
    if template_profile:
        subs = (template_profile.get("fonts") or {}).get("substitutions") or []
        if subs:
            warnings.append(f"Template font substitutions were applied: {subs}.")
        details["template_fonts"] = template_profile.get("fonts")

    # Render checks.
    if render_report:
        details["render"] = {
            "ok": render_report.get("ok"),
            "pages": render_report.get("pages"),
            "pdf": render_report.get("pdf"),
            "previews": len(render_report.get("previews") or []),
            "fonts": render_report.get("fonts"),
        }
        if not render_report.get("ok"):
            errors.append(f"Render failed: {render_report.get('error')}")
        else:
            if render_report.get("pages") != len(slides):
                errors.append(f"Rendered PDF has {render_report.get('pages')} pages but deck has {len(slides)} slides.")
            if render_report.get("text_out_of_bounds"):
                errors.append(f"Rendered text outside page bounds: {render_report.get('text_out_of_bounds')[:5]}")
            if render_report.get("image_out_of_bounds"):
                errors.append(f"Rendered image outside page bounds: {render_report.get('image_out_of_bounds')[:5]}")
            if render_report.get("blank_pages"):
                errors.append(f"Blank rendered page(s): {render_report.get('blank_pages')}")
            # Check expected fonts appear in the PDF (not a proof of exact glyph identity, but catches obvious substitution).
            expected = []
            if template_profile:
                for k in ("title", "body", "cjk_ea"):
                    f = (template_profile.get("fonts") or {}).get(k)
                    if f:
                        expected.append(f)
            pdf_fonts = " ".join(str(f.get("basefont", "")) for f in (render_report.get("fonts") or [])).lower()
            missing_expected = []
            for f in set(expected):
                key = re.sub(r"[^a-z0-9]+", "", f.lower())
                if key and key not in re.sub(r"[^a-z0-9]+", "", pdf_fonts):
                    missing_expected.append(f)
            details["render"]["expected_fonts"] = sorted(set(expected))
            details["render"]["expected_fonts_not_visible_in_pdf"] = missing_expected
            if missing_expected:
                warnings.append(f"Some expected fonts were not visible by name in the exported PDF: {missing_expected}. Inspect previews and font embedding.")
    else:
        warnings.append("No render report supplied; PDF/preview checks skipped.")

    # Build warnings are promoted to warnings (not errors).
    for w in (build_report or {}).get("warnings") or []:
        warnings.append(str(w))

    passed = len(errors) == 0
    return {
        "passed": passed,
        "errors": errors,
        "warnings": warnings,
        "details": details,
        "checked_at": __import__("datetime").datetime.now(__import__("datetime").timezone.utc).isoformat(),
    }
