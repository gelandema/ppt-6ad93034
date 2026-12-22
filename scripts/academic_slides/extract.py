"""Source-material extraction with page/section anchors and original-figure crops."""

from __future__ import annotations

import csv
import io
import math
import os
import re
import statistics
import subprocess
from pathlib import Path
from typing import Any

from .util import (
    clip_text,
    ensure_dir,
    find_executable,
    normalize_ws,
    read_json,
    run_command,
    sha256_file,
    split_sentences,
    write_json,
    write_text,
)

try:  # PyMuPDF >= 1.24 exposes the pymupdf module name
    import pymupdf as fitz  # type: ignore
except Exception:  # pragma: no cover
    import fitz  # type: ignore


CAPTION_FIGURE_RE = re.compile(
    r"^\s*(?:Fig(?:ure)?\.?|图)\s*([0-9]+[A-Za-z]?)\s*(?:[.:：\-—|]\s*|\s+)(.*)$",
    re.IGNORECASE | re.DOTALL,
)
CAPTION_TABLE_RE = re.compile(
    r"^\s*(?:Table|Tab\.?|表)\s*([0-9]+[A-Za-z]?)\s*(?:[.:：\-—|]\s*|\s+)(.*)$",
    re.IGNORECASE | re.DOTALL,
)
CAPTION_NOT_CLAIM_RE = re.compile(
    r"(?:shows?|illustrates?|presents?|reports?|compares?|depicts?|summari[sz]es?|is\s+shown|are\s+shown|显示了|展示了|给出了|比较了)",
    re.IGNORECASE,
)
SECTION_NAMES = (
    "abstract", "introduction", "background", "related work", "methods", "method",
    "materials and methods", "experimental", "experiments", "results", "discussion",
    "conclusion", "conclusions", "limitations", "references", "acknowledgements",
    "acknowledgments", "appendix", "supplementary",
    "摘要", "引言", "背景", "相关工作", "方法", "材料与方法", "实验", "结果", "讨论",
    "结论", "局限", "参考文献", "致谢", "附录",
)
SECTION_RE = re.compile(
    r"^(?:\d+(?:\.\d+)*\.?\s+)?(?:"
    + "|".join(re.escape(s) for s in sorted(SECTION_NAMES, key=len, reverse=True))
    + r")(?:\s|:|：|$)",
    re.IGNORECASE,
)
HEADING_NUMBERED_RE = re.compile(r"^\d+(?:\.\d+)*\.?\s+[A-Z\u4e00-\u9fff][^\n]{1,80}$")
HEADING_SHORT_RE = re.compile(r"^[A-Z][A-Za-z0-9\-]*(?:\s+[A-Za-z0-9\-]+){0,7}$")


def _avg_font_size(block: dict[str, Any]) -> tuple[float, float, str]:
    sizes: list[float] = []
    bold_chars = 0
    total_chars = 0
    text_parts: list[str] = []
    for line in block.get("lines", []):
        line_parts = []
        for span in line.get("spans", []):
            txt = span.get("text", "")
            if not txt:
                continue
            line_parts.append(txt)
            size = float(span.get("size", 10.0) or 10.0)
            n = max(1, len(txt.strip()))
            sizes.extend([size] * min(n, 80))
            total_chars += n
            if int(span.get("flags", 0) or 0) & 16:
                bold_chars += n
        if line_parts:
            text_parts.append("".join(line_parts))
    text = normalize_ws(" ".join(text_parts))
    size = statistics.median(sizes) if sizes else 10.0
    bold_ratio = bold_chars / max(1, total_chars)
    return size, bold_ratio, text


def _is_heading(text: str, size: float, bold_ratio: float, body_size: float) -> bool:
    t = normalize_ws(text)
    if not t or len(t) > 110:
        return False
    if CAPTION_FIGURE_RE.match(t) or CAPTION_TABLE_RE.match(t):
        return False
    if t.endswith((".", "。")) and not SECTION_RE.match(t):
        return False
    if SECTION_RE.match(t):
        return True
    if size >= body_size * 1.12 and len(t) <= 90:
        return True
    if bold_ratio >= 0.72 and len(t) <= 80 and HEADING_NUMBERED_RE.match(t):
        return True
    if HEADING_NUMBERED_RE.match(t) and (size >= body_size * 1.02 or bold_ratio >= 0.45):
        return True
    if HEADING_SHORT_RE.match(t) and size >= body_size * 1.16 and len(t.split()) <= 7:
        return True
    return False


def _section_from_heading(text: str) -> str:
    t = normalize_ws(text)
    t = re.sub(r"^\d+(?:\.\d+)*\.?\s*", "", t).strip(" :：")
    low = t.lower()
    for name in SECTION_NAMES:
        if low.startswith(name):
            return name.title() if name.isascii() else name
    return t[:80] or "Body"


def _normalise_section(section: str) -> str:
    s = normalize_ws(section or "Body")
    low = s.lower()
    if any(k in low for k in ("reference", "bibliograph", "参考文献")):
        return "References"
    if any(k in low for k in ("abstract", "摘要")):
        return "Abstract"
    if any(k in low for k in ("method", "methodolog", "experimental", "材料", "方法")):
        return "Methods"
    if any(k in low for k in ("result", "结果")):
        return "Results"
    if any(k in low for k in ("discussion", "讨论")):
        return "Discussion"
    if any(k in low for k in ("conclusion", "结论")):
        return "Conclusion"
    if any(k in low for k in ("introduction", "background", "引言", "背景")):
        return "Introduction"
    if any(k in low for k in ("limitation", "局限")):
        return "Limitations"
    return s


def _resolve_visual_bbox(page: Any, x0: float, x1: float, y0: float, y1: float) -> tuple[float, float, float, float] | None:
    """Union nearby image/drawing bboxes inside a search window; None if nothing substantial."""
    rect = page.rect
    boxes: list[tuple[float, float, float, float]] = []

    def add_box(b: Any) -> None:
        try:
            bx0, by0, bx1, by1 = float(b[0]), float(b[1]), float(b[2]), float(b[3])
        except Exception:
            return
        if bx1 <= bx0 or by1 <= by0:
            return
        if bx1 < x0 - 12 or bx0 > x1 + 12 or by1 < y0 - 12 or by0 > y1 + 12:
            return
        if bx0 < x0 - 24 or bx1 > x1 + 24:
            # A figure may intentionally span both columns; keep only large full-width visuals.
            if (bx1 - bx0) < 0.55 * rect.width:
                return
        if (bx1 - bx0) * (by1 - by0) < 160:
            return
        boxes.append((bx0, by0, bx1, by1))

    try:
        for info in page.get_image_info():
            add_box(info.get("bbox"))
    except Exception:
        pass
    try:
        for drawing in page.get_drawings():
            r = drawing.get("rect")
            if r is not None:
                add_box((r.x0, r.y0, r.x1, r.y1))
    except Exception:
        pass

    if not boxes:
        return None
    bx0 = min(b[0] for b in boxes)
    by0 = min(b[1] for b in boxes)
    bx1 = max(b[2] for b in boxes)
    by1 = max(b[3] for b in boxes)
    # Ignore tiny clusters that are likely glyph decorations.
    if (bx1 - bx0) * (by1 - by0) < 0.012 * rect.width * rect.height:
        return None
    return (
        max(0.0, bx0 - 4),
        max(0.0, by0 - 4),
        min(rect.width, bx1 + 4),
        min(rect.height, by1 + 4),
    )


def _crop_rect_for_caption(
    page: Any,
    cap_bbox: tuple[float, float, float, float],
    kind: str,
) -> tuple[float, float, float, float]:
    rect = page.rect
    w, h = rect.width, rect.height
    cx0, cy0, cx1, cy1 = cap_bbox
    cap_w = cx1 - cx0
    full_width = cap_w >= 0.58 * w
    if full_width:
        x0, x1 = 0.04 * w, 0.96 * w
    elif (cx0 + cx1) / 2.0 < w / 2.0:
        x0, x1 = 0.03 * w, 0.50 * w
    else:
        x0, x1 = 0.50 * w, 0.97 * w

    # Caption below figure (common for figures); caption above table (common for tables).
    prefer_above = kind == "figure" or cy0 > 0.42 * h
    if prefer_above:
        search_top = max(0.02 * h, cy0 - 0.58 * h)
        search_bottom = max(0.02 * h, cy0 - 2)
        visual = _resolve_visual_bbox(page, x0, x1, search_top, search_bottom)
        if visual:
            vx0, vy0, vx1, vy1 = visual
            # Avoid swallowing the title/header area above the figure.
            if vy1 > search_bottom:
                vy1 = search_bottom
            if vy0 < 0.045 * h:
                vy0 = 0.045 * h
            if (vx1 - vx0) * (vy1 - vy0) >= 0.012 * w * h:
                return (max(0, vx0), max(0, vy0), min(w, vx1), min(h, vy1))
        fallback_top = max(0.06 * h, cy0 - 0.38 * h)
        return (x0, fallback_top, x1, max(fallback_top + 8, cy0 - 2))
    else:
        search_top = min(h - 0.02 * h, cy1 + 2)
        search_bottom = min(0.98 * h, cy1 + 0.58 * h)
        visual = _resolve_visual_bbox(page, x0, x1, search_top, search_bottom)
        if visual:
            vx0, vy0, vx1, vy1 = visual
            if (vx1 - vx0) * (vy1 - vy0) >= 0.012 * w * h:
                return (max(0, vx0), max(0, vy0), min(w, vx1), min(h, vy1))
        fallback_bottom = min(0.94 * h, cy1 + 0.38 * h)
        return (x0, min(fallback_bottom - 8, cy1 + 2), x1, fallback_bottom)


def _save_clip(page: Any, bbox: tuple[float, float, float, float], out_path: Path, zoom: float = 2.2) -> dict[str, Any] | None:
    try:
        x0, y0, x1, y1 = bbox
        if x1 - x0 < 8 or y1 - y0 < 8:
            return None
        clip = fitz.Rect(x0, y0, x1, y1)
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), clip=clip, alpha=False)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        pix.save(str(out_path))
        return {"path": str(out_path).replace("\\", "/"), "width_px": pix.width, "height_px": pix.height}
    except Exception:
        return None


def _extract_page_blocks(page: Any, page_number: int) -> tuple[list[dict[str, Any]], float]:
    """Return text blocks with font metadata and body font size."""
    raw = page.get_text("dict")
    blocks: list[dict[str, Any]] = []
    size_weight: list[float] = []
    for b in raw.get("blocks", []):
        if b.get("type") != 0:
            continue
        size, bold_ratio, text = _avg_font_size(b)
        if not text:
            continue
        bbox = tuple(float(v) for v in b.get("bbox", (0, 0, 0, 0)))
        blocks.append({
            "kind": "text",
            "page": page_number,
            "bbox": bbox,
            "text": text,
            "font_size": round(float(size), 2),
            "bold_ratio": round(float(bold_ratio), 2),
        })
        n = max(1, len(text))
        size_weight.extend([float(size)] * min(n, 120))
    body = statistics.median(size_weight) if size_weight else 10.0
    blocks.sort(key=lambda x: (round(x["bbox"][1], 1), round(x["bbox"][0], 1)))
    return blocks, body


def _clean_paragraph(text: str) -> str:
    t = normalize_ws(text)
    t = re.sub(r"(\w)-\s+(\w)", r"\1\2", t)
    return t


def _ocr_page(page: Any, lang: str = "eng") -> str:
    tesseract = find_executable("tesseract")
    if not tesseract:
        return ""
    tmp_dir = Path(os.environ.get("TMPDIR") or os.environ.get("TEMP") or "/tmp") / "academic_slides_ocr"
    tmp_dir.mkdir(parents=True, exist_ok=True)
    img = tmp_dir / f"page_{page.number + 1}.png"
    try:
        pix = page.get_pixmap(matrix=fitz.Matrix(2.0, 2.0), alpha=False)
        pix.save(str(img))
        res = run_command([tesseract, str(img), "stdout", "-l", lang, "--psm", "3"], timeout=90)
        if res["ok"] and res["stdout"].strip():
            return res["stdout"].strip()
        if lang != "eng":
            res = run_command([tesseract, str(img), "stdout", "-l", "eng", "--psm", "3"], timeout=90)
            if res["ok"]:
                return res["stdout"].strip()
    except Exception:
        pass
    return ""


def extract_pdf(path: str | os.PathLike[str], work_dir: str | os.PathLike[str], logger: Any = None) -> dict[str, Any]:
    pdf_path = Path(path)
    work = ensure_dir(work_dir)
    fig_dir = ensure_dir(work / "figures")
    table_dir = ensure_dir(work / "tables")
    doc = fitz.open(str(pdf_path))
    page_count = doc.page_count
    metadata = dict(doc.metadata or {})
    pages: list[dict[str, Any]] = []
    all_blocks: list[dict[str, Any]] = []
    page_dims: list[dict[str, float]] = []
    page_texts: list[str] = []
    ocr_used = False
    ocr_pages: list[int] = []

    for i in range(page_count):
        page = doc[i]
        blocks, body_size = _extract_page_blocks(page, i + 1)
        page_texts.append(normalize_ws(page.get_text("text")))
        page_dims.append({"width_pt": round(page.rect.width, 2), "height_pt": round(page.rect.height, 2)})
        pages.append({
            "number": i + 1,
            "width_pt": round(page.rect.width, 2),
            "height_pt": round(page.rect.height, 2),
            "body_font_size": round(body_size, 2),
            "blocks": blocks,
        })
        all_blocks.extend(blocks)

    # OCR fallback for image-only PDFs.
    low_text_pages = [i for i, txt in enumerate(page_texts) if len(txt.strip()) < 40]
    if page_count and len(low_text_pages) >= max(1, int(page_count * 0.6)):
        lang = "eng+chi_sim" if re.search(r"[\u4e00-\u9fff]", " ".join(page_texts[:3])) else "eng"
        if find_executable("tesseract"):
            for i in low_text_pages:
                txt = _ocr_page(doc[i], lang=lang)
                if txt:
                    ocr_used = True
                    ocr_pages.append(i + 1)
                    page_texts[i] = normalize_ws(txt)
                    # Replace pseudo-blocks on the page with one OCR block, preserving page anchor.
                    pages[i]["blocks"] = [{
                        "kind": "text", "page": i + 1, "bbox": [0.0, 0.0, float(doc[i].rect.width), float(doc[i].rect.height)],
                        "text": normalize_ws(txt), "font_size": 10.0, "bold_ratio": 0.0, "ocr": True,
                    }]
                    all_blocks.extend(pages[i]["blocks"])
            if logger:
                logger.log("ocr", f"OCR applied to {len(ocr_pages)} page(s)", pages=ocr_pages)
        elif logger:
            logger.log("ocr_unavailable", "PDF has little extractable text and tesseract is unavailable", low_text_pages=low_text_pages)

    # Determine body font size across the document.
    weighted_sizes: list[float] = []
    for p in pages:
        for b in p["blocks"]:
            weighted_sizes.extend([b["font_size"]] * min(120, max(1, len(b["text"]))))
    body_font = statistics.median(weighted_sizes) if weighted_sizes else 10.0

    # Section-aware reading order.
    paragraphs: list[dict[str, Any]] = []
    sections: list[dict[str, Any]] = []
    current_section = "Front matter"
    para_id = 0
    seen_footer: set[str] = set()
    for p in pages:
        pno = p["number"]
        h = p["height_pt"]
        current_heading_obj = None
        blocks = p["blocks"]
        for b in blocks:
            text = _clean_paragraph(b["text"])
            if not text:
                continue
            y0 = b["bbox"][1]
            # Repeated headers/footers are tiny text at the page edge.
            if (y0 < 0.035 * h or b["bbox"][3] > 0.965 * h) and b["font_size"] < body_font * 0.85:
                key = re.sub(r"\d+", "#", text[:80])
                if key in seen_footer or len(text) < 12:
                    seen_footer.add(key)
                    continue
            heading = _is_heading(text, b["font_size"], b["bold_ratio"], body_font)
            if heading:
                current_section = _normalise_section(_section_from_heading(text))
                current_heading_obj = {
                    "heading": text[:160],
                    "section": current_section,
                    "page": pno,
                    "bbox": list(b["bbox"]),
                    "font_size": b["font_size"],
                }
                sections.append(current_heading_obj)
                b["is_heading"] = True
                continue
            if len(text) < 4:
                continue
            para_id += 1
            item = {
                "id": f"p{para_id}",
                "page": pno,
                "section": current_section,
                "text": text,
                "bbox": [round(float(v), 2) for v in b["bbox"]],
                "font_size": b["font_size"],
                "ocr": bool(b.get("ocr")),
            }
            paragraphs.append(item)

    # Title and authors from page 1.
    title = ""
    authors = ""
    first_page = pages[0]["blocks"] if pages else []
    if first_page:
        top_blocks = [b for b in first_page if b["bbox"][1] < 0.48 * pages[0]["height_pt"] and 8 <= len(b["text"]) <= 300]
        # The title is the largest type on the first page; a long abstract block
        # must not outrank it merely because it contains more characters.
        top_blocks.sort(key=lambda b: (round(float(b["font_size"]), 1), min(len(b["text"]), 120)), reverse=True)
        if top_blocks:
            title = clip_text(top_blocks[0]["text"], 260, "")
        meta_title = normalize_ws(str(metadata.get("title") or ""))
        if meta_title and (len(meta_title) > 8) and not re.search(r"^(untitled|microsoft word|title)", meta_title, re.I):
            if not title or meta_title.lower() in title.lower() or title.lower() in meta_title.lower():
                title = meta_title
        if top_blocks:
            title_bbox = top_blocks[0]["bbox"]
            below = [b for b in first_page if b["bbox"][1] > title_bbox[3] - 2 and b["bbox"][1] < title_bbox[3] + 0.12 * pages[0]["height_pt"] and len(b["text"]) < 300]
            below.sort(key=lambda b: b["bbox"][1])
            if below:
                authors = clip_text(below[0]["text"], 240, "")
    if not title:
        title = str(metadata.get("title") or pdf_path.stem).strip() or pdf_path.stem

    # Abstract.
    abstract = ""
    abs_parts = []
    in_abs = False
    for p in paragraphs:
        sec = p["section"].lower()
        if sec == "abstract" or "abstract" in sec or "摘要" in sec:
            in_abs = True
        elif in_abs and sec in {"introduction", "methods", "results", "discussion", "conclusion"}:
            in_abs = False
            break
        if in_abs:
            abs_parts.append(p["text"])
    abstract = normalize_ws(" ".join(abs_parts))[:3000]
    if not abstract:
        # First substantial paragraph after the title.
        for p in paragraphs[:12]:
            if p["page"] == 1 and len(p["text"]) > 220:
                abstract = p["text"][:3000]
                break

    # Captions and figure/table crops.
    figures: list[dict[str, Any]] = []
    tables: list[dict[str, Any]] = []
    caption_blocks: list[dict[str, Any]] = []
    for p in pages:
        for b in p["blocks"]:
            text = normalize_ws(b["text"])
            mfig = CAPTION_FIGURE_RE.match(text)
            mtab = CAPTION_TABLE_RE.match(text)
            if mfig:
                label, rest = mfig.group(1), mfig.group(2).strip()
                score = 0
                if re.match(r"^[.:：\-—|]", text[len(mfig.group(0)) - len(rest) - 1:]) if rest else False:
                    score += 1
                if b["font_size"] <= body_font * 1.05:
                    score += 1
                if CAPTION_NOT_CLAIM_RE.search(rest[:140]):
                    score -= 4
                if len(text) < 12 or len(text) > 1800:
                    score -= 2
                if score >= 0:
                    prefix = re.match(r"^\s*(?:图|表|Figure|Fig\.?|Table)\s*[0-9A-Za-z]+", text, re.I)
                    label_text = normalize_ws(prefix.group(0)) if prefix else f"Figure {label}"
                    caption_blocks.append({"kind": "figure", "label": label_text, "caption": text, "page": p["number"], "bbox": b["bbox"], "score": score})
            elif mtab:
                label, rest = mtab.group(1), mtab.group(2).strip()
                if len(text) >= 8 and len(text) <= 1800 and not CAPTION_NOT_CLAIM_RE.search(rest[:100]):
                    prefix = re.match(r"^\s*(?:表|Table)\s*[0-9A-Za-z]+", text, re.I)
                    label_text = normalize_ws(prefix.group(0)) if prefix else f"Table {label}"
                    caption_blocks.append({"kind": "table", "label": label_text, "caption": text, "page": p["number"], "bbox": b["bbox"], "score": 2})

    # Table extraction via PyMuPDF, if available.
    table_by_page: dict[int, list[Any]] = {}
    for i in range(page_count):
        try:
            finder = doc[i].find_tables()
            if finder and getattr(finder, "tables", None):
                table_by_page[i + 1] = list(finder.tables)
        except Exception:
            pass

    caption_blocks.sort(key=lambda c: (c["page"], c["bbox"][1], c["bbox"][0]))
    used_table_bboxes: set[str] = set()
    for idx, cap in enumerate(caption_blocks, start=1):
        pno = cap["page"]
        page = doc[pno - 1]
        kind = cap["kind"]
        crop_box = _crop_rect_for_caption(page, tuple(cap["bbox"]), kind)
        prefix = "fig" if kind == "figure" else "table"
        safe_label = re.sub(r"[^A-Za-z0-9]+", "_", cap["label"]).strip("_").lower()
        filename = f"{prefix}_{idx:02d}_{safe_label}.png"
        saved = _save_clip(page, crop_box, (fig_dir if kind == "figure" else table_dir) / filename)
        item: dict[str, Any] = {
            "id": f"{prefix}-{idx}",
            "kind": kind,
            "label": cap["label"],
            "caption": cap["caption"],
            "page": pno,
            "bbox_pt": [round(float(v), 2) for v in cap["bbox"]],
            "crop_bbox_pt": [round(float(v), 2) for v in crop_box],
            "crop_path": saved["path"] if saved else None,
            "crop_px": [saved["width_px"], saved["height_px"]] if saved else None,
            "data_extracted": False,
            "source_type": "original_pdf_crop",
            "note": "Figure/table is kept as an original crop; data are not digitized from a bitmap.",
        }
        if kind == "figure":
            # Record embedded image info for provenance; never invent values.
            try:
                imgs = page.get_image_info(xrefs=True)
                item["embedded_images"] = [
                    {"width": im.get("width"), "height": im.get("height"), "bbox": [round(float(v), 2) for v in im.get("bbox", [])]}
                    for im in imgs
                    if im.get("bbox") and float(im["bbox"][2]) - float(im["bbox"][0]) > 20
                ][:8]
            except Exception:
                item["embedded_images"] = []
            figures.append(item)
        else:
            # Attach a table grid if PyMuPDF found one on this page.
            page_tables = table_by_page.get(pno, [])
            best = None
            best_dist = 1e18
            for t in page_tables:
                try:
                    tb = tuple(float(v) for v in t.bbox)
                    key = f"{pno}:{round(tb[0], 1)}:{round(tb[1], 1)}:{round(tb[2], 1)}:{round(tb[3], 1)}"
                    cy = cap["bbox"][1]
                    dist = min(abs(cy - tb[3]), abs(tb[1] - cy))
                    if dist < best_dist and key not in used_table_bboxes:
                        best, best_dist, best_key = t, dist, key
                except Exception:
                    continue
            if best is not None and best_dist < 120:
                try:
                    data = best.extract()
                    rows = [[("" if c is None else str(c)) for c in row] for row in data]
                    rows = [r for r in rows if any(c.strip() for c in r)]
                    if rows:
                        csv_path = table_dir / f"{prefix}_{idx:02d}_{safe_label}.csv"
                        with open(csv_path, "w", newline="", encoding="utf-8") as fh:
                            writer = csv.writer(fh)
                            writer.writerows(rows)
                        item["data_extracted"] = True
                        item["source_type"] = "table_grid_extracted_from_pdf"
                        item["rows"] = len(rows)
                        item["columns"] = max(len(r) for r in rows)
                        item["data_csv"] = str(csv_path).replace("\\", "/")
                        item["table_text"] = "\n".join("\t".join(r) for r in rows[:60])
                        item["note"] = "Table cells were extracted from the PDF text layer; verify merged-cell interpretation before restyling."
                        used_table_bboxes.add(best_key)
                        # Use exact table bbox plus a small margin for the crop.
                        tb = best.bbox
                        exact_box = (max(0, float(tb[0]) - 3), max(0, float(tb[1]) - 3), min(page.rect.width, float(tb[2]) + 3), min(page.rect.height, float(tb[3]) + 3))
                        saved2 = _save_clip(page, exact_box, (table_dir / f"{prefix}_{idx:02d}_{safe_label}.png"))
                        if saved2:
                            item["crop_path"] = saved2["path"]
                            item["crop_px"] = [saved2["width_px"], saved2["height_px"]]
                except Exception:
                    pass
            tables.append(item)

    # References section.
    refs = []
    in_refs = False
    for p in paragraphs:
        if p["section"] == "References":
            in_refs = True
        elif in_refs and p["section"] not in {"References", "Appendix"}:
            in_refs = False
        if in_refs and len(p["text"]) > 20:
            refs.append({"page": p["page"], "text": p["text"]})
    references = [r["text"] for r in refs[:80]]

    # Year / DOI from first pages.
    front_text = " ".join(page_texts[:2])
    year_match = re.search(r"(?:19|20)\d{2}", str(metadata.get("creationDate") or "") + " " + front_text)
    year = year_match.group(0) if year_match else None
    doi_match = re.search(r"\b10\.\d{4,9}/[-._;()/:A-Za-z0-9]+\b", front_text)
    doi = doi_match.group(0).rstrip(".,;") if doi_match else None

    doc.close()

    paper = {
        "format": "pdf",
        "source": str(pdf_path).replace("\\", "/"),
        "source_name": pdf_path.name,
        "source_sha256": sha256_file(pdf_path),
        "page_count": page_count,
        "metadata": metadata,
        "title": title,
        "authors": authors,
        "year": year,
        "doi": doi,
        "abstract": abstract,
        "sections": sections,
        "paragraphs": paragraphs,
        "figures": figures,
        "tables": tables,
        "references": references,
        "pages": [{"number": p["number"], "text_chars": len(" ".join(b["text"] for b in p["blocks"])), "ocr": bool(p["blocks"] and p["blocks"][0].get("ocr"))} for p in pages],
        "ocr_used": ocr_used,
        "ocr_pages": ocr_pages,
        "uncertainty": [],
    }
    if ocr_used:
        paper["uncertainty"].append(f"OCR was used on page(s) {ocr_pages}; quote punctuation and symbols may be imperfect.")
    if not paragraphs:
        paper["uncertainty"].append("No extractable prose was found; the deck cannot assert paper-specific results without manual inspection.")
    return paper


def _extract_docx(path: str | os.PathLike[str], work_dir: str | os.PathLike[str]) -> dict[str, Any]:
    from docx import Document

    doc = Document(str(path))
    paragraphs: list[dict[str, Any]] = []
    sections: list[dict[str, Any]] = []
    current = "Front matter"
    title = ""
    for i, para in enumerate(doc.paragraphs):
        text = normalize_ws(para.text)
        if not text:
            continue
        style = (para.style.name if para.style else "") or ""
        heading = style.lower().startswith("heading") or style.lower() in {"title", "subtitle"}
        if heading:
            current = _normalise_section(text)
            sections.append({"heading": text[:160], "section": current, "page": None, "anchor": f"para {i + 1}", "font_size": None})
            if not title and style.lower() == "title":
                title = text
            continue
        paragraphs.append({
            "id": f"p{len(paragraphs) + 1}",
            "page": None,
            "section": current,
            "text": text,
            "anchor": f"para {i + 1}",
            "bbox": None,
            "font_size": None,
        })
    if not title and paragraphs:
        title = clip_text(paragraphs[0]["text"], 220, "")
    abstract = " ".join(p["text"] for p in paragraphs if p["section"].lower() == "abstract")
    return {
        "format": "docx",
        "source": str(path).replace("\\", "/"),
        "source_name": Path(path).name,
        "source_sha256": sha256_file(path),
        "page_count": None,
        "metadata": {},
        "title": title or Path(path).stem,
        "authors": "",
        "year": None,
        "doi": None,
        "abstract": abstract or (paragraphs[0]["text"] if paragraphs else ""),
        "sections": sections,
        "paragraphs": paragraphs,
        "figures": [],
        "tables": [],
        "references": [p["text"] for p in paragraphs if p["section"] == "References"],
        "pages": [],
        "ocr_used": False,
        "ocr_pages": [],
        "uncertainty": ["DOCX extraction preserves paragraph anchors, not typeset page numbers."],
    }


def _extract_markdown(path: str | os.PathLike[str], work_dir: str | os.PathLike[str]) -> dict[str, Any]:
    text = Path(path).read_text(encoding="utf-8", errors="replace")
    lines = text.splitlines()
    paragraphs: list[dict[str, Any]] = []
    sections: list[dict[str, Any]] = []
    current = "Front matter"
    title = ""
    buf: list[str] = []
    start_line = 0

    def flush() -> None:
        nonlocal buf
        if not buf:
            return
        t = normalize_ws(" ".join(buf))
        buf = []
        if t:
            paragraphs.append({
                "id": f"p{len(paragraphs) + 1}",
                "page": None,
                "section": current,
                "text": t,
                "anchor": f"lines {start_line}-{last_line}",
                "bbox": None,
                "font_size": None,
            })

    last_line = 0
    for i, line in enumerate(lines, start=1):
        s = line.strip()
        if s.startswith("#"):
            flush()
            level = len(s) - len(s.lstrip("#"))
            heading = s.lstrip("#").strip()
            if level == 1 and not title:
                title = heading
                current = "Front matter"
                continue
            current = _normalise_section(heading)
            sections.append({"heading": heading[:160], "section": current, "page": None, "anchor": f"line {i}", "font_size": None})
            start_line = i
            continue
        if not s:
            flush()
            start_line = i + 1
            continue
        if not buf:
            start_line = i
        buf.append(s)
        last_line = i
    flush()
    abstract = " ".join(p["text"] for p in paragraphs if p["section"].lower() == "abstract")
    return {
        "format": "markdown",
        "source": str(path).replace("\\", "/"),
        "source_name": Path(path).name,
        "source_sha256": sha256_file(path),
        "page_count": None,
        "metadata": {},
        "title": title or Path(path).stem,
        "authors": "",
        "year": None,
        "doi": None,
        "abstract": abstract or (paragraphs[0]["text"] if paragraphs else ""),
        "sections": sections,
        "paragraphs": paragraphs,
        "figures": [],
        "tables": [],
        "references": [p["text"] for p in paragraphs if p["section"] == "References"],
        "pages": [],
        "ocr_used": False,
        "ocr_pages": [],
        "uncertainty": ["Markdown extraction preserves line anchors, not page numbers."],
    }


def _extract_text(path: str | os.PathLike[str], work_dir: str | os.PathLike[str]) -> dict[str, Any]:
    text = Path(path).read_text(encoding="utf-8", errors="replace")
    # Treat plain text like markdown without heading syntax: detect section-like lines.
    paragraphs = []
    current = "Body"
    for i, line in enumerate(text.splitlines(), start=1):
        s = normalize_ws(line)
        if not s:
            continue
        if len(s) < 80 and SECTION_RE.match(s):
            current = _normalise_section(s)
            continue
        paragraphs.append({
            "id": f"p{len(paragraphs) + 1}", "page": None, "section": current, "text": s,
            "anchor": f"line {i}", "bbox": None, "font_size": None,
        })
    title = Path(path).stem
    return {
        "format": "text",
        "source": str(path).replace("\\", "/"),
        "source_name": Path(path).name,
        "source_sha256": sha256_file(path),
        "page_count": None,
        "metadata": {},
        "title": title,
        "authors": "",
        "year": None,
        "doi": None,
        "abstract": paragraphs[0]["text"] if paragraphs else "",
        "sections": [],
        "paragraphs": paragraphs,
        "figures": [],
        "tables": [],
        "references": [],
        "pages": [],
        "ocr_used": False,
        "ocr_pages": [],
        "uncertainty": ["Plain-text extraction preserves line anchors, not page numbers."],
    }


def _extract_tex(path: str | os.PathLike[str], work_dir: str | os.PathLike[str]) -> dict[str, Any]:
    raw = Path(path).read_text(encoding="utf-8", errors="replace")
    body = re.sub(r"%.*", "", raw)
    body = re.sub(r"\\begin\{(?:figure|table)\*?\}.*?\\end\{(?:figure|table)\*?\}", " ", body, flags=re.S)
    body = re.sub(r"\\(?:cite|ref|label|eqref)\{[^}]*\}", " ", body)
    body = re.sub(r"\\[a-zA-Z]+\*?(?:\[[^\]]*\])?(?:\{[^{}]*\})?", " ", body)
    body = re.sub(r"[{}]", " ", body)
    body = normalize_ws(body)
    return _extract_text_from_string(body, path, work_dir, fmt="tex")


def _extract_text_from_string(text: str, path: str | os.PathLike[str], work_dir: str | os.PathLike[str], fmt: str = "text") -> dict[str, Any]:
    paragraphs = []
    for i, sent in enumerate(split_sentences(text)):
        if len(sent) > 20:
            paragraphs.append({
                "id": f"p{len(paragraphs) + 1}", "page": None, "section": "Body", "text": sent,
                "anchor": f"text paragraph {i + 1}", "bbox": None, "font_size": None,
            })
    return {
        "format": fmt,
        "source": str(path).replace("\\", "/"),
        "source_name": Path(path).name,
        "source_sha256": sha256_file(path),
        "page_count": None,
        "metadata": {},
        "title": Path(path).stem,
        "authors": "",
        "year": None,
        "doi": None,
        "abstract": paragraphs[0]["text"] if paragraphs else "",
        "sections": [],
        "paragraphs": paragraphs,
        "figures": [],
        "tables": [],
        "references": [],
        "pages": [],
        "ocr_used": False,
        "ocr_pages": [],
        "uncertainty": ["TeX was converted to plain text; equations and figure data require separate inspection."],
    }


def extract_source(path: str | os.PathLike[str], work_dir: str | os.PathLike[str], logger: Any = None) -> dict[str, Any]:
    p = Path(path)
    ext = p.suffix.lower()
    if ext == ".pdf":
        return extract_pdf(p, work_dir, logger=logger)
    if ext == ".docx":
        return _extract_docx(p, work_dir)
    if ext in {".md", ".markdown"}:
        return _extract_markdown(p, work_dir)
    if ext == ".tex":
        return _extract_tex(p, work_dir)
    if ext in {".txt", ".text", ".rtf", ".html", ".htm"}:
        return _extract_text(p, work_dir)
    raise ValueError(f"Unsupported source format: {ext}")


def build_evidence_corpus(paper: dict[str, Any]) -> dict[str, Any]:
    """Index exact source text by page and section for evidence verification."""
    by_page: dict[str, str] = {}
    for para in paper.get("paragraphs", []):
        pno = "none" if para.get("page") is None else str(para["page"])
        by_page[pno] = (by_page.get(pno, "") + " " + para.get("text", "")).strip()
    all_text = " ".join(p.get("text", "") for p in paper.get("paragraphs", []))
    for f in paper.get("figures", []) + paper.get("tables", []):
        pno = "none" if f.get("page") is None else str(f["page"])
        by_page[pno] = (by_page.get(pno, "") + " " + f.get("caption", "")).strip()
        all_text += " " + f.get("caption", "")
    return {"by_page": by_page, "all_text": all_text}
