"""Template-preserving editable PPTX generation and single-slide local editing."""

from __future__ import annotations

import hashlib
import math
import os
import re
import zipfile
from pathlib import Path
from typing import Any

from PIL import Image
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from .util import (
    clip_text,
    ensure_dir,
    is_cjk,
    normalize_ws,
    sha256_file,
    write_json,
)


# ---------------------------------------------------------------------------
# Low-level helpers
# ---------------------------------------------------------------------------

def _rgb(value: str | None, default: tuple[int, int, int] = (34, 34, 34)) -> RGBColor:
    if not value:
        value = "222222"
    v = str(value).strip().lstrip("#")
    if not re.fullmatch(r"[0-9A-Fa-f]{6}", v):
        return RGBColor(*default)
    return RGBColor(int(v[0:2], 16), int(v[2:4], 16), int(v[4:6], 16))


def _blend(a: str | None, b: str | None, t: float = 0.45) -> RGBColor:
    ca = _rgb(a)
    cb = _rgb(b, (255, 255, 255))
    vals = [int(round(ca[i] * t + cb[i] * (1 - t))) for i in range(3)]
    return RGBColor(*vals)


def _set_east_asian_font(run: Any, font_name: str | None) -> None:
    if not font_name:
        return
    try:
        rpr = run._r.get_or_add_rPr()
        ea = rpr.find(qn("a:ea"))
        if ea is None:
            ea = etree.SubElement(rpr, qn("a:ea"))
        ea.set("typeface", font_name)
    except Exception:
        pass


def _set_run_font(
    run: Any,
    font_name: str | None = None,
    size_pt: float | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
    color: RGBColor | None = None,
    cjk_font: str | None = None,
) -> None:
    if font_name:
        run.font.name = font_name
    if size_pt:
        run.font.size = Pt(float(size_pt))
    if bold is not None:
        run.font.bold = bool(bold)
    if italic is not None:
        run.font.italic = bool(italic)
    if color is not None:
        run.font.color.rgb = color
    _set_east_asian_font(run, cjk_font or font_name)


def _clear_text_frame(tf: Any) -> None:
    tf.clear()
    try:
        tf.word_wrap = True
    except Exception:
        pass


def _add_run(paragraph: Any, text: str, **kwargs: Any) -> Any:
    run = paragraph.add_run()
    run.text = str(text)
    _set_run_font(run, **kwargs)
    return run


def _display_units(text: str) -> float:
    """Approximate text width in em units (CJK = 1, Latin = ~0.55)."""
    total = 0.0
    for ch in str(text):
        if "\u3400" <= ch <= "\u9fff":
            total += 1.0
        elif ch in "，。；：！？、（）【】《》":
            total += 1.0
        elif ch.isupper():
            total += 0.64
        elif ch.isspace():
            total += 0.3
        else:
            total += 0.53
    return total


def _estimate_lines(text: str, width_in: float, font_pt: float) -> int:
    if width_in <= 0.2:
        return 99
    width_pt = width_in * 72.0
    per_line_em = max(2.0, width_pt / max(6.0, font_pt) - 1.2)
    total = _display_units(text)
    return max(1, int(math.ceil(total / per_line_em)))


def _fit_bullet_size(
    bullets: list[str],
    width_in: float,
    height_in: float,
    base_pt: float,
    min_pt: float = 12.0,
    max_pt: float = 30.0,
) -> tuple[float, bool]:
    """Choose the largest font size that likely fits; return (size, fits)."""
    size = min(float(base_pt), float(max_pt))
    min_size = min(float(min_pt), size)
    while size >= min_size - 0.01:
        total_h = 0.0
        for i, b in enumerate(bullets):
            lines = _estimate_lines(str(b), width_in, size)
            total_h += lines * size * 1.24 / 72.0
            if i < len(bullets) - 1:
                total_h += max(4.0, size * 0.36) / 72.0
        if total_h <= height_in * 0.91:
            return round(size, 1), True
        size -= 0.5
    return round(min_size, 1), False


def _fit_single_line_size(text: str, width_in: float, base_pt: float, min_pt: float = 16.0, max_pt: float = 40.0) -> float:
    size = min(float(base_pt), float(max_pt))
    while size > min_pt:
        if _estimate_lines(text, width_in, size) <= 1:
            return round(size, 1)
        size -= 1.0
    return round(min_pt, 1)


def _shape_box(shape: Any, slide_w: float, slide_h: float) -> tuple[float, float, float, float]:
    def conv(v: Any) -> float | None:
        try:
            return float(v) / 914400.0
        except Exception:
            return None

    left = conv(getattr(shape, "left", None))
    top = conv(getattr(shape, "top", None))
    width = conv(getattr(shape, "width", None))
    height = conv(getattr(shape, "height", None))
    if left is None:
        left = 0.55
    if top is None:
        top = 0.45
    if width is None:
        width = slide_w - 1.1
    if height is None:
        height = slide_h - 1.0
    return left, top, width, height


def _delete_shape(shape: Any) -> None:
    try:
        el = shape._element
        el.getparent().remove(el)
    except Exception:
        pass


def _placeholder_kind(shape: Any) -> str:
    try:
        if not shape.is_placeholder:
            return ""
        t = shape.placeholder_format.type
        name = str(getattr(t, "name", "") or str(t).split(".")[-1])
        return re.sub(r"\s*\(\d+\)\s*$", "", name).upper()
    except Exception:
        return ""


def _is_title_shape(shape: Any) -> bool:
    try:
        if shape == shape.part.slide.shapes.title:
            return True
    except Exception:
        pass
    return "TITLE" in _placeholder_kind(shape) and "SUBTITLE" not in _placeholder_kind(shape)


def _find_title(slide: Any) -> Any | None:
    try:
        if slide.shapes.title is not None:
            return slide.shapes.title
    except Exception:
        pass
    candidates = []
    h = float(getattr(slide.part, "slide_height", 6858000) or 6858000) / 914400.0
    for sh in slide.shapes:
        if not getattr(sh, "has_text_frame", False):
            continue
        try:
            top = float(sh.top) / 914400.0
        except Exception:
            top = 99.0
        if top < h * 0.30:
            candidates.append(sh)
    candidates.sort(key=lambda s: (float(getattr(s, "top", 0) or 0)), reverse=False)
    return candidates[0] if candidates else None


def _find_body(slide: Any, exclude: set[Any] | None = None) -> Any | None:
    exclude = exclude or []
    exclude_keys = {id(x._element) for x in exclude if hasattr(x, "_element")}
    title_shape = _find_title(slide)
    title_key = id(title_shape._element) if title_shape is not None and hasattr(title_shape, "_element") else None

    def candidates(kinds: set[str]) -> list[Any]:
        out = []
        for sh in slide.placeholders:
            if id(getattr(sh, "_element", None)) in exclude_keys or id(getattr(sh, "_element", None)) == title_key:
                continue
            kind = _placeholder_kind(sh)
            if kind in kinds:
                out.append(sh)
        return out

    # Prefer a real text/body placeholder over a generic OBJECT slot. In layouts
    # such as "Content with Caption", the large OBJECT is the picture and the
    # BODY placeholder is the caption/content slot; choosing by area alone would
    # put bullet text into the picture area.
    for kinds in ({"BODY", "CONTENT", "VERTICAL_BODY"}, {"OBJECT", "CHART", "TABLE"}):
        phs = candidates(kinds)
        if phs:
            phs.sort(key=lambda s: float(getattr(s, "width", 0) or 0) * float(getattr(s, "height", 0) or 0), reverse=True)
            return phs[0]
    # Custom text area fallback: largest text shape that is not the title and not a tiny footer.
    best = None
    best_area = 0.0
    for sh in slide.shapes:
        if not getattr(sh, "has_text_frame", False):
            continue
        if id(getattr(sh, "_element", None)) in exclude_keys or id(getattr(sh, "_element", None)) == title_key:
            continue
        area = float(getattr(sh, "width", 0) or 0) * float(getattr(sh, "height", 0) or 0)
        if area > best_area:
            best, best_area = sh, area
    return best


def _find_subtitle(slide: Any, title: Any | None = None) -> Any | None:
    for sh in slide.placeholders:
        if "SUBTITLE" in _placeholder_kind(sh):
            return sh
    return _find_body(slide, exclude=[title] if title is not None else [])


def _find_picture_placeholder(slide: Any, body: Any | None = None, title: Any | None = None) -> Any | None:
    """Find the template's intended image slot (PICTURE, or a spare large OBJECT)."""
    exclude_keys = {id(x._element) for x in (body, title) if x is not None and hasattr(x, "_element")}
    spare_objects = []
    for sh in slide.placeholders:
        if id(getattr(sh, "_element", None)) in exclude_keys:
            continue
        kind = _placeholder_kind(sh)
        if "PICTURE" in kind:
            return sh
        if kind == "OBJECT":
            spare_objects.append(sh)
    if spare_objects:
        spare_objects.sort(key=lambda s: float(getattr(s, "width", 0) or 0) * float(getattr(s, "height", 0) or 0), reverse=True)
        cand = spare_objects[0]
        # Only treat it as an image slot when it is a substantial region, not a tiny icon/caption.
        w = float(getattr(cand, "width", 0) or 0)
        h = float(getattr(cand, "height", 0) or 0)
        if w * h >= 4.0:
            return cand
    return None


def _remove_unused_placeholders(slide: Any, keep: Any) -> None:
    keep_keys: set[int] = set()
    for item in keep or []:
        if item is None:
            continue
        el = getattr(item, "_element", item)
        try:
            keep_keys.add(id(el))
        except Exception:
            pass
    for sh in list(slide.placeholders):
        kind = _placeholder_kind(sh)
        if id(getattr(sh, "_element", None)) in keep_keys:
            continue
        if kind in {"FOOTER", "SLIDE_NUMBER", "DATE"}:
            continue
        _delete_shape(sh)


def _remove_all_slides(prs: Any) -> int:
    sld_id_lst = prs.slides._sldIdLst
    removed = 0
    for sld_id in list(sld_id_lst):
        r_id = sld_id.rId
        prs.part.drop_rel(r_id)
        sld_id_lst.remove(sld_id)
        removed += 1
    return removed


def _remove_slide_by_index(prs: Any, index_1based: int) -> bool:
    slides = list(prs.slides._sldIdLst)
    if index_1based < 1 or index_1based > len(slides):
        return False
    sld_id = slides[index_1based - 1]
    prs.part.drop_rel(sld_id.rId)
    prs.slides._sldIdLst.remove(sld_id)
    return True


def _canonical_ph_kind(kind: str) -> str:
    k = (kind or "").upper()
    if "TITLE" in k:
        return "TITLE"
    if k in {"BODY", "OBJECT", "CONTENT", "VERTICAL_BODY", "CHART", "TABLE"}:
        return "BODY"
    if "PICTURE" in k:
        return "PICTURE"
    if "SUBTITLE" in k:
        return "SUBTITLE"
    return k


def _fix_inherited_geometry(slide: Any, prs: Any) -> None:
    """Fill zero/inherited placeholder geometry from the slide master.

    Some organizer layouts store 0x0 placeholder transforms and rely on the
    master for position. python-pptx exposes 0x0 literally, which makes
    LibreOffice place titles at y=0 and can push the first line off-page.
    """
    master_geo: dict[str, tuple[int, int, int, int]] = {}
    try:
        for ph in prs.slide_master.placeholders:
            kind = _canonical_ph_kind(_placeholder_kind(ph))
            if kind in {"TITLE", "BODY", "PICTURE"} and all(getattr(ph, a, None) is not None for a in ("left", "top", "width", "height")):
                w, h = int(ph.width), int(ph.height)
                if w > 0 and h > 0:
                    master_geo[kind] = (int(ph.left), int(ph.top), w, h)
    except Exception:
        pass
    if not master_geo:
        return
    for sh in slide.placeholders:
        kind = _canonical_ph_kind(_placeholder_kind(sh))
        if kind not in master_geo:
            continue
        try:
            w = int(sh.width or 0)
            h = int(sh.height or 0)
            if w <= 0 or h <= 0:
                l, t, mw, mh = master_geo[kind]
                sh.left = l
                sh.top = t
                sh.width = mw
                sh.height = mh
        except Exception:
            pass


def _resolve_title_body_overlap(slide: Any, sw: float = 13.333, sh: float = 7.5) -> None:
    """If a layout's body placeholder starts behind the title, move it below."""
    try:
        title = _find_title(slide)
        body = _find_body(slide, exclude=[title] if title is not None else [])
        if title is None or body is None:
            return
        tl, tt, tw, th = _shape_box(title, sw, sh)
        bl, bt, bw, bh = _shape_box(body, sw, sh)
        title_bottom = tt + th
        # Horizontal overlap test.
        x_overlap = min(tl + tw, bl + bw) - max(tl, bl)
        if x_overlap > 0.25 * max(0.1, min(tw, bw)) and bt < title_bottom - 0.05:
            bottom = bt + bh
            new_top = min(title_bottom + 0.12, bottom - 1.0)
            if new_top > bt + 0.02:
                body.left = Inches(bl)
                body.top = Inches(new_top)
                body.width = Inches(bw)
                body.height = Inches(max(1.0, bottom - new_top))
    except Exception:
        pass


def _layout_by_index(prs: Any, idx: int | None) -> Any:
    try:
        if idx is not None and 0 <= int(idx) < len(prs.slide_layouts):
            return prs.slide_layouts[int(idx)]
    except Exception:
        pass
    return prs.slide_layouts[0] if len(prs.slide_layouts) else prs.slide_layouts[6]


def _layout_info(profile: dict[str, Any], idx: int | None) -> dict[str, Any]:
    try:
        return profile["layouts"][int(idx)] if idx is not None else profile["layouts"][0]
    except Exception:
        return {"index": 0, "name": "layout", "has_title": True, "body_count": 0, "has_picture": False, "placeholders": []}


# ---------------------------------------------------------------------------
# Text and visual filling
# ---------------------------------------------------------------------------

def _fill_title(shape: Any, text: str, profile: dict[str, Any], slide_w: float) -> float:
    tf = shape.text_frame
    _clear_text_frame(tf)
    width = float(getattr(shape, "width", 0) or 0) / 914400.0 or slide_w - 1.1
    base = float(profile.get("sizes", {}).get("title_pt") or 30)
    size = _fit_single_line_size(text, width, base, min_pt=max(20.0, base * 0.62), max_pt=base)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    _add_run(
        p, text,
        font_name=profile["fonts"].get("title"),
        size_pt=size,
        bold=True,
        color=None,
        cjk_font=profile["fonts"].get("cjk_ea") or profile["fonts"].get("title"),
    )
    return size


def _fill_text_block(
    shape: Any,
    lines: list[str],
    profile: dict[str, Any],
    prefix_bullets: bool = False,
    base_pt: float | None = None,
    min_pt: float = 12.0,
) -> dict[str, Any]:
    tf = shape.text_frame
    left, top, width, height = _shape_box(shape, profile["slide_width_in"], profile["slide_height_in"])
    base = float(base_pt or profile.get("sizes", {}).get("body_pt") or 18)
    lines = [str(x).strip() for x in lines if str(x).strip()]
    size, fits = _fit_bullet_size(lines or [""], max(1.0, width - 0.12), max(0.6, height - 0.08), base, min_pt=min_pt)
    _clear_text_frame(tf)
    try:
        tf.vertical_anchor = MSO_ANCHOR.TOP
        tf.margin_left = Inches(0.06)
        tf.margin_right = Inches(0.06)
        tf.margin_top = Inches(0.03)
        tf.margin_bottom = Inches(0.03)
    except Exception:
        pass
    for i, line in enumerate(lines or [""]):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.level = 0
        p.space_after = Pt(max(4.0, size * 0.40))
        p.line_spacing = 1.08
        p.alignment = PP_ALIGN.LEFT
        txt = ("• " + line) if prefix_bullets and line else line
        _add_run(
            p, txt,
            font_name=profile["fonts"].get("body"),
            size_pt=size,
            bold=False,
            color=None,
            cjk_font=profile["fonts"].get("cjk_ea") or profile["fonts"].get("body"),
        )
    return {"font_pt": size, "fits": fits, "lines": len(lines), "box_in": [round(left, 2), round(top, 2), round(width, 2), round(height, 2)]}


def _add_textbox(
    slide: Any,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    profile: dict[str, Any],
    size_pt: float | None = None,
    bold: bool = False,
    color: RGBColor | None = None,
    align: Any = PP_ALIGN.LEFT,
    anchor: Any = MSO_ANCHOR.TOP,
    italic: bool = False,
    name: str | None = None,
    font_role: str = "body",
) -> Any:
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    if name:
        box.name = name
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    try:
        tf.vertical_anchor = anchor
        tf.margin_left = Inches(0.0)
        tf.margin_right = Inches(0.0)
        tf.margin_top = Inches(0.0)
        tf.margin_bottom = Inches(0.0)
    except Exception:
        pass
    size = size_pt or profile.get("sizes", {}).get("caption_pt") or 10
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = 1.0
    font_name = profile["fonts"].get("title" if font_role == "title" else "caption" if font_role == "caption" else "body")
    _add_run(
        p, text,
        font_name=font_name,
        size_pt=size,
        bold=bold,
        italic=italic,
        color=color,
        cjk_font=profile["fonts"].get("cjk_ea") or font_name,
    )
    return box


def _add_claim_box(
    slide: Any,
    claim: str,
    left: float,
    top: float,
    width: float,
    profile: dict[str, Any],
    lang: str,
) -> float:
    """Render the page-level claim as a prominent, editable text box."""
    text = clip_text(normalize_ws(claim), 190)
    if not text:
        return 0.0
    base = float(profile.get("sizes", {}).get("body_pt") or 18)
    size = max(14.0, min(18.0, base * 0.95))
    lines = _estimate_lines(text, max(1.2, width), size)
    height = min(1.12, max(0.30, lines * size * 1.25 / 72.0 + 0.10))
    accent = profile.get("colors", {}).get("accent") or profile.get("colors", {}).get("title") or "1F4E79"
    _add_textbox(
        slide, left, top, width, height, text, profile,
        size_pt=size, bold=True, color=_rgb(accent), name="CLAIM", font_role="body",
    )
    return height


def _fit_image_box(image_path: str, box: tuple[float, float, float, float]) -> tuple[float, float, float, float] | None:
    try:
        with Image.open(image_path) as im:
            iw, ih = im.size
    except Exception:
        return None
    if iw <= 0 or ih <= 0:
        return None
    left, top, width, height = box
    if width <= 0.15 or height <= 0.15:
        return None
    aspect = iw / ih
    box_aspect = width / height
    if aspect >= box_aspect:
        w = width
        h = width / aspect
    else:
        h = height
        w = height * aspect
    l = left + (width - w) / 2.0
    t = top + (height - h) / 2.0
    return l, t, w, h


def _add_picture_fit(slide: Any, image_path: str, box: tuple[float, float, float, float], name: str = "Content figure") -> dict[str, Any] | None:
    fit = _fit_image_box(image_path, box)
    if not fit:
        return None
    l, t, w, h = fit
    pic = slide.shapes.add_picture(image_path, Inches(l), Inches(t), width=Inches(w), height=Inches(h))
    pic.name = name
    return {"left": round(l, 3), "top": round(t, 3), "width": round(w, 3), "height": round(h, 3), "source": image_path.replace("\\", "/")}


def _add_caption(slide: Any, text: str, left: float, top: float, width: float, profile: dict[str, Any], lang: str) -> Any:
    color = _blend(profile["colors"].get("text"), profile["colors"].get("background"), 0.62)
    size = min(11.0, max(8.5, float(profile["sizes"].get("caption_pt") or 10)))
    return _add_textbox(
        slide, left, top, width, 0.42, clip_text(text, 190), profile,
        size_pt=size, color=color, name="Figure caption", font_role="caption",
    )


def _evidence_footer_text(slide_spec: dict[str, Any], lang: str) -> str:
    ev = slide_spec.get("evidence") or []
    pages: list[str] = []
    labels: list[str] = []
    for e in ev:
        p = e.get("page")
        if p is not None and str(p) not in pages:
            pages.append(str(p))
        sec = e.get("section")
        if sec and str(sec) not in {"Title/Abstract", "scope"} and len(labels) < 2:
            if str(sec) not in labels:
                labels.append(str(sec))
    figs = [f.get("label") for f in slide_spec.get("figures", []) if f.get("label")]
    bits = []
    if pages:
        bits.append(("p." if lang != "zh" else "第 ") + ", ".join(pages[:3]) + (" 页" if lang == "zh" else ""))
    if figs:
        bits.append(", ".join(figs[:1]))
    elif labels:
        bits.append(clip_text(labels[0], 28))
    if not bits:
        return "来源：未定位到原文页码" if lang == "zh" else "Source: no page anchor"
    return ("来源：" if lang == "zh" else "Source: ") + " · ".join(bits)


def _add_evidence_footer(slide: Any, slide_spec: dict[str, Any], profile: dict[str, Any], lang: str) -> None:
    if slide_spec.get("role") == "title":
        return
    sw = profile["slide_width_in"]
    sh = profile["slide_height_in"]
    text = _evidence_footer_text(slide_spec, lang)
    color = _blend(profile["colors"].get("text"), profile["colors"].get("background"), 0.55)
    _add_textbox(
        slide, 0.55, sh - 0.48, max(3.0, sw - 1.75), 0.25, text, profile,
        size_pt=max(8.0, min(10.0, float(profile["sizes"].get("caption_pt") or 9))),
        color=color, name="EVIDENCE_FOOTER", font_role="caption",
    )


def _add_page_number(slide: Any, page_no: int, total: int, profile: dict[str, Any]) -> None:
    sw = profile["slide_width_in"]
    sh = profile["slide_height_in"]
    # Use an existing slide-number placeholder if present.
    for shp in slide.placeholders:
        if "SLIDE_NUMBER" in _placeholder_kind(shp):
            try:
                tf = shp.text_frame
                tf.clear()
                p = tf.paragraphs[0]
                _add_run(p, f"{page_no} / {total}", size_pt=9, color=_blend(profile["colors"].get("text"), profile["colors"].get("background"), 0.55))
                return
            except Exception:
                pass
    color = _blend(profile["colors"].get("text"), profile["colors"].get("background"), 0.52)
    _add_textbox(
        slide, sw - 1.18, sh - 0.48, 0.68, 0.24, f"{page_no} / {total}", profile,
        size_pt=max(8.0, min(10.0, float(profile["sizes"].get("caption_pt") or 9))),
        color=color, align=PP_ALIGN.RIGHT, name="PAGE_NUMBER", font_role="caption",
    )


def _content_box_from_body(body: Any | None, profile: dict[str, Any]) -> tuple[float, float, float, float]:
    sw, sh = profile["slide_width_in"], profile["slide_height_in"]
    if body is not None:
        l, t, w, h = _shape_box(body, sw, sh)
        # Leave space for the evidence footer.
        return l, t, w, max(1.0, min(h, sh - 0.72 - t))
    return 0.62, 1.38, sw - 1.24, sh - 2.10


def _add_native_table(
    slide: Any,
    fig: dict[str, Any],
    box: tuple[float, float, float, float],
    profile: dict[str, Any],
    lang: str,
) -> dict[str, Any] | None:
    """Render an editable native PowerPoint table from extracted table data."""
    data_csv = fig.get("data_csv")
    if not data_csv or not Path(str(data_csv)).exists():
        return None
    try:
        from .charts import _load_table
        header, body = _load_table(Path(str(data_csv)))
    except Exception:
        return None
    if not header:
        return None
    max_body = 6
    max_cols = 6
    rows = [header] + body
    truncated_rows = max(0, len(rows) - (max_body + 1))
    rows = rows[: max_body + 1]
    total_cols = min(max(len(r) for r in rows), max_cols)
    if total_cols < 1:
        return None
    table_rows = len(rows)
    left, top, width, height = box
    shape = slide.shapes.add_table(
        table_rows, total_cols,
        Inches(left), Inches(top), Inches(width), Inches(height),
    )
    table = shape.table
    font_pt = max(7.5, min(11.0, float(profile.get("sizes", {}).get("body_pt") or 18) * 0.58))
    header_fill = _rgb(profile.get("colors", {}).get("accent"))
    text_color = _rgb(profile.get("colors", {}).get("text"), (34, 34, 34))
    light_fill = _rgb("F2F5F9")
    for r_idx in range(table_rows):
        for c_idx in range(total_cols):
            cell = table.cell(r_idx, c_idx)
            value = rows[r_idx][c_idx] if c_idx < len(rows[r_idx]) else ""
            cell.text = str(value)
            try:
                cell.margin_left = Inches(0.035)
                cell.margin_right = Inches(0.035)
                cell.margin_top = Inches(0.018)
                cell.margin_bottom = Inches(0.018)
            except Exception:
                pass
            if r_idx == 0:
                try:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = header_fill
                except Exception:
                    pass
            elif r_idx % 2 == 0:
                try:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = light_fill
                except Exception:
                    pass
            for para in cell.text_frame.paragraphs:
                for run in para.runs:
                    run.font.size = Pt(font_pt)
                    run.font.name = str(profile.get("fonts", {}).get("body") or "Calibri")
                    if r_idx == 0:
                        run.font.bold = True
                        try:
                            run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                        except Exception:
                            pass
                    else:
                        try:
                            run.font.color.rgb = text_color
                        except Exception:
                            pass
    try:
        col_w = width / max(1, total_cols)
        for c_idx in range(total_cols):
            table.columns[c_idx].width = Inches(col_w)
    except Exception:
        pass
    return {
        "placed": True,
        "left": left,
        "top": top,
        "width": width,
        "height": height,
        "layout": "native_table",
        "table_rows": table_rows,
        "table_cols": total_cols,
        "truncated_rows": truncated_rows,
        "data_csv": str(data_csv),
    }


def _place_visual_in_box(
    slide: Any,
    fig: dict[str, Any],
    box: tuple[float, float, float, float],
    profile: dict[str, Any],
    lang: str,
    sh: float,
) -> dict[str, Any] | None:
    """Place one native table or picture plus its caption in a supplied box."""
    left, top, width, height = box
    caption = str(fig.get("caption") or fig.get("label") or "")
    label = str(fig.get("label") or "")
    if label and not re.match(r"^(?:Fig(?:ure)?|Table|图|表)", caption, re.I):
        caption = f"{label}. {caption}"
    if fig.get("kind") == "table" and fig.get("data_csv"):
        caption_h = 0.30 if height >= 1.5 else 0.24
        info = _add_native_table(
            slide, fig,
            (left, top, width, max(0.8, height - caption_h - 0.04)),
            profile, lang,
        )
        if info:
            _add_caption(slide, caption, left, min(sh - 0.72, top + height - caption_h), width, profile, lang)
            return info
        return None
    image_path = fig.get("crop_path")
    if not image_path or not Path(image_path).exists():
        return None
    info = _add_picture_fit(slide, image_path, (left, top, width, max(0.8, height - 0.34)))
    if not info:
        return None
    cap_top = min(sh - 0.74, info["top"] + info["height"] + 0.04)
    _add_caption(slide, caption, max(0.55, info["left"]), cap_top, min(profile["slide_width_in"] - max(0.55, info["left"]) - 0.55, max(2.0, info["width"])), profile, lang)
    return info


def _add_figure_to_slide(
    slide: Any,
    fig: dict[str, Any],
    profile: dict[str, Any],
    lang: str,
    body: Any | None,
    picture_placeholder: Any | None,
) -> dict[str, Any]:
    sw, sh = profile["slide_width_in"], profile["slide_height_in"]
    image_path = fig.get("crop_path")
    is_native_table = bool(fig.get("kind") == "table" and fig.get("data_csv") and Path(str(fig.get("data_csv"))).exists())
    if not is_native_table and (not image_path or not Path(image_path).exists()):
        return {"placed": False, "reason": "figure crop missing"}
    caption = str(fig.get("caption") or fig.get("label") or "")
    label = str(fig.get("label") or "")
    if label and not re.match(r"^(?:Fig(?:ure)?|Table|图|表)", caption, re.I):
        caption = f"{label}. {caption}"

    # A dedicated picture placeholder is the template's intended image slot.
    # Use it even when a body placeholder is also present; keep the body in its own slot.
    if picture_placeholder is not None:
        l, t, w, h = _shape_box(picture_placeholder, sw, sh)
        _delete_shape(picture_placeholder)
        if is_native_table:
            return _place_visual_in_box(slide, fig, (l, t, w, max(1.2, h)), profile, lang, sh) or {"placed": False, "reason": "native table could not be placed"}
        caption_h = 0.34 if h >= 1.8 else 0.28
        pic_info = _add_picture_fit(slide, image_path, (l, t, w, max(1.2, h - caption_h - 0.04)))
        if pic_info:
            cap_top = min(sh - 0.72, t + h - caption_h)
            _add_caption(slide, caption, l, cap_top, w, profile, lang)
            return {"placed": True, **pic_info, "layout": "picture_placeholder"}

    # No picture placeholder: split the body slot into text on the left and figure on the right.
    if body is not None:
        bl, bt, bw, bh = _content_box_from_body(body, profile)
        left_w = max(2.6, bw * 0.43)
        gap = 0.22
        # Shrink the body placeholder in place.
        try:
            body.left = Inches(bl)
            body.top = Inches(bt)
            body.width = Inches(left_w)
            body.height = Inches(bh)
        except Exception:
            pass
        fig_box = (bl + left_w + gap, bt, max(2.5, bw - left_w - gap), max(1.4, bh - 0.52))
    else:
        fig_box = (0.75, 1.35, sw - 1.5, sh - 2.35)

    if is_native_table:
        placed = _place_visual_in_box(slide, fig, fig_box, profile, lang, sh)
        return placed if placed else {"placed": False, "reason": "native table could not be placed"}
    pic_info = _add_picture_fit(slide, image_path, fig_box)
    if not pic_info:
        return {"placed": False, "reason": "image could not be fitted"}
    cap_top = min(sh - 0.74, pic_info["top"] + pic_info["height"] + 0.05)
    cap_left = max(0.55, pic_info["left"])
    cap_width = min(sw - cap_left - 0.55, max(2.0, pic_info["width"]))
    _add_caption(slide, caption, cap_left, cap_top, cap_width, profile, lang)
    return {"placed": True, **pic_info, "layout": "body_plus_figure"}


def _add_multi_visuals(
    slide: Any,
    figs: list[dict[str, Any]],
    profile: dict[str, Any],
    lang: str,
    area: tuple[float, float, float, float],
    page_no: int,
    build_warnings: list[str],
) -> list[dict[str, Any]]:
    """Place up to two exhibits in stacked rows on the right/bottom area."""
    sw, sh = profile["slide_width_in"], profile["slide_height_in"]
    placed: list[dict[str, Any]] = []
    n = min(2, len(figs))
    gap = 0.16
    if n == 2 and area[2] >= 5.0:
        # Wide exhibit area: two columns use the page width and keep each caption readable.
        col_w = (area[2] - gap) / 2
        boxes = [
            (area[0], area[1], col_w, area[3]),
            (area[0] + col_w + gap, area[1], col_w, area[3]),
        ]
    else:
        row_h = max(1.0, (area[3] - gap * (n - 1)) / max(1, n))
        boxes = [
            (area[0], area[1] + k * (row_h + gap), area[2], row_h)
            for k in range(n)
        ]
    for k, fig in enumerate(figs[:n]):
        info = _place_visual_in_box(slide, fig, boxes[k], profile, lang, sh)
        if info:
            placed.append(info)
        else:
            build_warnings.append(f"Slide {page_no}: exhibit {fig.get('label') or k + 1} could not be placed.")
    return placed


# ---------------------------------------------------------------------------
# Slide filling and generation
# ---------------------------------------------------------------------------

def _fill_slide(
    slide: Any,
    spec: dict[str, Any],
    profile: dict[str, Any],
    lang: str,
    page_no: int,
    total: int,
    build_warnings: list[str],
) -> dict[str, Any]:
    role = spec.get("role", "content")
    sw, sh = profile["slide_width_in"], profile["slide_height_in"]
    title_shape = _find_title(slide)
    title_size = None
    if title_shape is not None and spec.get("title"):
        title_size = _fill_title(title_shape, str(spec.get("title")), profile, sw)
    body = _find_body(slide, exclude=[title_shape] if title_shape is not None else [])

    info: dict[str, Any] = {"layout": slide.slide_layout.name, "title_size_pt": title_size, "visuals": []}
    claim_h = 0.0
    if role != "title" and spec.get("claim"):
        cl, ct, cw, ch = _content_box_from_body(body, profile)
        claim_h = _add_claim_box(slide, str(spec.get("claim")), cl, ct, cw, profile, lang)
        if claim_h > 0:
            info["claim"] = {"font_pt": max(14.0, min(18.0, float(profile["sizes"].get("body_pt") or 18) * 0.95)), "box_in": [round(cl, 2), round(ct, 2), round(cw, 2), round(claim_h, 2)]}
            if body is not None:
                try:
                    body.left = Inches(cl)
                    body.top = Inches(ct + claim_h + 0.10)
                    body.width = Inches(cw)
                    body.height = Inches(max(1.0, ch - claim_h - 0.10))
                except Exception:
                    pass

    if role == "title":
        subtitle_shape = _find_subtitle(slide, title_shape)
        subtitle_text = spec.get("subtitle") or ""
        if subtitle_shape is not None:
            if subtitle_text:
                res = _fill_text_block(subtitle_shape, [subtitle_text], profile, prefix_bullets=False, base_pt=min(20.0, max(12.0, float(profile["sizes"].get("body_pt") or 18))), min_pt=10.0)
                info["subtitle"] = res
            else:
                _delete_shape(subtitle_shape)
            keep = []
            if title_shape is not None:
                keep.append(title_shape)
            if subtitle_text and subtitle_shape is not None:
                keep.append(subtitle_shape)
            _remove_unused_placeholders(slide, keep)
        elif subtitle_text:
            l, t, w, h = _content_box_from_body(body, profile)
            _add_textbox(slide, l + 0.1, t, min(w, sw - 1.1), 0.8, clip_text(subtitle_text, 180), profile, size_pt=18, name="Subtitle")
        # Add a small source line at the bottom.
        src_bits = []
        if spec.get("source", {}).get("paper"):
            src_bits.append(Path(str(spec["source"]["paper"])).name)
        if spec.get("source", {}).get("doi"):
            src_bits.append("DOI: " + str(spec["source"]["doi"]))
        if src_bits:
            _add_textbox(slide, 0.7, sh - 0.72, sw - 1.4, 0.3, " · ".join(src_bits), profile, size_pt=10, color=_blend(profile["colors"].get("text"), profile["colors"].get("background"), 0.55), name="SOURCE_LINE", font_role="caption")
        info["title_slide"] = True
    else:
        bullets = spec.get("bullets") or []
        figs = spec.get("figures") or []

        def _valid_visual(f: dict[str, Any]) -> bool:
            if f.get("kind") == "table" and f.get("data_csv") and Path(str(f.get("data_csv"))).exists():
                return True
            cp = f.get("crop_path")
            return bool(cp and Path(str(cp)).exists())

        valid_figs = [f for f in figs if _valid_visual(f)]
        fig = valid_figs[0] if valid_figs else None
        multi_area = None
        if body is not None and bullets:
            # Two or more exhibits: reserve a right-hand exhibit column before filling text.
            if len(valid_figs) >= 2:
                bl, bt, bw, bh = _content_box_from_body(body, profile)
                left_w = bw if bw <= 5.0 else max(3.0, bw * 0.38)
                gap = 0.18
                try:
                    body.left = Inches(bl)
                    body.top = Inches(bt)
                    body.width = Inches(left_w)
                    body.height = Inches(bh)
                except Exception:
                    pass
                right_w = max(2.8, sw - (bl + left_w + gap) - 0.55)
                multi_area = (bl + left_w + gap, bt, right_w, bh)
                res = _fill_text_block(body, bullets, profile, prefix_bullets=not body.is_placeholder, base_pt=float(profile["sizes"].get("body_pt") or 18), min_pt=11.0)
                info["body"] = res
                if not res.get("fits"):
                    build_warnings.append(f"Slide {page_no}: body text may be tight after fitting ({res.get('font_pt')} pt).")
            elif fig:
                # Fill the left side first; _add_figure_to_slide shrinks the placeholder.
                res = _fill_text_block(body, bullets, profile, prefix_bullets=not body.is_placeholder, base_pt=float(profile["sizes"].get("body_pt") or 18), min_pt=11.0)
                info["body"] = res
                if not res.get("fits"):
                    build_warnings.append(f"Slide {page_no}: body text may be tight after fitting ({res.get('font_pt')} pt).")
            else:
                res = _fill_text_block(body, bullets, profile, prefix_bullets=not body.is_placeholder, base_pt=float(profile["sizes"].get("body_pt") or 18), min_pt=12.0)
                info["body"] = res
                if not res.get("fits"):
                    build_warnings.append(f"Slide {page_no}: body text may overflow at minimum font size.")
        elif bullets:
            # No body placeholder/shape: create a text box in the content area.
            l, t, w, h = _content_box_from_body(None, profile)
            if body is None and claim_h > 0:
                t += claim_h + 0.10
                h = max(1.0, h - claim_h - 0.10)
            if len(valid_figs) >= 2:
                left_w = max(3.0, w * 0.38)
                gap = 0.18
                multi_area = (l + left_w + gap, t, max(2.4, w - left_w - gap), h)
                w = left_w
            elif fig:
                w = max(2.6, w * 0.43)
            box = _add_textbox(slide, l, t, w, h, "", profile)
            res = _fill_text_block(box, bullets, profile, prefix_bullets=True, base_pt=float(profile["sizes"].get("body_pt") or 18), min_pt=12.0)
            info["body"] = res
            if not res.get("fits"):
                build_warnings.append(f"Slide {page_no}: generated text box may overflow at minimum font size.")

        if len(valid_figs) >= 2:
            if multi_area is None:
                if body is not None:
                    bl, bt, bw, bh = _content_box_from_body(body, profile)
                    left_w = bw if bw <= 5.0 else max(3.0, bw * 0.38)
                    try:
                        body.left = Inches(bl)
                        body.top = Inches(bt)
                        body.width = Inches(left_w)
                        body.height = Inches(bh)
                    except Exception:
                        pass
                    right_w = max(2.8, sw - (bl + left_w + 0.18) - 0.55)
                    multi_area = (bl + left_w + 0.18, bt, right_w, bh)
                else:
                    l, t, w, h = _content_box_from_body(None, profile)
                    if claim_h > 0:
                        t += claim_h + 0.10
                        h = max(1.0, h - claim_h - 0.10)
                    multi_area = (l, t, w, h)
            info["visuals"].extend(_add_multi_visuals(slide, valid_figs, profile, lang, multi_area, page_no, build_warnings))
        elif fig:
            pic_ph = _find_picture_placeholder(slide, body=body, title=title_shape)
            vis = _add_figure_to_slide(slide, fig, profile, lang, body, pic_ph)
            info["visuals"].append(vis)
            if not vis.get("placed"):
                build_warnings.append(f"Slide {page_no}: figure could not be placed ({vis.get('reason')}).")
            if fig.get("data_extracted") is False:
                # Record the bitmap boundary in the page footer only via evidence map, not as a fake data claim.
                pass

        keep = []
        if title_shape is not None:
            keep.append(title_shape)
        if body is not None:
            keep.append(body)
        _remove_unused_placeholders(slide, keep)
        _add_evidence_footer(slide, spec, profile, lang)
        _add_page_number(slide, page_no, total, profile)

    # Speaker notes.
    notes = str(spec.get("notes") or "").strip()
    if notes:
        try:
            slide.notes_slide.notes_text_frame.text = notes
        except Exception:
            build_warnings.append(f"Slide {page_no}: speaker notes could not be written.")
    else:
        build_warnings.append(f"Slide {page_no}: no speaker notes supplied.")
    return info


def _choose_layout_for_slide(prs: Any, profile: dict[str, Any], spec: dict[str, Any]) -> tuple[Any, int]:
    chosen = profile.get("chosen_layouts", {})
    role = spec.get("role")
    figs = spec.get("figures") or []
    if role == "title":
        idx = chosen.get("title")
    elif figs and (
        (figs[0].get("crop_path") and Path(figs[0]["crop_path"]).exists())
        or (figs[0].get("kind") == "table" and figs[0].get("data_csv"))
        or (figs[0].get("kind") == "chart" and figs[0].get("data_file"))
    ):
        idx = chosen.get("figure")
        if idx is None:
            idx = chosen.get("content")
    elif role in {"conclusion", "takeaway"}:
        idx = chosen.get("content")
    else:
        idx = chosen.get("content")
    if idx is None:
        idx = 0
    return _layout_by_index(prs, idx), int(idx)


def build_deck(
    plan: dict[str, Any],
    profile: dict[str, Any],
    out_pptx: str | os.PathLike[str],
    work_dir: str | os.PathLike[str],
    mode: str = "template",
    starting_deck: str | os.PathLike[str] | None = None,
    base_profile: dict[str, Any] | None = None,
    logger: Any = None,
) -> dict[str, Any]:
    """Build a deck from a template (or adapt a starting deck) and return a build report."""
    out_path = Path(out_pptx)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    work = ensure_dir(work_dir)
    warnings: list[str] = []
    source_mode = mode
    removed_slides = 0

    if mode in {"edit", "starting_deck", "adapt"} and starting_deck and Path(starting_deck).exists():
        prs = Presentation(str(starting_deck))
        # Use the starting deck's own master/layout profile for appended slides.
        if base_profile is None:
            try:
                from .template import inspect_template
                base_profile = inspect_template(starting_deck)
            except Exception:
                base_profile = profile
        # Fit slide count.
        while len(prs.slides) < len(plan.get("slides", [])):
            layout, _ = _choose_layout_for_slide(prs, base_profile, plan["slides"][len(prs.slides)])
            prs.slides.add_slide(layout)
        while len(prs.slides) > len(plan.get("slides", [])):
            _remove_slide_by_index(prs, len(prs.slides))
            removed_slides += 1
        for existing_slide in prs.slides:
            _fix_inherited_geometry(existing_slide, prs)
            _resolve_title_body_overlap(existing_slide, float(prs.slide_width) / 914400.0, float(prs.slide_height) / 914400.0)
        source_mode = "adapt_starting_deck"
    else:
        prs = Presentation(str(profile["path"]))
        removed_slides = _remove_all_slides(prs)
        source_mode = "template_layouts"

    total = len(plan.get("slides", []))
    slide_reports = []
    for i, spec in enumerate(plan.get("slides", []), start=1):
        layout_idx = None
        if source_mode == "adapt_starting_deck":
            slide = prs.slides[i - 1]
            try:
                lname = slide.slide_layout.name
                for _l in (base_profile or profile).get("layouts") or []:
                    if _l.get("name") == lname:
                        layout_idx = _l.get("index")
                        break
            except Exception:
                pass
            # Remove old large content images (not small template logos/backgrounds).
            try:
                area_slide = float(prs.slide_width) * float(prs.slide_height)
                for shp in list(slide.shapes):
                    if shp.shape_type == MSO_SHAPE_TYPE.PICTURE:
                        area = float(getattr(shp, "width", 0) or 0) * float(getattr(shp, "height", 0) or 0)
                        if 0.06 * area_slide <= area <= 0.65 * area_slide:
                            _delete_shape(shp)
            except Exception:
                pass
            # Remove an old evidence footer we previously added.
            for shp in list(slide.shapes):
                if getattr(shp, "name", "") == "EVIDENCE_FOOTER":
                    _delete_shape(shp)
        else:
            layout, layout_idx = _choose_layout_for_slide(prs, profile, spec)
            slide = prs.slides.add_slide(layout)
        _fix_inherited_geometry(slide, prs)
        _resolve_title_body_overlap(slide, float(prs.slide_width) / 914400.0, float(prs.slide_height) / 914400.0)
        info = _fill_slide(slide, spec, profile, plan.get("language", "zh"), i, total, warnings)
        info["slide"] = i
        info["role"] = spec.get("role")
        info["layout_index"] = layout_idx
        slide_reports.append(info)

    prs.save(str(out_path))
    report = {
        "pptx": str(out_path).replace("\\", "/"),
        "sha256": sha256_file(out_path),
        "bytes": out_path.stat().st_size,
        "mode": source_mode,
        "removed_existing_slides": removed_slides,
        "slide_count": len(plan.get("slides", [])),
        "slides": slide_reports,
        "warnings": warnings,
        "template_path": profile.get("path"),
        "template_sha256": profile.get("sha256"),
        "modified_at": __import__("datetime").datetime.now(__import__("datetime").timezone.utc).isoformat(),
    }
    write_json(work / "build_report.json", report)
    if logger:
        logger.log("deck_built", f"Built {report['slide_count']} editable slide(s)", pptx=report["pptx"], mode=source_mode, warnings=len(warnings))
    return report


# ---------------------------------------------------------------------------
# Single-slide local editing
# ---------------------------------------------------------------------------

def _update_notes(slide: Any, notes: str) -> None:
    if notes is not None:
        try:
            slide.notes_slide.notes_text_frame.text = str(notes)
        except Exception:
            pass


def edit_single_slide(
    deck_path: str | os.PathLike[str],
    slide_index: int,
    patch: dict[str, Any],
    out_pptx: str | os.PathLike[str],
    profile: dict[str, Any],
    plan: dict[str, Any] | None = None,
    work_dir: str | os.PathLike[str] | None = None,
    logger: Any = None,
) -> dict[str, Any]:
    """Edit one slide in place, leaving all other slide XML and master/layout untouched.

    patch keys: title, bullets (list), claim, notes, subtitle, figure (dict with crop_path/caption/label),
                evidence (list), language.
    """
    prs = Presentation(str(deck_path))
    slides = list(prs.slides)
    if slide_index < 1 or slide_index > len(slides):
        raise ValueError(f"slide index {slide_index} out of range 1..{len(slides)}")
    slide = slides[slide_index - 1]
    lang = patch.get("language") or (plan or {}).get("language") or "zh"
    before = slide_fingerprint(slide)

    title_shape = _find_title(slide)
    if "title" in patch and patch["title"] is not None and title_shape is not None:
        _fill_title(title_shape, str(patch["title"]), profile, profile["slide_width_in"])
    elif "title" in patch and patch["title"] is not None:
        _add_textbox(slide, 0.6, 0.35, profile["slide_width_in"] - 1.2, 0.8, str(patch["title"]), profile, size_pt=profile["sizes"]["title_pt"], bold=True, name="TITLE", font_role="title")

    if "bullets" in patch and patch["bullets"] is not None:
        body = _find_body(slide, exclude=[title_shape] if title_shape is not None else [])
        bullets = [str(x) for x in patch["bullets"] if str(x).strip()]
        if body is not None:
            _fill_text_block(body, bullets, profile, prefix_bullets=not body.is_placeholder, base_pt=float(profile["sizes"].get("body_pt") or 18), min_pt=11.0)
        else:
            l, t, w, h = _content_box_from_body(None, profile)
            box = _add_textbox(slide, l, t, w, h, "", profile)
            _fill_text_block(box, bullets, profile, prefix_bullets=True, base_pt=float(profile["sizes"].get("body_pt") or 18), min_pt=11.0)

    if "subtitle" in patch and patch["subtitle"] is not None:
        sub = _find_subtitle(slide, title_shape)
        if sub is not None:
            _fill_text_block(sub, [str(patch["subtitle"])], profile, prefix_bullets=False, base_pt=18.0, min_pt=10.0)

    if "notes" in patch and patch["notes"] is not None:
        _update_notes(slide, str(patch["notes"]))

    # Replace only the content figure when explicitly requested.
    if "figure" in patch:
        try:
            area_slide = float(prs.slide_width) * float(prs.slide_height)
            for shp in list(slide.shapes):
                if shp.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    area = float(getattr(shp, "width", 0) or 0) * float(getattr(shp, "height", 0) or 0)
                    if 0.06 * area_slide <= area <= 0.65 * area_slide:
                        _delete_shape(shp)
        except Exception:
            pass
        fig = patch.get("figure")
        if isinstance(fig, dict) and fig.get("crop_path") and Path(fig["crop_path"]).exists():
            body = _find_body(slide, exclude=[title_shape] if title_shape is not None else [])
            _add_figure_to_slide(slide, fig, profile, lang, body, None)
        # Update caption shape text if provided and a caption exists.
        if isinstance(fig, dict) and fig.get("caption"):
            for shp in slide.shapes:
                if getattr(shp, "name", "") == "Figure caption" and getattr(shp, "has_text_frame", False):
                    txt = str(fig.get("caption"))
                    if fig.get("label") and not re.match(r"^(?:Fig(?:ure)?|Table|图|表)", txt, re.I):
                        txt = f"{fig['label']}. {txt}"
                    tf = shp.text_frame
                    _clear_text_frame(tf)
                    _add_run(tf.paragraphs[0], clip_text(txt, 190), font_name=profile["fonts"].get("caption"), size_pt=profile["sizes"].get("caption_pt"), color=_blend(profile["colors"].get("text"), profile["colors"].get("background"), 0.62))
                    break

    # Update evidence footer if evidence/figures changed.
    if any(k in patch for k in ("evidence", "figures", "figure", "role")):
        for shp in list(slide.shapes):
            if getattr(shp, "name", "") == "EVIDENCE_FOOTER":
                _delete_shape(shp)
        # Build a pseudo spec for footer text.
        pseudo = {
            "role": patch.get("role") or (plan["slides"][slide_index - 1].get("role") if plan and slide_index <= len(plan.get("slides", [])) else "content"),
            "evidence": patch.get("evidence") or (plan["slides"][slide_index - 1].get("evidence") if plan and slide_index <= len(plan.get("slides", [])) else []),
            "figures": patch.get("figures") or ([patch["figure"]] if isinstance(patch.get("figure"), dict) else []),
        }
        if pseudo["role"] != "title":
            _add_evidence_footer(slide, pseudo, profile, lang)

    # Ensure page number exists.
    found_page = any(getattr(shp, "name", "") == "PAGE_NUMBER" for shp in slide.shapes)
    if not found_page and (patch.get("role") or (plan["slides"][slide_index - 1].get("role") if plan and slide_index <= len(plan.get("slides", [])) else "content")) != "title":
        _add_page_number(slide, slide_index, len(slides), profile)

    prs.save(str(out_pptx))
    after = slide_fingerprint(slide)
    diff = {
        "slide": slide_index,
        "before": before,
        "after": after,
        "changed_fields": [k for k in ("title", "texts", "notes", "images") if before.get(k) != after.get(k)],
        "other_slides_unchanged": _other_slides_unchanged(deck_path, out_pptx, slide_index),
    }
    report = {
        "source_deck": str(deck_path).replace("\\", "/"),
        "output_deck": str(out_pptx).replace("\\", "/"),
        "slide_index": slide_index,
        "patch_fields": sorted(patch.keys()),
        "diff": diff,
        "sha256": sha256_file(out_pptx),
    }
    if work_dir:
        write_json(Path(work_dir) / f"edit_diff_slide_{slide_index}.json", report)
    if logger:
        logger.log("slide_edited", f"Edited slide {slide_index} in place", out=report["output_deck"], changed=diff["changed_fields"], other_slides_unchanged=diff["other_slides_unchanged"])
    return report


# ---------------------------------------------------------------------------
# Fingerprints and template integrity
# ---------------------------------------------------------------------------

def _image_hash(shape: Any) -> str | None:
    try:
        blob = shape.image.blob
        return hashlib.sha256(blob).hexdigest()[:16]
    except Exception:
        return None


def slide_fingerprint(slide: Any) -> dict[str, Any]:
    texts = []
    images = []
    for shp in slide.shapes:
        if getattr(shp, "has_text_frame", False):
            t = normalize_ws(shp.text_frame.text)
            if t:
                texts.append(t)
        if shp.shape_type == MSO_SHAPE_TYPE.PICTURE:
            images.append(_image_hash(shp))
    notes = ""
    try:
        notes = normalize_ws(slide.notes_slide.notes_text_frame.text)
    except Exception:
        pass
    title = ""
    try:
        if slide.shapes.title is not None:
            title = normalize_ws(slide.shapes.title.text)
    except Exception:
        pass
    return {
        "layout": slide.slide_layout.name,
        "title": title,
        "texts": texts,
        "texts_hash": hashlib.sha256("\n".join(texts).encode("utf-8")).hexdigest()[:16],
        "notes": notes,
        "notes_hash": hashlib.sha256(notes.encode("utf-8")).hexdigest()[:16],
        "images": images,
    }


def deck_fingerprints(pptx_path: str | os.PathLike[str]) -> list[dict[str, Any]]:
    prs = Presentation(str(pptx_path))
    out = []
    for i, slide in enumerate(prs.slides, start=1):
        fp = slide_fingerprint(slide)
        fp["slide"] = i
        out.append(fp)
    return out


def _other_slides_unchanged(before_path: str | os.PathLike[str], after_path: str | os.PathLike[str], edited_index: int) -> bool:
    try:
        a = deck_fingerprints(before_path)
        b = deck_fingerprints(after_path)
        if len(a) != len(b):
            return False
        for i, (x, y) in enumerate(zip(a, b), start=1):
            if i == edited_index:
                continue
            if x != y:
                return False
        return True
    except Exception:
        return False


def diff_fingerprints(before: list[dict[str, Any]], after: list[dict[str, Any]]) -> dict[str, Any]:
    changes = []
    max_len = max(len(before), len(after))
    for i in range(max_len):
        b = before[i] if i < len(before) else None
        a = after[i] if i < len(after) else None
        if b is None:
            changes.append({"slide": i + 1, "change": "added", "after": a})
            continue
        if a is None:
            changes.append({"slide": i + 1, "change": "removed", "before": b})
            continue
        if a != b:
            fields = []
            for k in ("layout", "title", "texts_hash", "notes_hash", "images"):
                if a.get(k) != b.get(k):
                    fields.append(k)
            changes.append({"slide": i + 1, "change": "modified", "fields": fields, "before": b, "after": a})
    return {
        "before_count": len(before),
        "after_count": len(after),
        "changed_slides": len(changes),
        "unchanged_slides": max(0, min(len(before), len(after)) - len([c for c in changes if c["change"] == "modified"])),
        "changes": changes,
    }


def template_integrity(template_path: str | os.PathLike[str], deck_path: str | os.PathLike[str]) -> dict[str, Any]:
    """Compare master/layout/theme parts between template and generated deck."""
    def parts(path: str | os.PathLike[str]) -> dict[str, str]:
        out = {}
        try:
            with zipfile.ZipFile(path) as z:
                for n in z.namelist():
                    if re.match(r"ppt/(slideMasters|slideLayouts|theme)/[^/]+\.xml$", n):
                        out[n] = hashlib.sha256(z.read(n)).hexdigest()
        except Exception:
            pass
        return out

    tp = parts(template_path)
    dp = parts(deck_path)
    common = sorted(set(tp) & set(dp))
    changed = [n for n in common if tp[n] != dp[n]]
    only_template = sorted(set(tp) - set(dp))
    only_deck = sorted(set(dp) - set(tp))
    return {
        "template_parts": len(tp),
        "deck_parts": len(dp),
        "common_parts": len(common),
        "changed_parts": changed,
        "only_in_template": only_template,
        "only_in_deck": only_deck,
        "master_layouts_unchanged": len(changed) == 0 and len(only_template) == 0,
    }
