"""Template/master/layout profiling with theme font and slot preservation."""

from __future__ import annotations

import re
import statistics
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

from .util import (
    font_available,
    fallback_font,
    sha256_file,
    unique_preserve,
)

EMU_PER_INCH = 914400.0
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _emu_to_in(value: Any, default: float | None = None) -> float | None:
    try:
        if value is None:
            return default
        return round(float(value) / EMU_PER_INCH, 4)
    except Exception:
        return default


def _placeholder_type_name(ph: Any) -> str:
    try:
        t = ph.placeholder_format.type
        name = str(getattr(t, "name", "") or str(t).split(".")[-1])
        name = re.sub(r"\s*\(\d+\)\s*$", "", name).upper()
        return name
    except Exception:
        return "UNKNOWN"


def _layout_dict(layout: Any, index: int) -> dict[str, Any]:
    phs = []
    for ph in layout.placeholders:
        item: dict[str, Any] = {
            "idx": int(ph.placeholder_format.idx),
            "type": _placeholder_type_name(ph),
            "name": ph.name,
            "left": _emu_to_in(ph.left),
            "top": _emu_to_in(ph.top),
            "width": _emu_to_in(ph.width),
            "height": _emu_to_in(ph.height),
        }
        prompt = ""
        if getattr(ph, "has_text_frame", False):
            try:
                prompt = str(ph.text_frame.text or "").strip()
            except Exception:
                prompt = ""
        item["prompt"] = prompt[:120]
        phs.append(item)
    types = [p["type"] for p in phs]
    return {
        "index": index,
        "name": layout.name,
        "placeholders": phs,
        "types": types,
        "has_title": any("TITLE" in t for t in types),
        "body_count": sum(1 for t in types if t in {"BODY", "CONTENT", "OBJECT"}),
        "has_picture": any(t in {"PICTURE", "CHART", "TABLE", "OBJECT"} for t in types),
        "has_subtitle": any(t == "SUBTITLE" for t in types),
        "has_footer": any(t in {"FOOTER", "SLIDE_NUMBER", "DATE"} for t in types),
    }


def _parse_theme(pptx_path: Path) -> dict[str, Any]:
    out: dict[str, Any] = {"major_latin": None, "major_ea": None, "minor_latin": None, "minor_ea": None, "colors": {}}
    try:
        with zipfile.ZipFile(pptx_path) as z:
            theme_names = sorted(n for n in z.namelist() if re.match(r"ppt/theme/theme\d+\.xml$", n))
            if not theme_names:
                return out
            root = ET.fromstring(z.read(theme_names[0]))
            ns = {"a": A_NS}
            fs = root.find(".//a:fontScheme", ns)
            if fs is not None:
                for key, tag in (("major_latin", "majorFont"), ("minor_latin", "minorFont")):
                    node = fs.find(f"a:{tag}/a:latin", ns)
                    if node is not None:
                        out[key] = node.get("typeface")
                    ea = fs.find(f"a:{tag}/a:ea", ns)
                    if ea is not None:
                        out[key.replace("_latin", "_ea")] = ea.get("typeface")
            cs = root.find(".//a:clrScheme", ns)
            if cs is not None:
                for child in list(cs):
                    name = child.tag.split("}")[-1]
                    for sub in list(child):
                        val = sub.get("val") or sub.get("lastClr")
                        if val:
                            out["colors"][name] = val
                            break
    except Exception:
        pass
    for key in ("major_latin", "major_ea", "minor_latin", "minor_ea"):
        if out.get(key) and out[key].startswith("+"):
            out[key] = None
    return out


def _color_hex_to_rgb(value: str | None) -> tuple[int, int, int] | None:
    if not value:
        return None
    v = str(value).strip().lstrip("#")
    if re.fullmatch(r"[0-9A-Fa-f]{6}", v):
        return tuple(int(v[i:i + 2], 16) for i in (0, 2, 4))  # type: ignore[return-value]
    return None


def _sample_fonts(prs: Any) -> dict[str, Any]:
    title_sizes: list[float] = []
    body_sizes: list[float] = []
    fonts: list[str] = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if not getattr(shape, "has_text_frame", False):
                continue
            is_title = False
            try:
                is_title = shape.is_placeholder and "TITLE" in str(shape.placeholder_format.type).upper()
            except Exception:
                pass
            for para in shape.text_frame.paragraphs:
                for run in para.runs:
                    if run.text and run.font.name:
                        fonts.append(run.font.name)
                    if run.font.size is not None:
                        pt = float(run.font.size.pt)
                        if is_title:
                            title_sizes.append(pt)
                        else:
                            body_sizes.append(pt)
    return {
        "title_size": round(statistics.median(title_sizes), 1) if title_sizes else None,
        "body_size": round(statistics.median(body_sizes), 1) if body_sizes else None,
        "fonts": unique_preserve(fonts)[:30],
    }


def _font_substitutions(profile_fonts: dict[str, str | None]) -> list[dict[str, str]]:
    subs = []
    for role, name in profile_fonts.items():
        if not name:
            continue
        if not font_available(name):
            cjk = bool(re.search(r"[\u4e00-\u9fff]", name)) or role.endswith("_ea")
            fb = fallback_font(prefer_cjk=True if role.endswith("_ea") else cjk)
            subs.append({"role": role, "requested": name, "fallback": fb, "reason": "font not found by fc-list/filesystem scan"})
    return subs


def inspect_template(template_path: str | Path) -> dict[str, Any]:
    from pptx import Presentation

    p = Path(template_path)
    prs = Presentation(str(p))
    slide_w = _emu_to_in(prs.slide_width, 13.333)
    slide_h = _emu_to_in(prs.slide_height, 7.5)
    ratio = "16:9" if slide_w and slide_h and abs(slide_w / slide_h - 16 / 9) < 0.08 else ("4:3" if slide_w and slide_h and abs(slide_w / slide_h - 4 / 3) < 0.08 else "custom")
    layouts = [_layout_dict(layout, i) for i, layout in enumerate(prs.slide_layouts)]
    theme = _parse_theme(p)
    samples = _sample_fonts(prs)

    def score_layout(layout: dict[str, Any], kind: str) -> float:
        name = layout["name"].lower()
        score = 0.0
        if kind == "title":
            score += 3.0 if layout["has_title"] else 0.0
            score += 2.1 if layout["has_subtitle"] else 0.0
            score += 0.8 if layout["body_count"] == 1 else 0.0
            score -= 1.5 if layout["has_picture"] else 0.0
            if any(k in name for k in ("title slide", "标题幻灯片", "封面", "cover")):
                score += 2.0
        elif kind == "content":
            score += 3.0 if layout["has_title"] else 0.0
            score += 3.2 if layout["body_count"] >= 1 else 0.0
            score += 0.7 if layout["body_count"] == 1 else 0.0
            score -= 1.3 if layout["has_picture"] else 0.0
            if any(k in name for k in ("title and content", "内容", "正文", "title and body")):
                score += 1.8
        elif kind == "figure":
            score += 2.4 if layout["has_title"] else 0.0
            score += 3.2 if layout["has_picture"] else 0.0
            score += 1.0 if layout["body_count"] >= 1 else 0.0
            score += 1.2 if layout["body_count"] >= 2 else 0.0
            body_phs = [p for p in layout.get("placeholders", []) if p.get("type") in {"BODY", "CONTENT", "OBJECT"}]
            max_body_h = max([float(p.get("height") or 0.0) for p in body_phs] + [0.0])
            max_body_area = max([float(p.get("width") or 0.0) * float(p.get("height") or 0.0) for p in body_phs] + [0.0])
            if max_body_h >= 2.2:
                score += 2.0
            elif 0.0 < max_body_h < 1.2:
                # A short body slot is usually a caption, not a bullet area.
                score -= 2.5
            if max_body_area >= 12.0:
                score += 1.0
            if any(k in name for k in ("content with caption", "picture with caption", "图片", "two content", "两栏", "caption")):
                score += 1.4
        elif kind == "section":
            score += 2.0 if layout["has_title"] else 0.0
            score -= 1.0 if layout["has_picture"] else 0.0
        return score

    def best(kind: str, exclude: set[int] | None = None) -> int | None:
        exclude = exclude or set()
        ranked = sorted(
            ((score_layout(l, kind), l["index"]) for l in layouts if l["index"] not in exclude),
            reverse=True,
        )
        if not ranked:
            return None
        if kind == "figure" and ranked[0][0] < 2.0:
            return None
        return ranked[0][1]

    title_idx = best("title")
    content_idx = best("content", {title_idx} if title_idx is not None else set())
    if content_idx is None and layouts:
        content_idx = 0
    figure_idx = best("figure", {title_idx} if title_idx is not None else set())
    if figure_idx is None:
        # Two-content layouts can hold a figure if a picture placeholder is absent.
        for l in sorted(layouts, key=lambda x: (x["body_count"], x["has_title"]), reverse=True):
            if l["body_count"] >= 2:
                figure_idx = l["index"]
                break
    section_idx = best("section", {title_idx, content_idx} if title_idx is not None else set())

    # Footer detection from master shapes and layouts.
    has_footer = any(l.get("has_footer") for l in layouts)
    master_texts = []
    try:
        for shape in prs.slide_master.shapes:
            if getattr(shape, "has_text_frame", False):
                txt = str(shape.text_frame.text or "").strip()
                if txt:
                    master_texts.append(txt[:120])
    except Exception:
        pass
    if master_texts:
        has_footer = True

    existing = []
    for i, slide in enumerate(prs.slides, start=1):
        title = ""
        try:
            if slide.shapes.title is not None:
                title = str(slide.shapes.title.text or "").strip()
        except Exception:
            pass
        existing.append({"index": i, "layout": slide.slide_layout.name, "title": title[:160]})

    # Fallback font choices, preserving the template if the font exists.
    title_font = theme.get("major_latin") or theme.get("major_ea") or (samples["fonts"][0] if samples["fonts"] else None)
    body_font = theme.get("minor_latin") or theme.get("minor_ea") or (samples["fonts"][0] if samples["fonts"] else None)
    cjk_ea = theme.get("minor_ea") or theme.get("major_ea")
    if not cjk_ea:
        cjk_ea = fallback_font(prefer_cjk=True)
    if not title_font:
        title_font = fallback_font(prefer_cjk=False)
    if not body_font:
        body_font = fallback_font(prefer_cjk=False)

    subs = _font_substitutions({
        "title": title_font,
        "body": body_font,
        "major_ea": theme.get("major_ea"),
        "minor_ea": theme.get("minor_ea"),
    })
    # If the substitution table says a font is missing, apply it to the profile.
    for s in subs:
        if s["role"] == "title":
            title_font = s["fallback"]
        elif s["role"] == "body":
            body_font = s["fallback"]
        elif s["role"] == "minor_ea":
            cjk_ea = s["fallback"]

    colors = theme.get("colors", {})
    accent = colors.get("accent1") or colors.get("dk2") or "1F4E79"
    text_color = colors.get("dk1") or "222222"
    bg_color = colors.get("lt1") or "FFFFFF"

    default_title = 32.0 if ratio == "16:9" else 28.0
    default_body = 18.0 if ratio == "16:9" else 16.0
    title_size = samples["title_size"] or (default_title if slide_h > 6.8 else default_body + 8)
    body_size = samples["body_size"] or default_body

    return {
        "path": str(p).replace("\\", "/"),
        "name": p.name,
        "sha256": sha256_file(p),
        "slide_width_in": slide_w,
        "slide_height_in": slide_h,
        "ratio": ratio,
        "layout_count": len(layouts),
        "layouts": layouts,
        "chosen_layouts": {
            "title": title_idx,
            "content": content_idx,
            "figure": figure_idx if figure_idx is not None else content_idx,
            "section": section_idx if section_idx is not None else content_idx,
        },
        "placeholder_available": {
            "title": any(l["has_title"] for l in layouts),
            "body": any(l["body_count"] for l in layouts),
            "picture": any(l["has_picture"] for l in layouts),
        },
        "theme": theme,
        "theme_fonts": {"major_latin": theme.get("major_latin"), "major_ea": theme.get("major_ea"), "minor_latin": theme.get("minor_latin"), "minor_ea": theme.get("minor_ea")},
        "fonts": {
            "title": title_font,
            "body": body_font,
            "cjk_ea": cjk_ea,
            "caption": body_font,
            "substitutions": subs,
            "available_title": font_available(title_font) if title_font else None,
            "available_body": font_available(body_font) if body_font else None,
        },
        "sizes": {"title_pt": round(float(title_size), 1), "body_pt": round(float(body_size), 1), "caption_pt": round(max(9.0, float(body_size) * 0.58), 1)},
        "colors": {"accent": accent, "text": text_color, "background": bg_color, "raw": colors},
        "has_footer": bool(has_footer),
        "master_texts": master_texts[:12],
        "existing_slides": existing,
        "existing_slide_count": len(existing),
        "is_potx": p.suffix.lower() == ".potx",
    }


def summarize_template(profile: dict[str, Any]) -> dict[str, Any]:
    """Compact template summary for analysis.json and result.json."""
    return {
        "path": profile.get("path"),
        "name": profile.get("name"),
        "sha256": profile.get("sha256"),
        "ratio": profile.get("ratio"),
        "slide_width_in": profile.get("slide_width_in"),
        "slide_height_in": profile.get("slide_height_in"),
        "layout_count": profile.get("layout_count"),
        "chosen_layouts": profile.get("chosen_layouts"),
        "placeholder_available": profile.get("placeholder_available"),
        "theme_fonts": profile.get("theme_fonts"),
        "fonts": profile.get("fonts"),
        "sizes": profile.get("sizes"),
        "colors": profile.get("colors"),
        "has_footer": profile.get("has_footer"),
        "existing_slide_count": profile.get("existing_slide_count"),
        "existing_slides": profile.get("existing_slides"),
    }
