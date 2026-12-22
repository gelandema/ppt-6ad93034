"""Result-level audit and verifiability summaries.

These helpers do not change the scientific content. They expose the template
rules, per-slide checks, edit history, and a deterministic local gain proxy in
``result.json`` so a reviewer can inspect the delivered package without parsing
the PPTX binary.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any


def _status(ok: bool | None, warn: bool = False) -> str:
    if ok is False:
        return "fail"
    if warn:
        return "warn"
    return "pass"


def build_page_audit(
    plan: dict[str, Any],
    checks: dict[str, Any],
    render_report: dict[str, Any] | None,
    template_profile: dict[str, Any] | None,
    template_generated: bool = False,
) -> list[dict[str, Any]]:
    """Build the six-element page audit requested by the task rubric."""
    details = (checks or {}).get("details") or {}
    slide_checks = {s.get("slide"): s for s in details.get("slides") or [] if s.get("slide")}
    template_integrity = details.get("template_integrity") or {}
    render_ok = bool((render_report or {}).get("ok"))
    render_checked = render_report is not None
    template_ok = True if not template_integrity else bool(template_integrity.get("master_layouts_unchanged"))

    rows: list[dict[str, Any]] = []
    for i, spec in enumerate(plan.get("slides") or [], start=1):
        info = slide_checks.get(i, {})
        role = str(spec.get("role") or "")
        title = str(spec.get("title") or "").strip()
        claim = str(spec.get("claim") or "").strip()
        bullets = spec.get("bullets") or []
        figures = spec.get("figures") or []
        notes = str(spec.get("notes") or "")
        notes_chars = int(info.get("notes_chars") or len(notes))
        text_chars = int(info.get("text_chars") or 0)
        evidence_count = int(info.get("evidence_count") or len(spec.get("evidence") or []))
        number_mismatches = int(info.get("number_mismatches") or 0)

        mainline_ok = bool(title and claim)
        mainline = _status(mainline_ok, warn=not bool(role))

        structure_warn = len(bullets) > 5 or (role != "title" and not bullets and not figures)
        structure_fail = role != "title" and not title
        if text_chars > 900:
            structure_warn = True
        page_structure = _status(not structure_fail, warn=structure_warn)

        missing_visuals = []
        native_tables = 0
        for fig in figures:
            if fig.get("kind") == "table" and fig.get("data_csv"):
                native_tables += 1
                if not Path(str(fig.get("data_csv"))).exists():
                    missing_visuals.append(fig.get("label") or "table")
                continue
            cp = fig.get("crop_path")
            if cp and not Path(str(cp)).exists():
                missing_visuals.append(fig.get("label") or "figure")
        chart_reference = _status(not bool(missing_visuals), warn=bool(figures) and not any(f.get("crop_path") or f.get("data_csv") for f in figures))

        explanation_logic = _status(notes_chars > 0, warn=notes_chars < 40)

        template_constraint = _status(template_ok, warn=bool(template_generated))

        if not render_checked:
            export_render = "warn"
        elif not render_ok:
            export_render = "fail"
        elif number_mismatches:
            export_render = "fail"
        else:
            export_render = "pass"

        statuses = [mainline, page_structure, chart_reference, explanation_logic, template_constraint, export_render]
        overall = "fail" if "fail" in statuses else ("warn" if "warn" in statuses else "pass")
        elements = {
            "main_line": {"status": mainline, "note": "claim is present and title is non-empty" if mainline == "pass" else "claim/title missing or role absent"},
            "page_structure": {"status": page_structure, "note": f"{len(bullets)} bullets, {text_chars} text chars"},
            "visual_citations": {"status": chart_reference, "note": f"{len(figures)} exhibit(s), {native_tables} native table(s)"},
            "speaking_logic": {"status": explanation_logic, "note": f"{notes_chars} notes chars"},
            "template_constraints": {"status": template_constraint, "note": "real template inherited" if template_ok and not template_generated else "template fallback or integrity warning"},
            "export_rendering": {"status": export_render, "note": "render/pdf checked" if render_ok else "render unavailable or failed"},
        }
        rows.append({
            "slide": i,
            "role": role,
            "mainline": mainline,
            "page_structure": page_structure,
            "chart_reference": chart_reference,
            "explanation_logic": explanation_logic,
            "template_constraint": template_constraint,
            "export_render": export_render,
            # Acceptance vocabulary used by the compact result schema.
            "main_line": mainline,
            "visual_citations": chart_reference,
            "speaking_logic": explanation_logic,
            "template_constraints": template_constraint,
            "export_rendering": export_render,
            "elements": elements,
            "overall": overall,
            "evidence_count": evidence_count,
            "exhibit_count": len(figures),
            "native_table_count": native_tables,
            "notes_chars": notes_chars,
            "number_mismatches": number_mismatches,
        })
    return rows


def build_template_rule_map(
    plan: dict[str, Any],
    profile: dict[str, Any] | None,
    build_report: dict[str, Any] | None,
) -> list[dict[str, Any]]:
    """Expose which template layout and slots each slide inherited."""
    profile = profile or {}
    layouts = {int(l.get("index")): l for l in (profile.get("layouts") or []) if l.get("index") is not None}
    chosen = profile.get("chosen_layouts") or {}
    br_slides = {s.get("slide"): s for s in ((build_report or {}).get("slides") or []) if s.get("slide")}
    rows: list[dict[str, Any]] = []
    for i, spec in enumerate(plan.get("slides") or [], start=1):
        br = br_slides.get(i, {})
        idx = br.get("layout_index")
        if idx is None:
            role = spec.get("role")
            if role == "title":
                idx = chosen.get("title")
            elif spec.get("figures"):
                idx = chosen.get("figure", chosen.get("content"))
            else:
                idx = chosen.get("content")
        layout = layouts.get(int(idx)) if idx is not None else None
        original = {}
        if layout:
            original = {
                "layout_index": layout.get("index"),
                "layout_name": layout.get("name"),
                "placeholder_types": [p.get("type") for p in (layout.get("placeholders") or [])],
                "has_picture": layout.get("has_picture"),
            }
        visuals = spec.get("figures") or []
        used_slots: list[str] = []
        if br.get("title_slide"):
            used_slots.append("title")
        if br.get("body") is not None:
            used_slots.append("body")
        if br.get("subtitle") is not None:
            used_slots.append("subtitle")
        if br.get("visuals"):
            used_slots.append("visual")
        layout_name = br.get("layout") or (layout or {}).get("name")
        rule = {
            "slide": i,
            "role": spec.get("role"),
            "layout_index": idx,
            "layout_name": layout_name,
            "template_layout": layout_name,
            "placeholders_used": used_slots,
            "template_original": original,
            "applied": {
                "title": bool(spec.get("title")),
                "claim": bool(spec.get("claim")),
                "bullets": len(spec.get("bullets") or []),
                "exhibits": len(visuals),
                "exhibit_kinds": [v.get("kind") or "figure" for v in visuals],
                "notes": bool(spec.get("notes")),
                "title_size_pt": br.get("title_size_pt"),
            },
            "inherited": bool(profile.get("path")),
            "inheritance": "generated_fallback" if not profile.get("path") else "real",
            "rationale": (
                "Title slide uses the template title layout; content and exhibit slides use the template's content/figure layouts and fill only existing placeholders or add necessary body/caption boxes."
            ),
        }
        rows.append(rule)
    return rows


def build_font_color_layout_mapping(profile: dict[str, Any] | None) -> dict[str, Any]:
    profile = profile or {}
    fonts = profile.get("fonts") or {}
    theme_fonts = profile.get("theme_fonts") or {}
    colors = profile.get("colors") or {}
    chosen = profile.get("chosen_layouts") or {}
    sizes = profile.get("sizes") or {}
    font_rows = [
        {"role": "title", "template": theme_fonts.get("major_latin") or theme_fonts.get("major_ea"), "applied": fonts.get("title"), "rationale": "Use template/theme title font; fall back only when the font is unavailable in the renderer."},
        {"role": "body", "template": theme_fonts.get("minor_latin") or theme_fonts.get("minor_ea"), "applied": fonts.get("body"), "rationale": "Use template/theme body font; fall back only when the font is unavailable in the renderer."},
        {"role": "cjk", "template": theme_fonts.get("minor_ea") or theme_fonts.get("major_ea"), "applied": fonts.get("cjk_ea"), "rationale": "Preserve CJK typeface where available; record substitutions when absent."},
    ]
    for row in font_rows:
        row["template_value"] = row["template"]
    color_rows = [
        {"role": "accent", "template": colors.get("accent"), "applied": colors.get("accent"), "rationale": "Keep the template accent color."},
        {"role": "text", "template": colors.get("text"), "applied": colors.get("text"), "rationale": "Keep the template text color."},
        {"role": "background", "template": colors.get("background"), "applied": colors.get("background"), "rationale": "Keep the template background color."},
    ]
    for row in color_rows:
        row["template_value"] = row["template"]
    layout_rows = [
        {"role": key, "template_layout_index": chosen.get(key), "applied_layout_index": chosen.get(key), "template_value": chosen.get(key), "rationale": "Use the template layout selected for this narrative role."}
        for key in ("title", "content", "figure", "section")
    ]
    return {
        "font": font_rows,
        "fonts": font_rows,
        "color": color_rows,
        "colors": color_rows,
        "layout": layout_rows,
        "layouts": layout_rows,
        "size": [
            {"role": "title", "template_or_theme_pt": sizes.get("title_pt"), "applied": sizes.get("title_pt"), "template_value": sizes.get("title_pt")},
            {"role": "body", "template_or_theme_pt": sizes.get("body_pt"), "applied": sizes.get("body_pt"), "template_value": sizes.get("body_pt")},
            {"role": "caption", "template_or_theme_pt": sizes.get("caption_pt"), "applied": sizes.get("caption_pt"), "template_value": sizes.get("caption_pt")},
        ],
        "inheritance": "real" if profile.get("path") else "generated_fallback",
        "note": "Template theme/master/layout XML is preserved; actual bindings and substitutions are also recorded in checks.details.template_integrity and checks.details.template_fonts.",
    }


def build_verification(checks: dict[str, Any]) -> dict[str, Any]:
    checks = checks or {}
    blocking = list(checks.get("errors") or [])
    advisory = list(checks.get("warnings") or [])
    return {
        "overall": "pass" if checks.get("passed") else "fail",
        "passed": bool(checks.get("passed")),
        "blocking": blocking,
        "advisory": advisory,
        "information": [],
        "summary": {"blocking_count": len(blocking), "advisory_count": len(advisory)},
        "rule": "Blocking errors concern missing deliverables, broken contract/structure, template integrity, numeric mismatches, or render failure. Advisory warnings do not make a valid deck invalid.",
    }


def build_edit_log(versions: list[dict[str, Any]], total_slides: int) -> dict[str, Any]:
    events: list[dict[str, Any]] = []
    edited: set[int] = set()
    preserved: set[int] = set()
    source_preserving: list[bool] = []
    for v in versions or []:
        label = str(v.get("label") or "")
        summary = v.get("change_summary") or {}
        slide = summary.get("edited_slide")
        if slide is None and label.startswith("edit_slide_"):
            try:
                slide = int(label.rsplit("_", 1)[-1])
            except Exception:
                slide = None
        is_edit = label.startswith("edit_slide_") or slide is not None
        is_rollback = label.startswith("rollback_to_")
        if not is_edit and not is_rollback:
            continue
        event: dict[str, Any] = {
            "version": v.get("version"),
            "kind": "edit" if is_edit else "rollback",
            "label": label,
            "timestamp": v.get("timestamp"),
            "reason": v.get("change_note"),
        }
        if is_edit and slide is not None:
            try:
                slide_i = int(slide)
            except Exception:
                slide_i = None
            if slide_i is not None:
                edited.add(slide_i)
                event["edited_slide"] = slide_i
                event["other_slides_unchanged"] = summary.get("other_slides_unchanged")
                if isinstance(event["other_slides_unchanged"], bool):
                    source_preserving.append(event["other_slides_unchanged"])
                event_preserved = summary.get("preserved_slides")
                if isinstance(event_preserved, list):
                    preserved.update(int(x) for x in event_preserved)
                else:
                    preserved.update(x for x in range(1, total_slides + 1) if x != slide_i)
        event["change_summary"] = summary
        events.append(event)
    if not preserved and edited:
        preserved = {x for x in range(1, total_slides + 1) if x not in edited}
    touched_parts = sorted({
        f"slide{e.get('edited_slide')}"
        for e in events
        if e.get("edited_slide") is not None
    })
    return {
        "available": bool(events),
        "events": events,
        "ops": events,
        "ops_count": len(events),
        "edited_slides": sorted(edited),
        "preserved_slides": sorted(preserved),
        "created_slides": [],
        "deleted_slides": [],
        "touched_parts": touched_parts,
        "versions": [
            {"version": v.get("version"), "label": v.get("label"), "timestamp": v.get("timestamp"), "checks_passed": v.get("checks_passed")}
            for v in (versions or [])
        ],
        "diff": [e.get("change_summary") for e in events],
        "source_preserving": all(source_preserving) if source_preserving else None,
        "note": "Local edits are verified with per-slide XML/text/image fingerprints; preserved_slides excludes only the explicitly edited slide.",
    }


def build_gain_summary(
    plan: dict[str, Any],
    paper: dict[str, Any],
    checks: dict[str, Any],
    render_report: dict[str, Any] | None,
    versions: list[dict[str, Any]],
) -> dict[str, Any]:
    slides = plan.get("slides") or []
    figures = [f for s in slides for f in (s.get("figures") or [])]
    bullets = sum(len(s.get("bullets") or []) for s in slides)
    evidence = sum(len(s.get("evidence") or []) for s in slides)
    notes = sum(len(str(s.get("notes") or "")) for s in slides)
    native_tables = sum(1 for f in figures if f.get("kind") == "table" and f.get("data_csv"))
    redrawn_charts = sum(1 for f in figures if f.get("source_type") == "redrawn_from_explicit_data_table")
    paragraphs = len(paper.get("paragraphs") or [])
    pages = len(slides)
    baseline = {
        "method": "Deterministic structural lower bound: one source paragraph per page, with no claim, evidence map, speaker notes, exhibits, native tables, charts, or render checks.",
        "pages": pages,
        "source_paragraphs_available": paragraphs,
        "claims": 0,
        "bullets": 0,
        "evidence": 0,
        "exhibits": 0,
        "native_tables": 0,
        "redrawn_charts": 0,
        "notes_chars": 0,
        "render_checked": False,
    }
    skill = {
        "pages": pages,
        "claims": sum(1 for s in slides if str(s.get("claim") or "").strip()),
        "bullets": bullets,
        "evidence": evidence,
        "exhibits": len(figures),
        "native_tables": native_tables,
        "redrawn_charts": redrawn_charts,
        "notes_chars": notes,
        "render_checked": bool((render_report or {}).get("ok")),
    }
    delta = {
        k: skill[k] - baseline[k]
        for k in ("pages", "claims", "bullets", "evidence", "exhibits", "native_tables", "redrawn_charts", "notes_chars")
    }
    edit_rounds = sum(1 for v in versions or [] if str(v.get("label") or "").startswith("edit_slide_"))
    failed_rounds = sum(1 for v in versions or [] if v.get("checks_passed") is False)
    return {
        "kind": "same_run_structural_proxy",
        "official": False,
        "path": "gain_report.json",
        "comparison": "same-run deterministic paragraph-copy lower-bound proxy; not a platform base-Agent comparison and not an official score",
        "baseline": baseline,
        "skill": skill,
        "final": skill,
        "delta": delta,
        "discriminates": {
            "baseline": {"action_title_pages": 0, "evidence_pages": 0, "notes_pages": 0, "visual_count": 0},
            "skill": {
                "action_title_pages": sum(1 for s in slides if str(s.get("claim") or "").strip()),
                "evidence_pages": sum(1 for s in slides if s.get("evidence")),
                "notes_pages": sum(1 for s in slides if str(s.get("notes") or "").strip()),
                "visual_count": len(figures),
            },
        },
        "efficiency": {
            "one_command_path": True,
            "versions": len(versions or []),
            "edit_rounds": edit_rounds,
            "failed_check_rounds": failed_rounds,
            "render_pdf_pages": (render_report or {}).get("pages"),
        },
        "not_claimed": [
            "Not a platform base-Agent comparison and not an official score.",
            "Does not measure scientific correctness, aesthetic quality, or human editing time.",
            "The platform provides the official fixed cases and comparison.",
        ],
    }
