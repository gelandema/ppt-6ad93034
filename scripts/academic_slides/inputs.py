"""Input discovery and requirement extraction for /input/case.json and task.md."""

from __future__ import annotations

import json
import os
import re
from pathlib import Path
from typing import Any

from .util import (
    as_int,
    guess_language,
    list_files,
    normalize_ws,
    read_json,
    sha256_file,
    unique_preserve,
)

SOURCE_EXTENSIONS = {".pdf", ".docx", ".doc", ".md", ".txt", ".tex", ".rtf", ".html", ".htm"}
PRESENTATION_EXTENSIONS = {".pptx", ".potx", ".ppt"}
DATA_EXTENSIONS = {".csv", ".tsv", ".xlsx", ".xls", ".json"}
IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".webp", ".svg"}

TEMPLATE_KEYS = (
    "template", "template_path", "pptx_template", "template_pptx", "master_template",
    "master_pptx", "master", "slide_template", "presentation_template",
)
START_DECK_KEYS = (
    "starting_deck", "start_deck", "existing_deck", "draft_deck", "source_deck",
    "input_deck", "starting_presentation", "draft_presentation", "deck_in", "deck",
    "input_presentation", "presentation_in",
)
PAPER_KEYS = (
    "paper", "paper_path", "paper_pdf", "article", "article_path", "manuscript",
    "source_paper", "source_material", "material", "research_material", "document",
)
DATA_KEYS = ("data", "data_path", "dataset", "dataset_path", "data_file", "table_data")
OUTPUT_CONTRACT_KEYS = (
    "output_contract", "outputs_contract", "expected_outputs", "output_schema",
    "deliverables", "required_outputs",
)

SLIDE_KEYS = (
    "slide_count", "slides", "num_slides", "n_slides", "target_slides",
    "page_count", "deck_slides", "number_of_slides", "n_slides_min", "min_slides",
    "max_slides", "slides_min", "slides_max",
)
AUDIENCE_KEYS = ("audience", "target_audience", "occasion", "presentation_audience", "listeners")
DURATION_KEYS = (
    "duration_min", "duration_minutes", "duration", "time_minutes", "talk_minutes",
    "talk_time", "minutes", "presentation_minutes", "time_limit_min",
)
LANGUAGE_KEYS = ("language", "lang", "output_language", "deck_language", "target_language")


def _walk_strings(obj: Any, prefix: str = "") -> list[tuple[str, str]]:
    out: list[tuple[str, str]] = []
    if isinstance(obj, str):
        out.append((prefix, obj))
    elif isinstance(obj, dict):
        for k, v in obj.items():
            out.extend(_walk_strings(v, f"{prefix}.{k}" if prefix else str(k)))
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            out.extend(_walk_strings(v, f"{prefix}[{i}]"))
    return out


def _first_nested(obj: Any, keys: tuple[str, ...]) -> tuple[Any, str | None]:
    """Find the first matching key at any depth; returns (value, path)."""
    if isinstance(obj, dict):
        for k, v in obj.items():
            if str(k).lower() in keys and v not in (None, "", []):
                return v, str(k)
        for k, v in obj.items():
            found, path = _first_nested(v, keys)
            if found not in (None, "", []):
                return found, f"{k}.{path}" if path else str(k)
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            found, path = _first_nested(v, keys)
            if found not in (None, "", []):
                return found, f"[{i}].{path}" if path else f"[{i}]"
    return None, None


def _all_nested(obj: Any, keys: tuple[str, ...], prefix: str = "") -> list[tuple[Any, str]]:
    out: list[tuple[Any, str]] = []
    if isinstance(obj, dict):
        for k, v in obj.items():
            path = f"{prefix}.{k}" if prefix else str(k)
            if str(k).lower() in keys and v not in (None, "", []):
                out.append((v, path))
            out.extend(_all_nested(v, keys, path))
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            out.extend(_all_nested(v, keys, f"{prefix}[{i}]"))
    return out


def _resolve_case_path(raw: Any, root: Path, expected_exts: set[str] | None = None) -> Path | None:
    if not isinstance(raw, str) or not raw.strip():
        return None
    candidates = [raw.strip()]
    if os.name == "nt":
        candidates.append(raw.strip().replace("/", "\\"))
    for c in candidates:
        p = Path(c)
        if not p.is_absolute():
            p = root / p
        if p.exists() and p.is_file():
            if expected_exts is None or p.suffix.lower() in expected_exts:
                return p
    return None


def _paths_from_nested(case: dict[str, Any], root: Path, keys: tuple[str, ...], exts: set[str]) -> list[Path]:
    out: list[Path] = []
    for value, _path in _all_nested(case, keys):
        values = value if isinstance(value, list) else [value]
        for item in values:
            if isinstance(item, dict):
                for k in ("path", "file", "filename", "pdf", "pptx", "source"):
                    p = _resolve_case_path(item.get(k), root, exts)
                    if p:
                        out.append(p)
            else:
                p = _resolve_case_path(item, root, exts)
                if p:
                    out.append(p)
    return unique_preserve(out)


def _classify_by_name(paths: list[Path], patterns: tuple[str, ...]) -> list[Path]:
    out = []
    for p in paths:
        low = p.name.lower()
        if any(pat in low for pat in patterns):
            out.append(p)
    return out


def _safe_json_load(path: Path) -> dict[str, Any]:
    data = read_json(path, None)
    if isinstance(data, dict):
        return data
    return {}


def discover_input(input_path: str | os.PathLike[str]) -> dict[str, Any]:
    raw = Path(input_path).expanduser().resolve()
    if raw.is_file():
        root = raw.parent
        case_file = raw if raw.suffix.lower() == ".json" else None
    else:
        root = raw
        case_file = root / "case.json" if (root / "case.json").exists() else None

    if case_file is None:
        candidates = []
        for p in sorted(root.glob("*.json")):
            data = _safe_json_load(p)
            score = 0
            for key in ("case_id", "input_id", "output_contract", "task", "requirements", "constraints"):
                if key in data:
                    score += 1
            if score:
                candidates.append((score, p.stat().st_mtime, p))
        if candidates:
            candidates.sort(reverse=True)
            case_file = candidates[0][2]

    case = _safe_json_load(case_file) if case_file else {}
    if not case:
        # Some cases may wrap the payload under "case" or "input".
        for k in ("case", "input", "data"):
            if isinstance(case.get(k), dict):
                case = {**case, **case[k]}

    task_text = ""
    for name in ("task.md", "instruction.md", "instructions.md", "prompt.md", "README.md"):
        p = root / name
        if p.exists() and p.is_file():
            try:
                task_text = p.read_text(encoding="utf-8", errors="replace")
                break
            except Exception:
                pass
    if not task_text:
        for key in ("task", "task_md", "instruction", "instructions", "prompt", "description", "brief"):
            v = case.get(key)
            if isinstance(v, str) and len(v.strip()) > 20:
                task_text = v.strip()
                break

    all_files = list_files(root)
    declared = _paths_from_nested(case, root, TEMPLATE_KEYS + START_DECK_KEYS + PAPER_KEYS + DATA_KEYS, None)
    all_files = unique_preserve([*all_files, *declared])

    templates = [
        p for p in all_files
        if p.suffix.lower() in PRESENTATION_EXTENSIONS
        and p in _paths_from_nested(case, root, TEMPLATE_KEYS, PRESENTATION_EXTENSIONS)
    ]
    starts = [
        p for p in all_files
        if p.suffix.lower() in PRESENTATION_EXTENSIONS
        and p in _paths_from_nested(case, root, START_DECK_KEYS, PRESENTATION_EXTENSIONS)
    ]

    ppt_files = [p for p in all_files if p.suffix.lower() in PRESENTATION_EXTENSIONS]
    if not templates:
        named = _classify_by_name(ppt_files, ("template", "master", "模板", "母版"))
        templates = named
    if not starts:
        named = _classify_by_name(ppt_files, ("start", "draft", "existing", "initial", "草稿", "初始", "待修改"))
        starts = [p for p in named if p not in templates]

    # If there is a single pptx and no explicit distinction, treat it as the template.
    if not templates and not starts and len(ppt_files) == 1:
        templates = ppt_files[:1]
    # If there are two pptx files, the one whose name looks like a template wins.
    if not templates and len(ppt_files) >= 2 and starts:
        templates = [p for p in ppt_files if p not in starts][:1]

    paper_candidates: list[Path] = []
    for p in _paths_from_nested(case, root, PAPER_KEYS, SOURCE_EXTENSIONS):
        if p.suffix.lower() in SOURCE_EXTENSIONS:
            paper_candidates.append(p)
    if not paper_candidates:
        source_files = [p for p in all_files if p.suffix.lower() in SOURCE_EXTENSIONS]
        preferred = _classify_by_name(source_files, ("paper", "article", "manuscript", "论文", "正文", "原文", "材料"))
        paper_candidates = preferred or source_files
    paper_candidates = unique_preserve([p for p in paper_candidates if p not in templates and p not in starts])

    data_files = [
        p for p in all_files
        if p.suffix.lower() in DATA_EXTENSIONS
        and p.name.lower() not in {"case.json", "config.json", "manifest.json", "result.json"}
    ]
    declared_data = _paths_from_nested(case, root, DATA_KEYS, DATA_EXTENSIONS)
    data_files = unique_preserve([*declared_data, *data_files])

    images = [p for p in all_files if p.suffix.lower() in IMAGE_EXTENSIONS]

    output_contract: Any = None
    for key in OUTPUT_CONTRACT_KEYS:
        if key in case and case[key] not in (None, "", []):
            output_contract = case[key]
            break
    if output_contract is None:
        for key in ("contract", "output"):
            if isinstance(case.get(key), dict):
                for k in ("output_contract", "deliverables", "required_files", "files"):
                    if k in case[key]:
                        output_contract = case[key][k]
                        break

    requirements = parse_requirements(task_text, case, output_contract, paper_candidates[0] if paper_candidates else None)

    case_id = None
    for key in ("case_id", "input_id", "caseId", "id", "name"):
        v = case.get(key)
        if isinstance(v, (str, int)) and str(v).strip():
            case_id = str(v).strip()
            break
    if not case_id:
        case_id = root.name
    input_id = str(case.get("input_id") or case.get("case_id") or case_id)

    return {
        "root": str(root).replace("\\", "/"),
        "case_file": str(case_file).replace("\\", "/") if case_file else None,
        "task_file": str(root / "task.md").replace("\\", "/") if (root / "task.md").exists() else None,
        "case": case,
        "case_id": case_id,
        "input_id": input_id,
        "task_text": task_text,
        "files": [{"path": str(p).replace("\\", "/"), "name": p.name, "ext": p.suffix.lower(), "bytes": p.stat().st_size} for p in all_files],
        "template": str(templates[0]).replace("\\", "/") if templates else None,
        "starting_deck": str(starts[0]).replace("\\", "/") if starts else None,
        "paper": str(paper_candidates[0]).replace("\\", "/") if paper_candidates else None,
        "paper_candidates": [str(p).replace("\\", "/") for p in paper_candidates],
        "data_files": [str(p).replace("\\", "/") for p in data_files],
        "images": [str(p).replace("\\", "/") for p in images],
        "output_contract": output_contract,
        "requirements": requirements,
    }


def _search_text_for_slide_count(text: str) -> tuple[int | None, str | None, str | None]:
    """Return (target, min, max) parsed from task prose."""
    t = normalize_ws(text)
    if not t:
        return None, None, None
    target = minimum = maximum = None

    # Ranges first.
    m = re.search(r"(\d{1,2})\s*[-–—~到至]\s*(\d{1,2})\s*(?:页|张)?\s*(?:幻灯片|PPT|演示稿|slides?)", t, re.I)
    if m:
        return None, int(m.group(1)), int(m.group(2))

    patterns = [
        r"(?:固定|总共|共|一共|恰好|正好|总计|页数为|幻灯片数(?:为|是)?|slides?\s*(?:count)?\s*(?:is|=|:)?)\s*(\d{1,2})\s*(?:页|张|slides?)",
        r"(\d{1,2})\s*(?:页|张)\s*(?:的)?\s*(?:幻灯片|PPT|演示稿|slides?)",
        r"(\d{1,2})\s*(?:slides?)\b",
        r"(?:exactly|fixed\s+at|total\s+of|limited\s+to|at\s+most|no\s+more\s+than)\s*(\d{1,2})\s*(?:slides?|pages?)",
    ]
    for pat in patterns:
        m = re.search(pat, t, re.I)
        if m:
            target = int(m.group(1))
            break

    m = re.search(r"(?:不超过|至多|最多|≤|<=|at\s+most|no\s+more\s+than|max(?:imum)?\s*)\s*(\d{1,2})\s*(?:页|张|slides?)", t, re.I)
    if m:
        maximum = int(m.group(1))
    m = re.search(r"(?:至少|不少于|≥|>=|at\s+least|min(?:imum)?\s*)\s*(\d{1,2})\s*(?:页|张|slides?)", t, re.I)
    if m:
        minimum = int(m.group(1))
    if target is None and maximum is not None and minimum is None:
        target = maximum
    return target, minimum, maximum


def _search_text_for_duration(text: str) -> tuple[int | None, str | None]:
    t = normalize_ws(text)
    m = re.search(r"(?:时长|时间|汇报|报告|演讲|talk|presentation|duration|time)[^。.;\n]{0,16}?(\d{1,3})\s*(?:分钟|min(?:ute)?s?)", t, re.I)
    if not m:
        m = re.search(r"(\d{1,3})\s*(?:分钟|min(?:ute)?s?)\s*(?:的)?\s*(?:汇报|报告|演讲|talk|presentation)", t, re.I)
    if m:
        return int(m.group(1)), "task_text"
    return None, None


def _search_text_for_audience(text: str) -> tuple[str | None, str | None]:
    t = normalize_ws(text)
    patterns = [
        r"(?:受众|听众|汇报对象|面向对象|面向|audience|listeners?)\s*(?:为|是|：|:)?\s*([^。.;\n]{2,60})",
        r"(?:给|向)\s*([^。.;\n]{2,30}?)\s*(?:做|进行)?\s*(?:汇报|报告|讲解|presentation)",
    ]
    for pat in patterns:
        m = re.search(pat, t, re.I)
        if m:
            val = m.group(1).strip(" ：:，,。.;")
            if val and len(val) <= 60:
                return val, "task_text"
    return None, None


def _search_text_for_language(text: str) -> tuple[str | None, str | None]:
    t = normalize_ws(text)
    if re.search(r"(?:用|使用|以)?\s*中文\s*(?:汇报|汇报稿|幻灯片|PPT|输出|撰写)|Chinese\s*(?:slides?|presentation|output)", t, re.I):
        return "zh", "task_text"
    if re.search(r"(?:用|使用|以)?\s*英文\s*(?:汇报|汇报稿|幻灯片|PPT|输出|撰写)|English\s*(?:slides?|presentation|output)", t, re.I):
        return "en", "task_text"
    if re.search(r"中英双语|bilingual", t, re.I):
        return "bilingual", "task_text"
    return None, None


def _extract_required_files(output_contract: Any, task_text: str) -> list[str]:
    files: list[str] = []

    def add(value: Any) -> None:
        if isinstance(value, str):
            for m in re.finditer(r"[A-Za-z0-9_\-./\u4e00-\u9fff]+\.(?:pptx|pdf|json|md|txt|png|svg)", value):
                name = Path(m.group(0)).name
                if name.lower() not in {"case.json", "task.md"} and name not in files:
                    files.append(name)
        elif isinstance(value, dict):
            for k, v in value.items():
                # Output contracts sometimes use descriptive keys (editable_deck, pdf_export);
                # accept filename-like values under any key, but never follow input keys.
                if str(k).lower() in {"template", "template_path", "paper", "paper_path", "starting_deck", "input", "source", "data_file"}:
                    continue
                add(v)
        elif isinstance(value, list):
            for v in value:
                add(v)

    if output_contract is not None:
        add(output_contract)
    else:
        # Only fall back to task prose when no structured contract exists; prefer
        # sentences that actually describe outputs rather than input filenames.
        for m in re.finditer(r"[A-Za-z0-9_\-./]+\.(?:pptx|pdf|json|md|png)", task_text):
            name = Path(m.group(0)).name
            if name.lower() not in {"case.json", "task.md", "paper.pdf", "template.pptx"} and name not in files:
                files.append(name)
    return files


def parse_requirements(
    task_text: str,
    case: dict[str, Any],
    output_contract: Any,
    paper_path: Path | None = None,
) -> dict[str, Any]:
    sources: dict[str, str] = {}
    constraints = {}
    for key in ("requirements", "constraints", "output_constraints", "task"):
        if isinstance(case.get(key), dict):
            constraints.update(case[key])

    target, min_slides, max_slides = _search_text_for_slide_count(task_text)
    if target is not None:
        sources["slide_count"] = "task_text"

    # Nested case keys.
    for key in ("slide_count", "num_slides", "n_slides", "target_slides", "number_of_slides"):
        for obj, path in ((case, "case"), (constraints, "constraints")):
            if key in obj and obj[key] not in (None, ""):
                v = as_int(obj[key])
                if v:
                    target = v
                    sources["slide_count"] = f"{path}.{key}"
                    break
        if "slide_count" in sources and sources["slide_count"].startswith("constraints"):
            break

    if min_slides is None:
        for key in ("min_slides", "slides_min", "n_slides_min", "slide_count_min"):
            for obj, path in ((case, "case"), (constraints, "constraints")):
                if key in obj:
                    v = as_int(obj[key])
                    if v:
                        min_slides = v
                        sources["min_slides"] = f"{path}.{key}"
    if max_slides is None:
        for key in ("max_slides", "slides_max", "n_slides_max", "slide_count_max"):
            for obj, path in ((case, "case"), (constraints, "constraints")):
                if key in obj:
                    v = as_int(obj[key])
                    if v:
                        max_slides = v
                        sources["max_slides"] = f"{path}.{key}"
    if target is None and isinstance(constraints.get("slides"), (int, float)):
        target = int(constraints["slides"])
        sources["slide_count"] = "constraints.slides"

    if target is None and max_slides is not None and min_slides is None:
        target = max_slides
    if target is None and min_slides is not None and max_slides is None:
        target = min_slides

    audience, audience_src = None, None
    for obj, path in ((case, "case"), (constraints, "constraints")):
        for key in AUDIENCE_KEYS:
            if key in obj and isinstance(obj[key], str) and obj[key].strip():
                audience = obj[key].strip()
                audience_src = f"{path}.{key}"
                break
        if audience:
            break
    if not audience:
        audience, audience_src = _search_text_for_audience(task_text)
    if audience:
        sources["audience"] = audience_src or "inferred"

    duration, duration_src = None, None
    for obj, path in ((case, "case"), (constraints, "constraints")):
        for key in DURATION_KEYS:
            if key in obj and obj[key] not in (None, ""):
                v = as_int(obj[key])
                if v:
                    duration = v
                    duration_src = f"{path}.{key}"
                    break
        if duration:
            break
    if not duration:
        duration, duration_src = _search_text_for_duration(task_text)
    if duration:
        sources["duration_min"] = duration_src or "inferred"

    language, language_src = None, None
    for obj, path in ((case, "case"), (constraints, "constraints"), (output_contract if isinstance(output_contract, dict) else {}, "output_contract")):
        for key in LANGUAGE_KEYS:
            if key in obj and isinstance(obj[key], str) and obj[key].strip():
                val = obj[key].strip().lower()
                if re.match(r"^(zh|cn|chinese|中文|简体中文)", val):
                    language = "zh"
                elif re.match(r"^(en|english|英文|英语)", val):
                    language = "en"
                elif "bilingual" in val or "双语" in val:
                    language = "bilingual"
                elif len(val) <= 12:
                    language = val
                if language:
                    language_src = f"{path}.{key}"
                    break
        if language:
            break
    if not language:
        language, language_src = _search_text_for_language(task_text)
    if not language:
        language = "zh" if task_text and guess_language(task_text) == "zh" else "en"
        language_src = "default"

    required_files = _extract_required_files(output_contract, task_text)

    # Identify canonical filenames from output_contract values.
    target_deck = "deck.pptx"
    target_pdf = "deck.pdf"
    target_evidence = "evidence_map.json"
    target_notes = "speaker_notes.md"
    target_result = "result.json"

    explicit_deck = False
    explicit_pdf = False
    input_keys = {"template", "template_path", "paper", "paper_path", "starting_deck", "input", "source", "data_file"}
    if isinstance(output_contract, dict):
        for k, v in output_contract.items():
            if str(k).lower() in input_keys:
                continue
            values = v if isinstance(v, list) else [v]
            for val in values:
                if not isinstance(val, str):
                    continue
                low = val.lower()
                key = str(k).lower()
                if low.endswith(".pptx") or "pptx" in key:
                    target_deck = Path(val).name
                    explicit_deck = True
                elif low.endswith(".pdf") or "pdf" in key:
                    target_pdf = Path(val).name
                    explicit_pdf = True
                elif low.endswith(".json") and ("evidence" in key or "evidence" in low or "mapping" in key):
                    target_evidence = Path(val).name
                elif low.endswith(".json") and ("result" in key or "result" in low):
                    target_result = Path(val).name
                elif low.endswith(".md") and ("note" in key or "script" in key or "speaker" in key):
                    target_notes = Path(val).name

    for f in required_files:
        low = f.lower()
        # Never let an input filename listed in prose override explicit output names.
        if low.endswith(".pptx") and not explicit_deck:
            target_deck = f
        elif low.endswith(".pdf") and not explicit_pdf:
            target_pdf = f
        elif low.endswith(".json") and ("evidence" in low or "mapping" in low or "source" in low):
            target_evidence = f
        elif low.endswith(".md") and ("note" in low or "script" in low or "speak" in low or "讲稿" in low):
            target_notes = f

    return {
        "slide_count": target,
        "min_slides": min_slides,
        "max_slides": max_slides,
        "audience": audience,
        "duration_min": duration,
        "language": language,
        "allowed_extra_slides": 0,
        "required_files": required_files,
        "target_deck": target_deck,
        "target_pdf": target_pdf,
        "target_evidence_map": target_evidence,
        "target_notes": target_notes,
        "target_result": target_result,
        "source": sources,
        "task_excerpt": task_text[:1500],
    }
