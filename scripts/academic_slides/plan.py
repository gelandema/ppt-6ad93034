"""Narrative planning from extracted source anchors.

The planner only reuses source sentences (or explicit excerpts of them) and
keeps an exact quote plus page/section anchor for every slide claim.
"""

from __future__ import annotations

import re
from typing import Any

from .util import (
    clip_text,
    extract_number_tokens,
    guess_language,
    is_cjk,
    normalize_ws,
    split_sentences,
    unique_preserve,
)
from .charts import chart_spec_from_file

ROLE_LABELS = {
    "title": ("标题", "Title"),
    "background": ("研究背景", "Background"),
    "question": ("研究问题", "Research question"),
    "approach": ("研究目标与贡献", "Objective and contributions"),
    "methods": ("方法路线", "Methods"),
    "results": ("关键结果", "Key result"),
    "discussion": ("解释与启示", "Interpretation"),
    "limitations": ("局限与边界", "Limitations"),
    "conclusion": ("结论", "Conclusion"),
    "takeaway": ("要点总结", "Take-home messages"),
}

METHOD_WORDS = (
    "method", "approach", "algorithm", "model", "framework", "pipeline", "workflow",
    "experiment", "simulation", "dataset", "sample", "participants", "instrument",
    "measure", "protocol", "training", "inference", "assay", "spectr", "microscop",
    "方法", "模型", "算法", "框架", "流程", "实验", "仿真", "模拟", "数据", "样本", "受试者",
    "测量", "训练", "推理", "检测",
)
RESULT_WORDS = (
    "show", "shows", "shown", "find", "finds", "found", "demonstrate", "demonstrates",
    "report", "reports", "achieve", "achieves", "improve", "improves", "increase",
    "increases", "decrease", "decreases", "reduce", "reduces", "higher", "lower",
    "significant", "significantly", "compared", "respectively", "correlat", "predict",
    "outperform", "gain", "enhanc", "表明", "显示", "发现", "证明", "报告", "实现", "达到",
    "提高", "降低", "减少", "显著", "相比", "优于", "预测", "相关",
)
GAP_WORDS = (
    "however", "remain", "remains", "unknown", "unclear", "lack", "lacks", "limited",
    "challeng", "gap", "few studies", "rarely", "cannot", "not yet",
    "然而", "仍不清楚", "尚未", "缺乏", "有限", "挑战", "空白", "难以", "不足",
)
OBJECTIVE_WORDS = (
    "here we", "we propose", "we present", "we develop", "we introduce", "we show",
    "we report", "we investigate", "this study", "in this work", "we aim", "objective",
    "本研究", "我们提出", "本文提出", "我们开发", "我们报告", "我们研究", "旨在", "目标是",
)
LIMITATION_WORDS = (
    "limitation", "limitations", "future work", "future studies", "remains to be",
    "is limited to", "are limited to", "limited to", "not generaliz", "cannot", "caveat",
    "we do not", "not tested", "further work",
    "局限", "局限性", "未来工作", "未来研究", "限于", "尚需", "不能", "无法", "未测试", "有待", "不足",
)
CONCLUSION_WORDS = (
    "in conclusion", "in summary", "taken together", "overall", "our results",
    "these results", "we conclude", "this work demonstrates", "结论", "综上", "总之",
    "总体而言", "研究表明", "这项工作",
)
DISCUSSION_WORDS = (
    "suggest", "suggests", "indicate", "indicates", "imply", "implies", "implication",
    "interpret", "may reflect", "likely", "mechanism", "consistent with",
    "提示", "表明", "可能", "机制", "解释", "启示", "一致",
)
BAD_SENTENCE_RE = re.compile(
    r"^(?:fig(?:ure)?\.?|table|图|表)\s*\d+|^(?:we thank|this work was supported|funded by|conflict of interest|author contributions|data availability)|https?://|@",
    re.IGNORECASE,
)


def _sentence_records(paper: dict[str, Any]) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []
    seen: set[str] = set()
    idx = 0
    for para in paper.get("paragraphs", []):
        section = str(para.get("section") or "Body")
        if section == "References":
            continue
        text = para.get("text", "")
        for sent in split_sentences(text):
            sent = normalize_ws(sent)
            # A 28-character minimum suits English prose but would discard normal
            # Chinese sentences; use a language-aware floor.
            min_len = 10 if is_cjk(sent) else 28
            if len(sent) < min_len or len(sent) > 700:
                continue
            if BAD_SENTENCE_RE.search(sent):
                continue
            if re.fullmatch(r"[\d\s.,;:()\-–—]+", sent):
                continue
            key = re.sub(r"\W+", "", sent[:120]).lower()
            if not key or key in seen:
                continue
            seen.add(key)
            idx += 1
            tokens = extract_number_tokens(sent)
            rec = {
                "id": f"s{idx}",
                "text": sent,
                "page": para.get("page"),
                "section": section,
                "anchor": para.get("anchor"),
                "numbers": tokens,
                "quote": sent,
            }
            rec["tags"], rec["score"] = _classify_sentence(rec)
            records.append(rec)
    return records


def _contains_any(text: str, words: tuple[str, ...]) -> int:
    low = text.lower()
    return sum(1 for w in words if w in low)


def _classify_sentence(rec: dict[str, Any]) -> tuple[list[str], float]:
    text = rec["text"]
    low = text.lower()
    # Bibliographic metadata is not a narrative claim.
    if re.match(r"^(?:key\s*words?|index terms|关键词|关键字)\b", low) or re.match(r"^\[\d+\]", text):
        return ["metadata"], -6.0
    sec = str(rec.get("section") or "").lower()
    tags: list[str] = []
    score = 0.0
    nums = rec.get("numbers", [])
    n_num = len(nums)
    if n_num:
        score += min(3.0, 1.5 + 0.35 * n_num)
        tags.append("numeric")
    result_hits = _contains_any(text, RESULT_WORDS)
    method_hits = _contains_any(text, METHOD_WORDS)
    gap_hits = _contains_any(text, GAP_WORDS)
    obj_hits = _contains_any(text, OBJECTIVE_WORDS)
    limit_hits = _contains_any(text, LIMITATION_WORDS)
    concl_hits = _contains_any(text, CONCLUSION_WORDS)
    disc_hits = _contains_any(text, DISCUSSION_WORDS)

    if result_hits:
        tags.append("result")
        score += 1.2 * min(3, result_hits)
    if method_hits:
        tags.append("method")
        score += 0.7 * min(3, method_hits)
    if gap_hits and not limit_hits:
        # "The approach is limited to ..." is a limitation, not a research gap.
        tags.append("gap")
        score += 1.0 * min(3, gap_hits)
    if obj_hits:
        tags.append("objective")
        score += 1.1 * min(3, obj_hits)
    if limit_hits:
        tags.append("limitation")
        score += 1.4 * min(3, limit_hits)
    if concl_hits:
        tags.append("conclusion")
        score += 1.0 * min(2, concl_hits)
    if disc_hits:
        tags.append("discussion")
        score += 0.8 * min(3, disc_hits)

    if "abstract" in sec or "summary" in sec:
        tags.append("summary")
        score += 0.6
    if "introduction" in sec or "background" in sec:
        tags.append("background")
        score += 0.5
    if "method" in sec or "experimental" in sec:
        tags.append("method")
        score += 0.7
    if "result" in sec:
        tags.append("result")
        score += 0.7
    if "discussion" in sec:
        tags.append("discussion")
        score += 0.6
    if "conclusion" in sec:
        tags.append("conclusion")
        score += 0.8
    if "limitation" in sec:
        tags.append("limitation")
        score += 1.0

    # Prefer mid-length complete sentences.
    if 55 <= len(text) <= 260:
        score += 0.8
    elif len(text) > 420:
        score -= 0.8
    if re.search(r"\[\d+(?:[,\-–]\s*\d+)*\]", text):
        score -= 0.4
    if re.search(r"^(?:these|this|it|they)\b", low) and not obj_hits and not result_hits:
        score -= 0.3
    return sorted(set(tags)), round(score, 2)


_SECTION_PREF = {
    "background": {"introduction", "abstract"},
    "gap": {"introduction", "abstract"},
    "objective": {"abstract", "introduction"},
    "method": {"methods"},
    "result": {"results", "abstract"},
    "discussion": {"discussion", "conclusion"},
    "limitation": {"limitations", "discussion", "conclusion"},
    "conclusion": {"conclusion", "abstract"},
    "summary": {"abstract", "conclusion"},
    "numeric": {"results", "abstract"},
}


def _pool(records: list[dict[str, Any]], tag: str, limit: int = 24) -> list[dict[str, Any]]:
    hits = [r for r in records if tag in r["tags"] and "metadata" not in r["tags"]]
    if tag == "gap":
        # A limitation sentence ("the approach is limited...") answers a different
        # slide role than the research gap; keep it out of the question pool.
        hits = [r for r in hits if "limitation" not in r["tags"] and "objective" not in r["tags"]]
    if tag == "background":
        filtered = [r for r in hits if "objective" not in r["tags"] and "method" not in r["tags"]]
        if filtered:
            hits = filtered
    pref = _SECTION_PREF.get(tag, set())
    hits.sort(key=lambda r: (1 if str(r.get("section", "")).lower() in pref else 0, r["score"]), reverse=True)
    return hits[:limit]


def _source_order(recs: list[dict[str, Any]]) -> list[dict[str, Any]]:
    def key(r: dict[str, Any]) -> int:
        try:
            return int(str(r.get("id", "s0"))[1:])
        except Exception:
            return 0
    return sorted(recs, key=key)


def _choose(records: list[dict[str, Any]], n: int, used_ids: set[str], fallback: list[dict[str, Any]] | None = None) -> list[dict[str, Any]]:
    chosen: list[dict[str, Any]] = []
    for rec in records:
        if rec["id"] in used_ids:
            continue
        # Avoid near-duplicate sentence openings in one selection.
        prefix = rec["text"][:45].lower()
        if any(prefix == c["text"][:45].lower() for c in chosen):
            continue
        chosen.append(rec)
        used_ids.add(rec["id"])
        if len(chosen) >= n:
            break
    if len(chosen) < n and fallback:
        for rec in fallback:
            if rec["id"] in used_ids:
                continue
            chosen.append(rec)
            used_ids.add(rec["id"])
            if len(chosen) >= n:
                break
    return chosen


def _condense(text: str, max_len: int = 128) -> str:
    """Keep a source-faithful clause; never introduces new numbers."""
    text = normalize_ws(text)
    if len(text) <= max_len:
        return text
    # Prefer a clause containing a number or a strong result word.
    parts = re.split(r"(?<=[;；])\s*|(?<=[，,])\s*", text)
    parts = [p.strip(" ,;，；") for p in parts if p.strip()]
    score = []
    for i, p in enumerate(parts):
        s = len(extract_number_tokens(p)) * 2 + _contains_any(p, RESULT_WORDS + CONCLUSION_WORDS + GAP_WORDS)
        score.append((s, i, p))
    if score:
        score.sort(key=lambda x: (x[0], len(x[2])), reverse=True)
        for s, i, p in score:
            if 28 <= len(p) <= max_len:
                return p
    return clip_text(text, max_len)


def _role_sequence(n: int) -> list[str]:
    n = max(1, int(n))
    if n == 1:
        return ["title"]
    if n == 2:
        return ["title", "conclusion"]
    if n == 3:
        return ["title", "results", "conclusion"]
    if n == 4:
        return ["title", "background", "results", "conclusion"]
    if n == 5:
        return ["title", "background", "methods", "results", "conclusion"]
    if n == 6:
        return ["title", "background", "approach", "results", "limitations", "conclusion"]
    if n == 7:
        return ["title", "background", "question", "methods", "results", "discussion", "conclusion"]
    if n == 8:
        return ["title", "background", "question", "methods", "results", "results", "limitations", "conclusion"]
    if n == 9:
        return ["title", "background", "question", "approach", "methods", "results", "results", "limitations", "conclusion"]
    if n == 10:
        return ["title", "background", "question", "approach", "methods", "results", "results", "discussion", "limitations", "conclusion"]
    if n == 11:
        return ["title", "background", "question", "approach", "methods", "results", "results", "results", "discussion", "limitations", "conclusion"]
    # 12+: expand results and an extra synthesis slide before the closing arc.
    results_n = n - 9
    return (
        ["title", "background", "question", "approach", "methods"]
        + ["results"] * max(1, results_n)
        + ["discussion", "limitations", "conclusion"]
    )


def _role_title(role: str, lang: str, index: int, fig: dict[str, Any] | None = None) -> str:
    zh = {
        "background": "研究背景：为什么值得关注",
        "question": "研究问题与知识缺口",
        "approach": "研究目标与核心贡献",
        "methods": "方法路线与关键设计",
        "results": "关键结果",
        "discussion": "结果解释与启示",
        "limitations": "局限、适用边界与后续工作",
        "conclusion": "结论与要点",
        "takeaway": "要点总结",
    }
    en = {
        "background": "Background and motivation",
        "question": "Research question and gap",
        "approach": "Objective and contributions",
        "methods": "Methods and study design",
        "results": "Key results",
        "discussion": "Interpretation and implications",
        "limitations": "Limitations, scope, and next steps",
        "conclusion": "Conclusions and take-home messages",
        "takeaway": "Take-home messages",
    }
    labels = zh if lang == "zh" else en
    if role == "results":
        if fig and fig.get("kind") == "chart":
            label = str(fig.get("label") or ("数据图" if lang == "zh" else "Data chart"))
            y_cols = fig.get("y") or []
            if y_cols:
                return f"{label}（{', '.join(str(c) for c in y_cols[:2])}）" if lang == "zh" else f"{label} ({', '.join(str(c) for c in y_cols[:2])})"
            return label
        if fig:
            cap = re.sub(r"^(?:Fig(?:ure)?\.?|Table|图|表)\s*[0-9A-Za-z]+\s*[.:：\-—|]?\s*", "", fig.get("caption", ""), flags=re.I)
            cap = re.sub(r"[（(][^）)]*[）)]", "", cap).strip()
            # Keep figure-derived titles short; the full caption stays under the figure.
            # Do not split on decimal points such as 72.4%.
            cap = re.split(r"(?<!\d)\.(?!\d)\s*|[;；。]", cap, maxsplit=1)[0]
            cap = re.split(r"\s+(?:with|compared with|versus|vs\.?)\s+|,\s*", cap, maxsplit=1, flags=re.I)[0]
            short = clip_text(cap, 52)
            if short:
                if lang == "zh":
                    return f"{fig.get('label', '图')}｜{short}"
                return f"{fig.get('label', 'Figure')} | {short}"
        return ("关键结果" if lang == "zh" else "Key result") + (f" {index}" if index > 1 else "")
    return labels.get(role, role.replace("_", " ").title())


def _notes_for_slide(slide: dict[str, Any], lang: str, audience: str | None, duration: int | None) -> str:
    evidence = slide.get("evidence") or []
    loc = ""
    if evidence:
        e0 = evidence[0]
        page = e0.get("page")
        sec = e0.get("section") or ""
        if page is not None:
            loc = (f"原文第 {page} 页" if lang == "zh" else f"page {page} of the source")
        else:
            loc = (f"原文 {sec or '正文'}" if lang == "zh" else f"source section {sec or 'body'}")
    if lang == "zh":
        if slide.get("role") == "title":
            return (
                f"开场：说明汇报题目、材料来源与本次汇报的受众定位"
                + (f"（{audience}）" if audience else "")
                + (f"，总时长约 {duration} 分钟" if duration else "")
                + "。先给听众一条主线：这篇材料解决什么问题、用什么方法、最关键的结果是什么。不要逐字念标题页；用 20–30 秒交代背景与阅读路线。"
            )
        claim = clip_text(slide.get("claim", ""), 150)
        bullets = slide.get("bullets", [])
        btxt = "；".join(clip_text(b, 55) for b in bullets[:2])
        return (
            f"本页角色：{(ROLE_LABELS.get(slide.get('role'), ('', ''))[0])}。核心主张：{claim} "
            f"讲解顺序：先指出这一页要回答的问题，再讲 {btxt if btxt else '支撑主张的关键证据'}。"
            f"证据定位：{loc}。说明边界：页面数字与表述均来自原文报告，本次生成未重新计算实验或文献数据；"
            f"如被追问数据口径，先说明本页数字直接引用原文、未做二次换算；更细的实验设置回到方法页，原文未报告的部分不要补写。"
            f"若听众追问方法细节，先回到方法页的对应设计，再指出原文未报告的部分。"
        )
    if slide.get("role") == "title":
        return (
            "Open with the paper title, the source material, and the route for the talk"
            + (f" for the {audience} audience" if audience else "")
            + (f" in about {duration} minutes" if duration else "")
            + ". State the problem, the approach, and the single most important result up front; do not read the title slide verbatim."
        )
    claim = clip_text(slide.get("claim", ""), 150)
    bullets = slide.get("bullets", [])
    btxt = "; ".join(clip_text(b, 55) for b in bullets[:2])
    return (
        f"Slide role: {ROLE_LABELS.get(slide.get('role'), ('', 'Content'))[1]}. Main claim: {claim} "
        f"Walk through the question first, then the evidence: {btxt if btxt else 'the key reported finding'}. "
        f"Evidence anchor: {loc}. State the boundary explicitly: numbers and statements are reported in the source and were not recomputed in this run; "
        f"if asked for a finer data definition, point to the cited source page and do not add an unreported calculation. "
        f"If asked for details not reported in the source, point to the gap rather than filling it."
    )


def _make_evidence(recs: list[dict[str, Any]], supports: str = "claim") -> list[dict[str, Any]]:
    out = []
    for rec in recs:
        out.append({
            "source": "paper",
            "page": rec.get("page"),
            "section": rec.get("section"),
            "anchor": rec.get("anchor"),
            "quote": rec.get("quote") or rec.get("text", ""),
            "supports": supports,
        })
    return out


def _visual_copy(fig: dict[str, Any]) -> dict[str, Any]:
    """Copy a visual exhibit without dropping data-binding fields."""
    fields = (
        "id", "kind", "label", "caption", "page", "crop_path", "crop_px",
        "data_extracted", "source_type", "note", "data_file", "data_sha256",
        "data_csv", "rows", "columns", "x", "y", "chart_type",
    )
    return {k: fig.get(k) for k in fields if fig.get(k) is not None}


def draft_plan(paper: dict[str, Any], requirements: dict[str, Any], input_meta: dict[str, Any] | None = None) -> dict[str, Any]:
    input_meta = input_meta or {}
    source_lang = guess_language((paper.get("title") or "") + " " + (paper.get("abstract") or ""))
    target_lang = requirements.get("language") or source_lang
    lang = "zh" if target_lang == "zh" or (target_lang == "bilingual" and source_lang == "zh") else "en"
    n = requirements.get("slide_count")
    min_n = requirements.get("min_slides")
    max_n = requirements.get("max_slides")
    if not n:
        n = max(8, min(12, 6 + int((paper.get("page_count") or 6) * 0.35)))
    if min_n and n < min_n:
        n = min_n
    if max_n and n > max_n:
        n = max_n
    n = max(3, min(18, int(n)))

    records = _sentence_records(paper)
    by_tag = {
        tag: _pool(records, tag)
        for tag in ("background", "gap", "objective", "method", "result", "discussion", "limitation", "conclusion", "summary", "numeric")
    }
    all_ranked = sorted(records, key=lambda r: r["score"], reverse=True)
    used: set[str] = set()

    roles = _role_sequence(n)
    figures = list(paper.get("figures") or [])
    tables = list(paper.get("tables") or [])
    chart_specs = []
    for data_file in input_meta.get("data_files") or []:
        spec = chart_spec_from_file(data_file)
        if spec:
            chart_specs.append(spec)
    visual_items = figures + tables + chart_specs
    fig_idx = 0
    result_idx = 0

    slides: list[dict[str, Any]] = []
    uncertainties: list[str] = []
    title_claim_text = ""
    if target_lang in {"zh", "en", "bilingual"} and source_lang != target_lang and target_lang != "bilingual":
        uncertainties.append(
            f"Target language is {target_lang} while the extracted source is {source_lang}; auto-drafted bullets keep source sentences. Localize the plan while preserving exact numbers."
        )
    if paper.get("ocr_used"):
        uncertainties.append("Some pages were OCRed; verify exact symbols and punctuation before presenting those quotes.")

    for pos, role in enumerate(roles, start=1):
        slide: dict[str, Any] = {
            "index": pos,
            "role": role,
            "title": "",
            "claim": "",
            "bullets": [],
            "evidence": [],
            "figures": [],
            "notes": "",
            "uncertainty": [],
            "layout_hint": "title" if role == "title" else ("figure" if role == "results" else "content"),
        }
        if role == "title":
            slide["title"] = paper.get("title") or "Academic presentation"
            subtitle_bits = []
            if paper.get("authors"):
                subtitle_bits.append(clip_text(paper["authors"], 120))
            if paper.get("year"):
                subtitle_bits.append(str(paper["year"]))
            if requirements.get("audience"):
                subtitle_bits.append(str(requirements["audience"]))
            slide["subtitle"] = " · ".join(subtitle_bits) if subtitle_bits else (paper.get("source_name") or "")
            abs_sents = split_sentences(paper.get("abstract") or "")
            first = abs_sents[0] if abs_sents else (paper.get("title") or "")
            slide["claim"] = clip_text(first, 190)
            title_claim_text = slide["claim"]
            if first:
                slide["evidence"].append({
                    "source": "paper",
                    "page": paper.get("paragraphs", [{}])[0].get("page") if paper.get("paragraphs") else 1,
                    "section": "Title/Abstract",
                    "anchor": "title",
                    "quote": clip_text(first, 400),
                    "supports": "title",
                })
            slide["notes"] = _notes_for_slide(slide, lang, requirements.get("audience"), requirements.get("duration_min"))
            slides.append(slide)
            continue

        if role == "background":
            recs = _choose(by_tag["background"], 4, used, [])
            if len(recs) < 4:
                recs += _choose(by_tag["summary"], 4 - len(recs), used, [])
            role_title = _role_title(role, lang, pos)
        elif role == "question":
            # The gap must dominate the question slide; objective sentences only fill.
            recs = _choose(by_tag["gap"], 3, used, [])
            if len(recs) < 4:
                recs += _choose(by_tag["objective"], 4 - len(recs), used, [])
            role_title = _role_title(role, lang, pos)
        elif role == "approach":
            recs = _choose(by_tag["objective"], 3, used, [])
            if len(recs) < 4:
                summary_pool = [r for r in by_tag["summary"] if normalize_ws(r["text"]) != normalize_ws(title_claim_text)]
                recs += _choose(summary_pool + by_tag["method"], 4 - len(recs), used, [])
            role_title = _role_title(role, lang, pos)
        elif role == "methods":
            recs = _choose(by_tag["method"], 4, used, [])
            role_title = _role_title(role, lang, pos)
        elif role == "results":
            result_idx += 1
            result_pool = [r for r in by_tag["result"] if str(r.get("section", "")).lower() not in {"conclusion", "discussion"}]
            recs = _choose(result_pool + by_tag["numeric"], 4, used, [])
            fig = None
            if fig_idx < len(visual_items):
                fig = visual_items[fig_idx]
                fig_idx += 1
            role_title = _role_title(role, lang, result_idx, fig)
        elif role == "discussion":
            recs = _choose(by_tag["discussion"] + by_tag["conclusion"], 4, used, [])
            role_title = _role_title(role, lang, pos)
        elif role == "limitations":
            recs = _choose(by_tag["limitation"], 3, used, [])
            if not recs:
                recs = _choose(by_tag["gap"], 3, used, [])
                slide["uncertainty"].append(
                    "The source does not explicitly list limitations; this slide states the reported scope and evidence boundary, not an author-claimed limitation."
                )
            role_title = _role_title(role, lang, pos)
        elif role in {"conclusion", "takeaway"}:
            summary_pool = [r for r in by_tag["summary"] if normalize_ws(r["text"]) != normalize_ws(title_claim_text)]
            recs = _choose(by_tag["conclusion"] + summary_pool, 3, used, [])
            role_title = _role_title(role, lang, pos)
        else:
            recs = _choose(all_ranked, 4, used, all_ranked)
            role_title = _role_title(role, lang, pos)
        if role in {"background", "question", "methods", "limitations"}:
            recs = _source_order(recs)

        if not recs:
            recs = _choose(all_ranked, 4, used, [])
            slide["uncertainty"].append("Insufficient source sentences for this role; selected general sentences from the paper.")
        if not recs:
            # Absolutely no usable source prose: emit an honest placeholder, never invented facts.
            slide["title"] = role_title
            slide["claim"] = "SOURCE_INSUFFICIENT: no usable sentence could be extracted from the supplied material."
            slide["bullets"] = ["No source-grounded bullet was extracted; inspect the original PDF before presenting this slide."]
            slide["uncertainty"].append("No source sentences were available for this slide.")
            slide["notes"] = _notes_for_slide(slide, lang, requirements.get("audience"), requirements.get("duration_min"))
            slides.append(slide)
            continue

        slide["title"] = role_title
        claim_rec = recs[0]
        # Prefer a numeric result as the claim when available.
        for r in recs:
            if extract_number_tokens(r["text"]) and role == "results":
                claim_rec = r
                recs = [r] + [x for x in recs if x is not r]
                break
        slide["claim"] = _condense(claim_rec["text"], 175)
        slide["evidence"].append({
            "source": "paper",
            "page": claim_rec.get("page"),
            "section": claim_rec.get("section"),
            "anchor": claim_rec.get("anchor"),
            "quote": claim_rec.get("quote") or claim_rec["text"],
            "supports": "claim",
        })
        bullets = []
        used_numbers = set(extract_number_tokens(claim_rec["text"]))
        seen_text = {str(slide["claim"]).strip().lower()}

        def add_bullet(rec: dict[str, Any], j: int) -> bool:
            bullet_text = _condense(rec["text"], 118)
            low = bullet_text.strip().lower()
            if not bullet_text or low in seen_text:
                return False
            nums = set(extract_number_tokens(rec["text"]))
            if nums and used_numbers and len(nums & used_numbers) == len(nums):
                # Skip a bullet only when every numeric token merely repeats the claim.
                return False
            bullets.append(bullet_text)
            seen_text.add(low)
            used_numbers.update(nums)
            slide["evidence"].append({
                "source": "paper",
                "page": rec.get("page"),
                "section": rec.get("section"),
                "anchor": rec.get("anchor"),
                "quote": rec.get("quote") or rec["text"],
                "supports": f"bullet {j}",
            })
            return True

        for rec in [r for r in recs if r is not claim_rec][:3]:
            add_bullet(rec, len(bullets) + 1)
        # Fill content pages toward two source-grounded bullets when the same
        # narrative role has unused material; never fall back to a wrong role.
        role_fallback = {
            "background": by_tag["background"] + by_tag["summary"],
            "question": by_tag["gap"] + by_tag["objective"],
            "approach": by_tag["objective"],
            "methods": by_tag["method"],
            "results": [r for r in by_tag["result"] if str(r.get("section", "")).lower() not in {"conclusion", "discussion"}],
            "discussion": by_tag["discussion"],
            "limitations": by_tag["limitation"],
            "conclusion": by_tag["conclusion"],
            "takeaway": by_tag["conclusion"],
        }.get(role, [])
        if role != "title" and len(bullets) < 2:
            for rec in role_fallback:
                if rec["id"] in used:
                    continue
                if add_bullet(rec, len(bullets) + 1):
                    used.add(rec["id"])
                if len(bullets) >= 2:
                    break
        if not bullets and role != "limitations":
            # Never repeat the claim as a bullet. Add an explicit evidence boundary instead.
            bullets = [
                "原文仅给出本页这一处可直接引用的表述；更细的范围与口径见所引页。" if lang == "zh"
                else "The source provides one directly quotable statement for this slide; finer scope and definitions stay on the cited page."
            ]
            slide["evidence"].append({
                "source": "paper", "page": None, "section": "scope", "anchor": "derived_boundary",
                "quote": "Derived evidence boundary; no additional source sentence was available for this slide.",
                "supports": "boundary",
            })
        slide["bullets"] = bullets

        if role == "limitations" and len(bullets) < 2:
            # Keep the scope disclaimer as an explicit boundary, not a fabricated limitation.
            boundary = (
                "原文未单列更多局限性；这里只说明已报告范围与证据边界。"
                if lang == "zh"
                else "The source does not list further limitations; this slide states only the reported scope and evidence boundary."
            )
            if boundary not in slide["bullets"] and boundary != slide["claim"]:
                slide["bullets"] = [boundary] + slide["bullets"][:2]
                slide["evidence"].append({
                    "source": "paper", "page": None, "section": "scope", "anchor": "derived_boundary",
                    "quote": "No additional explicit limitations statement was found in the extracted source.",
                    "supports": "boundary",
                })

        # Attach one visual (figure/table/chart) to a result slide.
        if role == "results" and fig:
            slide["figures"].append(_visual_copy(fig))
            slide["layout_hint"] = "figure"
            slide["evidence"].append({
                "source": "paper",
                "page": fig.get("page"),
                "section": "figure/table caption",
                "anchor": fig.get("label"),
                "quote": fig.get("caption", ""),
                "supports": "figure caption",
            })
            if fig.get("kind") in {"table", "chart"} and not fig.get("data_file") and not fig.get("data_csv"):
                slide["uncertainty"].append(f"Visual {fig.get('label')} has no explicit data binding; it is cited as an original crop.")
            elif not fig.get("crop_path") and not fig.get("data_file"):
                slide["uncertainty"].append(f"Visual {fig.get('label')} has no rendered crop; no placeholder image was invented.")

        slide["notes"] = _notes_for_slide(slide, lang, requirements.get("audience"), requirements.get("duration_min"))
        slide["uncertainty"] = unique_preserve(slide.get("uncertainty", []) + ([] if slide["evidence"] else ["No source anchor for this slide."]))
        slides.append(slide)

    # Put up to two exhibits on each non-title slide. Result pages fill first,
    # then methods/approach/background, so source figures/tables/charts are not
    # silently dropped just because there are more exhibits than result pages.
    if fig_idx < len(visual_items):
        role_priority = {
            "results": 0,
            "methods": 1,
            "approach": 2,
            "background": 3,
            "discussion": 4,
            "question": 5,
            "limitations": 6,
            "conclusion": 7,
            "takeaway": 8,
        }
        candidates = sorted(
            [s for s in slides if s.get("role") != "title"],
            key=lambda s: role_priority.get(str(s.get("role") or ""), 99),
        )
        for slide in candidates:
            while fig_idx < len(visual_items) and len(slide.get("figures") or []) < 2:
                fig = visual_items[fig_idx]
                fig_idx += 1
                before = len(slide.get("figures") or [])
                slide["figures"].append(_visual_copy(fig))
                slide["layout_hint"] = "figure" if before == 0 else "multi_figure"
                slide["evidence"].append({
                    "source": "paper",
                    "page": fig.get("page"),
                    "section": "figure/table caption",
                    "anchor": fig.get("label"),
                    "quote": fig.get("caption", ""),
                    "supports": "additional exhibit",
                })

    plan = {
        "schema_version": "academic-slides-plan/1.0",
        "case_id": input_meta.get("case_id"),
        "input_id": input_meta.get("input_id"),
        "language": target_lang,
        "source_language": source_lang,
        "audience": requirements.get("audience"),
        "duration_min": requirements.get("duration_min"),
        "slide_count": len(slides),
        "target_slide_count": n,
        "source": {
            "paper": paper.get("source"),
            "paper_sha256": paper.get("source_sha256"),
            "title": paper.get("title"),
            "authors": paper.get("authors"),
            "year": paper.get("year"),
            "doi": paper.get("doi"),
            "page_count": paper.get("page_count"),
        },
        "slides": slides,
        "uncertainty": uncertainties,
        "authoring_notes": [
            "Auto-drafted bullets are source sentences or source clauses. Keep numbers verbatim if you edit them.",
            "When localizing, keep the exact numeric tokens and keep the verbatim source quote in evidence.",
            "If a figure is a bitmap, do not digitize values; label it as an original figure.",
        ],
    }
    return plan


def validate_plan(plan: dict[str, Any], paper: dict[str, Any], requirements: dict[str, Any]) -> list[str]:
    warnings: list[str] = []
    slides = plan.get("slides") or []
    target = requirements.get("slide_count")
    if target and len(slides) != int(target):
        warnings.append(f"Plan has {len(slides)} slides, requirement says {target}.")
    if requirements.get("min_slides") and len(slides) < int(requirements["min_slides"]):
        warnings.append(f"Plan has fewer than minimum {requirements['min_slides']} slides.")
    if requirements.get("max_slides") and len(slides) > int(requirements["max_slides"]):
        warnings.append(f"Plan has more than maximum {requirements['max_slides']} slides.")
    for s in slides:
        idx = s.get("index")
        if not str(s.get("title", "")).strip():
            warnings.append(f"Slide {idx}: empty title.")
        if not str(s.get("claim", "")).strip():
            warnings.append(f"Slide {idx}: empty claim.")
        if not s.get("evidence"):
            warnings.append(f"Slide {idx}: no evidence mapping.")
        if not str(s.get("notes", "")).strip():
            warnings.append(f"Slide {idx}: no speaker notes.")
        if len(s.get("bullets") or []) > 4:
            warnings.append(f"Slide {idx}: more than 4 bullets; visual density risk.")
    return warnings


def notes_markdown(plan: dict[str, Any]) -> str:
    lines = []
    title = plan.get("source", {}).get("title") or "Academic presentation"
    lines.append(f"# Speaker notes — {title}")
    lines.append("")
    lines.append("> These notes are generated from the same evidence-anchored plan as the slides. They are a speaking guide, not a replacement for the source.")
    lines.append("")
    for s in plan.get("slides", []):
        lines.append(f"## Slide {s.get('index')}: {s.get('title', '')}")
        lines.append("")
        lines.append(f"- **Role:** {s.get('role', '')}")
        lines.append(f"- **Claim:** {s.get('claim', '')}")
        ev = s.get("evidence") or []
        if ev:
            e0 = ev[0]
            loc = f"p.{e0.get('page')}" if e0.get("page") is not None else (e0.get("section") or "source")
            lines.append(f"- **Evidence:** {loc} — {clip_text(e0.get('quote', ''), 220)}")
        lines.append("")
        lines.append(str(s.get("notes", "")).strip())
        lines.append("")
    return "\n".join(lines).rstrip() + "\n"


def evidence_map(plan: dict[str, Any], paper: dict[str, Any]) -> dict[str, Any]:
    rows = []
    for s in plan.get("slides", []):
        rows.append({
            "slide": s.get("index"),
            "title": s.get("title"),
            "role": s.get("role"),
            "claim": s.get("claim"),
            "bullets": s.get("bullets", []),
            "evidence": s.get("evidence", []),
            "figures": s.get("figures", []),
            "uncertainty": s.get("uncertainty", []),
        })
    return {
        "schema_version": "academic-slides-evidence-map/1.0",
        "case_id": plan.get("case_id"),
        "input_id": plan.get("input_id"),
        "source": plan.get("source"),
        "paper_sha256": paper.get("source_sha256"),
        "evidence_rule": "Every slide claim and bullet points to a verbatim source quote and a page/section anchor; figures are original crops unless a data table was explicitly extracted.",
        "slides": rows,
        "uncertainty": plan.get("uncertainty", []),
    }
