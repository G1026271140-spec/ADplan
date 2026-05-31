#!/usr/bin/env python3
"""Compact extractor for advertising proposal evaluations.

Goal: reduce token usage by extracting only high-signal planning content from
PDF/PPTX/DOCX/TXT sources. PPTX and DOCX extraction use only Python stdlib by
reading Office XML. PDF extraction uses optional pypdf when installed.

Usage:
  python scripts/extract_compact.py proposal.pptx --out compact_proposal.json --max-chars 16000
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import sys
import zipfile
from pathlib import Path
from typing import Dict, Iterable, List, Tuple
from xml.etree import ElementTree as ET

HIGH_SIGNAL_KEYWORDS = [
    "campaign", "slogan", "theme", "concept", "strategy", "objective", "activation",
    "mechanism", "participation", "challenge", "reward", "incentive", "stage", "phase",
    "kol", "koc", "influencer", "creator", "cooperation", "collaboration", "ip", "mascot",
    "visual", "kv", "poster", "video", "script", "short video", "social", "content",
    "offline", "pop-up", "popup", "store", "terminal", "merchandise", "peripheral",
    "media", "schedule", "budget", "cost", "kpi", "roi", "conversion", "live", "livestream",
    "insight", "consumer", "copy", "layout", "style", "typography", "character",
    "活动", "主题", "口号", "概念", "策略", "目标", "机制", "玩法", "参与", "挑战", "奖励",
    "阶段", "蓄势", "养草", "爆发", "达人", "博主", "品牌合作", "联名", "IP", "吉祥物",
    "视觉", "主视觉", "KV", "海报", "短视频", "脚本", "图文", "内容", "线下", "快闪",
    "门店", "终端", "周边", "媒介", "排期", "预算", "费用", "KPI", "转化", "直播",
    "洞察", "消费者", "人群", "痛点", "情绪", "文案", "版式", "风格", "字体", "排版", "角色",
]

LOW_SIGNAL_KEYWORDS = [
    "pest", "swot", "questionnaire", "survey", "appendix", "market size", "competitor",
    "consumer analysis", "persona", "methodology", "background", "宏观", "市场分析", "竞品分析",
    "用户画像", "消费者分析", "问卷", "附录", "调研方法", "PEST", "SWOT",
]

MODULE_HINTS = {
    "core_campaign_concept": ["主题", "口号", "concept", "slogan", "campaign theme", "核心主张", "传播主张"],
    "campaign_objective": ["目标", "objective", "goal", "KPI", "转化", "声量", "销量"],
    "target_audience": ["人群", "audience", "target", "用户", "persona", "圈层"],
    "strategic_insight": ["洞察", "insight", "痛点", "需求", "motivation"],
    "insight_copy": ["洞察", "insight", "消费者", "consumer", "痛点", "情绪", "文案", "slogan", "message", "主张"],
    "activity_mechanism": ["机制", "玩法", "participation", "challenge", "打卡", "任务", "互动", "reward"],
    "campaign_stages": ["阶段", "phase", "stage", "timeline", "节奏", "蓄势", "养草", "爆发"],
    "brand_cooperation": ["合作", "联名", "cooperation", "collaboration", "partner", "资源"],
    "visual_or_ip_design": ["视觉", "KV", "IP", "mascot", "海报", "物料", "形象"],
    "ppt_style_or_layout": ["PPT", "版式", "风格", "排版", "字体", "配色", "layout", "style", "typography", "slide"],
    "short_video_or_social_content": ["短视频", "脚本", "图文", "content", "social", "video", "小红书", "抖音"],
    "offline_activation_or_store_design": ["线下", "快闪", "门店", "终端", "store", "pop-up", "activation"],
    "peripheral_product_design": ["周边", "礼品", "merchandise", "peripheral", "赠品"],
    "media_schedule": ["媒介", "排期", "media", "schedule", "投放", "发布节奏"],
    "budget_structure": ["预算", "费用", "报价", "budget", "cost", "CPM", "CPE", "CPC"],
}


def file_hash(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()[:16]


def clean_text(text: str) -> str:
    text = re.sub(r"\s+", " ", text or "").strip()
    # Remove common repeated decorative separators.
    text = re.sub(r"[-_=]{4,}", " ", text)
    return text.strip()


def score_block(text: str) -> int:
    t = text.lower()
    high = sum(1 for k in HIGH_SIGNAL_KEYWORDS if k.lower() in t)
    low = sum(1 for k in LOW_SIGNAL_KEYWORDS if k.lower() in t)
    length_bonus = min(len(text) // 120, 4)
    return high * 3 + length_bonus - low * 2


def truncate(text: str, max_chars: int) -> str:
    text = clean_text(text)
    if len(text) <= max_chars:
        return text
    return text[: max_chars - 20].rstrip() + " ...[truncated]"


def extract_docx(path: Path) -> List[Dict[str, str]]:
    blocks: List[Dict[str, str]] = []
    with zipfile.ZipFile(path) as z:
        names = [n for n in z.namelist() if n.startswith("word/") and n.endswith(".xml")]
        target_names = ["word/document.xml"] + [n for n in names if n.startswith("word/header") or n.startswith("word/footer")]
        for name in target_names:
            if name not in z.namelist():
                continue
            xml = z.read(name)
            root = ET.fromstring(xml)
            texts = []
            for node in root.iter():
                if node.tag.endswith("}t") and node.text:
                    texts.append(node.text)
            # Split into rough paragraphs by punctuation/line surrogate.
            raw = clean_text(" ".join(texts))
            parts = re.split(r"(?<=[。！？.!?])\s+", raw)
            for idx, part in enumerate(parts):
                part = clean_text(part)
                if len(part) >= 12:
                    blocks.append({"location": f"{name} paragraph {idx+1}", "text": part})
    return blocks


def extract_pptx(path: Path) -> List[Dict[str, str]]:
    blocks: List[Dict[str, str]] = []
    with zipfile.ZipFile(path) as z:
        slide_names = sorted(
            [n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)],
            key=lambda x: int(re.search(r"slide(\d+)\.xml", x).group(1)),
        )
        for slide_name in slide_names:
            slide_no = int(re.search(r"slide(\d+)\.xml", slide_name).group(1))
            root = ET.fromstring(z.read(slide_name))
            texts = []
            for node in root.iter():
                if node.tag.endswith("}t") and node.text:
                    texts.append(node.text)
            text = clean_text(" ".join(texts))
            image_count = 0
            for node in root.iter():
                if node.tag.endswith("}blip"):
                    image_count += 1
            if text:
                blocks.append({"location": f"slide {slide_no}", "text": text, "image_count": image_count})
            elif image_count:
                blocks.append({"location": f"slide {slide_no}", "text": f"[image-only slide, image_count={image_count}]", "image_count": image_count})
    return blocks


def extract_pdf(path: Path) -> List[Dict[str, str]]:
    try:
        from pypdf import PdfReader  # type: ignore
    except Exception:
        return [{
            "location": "pdf extraction unavailable",
            "text": "PDF text extraction requires optional dependency pypdf. Install pypdf or convert PDF pages to text before running compact extraction.",
        }]

    blocks: List[Dict[str, str]] = []
    reader = PdfReader(str(path))
    for i, page in enumerate(reader.pages, start=1):
        try:
            text = clean_text(page.extract_text() or "")
        except Exception as exc:
            text = f"[page extraction failed: {exc}]"
        if text:
            # Keep page as one block; scorer will choose high-signal pages.
            blocks.append({"location": f"page {i}", "text": text})
    return blocks


def extract_txt(path: Path) -> List[Dict[str, str]]:
    text = path.read_text("utf-8", errors="ignore")
    parts = re.split(r"\n\s*\n|(?<=[。！？.!?])\s+", text)
    return [{"location": f"text block {i+1}", "text": clean_text(p)} for i, p in enumerate(parts) if clean_text(p)]


def extract_blocks(path: Path) -> List[Dict[str, str]]:
    ext = path.suffix.lower()
    if ext == ".docx":
        return extract_docx(path)
    if ext == ".pptx":
        return extract_pptx(path)
    if ext == ".pdf":
        return extract_pdf(path)
    if ext in {".txt", ".md"}:
        return extract_txt(path)
    raise SystemExit(f"Unsupported file type: {ext}. Supported: .pdf .pptx .docx .txt .md")


def best_for_module(blocks: List[Dict[str, str]], hints: List[str], max_items: int = 3) -> List[Dict[str, str]]:
    scored = []
    for b in blocks:
        t = b.get("text", "")
        hit = sum(1 for h in hints if h.lower() in t.lower())
        if hit:
            scored.append((hit * 10 + score_block(t), b))
    scored.sort(key=lambda x: x[0], reverse=True)
    return [b for _, b in scored[:max_items]]


def infer_value(items: List[Dict[str, str]], max_chars: int = 700) -> Tuple[str, List[str]]:
    if not items:
        return "Not clearly provided.", []
    text = " ".join(i.get("text", "") for i in items)
    locs = [i.get("location", "") for i in items]
    return truncate(text, max_chars), locs


def build_compact(path: Path, max_chars: int) -> Dict:
    blocks = extract_blocks(path)
    for b in blocks:
        b["score"] = score_block(b.get("text", ""))

    sorted_blocks = sorted(blocks, key=lambda b: b.get("score", 0), reverse=True)
    high_signal = []
    for b in sorted_blocks:
        if b.get("score", 0) > 0 and len(high_signal) < 24:
            high_signal.append({
                "location": b.get("location"),
                "text": truncate(b.get("text", ""), 900),
                "score": b.get("score"),
                "image_count": b.get("image_count"),
            })

    extracted_modules = {}
    for module, hints in MODULE_HINTS.items():
        items = best_for_module(blocks, hints)
        value, locs = infer_value(items)
        extracted_modules[module] = {"value": value, "evidence_locations": locs}

    omitted = []
    for b in blocks:
        txt = b.get("text", "")
        if any(k.lower() in txt.lower() for k in LOW_SIGNAL_KEYWORDS):
            omitted.append({"location": b.get("location"), "reason": "likely background / low-signal section"})
        if len(omitted) >= 20:
            break

    compact = {
        "metadata": {
            "source_file": path.name,
            "file_type": path.suffix.lower().lstrip("."),
            "file_hash": file_hash(path),
            "proposal_title": "Infer from extracted modules or first slides/pages.",
            "brand_or_project_name": "Infer from extracted modules or filename.",
            "company_or_owner": "Infer before searching; use as same-company exclusion.",
        },
        "exclusion_terms": [],
        "extracted_modules": extracted_modules,
        "high_signal_blocks": high_signal,
        "omitted_low_signal_sections": omitted,
        "stats": {"raw_blocks": len(blocks), "high_signal_blocks": len(high_signal)},
    }

    # Hard cap by reducing high_signal first.
    while len(json.dumps(compact, ensure_ascii=False)) > max_chars and compact["high_signal_blocks"]:
        compact["high_signal_blocks"].pop()
    # Then shorten module values.
    if len(json.dumps(compact, ensure_ascii=False)) > max_chars:
        for m in compact["extracted_modules"].values():
            m["value"] = truncate(m.get("value", ""), 350)
    return compact


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("input_file")
    parser.add_argument("--out", default="compact_proposal.json")
    parser.add_argument("--max-chars", type=int, default=16000)
    args = parser.parse_args()

    path = Path(args.input_file)
    compact = build_compact(path, args.max_chars)
    out = Path(args.out)
    out.write_text(json.dumps(compact, ensure_ascii=False, indent=2), "utf-8")
    print(json.dumps({"output": str(out), "chars": len(out.read_text('utf-8')), "stats": compact.get("stats")}, ensure_ascii=False))


if __name__ == "__main__":
    main()
