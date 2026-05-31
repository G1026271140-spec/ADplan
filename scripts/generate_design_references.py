#!/usr/bin/env python3
"""Generate design-reference prompts and optional images from an AdPlan Auditor XLSX report.

The script reads high reference-overlap rows from the evaluation workbook, creates one prompt per
high-overlap design part, calls the local image-generation-sh-imgref-gpt-image-2 helper
when available, downloads resulting images, and packages images + prompt TXT files
into a zip.

Usage:
  python scripts/generate_design_references.py audit_report.xlsx --out-dir outputs/design_refs
  python scripts/generate_design_references.py audit_report.xlsx --dry-run
"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import json
import os
import re
import subprocess
import sys
import time
import urllib.parse
import urllib.request
import zipfile
from dataclasses import dataclass, asdict
from pathlib import Path
from typing import Any, Iterable, List, Optional

from adplan_paths import IMAGE_GENERATION_SCRIPT

try:
    import openpyxl  # type: ignore
except Exception:  # pragma: no cover - user environment dependency
    openpyxl = None

INVALID_FILENAME_CHARS = r'[\\/:*?"<>|]'


@dataclass
class Candidate:
    source_sheet: str
    row_index: int
    design_part: str
    reference_brand: str
    planning_reference_value: float
    judgment_label: str
    reference_reason: str
    optimization_suggestion: str
    evidence: str
    shift_mechanism: str = ""
    rotate_operation: str = ""
    prompt: str = ""
    status: str = "pending"
    dst_url: str = ""
    dst_url_raw: str = ""
    image_filename: str = ""
    generation_status: str = "pending"
    download_status: str = "pending"
    prompt_filename: str = ""
    error: str = ""


def cell_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def normalize_header(value: Any) -> str:
    return cell_text(value).lower().replace(" ", "").replace("\n", "")


def parse_score(value: Any) -> Optional[float]:
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value)
    m = re.search(r"(\d+(?:\.\d+)?)", text)
    if not m:
        return None
    return float(m.group(1))


def sanitize_filename(text: str, max_len: int = 120) -> str:
    text = re.sub(INVALID_FILENAME_CHARS, "_", text or "未知")
    text = re.sub(r"\s+", "", text)
    text = text.strip("._-") or "未知"
    return text[:max_len]


def compact_text(text: str, limit: int = 260) -> str:
    text = re.sub(r"\s+", " ", text or "").strip()
    return text[:limit]


def clean_image_url(raw_url: str) -> str:
    """Extract a downloadable image URL from a possibly polluted API field.

    Some gpt-image-2 responses place additional escaped JSON fields after dst_url,
    e.g. `https://...jpg\",\"ext_prompt...`. Passing that raw string to
    urllib causes a 404. This function keeps only the first valid image URL.
    """
    if not raw_url:
        return ""
    text = str(raw_url).strip()
    text = text.replace("\\/", "/")

    match = re.search(
        r"https?://[^\\\"\s]+?\.(?:jpg|jpeg|png|webp)(?:\?[^\\\"\s]*)?",
        text,
        re.IGNORECASE,
    )
    if match:
        return match.group(0)

    # Conservative fallback for strings that include escaped JSON separators.
    for sep in ['\\"', '\",', '"', ',', ' ']:
        if sep in text:
            candidate = text.split(sep, 1)[0].strip()
            if candidate.startswith(("http://", "https://")):
                return candidate
    return text


def find_header_row_from_rows(rows: list[tuple[Any, ...]]) -> tuple[int, dict[str, int]]:
    """Return a likely 0-based header row index and normalized header -> 0-based column map."""
    best_row = 0
    best_score = -1
    best_map: dict[str, int] = {}
    keywords = [
        "参考", "分数", "score", "策划", "标签", "品牌", "案例", "元素", "部分", "维度", "优化", "建议", "证据", "重合"
    ]
    for idx, row_values in enumerate(rows[:12]):
        non_empty_count = sum(1 for value in row_values if cell_text(value))
        if non_empty_count < 2:
            continue
        headers = {normalize_header(value): col for col, value in enumerate(row_values) if cell_text(value)}
        score = non_empty_count * 2 + sum(1 for h in headers for kw in keywords if kw in h)
        if score > best_score:
            best_score = score
            best_row = idx
            best_map = headers
    return best_row, best_map


def row_get(row: tuple[Any, ...], col: Optional[int]) -> str:
    if col is None or col < 0 or col >= len(row):
        return ""
    return cell_text(row[col])

def col_by_keywords(headers: dict[str, int], groups: list[list[str]]) -> Optional[int]:
    for required in groups:
        for header, col in headers.items():
            if all(word.lower() in header for word in required):
                return col
    return None


def infer_columns(headers: dict[str, int]) -> dict[str, Optional[int]]:
    return {
        "score": col_by_keywords(headers, [["原始", "分"], ["策划", "参考"], ["参考值"], ["分数"], ["评分"], ["score"]]),
        "part": col_by_keywords(headers, [["元素"], ["部分"], ["维度"], ["模块"], ["设计"]]),
        "brand": col_by_keywords(headers, [["品牌"], ["案例"], ["case"], ["reference"]]),
        "label": col_by_keywords(headers, [["参考", "标签"], ["判断"], ["标签"], ["label"], ["重合"]]),
        "reason": col_by_keywords(headers, [["判断", "依据"], ["参考", "说明"], ["参考", "原因"], ["重合"], ["finding"], ["对比"]]),
        "suggestion": col_by_keywords(headers, [["优化", "方向"], ["优化"], ["建议"], ["修订"], ["改法"], ["recommend"]]),
        "shift": col_by_keywords(headers, [["shift"], ["创意", "机制"], ["机制", "说明"], ["整体", "创意"]]),
        "rotate": col_by_keywords(headers, [["rotate"], ["创意", "操作"], ["修改", "操作"], ["改造", "路线"], ["差异化", "改造"]]),
        "evidence": col_by_keywords(headers, [["证据"], ["url"], ["链接"], ["fileid"], ["local"]]),
    }


def is_high_reference_overlap(score: Optional[float], judgment_label: str, threshold: float) -> bool:
    if score is not None and score >= threshold:
        return True
    label = judgment_label.lower()
    return any(word in label for word in ["高参考重合", "高可参考", "中等偏高可参考", "需差异化", "high", "reference overlap", "very high"])


def split_reference_brand(text: str) -> str:
    text = text.strip() or "未知品牌"
    # Prefer the first named brand/case before separators.
    text = re.split(r"[/;；,，|]", text)[0].strip()
    # Remove generic words.
    text = re.sub(r"(?i)case|campaign|活动|案例|品牌", "", text).strip()
    return text or "未知品牌"


def guess_design_part(text: str) -> str:
    text = text.strip() or "设计方向"
    mapping = [
        ("活动机制", ["机制", "玩法", "参与", "任务", "打卡", "挑战", "路径"]),
        ("线下快闪空间", ["线下", "快闪", "门店", "终端", "空间", "pop", "store"]),
        ("KV主视觉", ["视觉", "kv", "海报", "主视觉", "画面"]),
        ("IP视觉形象", ["ip", "吉祥物", "角色", "形象"]),
        ("短视频内容场景", ["短视频", "视频", "脚本", "社媒", "social"]),
        ("周边产品", ["周边", "徽章", "贴纸", "礼品", "peripheral", "badge"]),
        ("品牌合作场景", ["合作", "联名", "cooperation", "collaboration"]),
        ("媒介发布视觉", ["媒介", "排期", "媒体", "发布"]),
    ]
    low = text.lower()
    for name, keys in mapping:
        if any(k.lower() in low for k in keys):
            return name
    return sanitize_filename(text, 24)


def guess_shift_mechanism(*parts: str) -> str:
    text = " ".join(part for part in parts if part).strip()
    low = text.lower()
    hits: list[str] = []
    if any(k in low for k in ["惊喜", "惊吓", "惊奇", "夸张", "悖论", "视错觉", "反转", "打破预期", "shock", "surprise", "abnormal", "absurd", "bizarre", "surreal"]):
        hits.append("Surprise")
    if any(k in low for k in ["混合", "组合", "重组", "跨界", "联名", "拼接", "戏仿", "类比", "并置", "recombine", "hybrid", "mix"]):
        hits.append("Hybrid")
    if any(k in low for k in ["互动", "参与", "游戏", "打卡", "挑战", "故事", "代入", "沉浸", "用户参与", "play", "immers", "story"]):
        hits.append("Immersion")
    if any(k in low for k in ["框架", "重构", "重新定义", "改变认知", "理解方式", "reframe", "frame shift", "认知冲突"]):
        hits.append("Frame Shift")
    if any(k in low for k in ["产品", "品牌", "用途", "场景", "转化", "落地", "use case", "transformation", "redefine"]):
        hits.append("Transformation")
    if not hits:
        hits = ["Hybrid", "Frame Shift"]
    ordered: list[str] = []
    for item in ["Surprise", "Hybrid", "Immersion", "Frame Shift", "Transformation"]:
        if item in hits and item not in ordered:
            ordered.append(item)
    return " + ".join(ordered)


def guess_rotate_operation(*parts: str) -> str:
    text = " ".join(part for part in parts if part).strip()
    low = text.lower()
    mapping = [
        ("Opposite 颠倒", ["反转", "逆向", "颠倒", "对立", "opposite", "reverse", "反向"]),
        ("Take away 剥离", ["去掉", "留白", "省略", "删减", "无字", "极简", "take away", "omission", "blank"]),
        ("Replace 替换", ["替换", "替代", "换成", "replace", "swap out"]),
        ("Exchange 交换", ["交换", "互换", "调换", "exchange", "swap"]),
        ("Add 添加", ["叠加", "重复", "累积", "增加", "添加", "add", "accumulate"]),
        ("Twist 扭曲", ["夸张", "悖论", "扭曲", "荒诞", "视错觉", "twist", "literal", "surreal"]),
    ]
    for label, keys in mapping:
        if any(k in low for k in keys):
            return label
    return "Opposite 颠倒"


def build_prompt(c: Candidate) -> str:
    design_part = guess_design_part(c.design_part)
    brand = c.reference_brand or "参考案例"
    score = int(c.planning_reference_value) if c.planning_reference_value.is_integer() else c.planning_reference_value
    reason = compact_text(c.reference_reason, 260)
    suggestion = compact_text(c.optimization_suggestion, 320)
    shift = c.shift_mechanism or guess_shift_mechanism(c.reference_reason, c.optimization_suggestion, c.judgment_label, c.design_part)
    rotate = c.rotate_operation or guess_rotate_operation(c.reference_reason, c.optimization_suggestion, c.judgment_label, c.design_part)
    if not suggestion:
        suggestion = "建立更独立的视觉语言、用户参与路径和品牌体验结构，避免复刻参考案例的画面、动线、奖励机制或版式。"

    return (
        f"生成一张原创广告策划设计参考图，主题是：{design_part}。\n"
        f"背景：策划参考值评估发现该部分与参考案例/品牌“{brand}”存在高参考重合，策划参考值为 {score}。\n"
        f"参考重合摘要：{reason or '报告未提供详细原因。'}\n"
        f"SHIFT目标：{shift}。\n"
        f"ROTATE操作：{rotate}。\n"
        f"请不要复制参考案例，不要使用其品牌 logo、商标、角色、口号、配色组合、版式、空间动线或具体活动机制。\n"
        f"请根据以下修订方向生成一个差异化设计参考：{suggestion}\n"
        f"请把 SHIFT 的创意效果和 ROTATE 的变化方式同时写进画面逻辑，确保不是简单换背景，而是重构表达方式。\n"
        f"画面要求：像一张适合放入营销策划案的高质量 concept board / design reference board；包含清晰的主体设计、场景层次、用户互动方式、视觉符号和材质氛围；突出原创性和可执行性；构图干净，商业提案风格，细节丰富。\n"
        f"禁止：现有品牌 logo、可读的受版权保护 slogan、知名 IP 角色、直接复刻已知活动画面。"
    )


def build_generation_prompt_en(c: Candidate) -> str:
    """Use English for the remote image call, while preserving Chinese TXT prompts."""
    part = c.design_part or "campaign design direction"
    brand = c.reference_brand or "the reference case"
    score = int(c.planning_reference_value) if c.planning_reference_value.is_integer() else c.planning_reference_value
    reason = compact_text(c.reference_reason, 240) or "the evaluation found high reference overlap"
    suggestion = compact_text(c.optimization_suggestion, 280) or "create a more original visual language and user participation path"
    shift = c.shift_mechanism or guess_shift_mechanism(c.reference_reason, c.optimization_suggestion, c.judgment_label, c.design_part)
    rotate = c.rotate_operation or guess_rotate_operation(c.reference_reason, c.optimization_suggestion, c.judgment_label, c.design_part)
    return (
        "Create an original advertising campaign design reference image, not a copy of any existing campaign. "
        f"Design part: {part}. The evaluation found high reference overlap with reference case or brand: {brand}, planning reference value {score}. "
        f"Reference-overlap point: {reason}. Revision direction: {suggestion}. "
        f"SHIFT target: {shift}. ROTATE operation: {rotate}. "
        "Make it a polished commercial concept board for a marketing proposal: clean composition, rich details, "
        "clear hero object, layered scene, user interaction cues, material references, and an executable activation idea. "
        "Do not use any real brand logo, trademark, known IP character, protected slogan, readable copyrighted text, "
        "or the same color palette, layout, scene flow, mascot, or mechanism from the reference case. "
        "The image should reflect a genuine creative transformation rather than a surface-level style swap. "
        "Use fictional neutral marks only. High quality, presentation-ready, no watermarks."
    )


def extract_candidates(report_xlsx: Path, threshold: float, max_items: int) -> list[Candidate]:
    if openpyxl is None:
        raise RuntimeError("openpyxl is required. Install with: python -m pip install openpyxl")
    wb = openpyxl.load_workbook(report_xlsx, data_only=True, read_only=True)
    preferred_sheets = [name for name in ["策划参考值评估", "创意修改建议", "可参考案例"] if name in wb.sheetnames]
    if not preferred_sheets:
        preferred_sheets = wb.sheetnames

    candidates: list[Candidate] = []
    seen_keys: set[tuple[str, str]] = set()

    for sheet_name in preferred_sheets:
        ws = wb[sheet_name]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue
        header_row, headers = find_header_row_from_rows(rows)
        cols = infer_columns(headers)
        score_col = cols.get("score")
        if score_col is None and sheet_name not in ["策划参考值评估", "创意修改建议"]:
            continue

        for row_num, row_values in enumerate(rows[header_row + 1:], start=header_row + 2):
            row_texts = [cell_text(value) for value in row_values]
            if not any(row_texts):
                continue

            score = parse_score(row_values[score_col]) if score_col is not None and score_col < len(row_values) else None
            judgment = row_get(row_values, cols.get("label"))
            if not is_high_reference_overlap(score, judgment, threshold):
                continue

            # Fallback positional handling for generated reports that use common score rows.
            part = row_get(row_values, cols.get("part")) or (row_texts[0] if len(row_texts) > 0 else "")
            brand = row_get(row_values, cols.get("brand"))
            if not brand and sheet_name == "策划参考值评估":
                brand = report_xlsx.stem.split("_", 1)[0] or "用户方案"
            if not brand:
                brand = row_texts[1] if len(row_texts) > 1 else ""
            reason = row_get(row_values, cols.get("reason")) or (row_texts[2] if len(row_texts) > 2 else "")
            suggestion = row_get(row_values, cols.get("suggestion"))
            if not suggestion and len(row_texts) > 6:
                suggestion = row_texts[6]
            evidence = row_get(row_values, cols.get("evidence")) or (row_texts[-1] if row_texts else "")
            shift = row_get(row_values, cols.get("shift"))
            rotate = row_get(row_values, cols.get("rotate"))

            numeric_score = float(score if score is not None else threshold)
            design_part = guess_design_part(part)
            reference_brand = split_reference_brand(brand)
            key = (reference_brand.lower(), design_part.lower())
            if key in seen_keys:
                continue
            seen_keys.add(key)

            candidate = Candidate(
                source_sheet=sheet_name,
                row_index=row_num,
                design_part=design_part,
                reference_brand=reference_brand,
                planning_reference_value=numeric_score,
                judgment_label=judgment,
                reference_reason=reason,
                optimization_suggestion=suggestion,
                evidence=evidence,
                shift_mechanism=shift,
                rotate_operation=rotate,
            )
            candidate.prompt = build_prompt(candidate)
            candidates.append(candidate)

    candidates.sort(key=lambda c: c.planning_reference_value, reverse=True)
    return candidates[:max_items]

def run_image_generation(script: Path, prompt: str, timeout: int) -> tuple[str, str]:
    """Run the image skill and return (clean_dst_url, raw_dst_url).

    The upstream helper may return a dst_url field that contains an image URL plus
    extra escaped JSON. Always clean before downloading, while preserving the raw
    value in the manifest for debugging.
    """
    cmd = [sys.executable, str(script), "--prompt", prompt, "--timeout", str(timeout), "--output", "json"]
    env = os.environ.copy()
    env["PYTHONUTF8"] = "1"
    proc = subprocess.run(
        cmd,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=timeout + 45,
        env=env,
    )
    if proc.returncode != 0:
        raise RuntimeError((proc.stderr or proc.stdout or "generation failed").strip())

    raw_url = ""
    try:
        payload = json.loads(proc.stdout)
        result = payload.get("result", {})
        msg = result.get("msg", {})
        if isinstance(msg, str):
            try:
                msg = json.loads(msg)
            except json.JSONDecodeError:
                msg = {}
        elif not isinstance(msg, dict):
            msg = {}
        raw_url = str(msg.get("dst_url") or "")
    except json.JSONDecodeError:
        m = re.search(r"dst_url:\s*(\S+)", proc.stdout)
        raw_url = m.group(1) if m else ""

    clean_url = clean_image_url(raw_url)
    if not clean_url.startswith(("http://", "https://")):
        raise RuntimeError(f"No downloadable dst_url in response: {proc.stdout[:800]}")
    return clean_url, raw_url


def download_file(url: str, target_base: Path) -> Path:
    url = clean_image_url(url)
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=60) as resp:
        data = resp.read()
        content_type = resp.headers.get("Content-Type", "")
    suffix = ".png"
    parsed_ext = Path(urllib.parse.urlparse(url).path).suffix.lower()
    if parsed_ext in [".png", ".jpg", ".jpeg", ".webp"]:
        suffix = parsed_ext
    elif "jpeg" in content_type:
        suffix = ".jpg"
    elif "webp" in content_type:
        suffix = ".webp"
    elif "png" in content_type:
        suffix = ".png"
    target = target_base.with_suffix(suffix)
    target.write_bytes(data)
    return target


def write_prompt_files(candidates: list[Candidate], out_dir: Path) -> None:
    combined = out_dir / "设计参考图_PROMPTS.txt"
    chunks = []
    for i, c in enumerate(candidates, start=1):
        base = sanitize_filename(f"设计参考_{c.reference_brand}_{int(c.planning_reference_value)}_{c.design_part}")
        c.prompt_filename = f"{base}_PROMPT.txt"
        prompt_path = out_dir / c.prompt_filename
        prompt_text = (
            f"编号：{i}\n"
            f"参考的策划案品牌：{c.reference_brand}\n"
            f"策划参考值：{c.planning_reference_value}\n"
            f"设计部分：{c.design_part}\n"
            f"来源工作表：{c.source_sheet}\n"
            f"判断标签：{c.judgment_label}\n"
            f"SHIFT目标：{c.shift_mechanism or guess_shift_mechanism(c.reference_reason, c.optimization_suggestion, c.judgment_label, c.design_part)}\n"
            f"ROTATE操作：{c.rotate_operation or guess_rotate_operation(c.reference_reason, c.optimization_suggestion, c.judgment_label, c.design_part)}\n"
            f"证据：{c.evidence}\n"
            f"\nPROMPT:\n{c.prompt}\n"
        )
        prompt_path.write_text(prompt_text, encoding="utf-8")
        chunks.append(prompt_text)
    combined.write_text("\n\n" + "=" * 80 + "\n\n".join(chunks), encoding="utf-8")


def write_manifest(candidates: list[Candidate], out_dir: Path, report_xlsx: Path, threshold: float) -> None:
    payload = {
        "report_xlsx": str(report_xlsx),
        "generated_at": dt.datetime.now().isoformat(timespec="seconds"),
        "threshold": threshold,
        "items": [asdict(c) for c in candidates],
    }
    (out_dir / "design_reference_manifest.json").write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    with (out_dir / "design_reference_manifest.csv").open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=[
                "reference_brand", "planning_reference_value", "design_part", "judgment_label", "source_sheet",
                "status", "generation_status", "download_status", "dst_url", "dst_url_raw",
                "image_filename", "prompt_filename", "error"
            ],
        )
        writer.writeheader()
        for c in candidates:
            writer.writerow({k: getattr(c, k) for k in writer.fieldnames})


def package_zip(out_dir: Path, zip_path: Path) -> Path:
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for path in sorted(out_dir.iterdir()):
            if path == zip_path or path.name.startswith("."):
                continue
            if path.is_file():
                zf.write(path, arcname=path.name)
    return zip_path


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("report_xlsx", help="Planning reference value report XLSX path.")
    parser.add_argument("--out-dir", default="outputs/design_reference_images", help="Output folder.")
    parser.add_argument("--threshold", type=float, default=61, help="Minimum planning reference value for image reference generation.")
    parser.add_argument("--max-images", type=int, default=8, help="Maximum design references to generate.")
    parser.add_argument("--image-skill-script", default=str(IMAGE_GENERATION_SCRIPT))
    parser.add_argument("--timeout", type=int, default=120, help="Generation timeout per image.")
    parser.add_argument("--dry-run", action="store_true", help="Only generate prompt TXT files and manifest; do not call image generation.")
    args = parser.parse_args()

    report_xlsx = Path(args.report_xlsx).expanduser().resolve()
    if not report_xlsx.is_file():
        print(f"Report XLSX not found: {report_xlsx}", file=sys.stderr)
        return 2

    out_dir = Path(args.out_dir).expanduser().resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    try:
        candidates = extract_candidates(report_xlsx, threshold=args.threshold, max_items=args.max_images)
    except Exception as exc:
        print(f"Failed to extract candidates: {exc}", file=sys.stderr)
        return 1

    if not candidates:
        # Still write an empty prompt file so final packaging is predictable.
        (out_dir / "设计参考图_PROMPTS.txt").write_text("未找到符合阈值的高参考重合设计参考项。\n", encoding="utf-8")
        write_manifest([], out_dir, report_xlsx, args.threshold)
        zip_path = package_zip(out_dir, out_dir / "design_reference_images.zip")
        print(json.dumps({"status": "no_candidates", "zip": str(zip_path), "count": 0}, ensure_ascii=False, indent=2))
        return 0

    write_prompt_files(candidates, out_dir)

    script = Path(args.image_skill_script).expanduser()
    can_generate = script.is_file() and not args.dry_run

    for c in candidates:
        base = sanitize_filename(f"设计参考_{c.reference_brand}_{int(c.planning_reference_value)}_{c.design_part}")
        try:
            if not can_generate:
                c.status = "prompt_only" if args.dry_run else "generation_script_unavailable"
                c.generation_status = c.status
                c.download_status = "not_started"
                c.error = "Dry run enabled" if args.dry_run else f"Image skill script not found: {script}"
                continue
            dst_url, raw_dst_url = run_image_generation(script, build_generation_prompt_en(c), timeout=args.timeout)
            c.dst_url = clean_image_url(dst_url)
            c.dst_url_raw = raw_dst_url
            c.generation_status = "done"
            try:
                image_path = download_file(c.dst_url, out_dir / base)
                c.image_filename = image_path.name
                c.download_status = "downloaded"
                c.status = "done"
            except Exception as download_exc:
                c.download_status = "download_failed"
                c.status = "download_failed"
                c.error = f"Image generated but download failed: {download_exc}"
        except Exception as exc:
            c.generation_status = "failed"
            c.download_status = "not_started"
            c.status = "failed"
            c.error = str(exc)
        # small pause to avoid hammering remote service
        time.sleep(1.0)

    # Re-write prompt files in case metadata changed and write manifest after generation.
    write_prompt_files(candidates, out_dir)
    write_manifest(candidates, out_dir, report_xlsx, args.threshold)
    zip_path = package_zip(out_dir, out_dir / "design_reference_images.zip")

    print(json.dumps({
        "status": "done",
        "zip": str(zip_path),
        "count": len(candidates),
        "generated": sum(1 for c in candidates if c.generation_status == "done"),
        "downloaded": sum(1 for c in candidates if c.download_status == "downloaded"),
        "prompt_only_or_failed": sum(1 for c in candidates if c.status != "done"),
    }, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
