#!/usr/bin/env python3
"""Build the Creative Design Add-on workbook and image package.

This Add-on validates the canvas-design brief step, then uses the local
image-generation-sh-imgref-gpt-image-2 helper for image generation/download.
"""
from __future__ import annotations

import argparse
import json
import re
import subprocess
import sys
import time
import urllib.parse
import urllib.request
import zipfile
from dataclasses import asdict, dataclass
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

from adplan_paths import IMAGE_GENERATION_SCRIPT
from specialized_design_addon_profiles import PROFILES, SpecializedDesignProfile


HEADERS = [
    "设计主题",
    "Add-on模式",
    "视觉哲学名称",
    "Canvas-design BRIEF",
    "核心画面方向",
    "颜色/材质",
    "构图/空间",
    "文本使用原则",
    "不可复制元素",
    "图片生成Prompt",
    "生成状态",
    "图片文件",
    "远程图片URL",
    "备注",
]


@dataclass
class CreativeDesignItem:
    design_topic: str
    addon_mode: str
    philosophy_name: str
    canvas_brief: str
    visual_direction: str
    color_material: str
    composition: str
    text_rule: str
    do_not_copy: str
    image_prompt: str
    generation_status: str = "pending"
    image_filename: str = ""
    dst_url: str = ""
    notes: str = ""


def clean_url(raw_url: str) -> str:
    text = str(raw_url or "").strip().replace("\\/", "/")
    match = re.search(
        r"https?://[^\\\"\s]+?\.(?:jpg|jpeg|png|webp)(?:\?[^\\\"\s]*)?",
        text,
        re.IGNORECASE,
    )
    if match:
        return match.group(0)
    return text


def default_item(profile: SpecializedDesignProfile | None = None) -> CreativeDesignItem:
    if profile is not None:
        return CreativeDesignItem(
            design_topic=profile.design_topic,
            addon_mode=f"{profile.addon_name} / 创意设计 Add-on 参数化模式",
            philosophy_name=profile.philosophy_name,
            canvas_brief=profile.canvas_brief,
            visual_direction=profile.visual_direction,
            color_material=profile.color_material,
            composition=profile.composition,
            text_rule=profile.text_rule,
            do_not_copy=profile.do_not_copy,
            image_prompt=profile.image_prompt,
        )
    canvas_brief = (
        "Chromatic Freshness treats refreshment as a spatial system rather than a decorative theme. "
        "The visual language should feel meticulously crafted: translucent layers, precise modular forms, "
        "and crisp material studies create the sense that a master designer has spent countless hours refining "
        "how light passes through fruit, tea, ice, acrylic, paper, and glass.\n\n"
        "The composition should communicate through space, rhythm, and material contrast. Product cues, pop-up "
        "architecture, and user movement should be expressed as an elegant concept board with sparse labels only. "
        "Every mark should look intentional, balanced, and painstakingly placed, avoiding template-like poster design.\n\n"
        "Color should be fresh but controlled: cool green, citrus yellow, coral accents, translucent white, and a small "
        "amount of charcoal for clinical structure. The palette should not imitate a known brand. It should feel original, "
        "commercially useful, and presentation-ready.\n\n"
        "Text is not the carrier of the idea; text is a restrained visual accent. Use fictional neutral micro-labels only, "
        "or avoid readable text entirely. The final image must not contain real logos, protected slogans, trademarked "
        "characters, or copied campaign layouts."
    )
    prompt = (
        "Original premium marketing concept board for a fictional summer tea pop-up campaign. "
        "Visual philosophy: Chromatic Freshness. Translucent citrus tea materials, modular kiosk shapes, "
        "cool green and coral accents, layered product and space design, user interaction cues, "
        "museum-quality commercial design reference, clean grid, rich details, no real logo, no readable brand text, "
        "no trademarked character, no copied campaign layout, no watermark."
    )
    return CreativeDesignItem(
        design_topic="虚构夏季茶饮快闪创意设计",
        addon_mode="创意设计 Add-on / 小范围测试",
        philosophy_name="Chromatic Freshness",
        canvas_brief=canvas_brief,
        visual_direction="高质感营销 concept board：茶饮产品、快闪空间、互动路径与材质氛围并置呈现。",
        color_material="冷绿色、柑橘黄、珊瑚色、半透明白、少量炭黑；玻璃、冰、亚克力、纸张与果肉肌理。",
        composition="模块化网格与留白并用，中心主视觉清晰，周围以材料切片、空间结构、互动线索构成层次。",
        text_rule="文字只作为微型标签或视觉锚点，不承担说明任务；不出现真实品牌名、slogan 或可侵权文本。",
        do_not_copy="不复制任何真实品牌 Logo、商标角色、口号、配色组合、海报版式、空间动线或活动机制。",
        image_prompt=prompt,
    )


def run_image_generation(script: Path, prompt: str, timeout: int) -> str:
    cmd = [
        sys.executable,
        str(script),
        "--prompt",
        prompt,
        "--timeout",
        str(timeout),
        "--output",
        "json",
    ]
    proc = subprocess.run(
        cmd,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=timeout + 60,
    )
    if proc.returncode != 0:
        raise RuntimeError((proc.stderr or proc.stdout or "image generation failed").strip())
    payload = json.loads(proc.stdout)
    result = payload.get("result", {})
    msg = result.get("msg", {})
    if isinstance(msg, str):
        msg = json.loads(msg)
    if not isinstance(msg, dict):
        raise RuntimeError(f"Unexpected generation response: {proc.stdout[:500]}")
    url = clean_url(str(msg.get("dst_url") or ""))
    if not url.startswith(("http://", "https://")):
        raise RuntimeError(f"No dst_url in generation response: {proc.stdout[:500]}")
    return url


def download_image(url: str, target_base: Path) -> Path:
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=60) as resp:
        data = resp.read()
        content_type = resp.headers.get("Content-Type", "")
    suffix = Path(urllib.parse.urlparse(url).path).suffix.lower()
    if suffix not in {".jpg", ".jpeg", ".png", ".webp"}:
        suffix = ".png"
        if "jpeg" in content_type:
            suffix = ".jpg"
        elif "webp" in content_type:
            suffix = ".webp"
    target = target_base.with_suffix(suffix)
    target.write_bytes(data)
    return target


def write_text_outputs(item: CreativeDesignItem, out_dir: Path, prompt_basename: str) -> None:
    (out_dir / "创意设计BRIEF.md").write_text(
        f"# {item.philosophy_name}\n\n{item.canvas_brief}\n\n"
        f"## Image Prompt\n\n{item.image_prompt}\n",
        encoding="utf-8",
    )
    (out_dir / "设计参考图_PROMPTS.txt").write_text(
        f"设计主题：{item.design_topic}\n"
        f"视觉哲学：{item.philosophy_name}\n\n"
        f"PROMPT:\n{item.image_prompt}\n",
        encoding="utf-8",
    )
    (out_dir / f"{prompt_basename}_PROMPT.txt").write_text(
        f"设计主题：{item.design_topic}\n"
        f"视觉哲学：{item.philosophy_name}\n\n"
        f"PROMPT:\n{item.image_prompt}\n",
        encoding="utf-8",
    )


def style_title(ws, last_col: int) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    ws["A1"] = "创意设计BRIEF汇总 - 专项 Add-on"
    ws["A1"].font = Font(name="Microsoft YaHei", bold=True, size=16, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="1F4E78")
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
    ws["A2"] = "由 canvas-design 视觉哲学/brief 方法生成，并通过 image-generation-sh-imgref-gpt-image-2 生成创意设计参考图。"
    ws["A2"].font = Font(name="Microsoft YaHei", color="1F4E78")
    ws["A2"].fill = PatternFill("solid", fgColor="D9EAF7")
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 36


def style_sheet(ws, headers: list[str]) -> None:
    ws.freeze_panes = "A5"
    ws.sheet_view.showGridLines = False
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col, value=header)
        cell.font = Font(name="Microsoft YaHei", bold=True, color="17365D")
        cell.fill = PatternFill("solid", fgColor="E2F0D9")
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    ref = f"A4:{get_column_letter(len(headers))}{ws.max_row}"
    table = Table(displayName="CreativeDesignBriefSummary", ref=ref)
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True, showColumnStripes=False)
    ws.add_table(table)
    thin = Side(style="thin", color="D9E2F3")
    for row in ws.iter_rows():
        for cell in row:
            current = cell.font
            cell.font = Font(name="Microsoft YaHei", size=10, bold=current.bold, color=current.color)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.border = Border(top=thin, bottom=thin, left=thin, right=thin)
    for column in ws.columns:
        width = 12
        for cell in column:
            width = max(width, min(64, len(str(cell.value or "")) + 2))
        ws.column_dimensions[get_column_letter(column[0].column)].width = width


def write_workbook(item: CreativeDesignItem, out_dir: Path, worksheet_title: str = "创意设计BRIEF汇总") -> Path:
    workbook_path = out_dir / "creative_design_addon.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = worksheet_title
    style_title(ws, len(HEADERS))
    ws.append([])
    ws.append(HEADERS)
    ws.append(
        [
            item.design_topic,
            item.addon_mode,
            item.philosophy_name,
            item.canvas_brief,
            item.visual_direction,
            item.color_material,
            item.composition,
            item.text_rule,
            item.do_not_copy,
            item.image_prompt,
            item.generation_status,
            item.image_filename,
            item.dst_url,
            item.notes,
        ]
    )
    style_sheet(ws, HEADERS)
    wb.save(workbook_path)
    return workbook_path


def write_manifest(
    item: CreativeDesignItem,
    out_dir: Path,
    workbook_path: Path,
    addon_name: str = "创意设计",
    profile_id: str = "creative_design_addon",
    prompt_basename: str = "设计参考_canvas-design_Add-on_创意设计BRIEF",
) -> None:
    manifest = {
        "created_at": time.strftime("%Y-%m-%dT%H:%M:%S"),
        "addon": addon_name,
        "profile_id": profile_id,
        "workflow": [
            "canvas-design visual philosophy / brief",
            "image-generation-sh-imgref-gpt-image-2 generation",
            "download image asset",
            "write 创意设计BRIEF汇总 workbook sheet",
            "preview with report + design_images modules",
        ],
        "workbook": str(workbook_path),
        "items": [asdict(item)],
    }
    (out_dir / "creative_design_addon_manifest.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    design_manifest = {
        "items": [
            {
                "design_part": item.design_topic,
                "reference_brand": "canvas-design brief",
                "planning_reference_value": "Add-on",
                "judgment_label": item.generation_status,
                "optimization_suggestion": item.visual_direction,
                "prompt": item.image_prompt,
                "status": item.generation_status,
                "image_filename": Path(item.image_filename).name if item.image_filename else "",
                "prompt_filename": "设计参考图_PROMPTS.txt",
                "per_image_prompt_filename": f"{prompt_basename}_PROMPT.txt",
            }
        ]
    }
    (out_dir / "design_reference_manifest.json").write_text(
        json.dumps(design_manifest, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def package_zip(out_dir: Path) -> Path:
    zip_path = out_dir / "creative_design_addon_package.zip"
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for path in sorted(out_dir.iterdir()):
            if path == zip_path or path.name.startswith("."):
                continue
            if path.is_file():
                archive.write(path, arcname=path.name)
    return zip_path


def main(default_profile: str | None = None) -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--out-dir", default="outputs/creative_design_addon_test_20260530", type=Path)
    parser.add_argument("--image-skill-script", default=str(IMAGE_GENERATION_SCRIPT), type=Path)
    parser.add_argument("--timeout", default=180, type=int)
    parser.add_argument("--dry-run", action="store_true")
    parser.add_argument("--profile", choices=sorted(PROFILES), default=default_profile)
    args = parser.parse_args()

    out_dir = args.out_dir.expanduser().resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    profile = PROFILES.get(args.profile) if args.profile else None
    prompt_basename = profile.image_basename if profile else "设计参考_canvas-design_Add-on_创意设计BRIEF"
    item = default_item(profile)
    write_text_outputs(item, out_dir, prompt_basename)

    if args.dry_run:
        item.generation_status = "prompt_only"
        item.notes = "Dry run: image generation not executed."
    else:
        try:
            dst_url = run_image_generation(args.image_skill_script.expanduser().resolve(), item.image_prompt, args.timeout)
            image_path = download_image(dst_url, out_dir / prompt_basename)
            item.dst_url = dst_url
            item.image_filename = str(image_path)
            item.generation_status = "done"
            item.notes = "canvas-design brief test passed; image generated and downloaded."
        except Exception as exc:
            item.generation_status = "failed"
            item.notes = str(exc)

    workbook_path = write_workbook(item, out_dir, profile.worksheet_title if profile else "创意设计BRIEF汇总")
    write_manifest(
        item,
        out_dir,
        workbook_path,
        addon_name=profile.addon_name if profile else "创意设计",
        profile_id=profile.profile_id if profile else "creative_design_addon",
        prompt_basename=prompt_basename,
    )
    zip_path = package_zip(out_dir)
    print(
        json.dumps(
            {
                "ok": item.generation_status in {"done", "prompt_only"},
                "status": item.generation_status,
                "out_dir": str(out_dir),
                "workbook": str(workbook_path),
                "image": item.image_filename,
                "zip": str(zip_path),
                "notes": item.notes,
                "profile": profile.profile_id if profile else "creative_design_addon",
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0 if item.generation_status in {"done", "prompt_only"} else 1


if __name__ == "__main__":
    raise SystemExit(main())
