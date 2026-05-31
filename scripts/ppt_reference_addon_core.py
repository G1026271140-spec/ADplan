#!/usr/bin/env python3
"""Shared builder for PPT reference Add-ons.

PPT content production is external to AdPlan Auditor. This module prepares the
brief/spec files that an external PPT skill needs, then optionally collects the
external skill's generated project back into the AdPlan output folder. A PPT
Add-on is preview-ready only after external output has been collected.
"""
from __future__ import annotations

import argparse
import csv
import json
import re
import shutil
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

try:
    import openpyxl  # type: ignore
except Exception as exc:  # pragma: no cover - runtime dependency check
    print(
        "openpyxl is required. In Codex Desktop, use the bundled Python runtime if the system one is missing.",
        file=sys.stderr,
    )
    raise SystemExit(2) from exc

from adplan_paths import GUIZANG_PPT_ROOT, PPT_MASTER_ROOT


IMAGE_SUFFIXES = {".jpg", ".jpeg", ".png", ".webp"}
PREVIEW_SUFFIXES = IMAGE_SUFFIXES | {".svg"}


def scalar(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "Yes" if value else "No"
    if isinstance(value, (list, tuple)):
        return "、".join(scalar(item) for item in value if scalar(item))
    if isinstance(value, dict):
        return json.dumps(value, ensure_ascii=False)
    return str(value).strip()


def compact_text(text: str, limit: int = 220) -> str:
    return re.sub(r"\s+", " ", scalar(text)).strip()[:limit]


@dataclass(frozen=True)
class PptReferenceConfig:
    addon_id: str
    title: str
    subtitle: str
    user_triggers: tuple[str, ...]
    default_skill: str
    default_skill_root: Path
    module_name: str = "ppt"
    max_pages: int = 30


def addon_configs() -> dict[str, PptReferenceConfig]:
    return {
        "report_to_ppt_reference": PptReferenceConfig(
            addon_id="report_to_ppt_reference",
            title="报告转PPT设计参考",
            subtitle="将策划报告整理为外部 PPT skill 可接手的 deck brief、页纲和素材清单；外部生成后收拢到 PPT 模块预览。",
            user_triggers=("报告转PPT", "PPT设计参考", "把策划报告做成PPT", "报告做成PPT"),
            default_skill="guizang-ppt-skill-main",
            default_skill_root=GUIZANG_PPT_ROOT,
        ),
        "addon_to_ppt_reference": PptReferenceConfig(
            addon_id="addon_to_ppt_reference",
            title="专项分析转PPT参考",
            subtitle="将专项 Add-on 结果整理为外部 PPT skill 可接手的 deck brief、页纲和素材清单；外部生成后收拢到 PPT 模块预览。",
            user_triggers=("专项分析转PPT", "专项分析PPT参考", "把专项分析做成PPT", "把竞品分析转PPT"),
            default_skill="guizang-ppt-skill-main",
            default_skill_root=GUIZANG_PPT_ROOT,
        ),
        "design_images_to_ppt_reference": PptReferenceConfig(
            addon_id="design_images_to_ppt_reference",
            title="创意图整理成PPT参考",
            subtitle="将创意设计参考图整理为外部 PPT skill 可接手的 deck brief，强调图片编排、页序和最终 PPT 模块预览。",
            user_triggers=("创意图整理成PPT", "图片做成PPT", "把参考图整理成PPT", "创意图PPT参考"),
            default_skill="guizang-ppt-skill-main",
            default_skill_root=GUIZANG_PPT_ROOT,
        ),
    }


def ensure_dir(path: Path) -> None:
    path.mkdir(parents=True, exist_ok=True)


def write_text(path: Path, text: str) -> None:
    ensure_dir(path.parent)
    path.write_text(text, encoding="utf-8")


def copy_tree_contents(src: Path, dst: Path) -> None:
    ensure_dir(dst)
    for item in src.iterdir():
        target = dst / item.name
        if item.is_dir():
            shutil.copytree(item, target, dirs_exist_ok=True)
        else:
            ensure_dir(target.parent)
            shutil.copy2(item, target)


def read_json_or_csv(path: Path) -> list[dict[str, Any]]:
    suffix = path.suffix.lower()
    if suffix == ".json":
        payload = json.loads(path.read_text(encoding="utf-8"))
        if isinstance(payload, list):
            return [row for row in payload if isinstance(row, dict)]
        if isinstance(payload, dict):
            for key in ("items", "rows", "records", "analysis", "sources", "references"):
                value = payload.get(key)
                if isinstance(value, list):
                    return [row for row in value if isinstance(row, dict)]
        return []
    if suffix == ".csv":
        with path.open("r", encoding="utf-8-sig", newline="") as handle:
            return list(csv.DictReader(handle))
    return []


def summarize_workbook(path: Path) -> dict[str, Any]:
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    sheet_summaries: list[dict[str, Any]] = []
    for sheet in wb.worksheets:
        rows: list[list[str]] = []
        for row in sheet.iter_rows(min_row=1, max_row=min(sheet.max_row, 8), values_only=True):
            rows.append([scalar(cell) for cell in row[:12]])
        sheet_summaries.append(
            {
                "name": sheet.title,
                "rows": sheet.max_row,
                "cols": sheet.max_column,
                "preview": rows,
            }
        )
    wb.close()
    return {"type": "workbook", "sheets": sheet_summaries}


def summarize_design_dir(path: Path) -> dict[str, Any]:
    files: list[dict[str, Any]] = []
    manifest = path / "design_reference_manifest.json"
    if manifest.is_file():
        try:
            payload = json.loads(manifest.read_text(encoding="utf-8"))
            if isinstance(payload, dict):
                items = payload.get("items", [])
                if isinstance(items, list):
                    files = [item for item in items if isinstance(item, dict)]
        except Exception:
            pass
    images = sorted(
        [p for p in path.iterdir() if p.is_file() and p.suffix.lower() in IMAGE_SUFFIXES],
        key=lambda p: p.name,
    )
    prompt_files = sorted(path.glob("*_PROMPT.txt"), key=lambda p: p.name)
    return {
        "type": "design_dir",
        "images": [p.name for p in images],
        "prompt_files": [p.name for p in prompt_files],
        "manifest_items": files,
    }


def summarize_input(path: Path) -> dict[str, Any]:
    if path.is_file():
        suffix = path.suffix.lower()
        if suffix in {".xlsx", ".xlsm"}:
            return summarize_workbook(path)
        if suffix in {".json", ".csv"}:
            return {"type": "records", "rows": read_json_or_csv(path)}
        if suffix in {".md", ".markdown", ".txt"}:
            return {"type": "markdown", "text": compact_text(path.read_text(encoding="utf-8", errors="replace"), 2000)}
        return {"type": "file", "name": path.name, "size": path.stat().st_size}
    if path.is_dir():
        return summarize_design_dir(path)
    raise FileNotFoundError(f"Input not found: {path}")


def page_plan_for_addon(addon_id: str, input_summary: dict[str, Any]) -> list[dict[str, str]]:
    if addon_id == "report_to_ppt_reference":
        return [
            {"page": "P1", "role": "封面与主题", "focus": "标题、品牌、deck 目标和使用场景"},
            {"page": "P2", "role": "报告要点", "focus": "关键结论、评分变化和最重要的发现"},
            {"page": "P3", "role": "结构化展开", "focus": "分模块讲解关键证据与结论"},
            {"page": "P4", "role": "行动与收束", "focus": "下一步建议、执行路径和待确认事项"},
        ]
    if addon_id == "addon_to_ppt_reference":
        return [
            {"page": "P1", "role": "封面与定位", "focus": "专项主题、deck 目标和适合受众"},
            {"page": "P2", "role": "专项结论", "focus": "核心发现与可讲述的结构"},
            {"page": "P3", "role": "落地建议", "focus": "如何把专项分析转成 PPT 叙事"},
        ]
    image_count = len(input_summary.get("images", []))
    if image_count >= 3:
        return [
            {"page": "P1", "role": "封面与风格锚点", "focus": "用一张最强参考图建立主题"},
            {"page": "P2", "role": "图像编排", "focus": "图片分组、顺序、节奏与版式关系"},
            {"page": "P3", "role": "叙事收束", "focus": "把图像转成 PPT 叙事与页序"},
            {"page": "P4", "role": "预留与附录", "focus": "素材来源、替换位与扩展页"},
        ]
    return [
        {"page": "P1", "role": "封面与风格锚点", "focus": "主题图像与 deck 风格方向"},
        {"page": "P2", "role": "图片整理", "focus": "从素材到页面的顺序建议"},
        {"page": "P3", "role": "叙事收束", "focus": "PPT 模块中的收尾页与注释"},
    ]


def summary_lines(input_summary: dict[str, Any], limit: int = 8) -> list[str]:
    source_type = input_summary.get("type")
    lines: list[str] = []
    if source_type == "workbook":
        for sheet in input_summary.get("sheets", [])[:limit]:
            lines.append(f"{sheet.get('name', '工作表')}：{sheet.get('rows', 0)} 行 / {sheet.get('cols', 0)} 列")
    elif source_type == "design_dir":
        images = input_summary.get("images", [])
        prompts = input_summary.get("prompt_files", [])
        lines.append(f"设计图：{len(images)} 张")
        lines.append(f"Prompt 文件：{len(prompts)} 个")
        lines.extend(str(name) for name in images[: max(0, limit - 2)])
    elif source_type == "records":
        rows = input_summary.get("rows", [])
        lines.append(f"结构化记录：{len(rows)} 条")
        for row in rows[: max(0, limit - 1)]:
            if isinstance(row, dict):
                lines.append(" / ".join(compact_text(v, 28) for v in list(row.values())[:3] if scalar(v)))
    elif source_type == "markdown":
        lines.append(compact_text(input_summary.get("text", ""), 220))
    else:
        lines.append(json.dumps(input_summary, ensure_ascii=False)[:220])
    return [line for line in lines if line]


def copy_design_assets(input_path: Path, assets_dir: Path) -> list[str]:
    copied: list[str] = []
    if not input_path.is_dir():
        return copied
    ensure_dir(assets_dir)
    for item in sorted(input_path.iterdir(), key=lambda p: p.name):
        if item.is_file() and item.suffix.lower() in IMAGE_SUFFIXES:
            target = assets_dir / item.name
            shutil.copy2(item, target)
            copied.append(str(target))
        elif item.is_file() and item.name.endswith("_PROMPT.txt"):
            target = assets_dir / "prompts" / item.name
            ensure_dir(target.parent)
            shutil.copy2(item, target)
            copied.append(str(target))
        elif item.is_file() and item.name in {"design_reference_manifest.json", "creative_design_addon.xlsx", "设计参考图_PROMPTS.txt"}:
            target = assets_dir / item.name
            shutil.copy2(item, target)
            copied.append(str(target))
    return copied


def skill_command(config: PptReferenceConfig, brief_path: Path) -> str:
    if config.default_skill == "ppt-master-main":
        return (
            "Use sibling ..\\ppt-master-main external skill. Generate a project with exports/*.pptx and svg_final/*.svg, "
            f"then rerun this Add-on with --external-ppt-project <generated_project>. Brief: {brief_path}"
        )
    return (
        "Use sibling ..\\guizang-ppt-skill-main external skill to generate an HTML deck folder with index.html, "
        f"then rerun this Add-on with --external-ppt-project <generated_deck_folder>. Brief: {brief_path}"
    )


def build_brief(config: PptReferenceConfig, input_path: Path, out_dir: Path, input_summary: dict[str, Any]) -> str:
    page_plan = page_plan_for_addon(config.addon_id, input_summary)[: config.max_pages]
    summary = "\n".join(f"- {line}" for line in summary_lines(input_summary, 10))
    return (
        f"# {config.title}\n\n"
        f"{config.subtitle}\n\n"
        "## 外部 PPT Skill 路由\n\n"
        f"- 指定 Skill: `{config.default_skill}`\n"
        f"- 最大页数: `{config.max_pages}`\n"
        f"- 输入来源: `{input_path}`\n"
        f"- AdPlan 回收目录: `{out_dir}`\n\n"
        "## 推荐页纲\n\n"
        + "\n".join(f"- {item['page']}｜{item['role']}：{item['focus']}" for item in page_plan)
        + "\n\n## 输入摘要\n\n"
        + (summary or "- 暂无可展开摘要")
        + "\n\n## 生产约束\n\n"
        "- PPT 内容、PPTX、HTML deck、SVG 预览页必须由外部 PPT skill 生成。\n"
        "- AdPlan Auditor 只负责准备 brief、收拢外部产物、启动预览和最终打包。\n"
        "- 不得在 AdPlan Auditor 内使用 python-pptx、OOXML、PowerPoint COM 或本地脚本生成 PPT/PPTX。\n"
        "- 不复制参考案例的视觉设计、logo、slogan、版式或商标角色。\n"
        "- 单次未指定页数时最多 30 页。\n"
    )


def build_spec_lock(config: PptReferenceConfig, input_summary: dict[str, Any]) -> str:
    page_plan = page_plan_for_addon(config.addon_id, input_summary)[: config.max_pages]
    return (
        "# PPT Reference Spec Lock\n\n"
        f"route: {config.default_skill}\n"
        f"module: {config.module_name}\n"
        f"max_pages: {config.max_pages}\n"
        "success_condition: external_ppt_project_collected\n\n"
        "page_focus:\n"
        + "\n".join(f"{item['page']}: {item['focus']}" for item in page_plan)
        + "\n\n"
        "required_external_outputs:\n"
        "- guizang route: index.html and related assets\n"
        "- ppt-master route: exports/*.pptx and svg_final/*.svg or svg_output/*.svg\n\n"
        "forbidden:\n"
        "- local PPTX generation inside AdPlan Auditor\n"
        "- treating a handoff-only folder as final output\n"
        "- copying reference-case layouts, logos, slogans, or trademarked assets\n"
    )


def build_design_spec(config: PptReferenceConfig, input_path: Path, input_summary: dict[str, Any]) -> str:
    page_plan = page_plan_for_addon(config.addon_id, input_summary)[: config.max_pages]
    return (
        "# Design Specification & Content Outline\n\n"
        f"## I. Project Info\n"
        f"- Project: {config.title}\n"
        f"- External route: {config.default_skill}\n"
        f"- Source: {input_path}\n\n"
        "## II. Canvas\n"
        "- Recommended format: ppt169\n"
        f"- Page count: {len(page_plan)}\n\n"
        "## III. Layout\n"
        + "\n".join(f"- {item['page']}: {item['role']} - {item['focus']}" for item in page_plan)
        + "\n\n"
        "## IV. Asset Handling\n"
        "- Use source images only when present and relevant.\n"
        "- Final visual deck must be generated by the external PPT skill.\n\n"
        "## V. Return Contract\n"
        "- Return a generated deck folder to AdPlan with index.html or exports/svg previews.\n"
        "- AdPlan will copy that folder into the Add-on output as the PPT module source.\n"
    )


def external_project_inventory(path: Path) -> dict[str, Any]:
    exports_dir = path / "exports"
    svg_final_dir = path / "svg_final"
    svg_output_dir = path / "svg_output"
    html_entry = path / "index.html"
    exports = sorted(exports_dir.glob("*.pptx")) if exports_dir.exists() else []
    svg_final = sorted([p for p in svg_final_dir.iterdir() if p.is_file() and p.suffix.lower() in PREVIEW_SUFFIXES]) if svg_final_dir.exists() else []
    svg_output = sorted([p for p in svg_output_dir.iterdir() if p.is_file() and p.suffix.lower() in PREVIEW_SUFFIXES]) if svg_output_dir.exists() else []
    images = sorted([p for p in path.rglob("*") if p.is_file() and p.suffix.lower() in IMAGE_SUFFIXES])
    return {
        "path": str(path),
        "has_index_html": html_entry.exists(),
        "exports": [str(p) for p in exports],
        "svg_final": [str(p) for p in svg_final],
        "svg_output": [str(p) for p in svg_output],
        "images": [str(p) for p in images],
        "preview_ready": html_entry.exists() or bool(exports) or bool(svg_final) or bool(svg_output),
    }


def collect_external_project(external_project: Path, project_dir: Path) -> dict[str, Any]:
    inventory = external_project_inventory(external_project)
    if not inventory["preview_ready"]:
        raise ValueError(
            "External PPT project is not preview-ready. Expected index.html, exports/*.pptx, "
            "svg_final/*, or svg_output/*: " + str(external_project)
        )
    if project_dir.exists():
        shutil.rmtree(project_dir)
    copy_tree_contents(external_project, project_dir)
    collected = external_project_inventory(project_dir)
    if not collected["preview_ready"]:
        raise ValueError("Collected PPT project is not preview-ready: " + str(project_dir))
    write_text(project_dir / "ADPLAN_EXTERNAL_SOURCE.txt", str(external_project))
    return collected


def build_handoff(
    config: PptReferenceConfig,
    input_path: Path,
    out_dir: Path,
    external_project: Path | None = None,
    require_external: bool = False,
) -> dict[str, Any]:
    input_summary = summarize_input(input_path)
    project_dir = out_dir / f"{config.addon_id}_ppt_project"
    handoff_dir = out_dir / "external_ppt_skill_handoff"
    source_assets_dir = handoff_dir / "source_assets"
    ensure_dir(handoff_dir)
    ensure_dir(source_assets_dir)

    copied_source_assets = copy_design_assets(input_path, source_assets_dir)
    brief = build_brief(config, input_path, out_dir, input_summary)
    spec_lock = build_spec_lock(config, input_summary)
    design_spec = build_design_spec(config, input_path, input_summary)
    command = skill_command(config, handoff_dir / "PPT设计参考_BRIEF.md")

    write_text(handoff_dir / "PPT设计参考_BRIEF.md", brief)
    write_text(handoff_dir / "PPT设计参考_DESIGN_SPEC.md", design_spec)
    write_text(handoff_dir / "PPT设计参考_SPEC_LOCK.md", spec_lock)
    write_text(handoff_dir / "PPT_EXTERNAL_SKILL_COMMAND.txt", command)
    write_text(handoff_dir / "PPT_REFERENCE_INPUT_SUMMARY.json", json.dumps(input_summary, ensure_ascii=False, indent=2))
    write_text(out_dir / "PPT设计参考_BRIEF.md", brief)
    write_text(out_dir / "PPT设计参考_DESIGN_SPEC.md", design_spec)
    write_text(out_dir / "PPT设计参考_SPEC_LOCK.md", spec_lock)
    write_text(out_dir / "PPT_EXTERNAL_SKILL_COMMAND.txt", command)
    write_text(out_dir / "PPT_REFERENCE_INPUT_SUMMARY.json", json.dumps(input_summary, ensure_ascii=False, indent=2))

    collected_external: dict[str, Any] | None = None
    status = "pending_external_ppt_project"
    if external_project is not None:
        collected_external = collect_external_project(external_project, project_dir)
        status = "preview_ready"
    elif require_external:
        raise ValueError("This PPT Add-on requires --external-ppt-project before it can be considered successful.")

    manifest = {
        "addon": config.addon_id,
        "title": config.title,
        "status": status,
        "ready_for_preview": collected_external is not None,
        "source": str(input_path),
        "output_dir": str(out_dir),
        "handoff_dir": str(handoff_dir),
        "ppt_project": str(project_dir) if collected_external else None,
        "external_project_source": str(external_project) if external_project else None,
        "collected_external": collected_external,
        "ppt_route": config.default_skill,
        "module": config.module_name,
        "max_pages": config.max_pages,
        "copied_source_assets": copied_source_assets,
        "page_plan": page_plan_for_addon(config.addon_id, input_summary)[: config.max_pages],
        "success_condition": "external_ppt_project_collected",
    }
    manifest_path = out_dir / "ppt_reference_manifest.json"
    write_text(manifest_path, json.dumps(manifest, ensure_ascii=False, indent=2))

    return {
        "ok": True,
        "status": status,
        "ready_for_preview": collected_external is not None,
        "addon": config.addon_id,
        "ppt_route": config.default_skill,
        "module": config.module_name,
        "input": str(input_path),
        "out_dir": str(out_dir),
        "handoff_dir": str(handoff_dir),
        "ppt_project": str(project_dir) if collected_external else None,
        "manifest": str(manifest_path),
        "command": command,
    }


def parse_args(config: PptReferenceConfig) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=f"Build the {config.addon_id} PPT reference add-on.")
    parser.add_argument("input_path", nargs="?", help="Report workbook, add-on workbook/JSON, or design image directory.")
    parser.add_argument("--out-dir", "-o", default="outputs/ppt_reference_addon_smoke_20260530")
    parser.add_argument("--template", help="Write a template JSON example and exit.")
    parser.add_argument("--ppt-skill", choices=["guizang-ppt-skill-main", "ppt-master-main"], default=config.default_skill)
    parser.add_argument("--max-pages", type=int, default=config.max_pages)
    parser.add_argument(
        "--external-ppt-project",
        help="Folder generated by the external PPT skill. It must contain index.html, exports/*.pptx, svg_final/*, or svg_output/*.",
    )
    parser.add_argument(
        "--require-external",
        action="store_true",
        help="Fail if --external-ppt-project is not provided. Use this for final delivery checks.",
    )
    return parser.parse_args()


def write_template(path: Path, config: PptReferenceConfig) -> None:
    payload = {
        "addon": config.addon_id,
        "title": config.title,
        "ppt_route": config.default_skill,
        "success_condition": "external_ppt_project_collected",
        "input_examples": [
            "outputs/addon_smoke_new_excel_20260530/base_report_with_new_addons.xlsx",
            "outputs/design_addon_smoke_20260530/kv_live",
        ],
        "external_project_examples": [
            "..\\guizang-ppt-skill-output\\your_deck_folder",
            "..\\ppt-master-main\\projects\\your_project",
        ],
    }
    ensure_dir(path.parent)
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def override_config(config: PptReferenceConfig, ppt_skill: str, max_pages: int) -> PptReferenceConfig:
    skill_root = PPT_MASTER_ROOT if ppt_skill == "ppt-master-main" else GUIZANG_PPT_ROOT
    return PptReferenceConfig(
        addon_id=config.addon_id,
        title=config.title,
        subtitle=config.subtitle,
        user_triggers=config.user_triggers,
        default_skill=ppt_skill,
        default_skill_root=skill_root,
        module_name=config.module_name,
        max_pages=max(1, min(max_pages, 30)),
    )


def run(config: PptReferenceConfig) -> int:
    args = parse_args(config)
    if args.template:
        write_template(Path(args.template).expanduser().resolve(), config)
        print(json.dumps({"ok": True, "template": str(Path(args.template).expanduser().resolve())}, ensure_ascii=False, indent=2))
        return 0

    if not args.input_path:
        print("input_path is required unless --template is used.", file=sys.stderr)
        return 2

    input_path = Path(args.input_path).expanduser().resolve()
    if not input_path.exists():
        print(f"Input path not found: {input_path}", file=sys.stderr)
        return 2

    external_project = Path(args.external_ppt_project).expanduser().resolve() if args.external_ppt_project else None
    if external_project is not None and not external_project.exists():
        print(f"External PPT project not found: {external_project}", file=sys.stderr)
        return 2

    out_dir = Path(args.out_dir).expanduser().resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    config = override_config(config, args.ppt_skill, args.max_pages)

    try:
        result = build_handoff(config, input_path, out_dir, external_project, args.require_external)
    except Exception as exc:
        print(str(exc), file=sys.stderr)
        return 1

    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0
