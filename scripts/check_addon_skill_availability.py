#!/usr/bin/env python3
"""Check optional Add-on skill availability without running generation workflows."""
from __future__ import annotations

import json
import re
import sys
from pathlib import Path

from adplan_paths import (
    AWESOME_CODEX_SKILLS_ROOT,
    GUIZANG_PPT_SKILL,
    IMAGE_GENERATION_SCRIPT,
    PPT_MASTER_SKILL,
)


OPTIONAL_SKILLS = [
    {
        "id": "competitive-ads-extractor",
        "category": "excel",
        "role": "竞品广告、竞品投放、竞品文案、平台广告素材专项分析",
        "status_if_present": "ready_for_manual_skill_call",
    },
    {
        "id": "content-research-writer",
        "category": "excel",
        "role": "市场环境、消费者洞察、传播概念、策略推导、短视频脚本文案研究",
        "status_if_present": "ready_for_manual_skill_call",
    },
    {
        "id": "spreadsheet-formula-helper",
        "category": "excel",
        "role": "媒介排期、预算测算、问卷统计、评分矩阵公式设计",
        "status_if_present": "ready_for_manual_skill_call",
    },
    {
        "id": "canvas-design",
        "category": "design_images",
        "role": "IP形象、平面广告、周边产品、终端店面视觉方向",
        "status_if_present": "ready_for_manual_skill_call",
    },
    {
        "id": "theme-factory",
        "category": "design_images,ppt",
        "role": "创意图、PPT、HTML deck 的统一主题与色彩字体体系",
        "status_if_present": "ready_for_manual_skill_call",
        "required_assets": ["theme-showcase.pdf", "themes"],
    },
    {
        "id": "image-enhancer",
        "category": "design_images,ppt",
        "role": "参考图、截图、PPT素材图清晰度与展示质量增强",
        "status_if_present": "ready_for_manual_skill_call",
    },
    {
        "id": "create-plan",
        "category": "excel",
        "role": "活动阶段、执行计划、行动清单类内容结构化",
        "status_if_present": "ready_for_manual_skill_call",
    },
    {
        "id": "helium-mcp",
        "category": "excel",
        "role": "实时市场、新闻、趋势信息补充；需要 Helium MCP 配置",
        "status_if_present": "requires_mcp_configuration",
    },
    {
        "id": "lead-research-assistant",
        "category": "excel",
        "role": "竞品公司、品牌、客户线索与企业资料研究",
        "status_if_present": "ready_for_manual_skill_call",
    },
    {
        "id": "meeting-notes-and-actions",
        "category": "excel",
        "role": "访谈、会议纪要、调研记录整理为洞察与行动项",
        "status_if_present": "ready_when_user_provides_transcript",
    },
    {
        "id": "meeting-insights-analyzer",
        "category": "excel",
        "role": "访谈、会议、焦点小组内容的洞察提炼",
        "status_if_present": "ready_when_user_provides_transcript",
    },
    {
        "id": "notion-research-documentation",
        "category": "excel",
        "role": "当用户研究资料在 Notion 中时，用于整理研究文档",
        "status_if_present": "requires_user_notion_access",
    },
]


SYSTEM_AND_PROJECT_SKILLS = [
    {
        "id": "imagegen",
        "category": "design_images",
        "role": "生成创意设计参考图的位图资产",
        "path": IMAGE_GENERATION_SCRIPT,
        "status_if_present": "ready_for_script_call",
    },
    {
        "id": "guizang-ppt-skill-main",
        "category": "ppt",
        "role": "默认 PPT / HTML deck 参考生成",
        "path": GUIZANG_PPT_SKILL,
        "status_if_present": "ready_for_manual_skill_call",
    },
    {
        "id": "ppt-master-main",
        "category": "ppt",
        "role": "多风格、多方向 PPT 探索",
        "path": PPT_MASTER_SKILL,
        "status_if_present": "ready_for_manual_skill_call",
    },
]


def parse_frontmatter(skill_md: Path) -> dict[str, str]:
    text = skill_md.read_text(encoding="utf-8", errors="replace")
    if not text.startswith("---"):
        return {}
    match = re.match(r"---\s*(.*?)\s*---", text, re.DOTALL)
    if not match:
        return {}
    metadata: dict[str, str] = {}
    for raw_line in match.group(1).splitlines():
        if ":" not in raw_line:
            continue
        key, value = raw_line.split(":", 1)
        metadata[key.strip()] = value.strip().strip('"')
    return metadata


def check_skill(spec: dict[str, object]) -> dict[str, object]:
    skill_id = str(spec["id"])
    skill_dir = AWESOME_CODEX_SKILLS_ROOT / skill_id
    skill_md = skill_dir / "SKILL.md"
    exists = skill_md.is_file()
    result: dict[str, object] = {
        "id": skill_id,
        "category": spec.get("category", ""),
        "role": spec.get("role", ""),
        "path": str(skill_md),
        "exists": exists,
        "status": "missing",
    }
    if exists:
        metadata = parse_frontmatter(skill_md)
        result["frontmatter_name"] = metadata.get("name", "")
        result["description"] = metadata.get("description", "")
        result["status"] = spec.get("status_if_present", "ready_for_manual_skill_call")
    missing_assets = []
    for rel_asset in spec.get("required_assets", []):
        asset_path = skill_dir / str(rel_asset)
        if not asset_path.exists():
            missing_assets.append(str(asset_path))
    if missing_assets:
        result["missing_assets"] = missing_assets
        result["status"] = "present_but_missing_assets"
    return result


def check_direct(spec: dict[str, object]) -> dict[str, object]:
    path = Path(spec["path"])
    exists = path.exists()
    return {
        "id": spec["id"],
        "category": spec.get("category", ""),
        "role": spec.get("role", ""),
        "path": str(path),
        "exists": exists,
        "status": spec.get("status_if_present", "ready") if exists else "missing",
    }


def main() -> int:
    optional_results = [check_skill(spec) for spec in OPTIONAL_SKILLS]
    project_results = [check_direct(spec) for spec in SYSTEM_AND_PROJECT_SKILLS]
    all_results = optional_results + project_results
    missing_required_for_current = [
        item["id"]
        for item in all_results
        if item["id"] in {"competitive-ads-extractor", "imagegen", "guizang-ppt-skill-main", "ppt-master-main"}
        and not item["exists"]
    ]
    summary = {
        "ok": not missing_required_for_current,
        "awesome_codex_skills_root": str(AWESOME_CODEX_SKILLS_ROOT),
        "checked": len(all_results),
        "missing_required_for_current": missing_required_for_current,
        "skills": all_results,
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0 if summary["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
