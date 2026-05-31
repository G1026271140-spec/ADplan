#!/usr/bin/env python3
"""Build a clean Excel preview workbook for the competitive ads Add-on."""
from __future__ import annotations

import argparse
import json
from pathlib import Path
from urllib.parse import urlparse

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


ADDON_HEADERS = [
    "竞品品牌",
    "平台/渠道",
    "广告或案例标题",
    "来源链接",
    "来源域名",
    "核心卖点",
    "目标人群",
    "痛点/需求",
    "文案钩子",
    "CTA",
    "视觉方向",
    "活动机制",
    "与本案相似点",
    "与本案差异点",
    "可借鉴方向",
    "不建议照搬的元素",
    "证据可信度",
    "素材截图/文件",
    "是否纳入主评分",
    "备注",
]

SOURCE_HEADERS = [
    "Search Batch",
    "来源类型",
    "检索阶段",
    "检索词",
    "案例名称/页面标题",
    "品牌/组织",
    "来源链接/本地ID",
    "来源域名/本地库",
    "可参考内容",
    "对应用户方案模块",
    "参考价值",
    "是否纳入评分",
    "排除原因",
    "证据类型",
    "备注",
]


def clean(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip()


def domain(url: str) -> str:
    try:
        return urlparse(url).netloc
    except Exception:
        return ""


def infer_reference_value(ad: dict[str, object]) -> str:
    text = " ".join(clean(ad.get(key)) for key in ["headline", "body_copy", "ad_title"])
    lower = text.lower()
    if "ai" in lower or "chatgpt" in lower or "agent" in lower:
        return "围绕 AI 能力、效率提升或风险应对建立明确问题场景，可借鉴其“问题先行 + 结果承诺”的表达方式。"
    if "security" in lower or "risk" in lower:
        return "把抽象技术能力转译为安全、风险、治理等具体业务痛点，适合用于 B2B 场景的利益点拆解。"
    if "learn" in lower or "guide" in lower:
        return "以指南、课程或资料下载承接兴趣人群，可参考其低门槛转化入口。"
    return "可参考其广告标题、CTA 与利益点组织方式，但需转化为自身品牌语境。"


def visual_note(ad: dict[str, object]) -> str:
    platform = clean(ad.get("platform"))
    if platform == "LinkedIn Ad Library":
        return "LinkedIn 信息流卡片：品牌名、Promoted 标记、短正文、结果型标题与 View details 入口。"
    if platform == "Meta Ad Library":
        return "Meta 广告卡片：投放状态、Library ID、品牌名、主文案、落地域名与 CTA 组合。"
    return ""


def do_not_copy() -> str:
    return "不要直接复制竞品文案、品牌名称、视觉版式、Logo、人物/角色或平台素材；仅提炼问题表达、利益点结构和 CTA 逻辑。"


def style_title(ws, last_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    ws["A1"] = title
    ws["A1"].font = Font(name="Microsoft YaHei", bold=True, size=16, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="1F4E78")
    ws["A1"].alignment = Alignment(vertical="center")
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
    ws["A2"] = subtitle
    ws["A2"].font = Font(name="Microsoft YaHei", color="1F4E78")
    ws["A2"].fill = PatternFill("solid", fgColor="D9EAF7")
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 34


def style_table(ws, headers: list[str], table_name: str, style_name: str) -> None:
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col, value=header)
        cell.font = Font(name="Microsoft YaHei", bold=True, color="17365D")
        cell.fill = PatternFill("solid", fgColor="E2F0D9")
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    ws.auto_filter.ref = f"A4:{get_column_letter(len(headers))}{ws.max_row}"
    table = Table(displayName=table_name, ref=ws.auto_filter.ref)
    table.tableStyleInfo = TableStyleInfo(name=style_name, showRowStripes=True, showColumnStripes=False)
    ws.add_table(table)


def final_style(ws) -> None:
    thin = Side(style="thin", color="D9E2F3")
    ws.freeze_panes = "A5"
    ws.sheet_view.showGridLines = False
    for row in ws.iter_rows():
        for cell in row:
            current = cell.font
            cell.font = Font(
                name="Microsoft YaHei",
                size=10,
                bold=current.bold,
                color=current.color,
            )
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.border = Border(top=thin, bottom=thin, left=thin, right=thin)
    for column in ws.columns:
        letter = get_column_letter(column[0].column)
        width = 10
        for cell in column:
            width = max(width, min(60, len(str(cell.value or "")) + 2))
        ws.column_dimensions[letter].width = width


def build_workbook(input_json: Path, output_dir: Path) -> dict[str, object]:
    data = json.loads(input_json.read_text(encoding="utf-8"))
    ads = data.get("ads", []) if isinstance(data, dict) else []
    if not isinstance(ads, list) or not ads:
        raise ValueError("Input JSON must contain a non-empty ads array.")

    output_dir.mkdir(parents=True, exist_ok=True)
    workbook_path = output_dir / "competitive_ads_analysis_addon.xlsx"

    wb = Workbook()
    ws = wb.active
    ws.title = "竞品广告分析"
    style_title(
        ws,
        len(ADDON_HEADERS),
        "竞品广告分析 - 专项 Add-on",
        "基于 competitive-ads-extractor 实时广告库 smoke test 输出生成；默认作为专项分析，不自动改变主评分。",
    )
    ws.append([])
    ws.append(ADDON_HEADERS)

    for ad in ads:
        if not isinstance(ad, dict):
            continue
        headline = clean(ad.get("headline") or ad.get("ad_title"))
        body = clean(ad.get("body_copy"))
        source_url = clean(ad.get("source_url") or ad.get("validation_platform_url"))
        copy_hook = "\n".join(part for part in [headline, body] if part)
        ws.append(
            [
                clean(ad.get("competitor_brand")),
                clean(ad.get("platform")),
                clean(ad.get("ad_title")),
                source_url,
                clean(ad.get("source_domain")) or domain(source_url),
                clean(ad.get("core_value_prop")) or headline,
                clean(ad.get("target_audience")) or "公开广告库受众，需结合投放平台进一步判断",
                clean(ad.get("pain_point")) or body[:120],
                copy_hook,
                clean(ad.get("cta")),
                clean(ad.get("visual_direction")) or visual_note(ad),
                clean(ad.get("activity_mechanism")) or "以广告点击、详情页或落地页转化为主",
                clean(ad.get("similarity_to_proposal")) or "本次为实时广告库能力验证，未绑定具体用户方案；仅作为竞品广告素材参考。",
                clean(ad.get("differentiation_gap")) or "正式用于方案评估时需结合用户方案判断差异化，避免只复用竞品表达。",
                clean(ad.get("recommended_reference")) or infer_reference_value(ad),
                clean(ad.get("do_not_copy")) or do_not_copy(),
                clean(ad.get("evidence_confidence")) or "high",
                clean(ad.get("screenshot_path")),
                "No",
                clean(ad.get("notes")) or "实时广告库 smoke test 抽取；默认不纳入主评分。",
            ]
        )

    style_table(ws, ADDON_HEADERS, "CompetitiveAdsAnalysis", "TableStyleMedium2")
    final_style(ws)

    evidence = wb.create_sheet("可参考案例")
    style_title(
        evidence,
        len(SOURCE_HEADERS),
        "可参考案例 - 竞品广告来源记录",
        "记录本次 Add-on 使用的 Meta / LinkedIn 公开广告库来源、截图文件与评分边界。",
    )
    evidence.append([])
    evidence.append(SOURCE_HEADERS)
    for index, ad in enumerate(ads, start=1):
        if not isinstance(ad, dict):
            continue
        source_url = clean(ad.get("source_url") or ad.get("validation_platform_url"))
        evidence.append(
            [
                f"ADADDON-COMP-{index:02d}",
                "Web / Competitive Ads",
                "专项 Add-on 实时广告库抓取",
                f"{clean(ad.get('platform'))} / {clean(ad.get('competitor_brand'))}",
                clean(ad.get("ad_title")),
                clean(ad.get("competitor_brand")),
                source_url,
                clean(ad.get("source_domain")) or domain(source_url),
                infer_reference_value(ad),
                "竞品广告分析",
                "专项参考，不直接改变主评分",
                "No",
                "专项分析默认不纳入主评分",
                "广告库页面文本 + 单广告截图",
                clean(ad.get("screenshot_path")),
            ]
        )
    style_table(evidence, SOURCE_HEADERS, "CompetitiveAdsEvidence", "TableStyleMedium4")
    final_style(evidence)

    wb.save(workbook_path)
    manifest = {
        "created_at": "2026-05-30T08:00:00+08:00",
        "source_json": str(input_json),
        "workbook": str(workbook_path),
        "ads_written": len(ads),
        "sheets": ["竞品广告分析", "可参考案例"],
        "preview_note": "Run scripts/preview_server.py on this output folder; report module previews workbook sheets live.",
    }
    (output_dir / "competitive_ads_addon_manifest.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return manifest


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--input", required=True, type=Path)
    parser.add_argument("--output-dir", required=True, type=Path)
    args = parser.parse_args()
    result = build_workbook(args.input.resolve(), args.output_dir.resolve())
    print(json.dumps({"ok": True, **result}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
