#!/usr/bin/env python3
"""Apply the Competitive Ads Analysis add-on to an AdPlan Auditor workbook.

This script is the workbook handoff point for the external
`competitive-ads-extractor` skill. The external skill can gather ad-library
evidence and write JSON/CSV; this script turns that structured result into a
new `竞品广告分析` worksheet and, by default, appends the ad sources to
`可参考案例` so the report remains traceable.
"""
from __future__ import annotations

import argparse
import csv
import json
import re
import shutil
import sys
from copy import copy
from dataclasses import dataclass
from pathlib import Path
from typing import Any
from urllib.parse import urlparse

try:
    import openpyxl  # type: ignore
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
except Exception as exc:  # pragma: no cover - runtime dependency check
    print(
        "openpyxl is required. In Codex Desktop, run with the bundled Python "
        "runtime shown by load_workspace_dependencies.",
        file=sys.stderr,
    )
    raise SystemExit(2) from exc


ADDON_SHEET_NAME = "竞品广告分析"
EVIDENCE_SHEET_NAME = "可参考案例"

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

EVIDENCE_HEADERS = [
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

TEMPLATE = {
    "proposal": {
        "name": "用户策划案名称",
        "owner": "用户品牌/公司",
        "industry": "行业",
    },
    "scope": {
        "competitor_set": ["竞品A", "竞品B"],
        "platforms": ["Facebook Ad Library", "LinkedIn Ads"],
        "search_query": "竞品广告分析检索词",
    },
    "ads": [
        {
            "competitor_brand": "竞品A",
            "platform": "Facebook Ad Library",
            "ad_title": "广告标题或素材名称",
            "source_url": "https://example.com/ad",
            "headline": "广告标题/主文案",
            "body_copy": "广告正文摘要",
            "cta": "Learn More",
            "core_value_prop": "主打卖点",
            "target_audience": "目标人群",
            "pain_point": "痛点/需求",
            "visual_direction": "视觉方向",
            "activity_mechanism": "活动机制",
            "similarity_to_proposal": "与本案相似点",
            "differentiation_gap": "与本案差异点",
            "recommended_reference": "可借鉴但需转化的方向",
            "do_not_copy": "不建议照搬的元素",
            "evidence_confidence": "中",
            "screenshot_path": "competitor-ads/example/ad-001.png",
            "include_in_scoring": False,
            "notes": "默认作为专项分析证据，不改主评分。",
        }
    ],
}


@dataclass
class CompetitiveAd:
    competitor_brand: str = ""
    platform: str = ""
    ad_title: str = ""
    source_url: str = ""
    source_domain: str = ""
    headline: str = ""
    body_copy: str = ""
    cta: str = ""
    core_value_prop: str = ""
    target_audience: str = ""
    pain_point: str = ""
    visual_direction: str = ""
    activity_mechanism: str = ""
    similarity_to_proposal: str = ""
    differentiation_gap: str = ""
    recommended_reference: str = ""
    do_not_copy: str = ""
    evidence_confidence: str = ""
    screenshot_path: str = ""
    include_in_scoring: bool = False
    notes: str = ""

    @property
    def copy_hook(self) -> str:
        parts = [self.headline, self.body_copy]
        return "\n".join(part for part in parts if part).strip()

    @property
    def evidence_summary(self) -> str:
        parts = [
            self.core_value_prop,
            self.pain_point,
            self.copy_hook,
            self.visual_direction,
            self.activity_mechanism,
        ]
        return "；".join(part for part in parts if part)

    @property
    def score_value(self) -> str:
        return "专项参考" if not self.include_in_scoring else "纳入重新评分"


def scalar(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "Yes" if value else "No"
    if isinstance(value, (list, tuple)):
        return "；".join(scalar(item) for item in value if scalar(item))
    if isinstance(value, dict):
        return json.dumps(value, ensure_ascii=False)
    return str(value).strip()


def truthy(value: Any) -> bool:
    if isinstance(value, bool):
        return value
    return scalar(value).lower() in {"1", "true", "yes", "y", "纳入", "是"}


def domain_from_url(url: str) -> str:
    try:
        return urlparse(url).netloc
    except Exception:
        return ""


def first_value(data: dict[str, Any], keys: list[str]) -> str:
    for key in keys:
        if key in data and scalar(data[key]):
            return scalar(data[key])
    return ""


def normalize_ad(item: dict[str, Any]) -> CompetitiveAd:
    source_url = first_value(item, ["source_url", "url", "ad_url", "link", "来源链接"])
    return CompetitiveAd(
        competitor_brand=first_value(item, ["competitor_brand", "brand", "company", "品牌", "竞品品牌"]),
        platform=first_value(item, ["platform", "channel", "ad_library", "平台", "平台/渠道"]),
        ad_title=first_value(item, ["ad_title", "title", "name", "headline", "广告或案例标题"]),
        source_url=source_url,
        source_domain=first_value(item, ["source_domain", "domain", "来源域名"]) or domain_from_url(source_url),
        headline=first_value(item, ["headline", "title_text", "copy_headline", "广告标题"]),
        body_copy=first_value(item, ["body_copy", "primary_text", "description", "copy", "广告正文"]),
        cta=first_value(item, ["cta", "call_to_action", "行动号召"]),
        core_value_prop=first_value(item, ["core_value_prop", "value_prop", "selling_point", "核心卖点"]),
        target_audience=first_value(item, ["target_audience", "audience", "目标人群"]),
        pain_point=first_value(item, ["pain_point", "problem", "need", "痛点/需求"]),
        visual_direction=first_value(item, ["visual_direction", "creative_pattern", "visual", "视觉方向"]),
        activity_mechanism=first_value(item, ["activity_mechanism", "mechanic", "offer", "活动机制"]),
        similarity_to_proposal=first_value(item, ["similarity_to_proposal", "similarity", "与本案相似点"]),
        differentiation_gap=first_value(item, ["differentiation_gap", "difference", "gap", "与本案差异点"]),
        recommended_reference=first_value(item, ["recommended_reference", "recommendation", "learning", "可借鉴方向"]),
        do_not_copy=first_value(item, ["do_not_copy", "avoid_copying", "risk", "不建议照搬的元素"]),
        evidence_confidence=first_value(item, ["evidence_confidence", "confidence", "证据可信度"]) or "中",
        screenshot_path=first_value(item, ["screenshot_path", "screenshot", "image_path", "素材截图/文件"]),
        include_in_scoring=truthy(item.get("include_in_scoring", item.get("是否纳入主评分", False))),
        notes=first_value(item, ["notes", "备注"]),
    )


def read_json(path: Path) -> list[CompetitiveAd]:
    data = json.loads(path.read_text(encoding="utf-8"))
    if isinstance(data, list):
        raw_ads = data
    elif isinstance(data, dict):
        raw_ads = data.get("ads") or data.get("items") or data.get("results") or []
    else:
        raw_ads = []
    if not isinstance(raw_ads, list):
        raise ValueError("JSON input must contain an ads/items/results array.")
    return [normalize_ad(item) for item in raw_ads if isinstance(item, dict)]


def read_csv(path: Path) -> list[CompetitiveAd]:
    with path.open("r", encoding="utf-8-sig", newline="") as handle:
        return [normalize_ad(row) for row in csv.DictReader(handle)]


def read_ads(path: Path) -> list[CompetitiveAd]:
    suffix = path.suffix.lower()
    if suffix == ".json":
        return read_json(path)
    if suffix == ".csv":
        return read_csv(path)
    raise ValueError("Competitive ads input must be .json or .csv.")


def autosize(ws: Any, max_width: int = 52) -> None:
    for column in ws.columns:
        letter = get_column_letter(column[0].column)
        width = 10
        for cell in column:
            width = max(width, min(max_width, len(str(cell.value or "")) + 2))
        ws.column_dimensions[letter].width = width


def style_title(ws: Any, last_col: int, title: str, subtitle: str) -> None:
    last = get_column_letter(last_col)
    ws.merge_cells(f"A1:{last}1")
    ws["A1"] = title
    ws["A1"].font = Font(name="Microsoft YaHei", bold=True, size=16, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="1F4E78")
    ws.merge_cells(f"A2:{last}2")
    ws["A2"] = subtitle
    ws["A2"].font = Font(name="Microsoft YaHei", color="1F4E78")
    ws["A2"].fill = PatternFill("solid", fgColor="D9EAF7")


def style_header(ws: Any, row: int, last_col: int) -> None:
    fill = PatternFill("solid", fgColor="E2F0D9")
    for col in range(1, last_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = Font(name="Microsoft YaHei", bold=True, color="17365D")
        cell.fill = fill
        cell.alignment = Alignment(wrap_text=True, vertical="top")


def style_body(ws: Any) -> None:
    for row in ws.iter_rows():
        for cell in row:
            cell.font = copy(cell.font)
            cell.font = Font(name="Microsoft YaHei", size=10, bold=cell.font.bold, color=cell.font.color)
            cell.alignment = Alignment(wrap_text=True, vertical="top")


def write_addon_sheet(wb: Workbook, ads: list[CompetitiveAd], replace: bool) -> None:
    if ADDON_SHEET_NAME in wb.sheetnames:
        if not replace:
            raise ValueError(f"Workbook already has `{ADDON_SHEET_NAME}`. Use --replace to overwrite it.")
        del wb[ADDON_SHEET_NAME]
    ws = wb.create_sheet(ADDON_SHEET_NAME)
    style_title(
        ws,
        len(ADDON_HEADERS),
        "竞品广告分析 - 专项 Add-on",
        "由 competitive-ads-extractor 或同等结构化竞品广告结果生成；默认作为专项分析，不自动改变主评分。",
    )
    ws.append([])
    ws.append(ADDON_HEADERS)
    style_header(ws, 4, len(ADDON_HEADERS))
    for ad in ads:
        ws.append(
            [
                ad.competitor_brand,
                ad.platform,
                ad.ad_title,
                ad.source_url,
                ad.source_domain,
                ad.core_value_prop,
                ad.target_audience,
                ad.pain_point,
                ad.copy_hook,
                ad.cta,
                ad.visual_direction,
                ad.activity_mechanism,
                ad.similarity_to_proposal,
                ad.differentiation_gap,
                ad.recommended_reference,
                ad.do_not_copy,
                ad.evidence_confidence,
                ad.screenshot_path,
                "Yes" if ad.include_in_scoring else "No",
                ad.notes,
            ]
        )
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:{get_column_letter(len(ADDON_HEADERS))}{max(ws.max_row, 4)}"
    style_body(ws)
    autosize(ws)


def simple_header(text: Any) -> str:
    return re.sub(r"\s+", "", scalar(text).lower())


def find_evidence_sheet(wb: Workbook) -> Any:
    if EVIDENCE_SHEET_NAME in wb.sheetnames:
        return wb[EVIDENCE_SHEET_NAME]
    for ws in wb.worksheets:
        if "参考案例" in ws.title or "案例" in ws.title:
            return ws
    ws = wb.create_sheet(EVIDENCE_SHEET_NAME)
    style_title(
        ws,
        len(EVIDENCE_HEADERS),
        "可参考案例 - 本地与公开案例记录",
        "默认按本地案例库与公开网络案例 1:1 检索；专项 Add-on 来源也在此记录。",
    )
    ws.append([])
    ws.append(EVIDENCE_HEADERS)
    style_header(ws, 4, len(EVIDENCE_HEADERS))
    return ws


def find_header_row(ws: Any) -> int | None:
    markers = ["来源链接", "本地id", "案例名称", "页面标题", "品牌", "组织"]
    for row in range(1, min(ws.max_row, 20) + 1):
        values = [simple_header(ws.cell(row=row, column=col).value) for col in range(1, ws.max_column + 1)]
        joined = "|".join(values)
        if sum(1 for marker in markers if marker in joined) >= 2:
            return row
    return None


def append_evidence_rows(ws: Any, ads: list[CompetitiveAd], search_batch: str) -> int:
    header_row = find_header_row(ws)
    if header_row is None:
        if ws.max_row:
            ws.append([])
        header_row = ws.max_row + 1
        ws.append(EVIDENCE_HEADERS)
        style_header(ws, header_row, len(EVIDENCE_HEADERS))

    next_row = ws.max_row + 1
    appended = 0
    for index, ad in enumerate(ads, start=1):
        row = [
            f"{search_batch}-{index:02d}",
            "Web / Competitive Ads",
            "专项 Add-on",
            f"{ad.competitor_brand} {ad.platform}".strip(),
            ad.ad_title or ad.headline,
            ad.competitor_brand,
            ad.source_url,
            ad.source_domain,
            ad.evidence_summary,
            "竞品广告分析",
            ad.score_value,
            "Yes" if ad.include_in_scoring else "No",
            "" if ad.include_in_scoring else "专项分析默认不纳入主评分",
            "Competitive Ads Add-on",
            ad.notes,
        ]
        for col, value in enumerate(row, start=1):
            ws.cell(row=next_row, column=col, value=value)
        next_row += 1
        appended += 1

    style_body(ws)
    autosize(ws)
    return appended


def write_template(path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(TEMPLATE, ensure_ascii=False, indent=2), encoding="utf-8")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Append a Competitive Ads Analysis add-on sheet to an AdPlan Auditor XLSX report."
    )
    parser.add_argument("report_xlsx", nargs="?", help="Existing AdPlan Auditor workbook.")
    parser.add_argument("--input", "-i", help="competitive-ads-extractor result JSON or CSV.")
    parser.add_argument("--out", "-o", help="Output workbook path. Defaults to overwriting report_xlsx.")
    parser.add_argument("--template", help="Write an input JSON template and exit.")
    parser.add_argument("--replace", action="store_true", default=True, help="Replace existing 竞品广告分析 sheet.")
    parser.add_argument("--no-replace", dest="replace", action="store_false", help="Fail if 竞品广告分析 already exists.")
    parser.add_argument("--no-evidence-sync", action="store_true", help="Do not append sources to 可参考案例.")
    parser.add_argument("--search-batch", default="ADADDON-COMP", help="Prefix for appended 可参考案例 rows.")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    if args.template:
        write_template(Path(args.template).expanduser().resolve())
        print(json.dumps({"ok": True, "template": str(Path(args.template).expanduser().resolve())}, ensure_ascii=False))
        return 0

    if not args.report_xlsx or not args.input:
        print("report_xlsx and --input are required unless --template is used.", file=sys.stderr)
        return 2

    report = Path(args.report_xlsx).expanduser().resolve()
    input_path = Path(args.input).expanduser().resolve()
    if not report.is_file():
        print(f"Report workbook not found: {report}", file=sys.stderr)
        return 2
    if not input_path.is_file():
        print(f"Competitive ads input not found: {input_path}", file=sys.stderr)
        return 2

    ads = read_ads(input_path)
    if not ads:
        print("No ads found in input; workbook was not changed.", file=sys.stderr)
        return 1

    out = Path(args.out).expanduser().resolve() if args.out else report
    if out != report:
        out.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(report, out)

    wb = openpyxl.load_workbook(out)
    write_addon_sheet(wb, ads, replace=args.replace)
    evidence_rows = 0
    if not args.no_evidence_sync:
        evidence_rows = append_evidence_rows(find_evidence_sheet(wb), ads, args.search_batch)
    wb.save(out)

    print(
        json.dumps(
            {
                "ok": True,
                "output": str(out),
                "addon_sheet": ADDON_SHEET_NAME,
                "ads": len(ads),
                "evidence_rows_appended": evidence_rows,
                "main_score_changed": any(ad.include_in_scoring for ad in ads),
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
