#!/usr/bin/env python3
"""Shared workbook builder for the planned AdPlan analysis Add-ons."""
from __future__ import annotations

import argparse
import csv
import json
import re
import shutil
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Callable, Iterable
from urllib.parse import urlparse

try:
    import openpyxl  # type: ignore
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except Exception as exc:  # pragma: no cover - runtime dependency check
    print(
        "openpyxl is required. In Codex Desktop, run with the bundled Python runtime shown by load_workspace_dependencies.",
        file=sys.stderr,
    )
    raise SystemExit(2) from exc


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


def scalar(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "Yes" if value else "No"
    if isinstance(value, (list, tuple)):
        return "，".join(scalar(item) for item in value if scalar(item))
    if isinstance(value, dict):
        return json.dumps(value, ensure_ascii=False)
    return str(value).strip()


def truthy(value: Any) -> bool:
    if isinstance(value, bool):
        return value
    return scalar(value).lower() in {"1", "true", "yes", "y", "是", "纳入", "包含"}


def first_value(data: dict[str, Any], keys: Iterable[str], default: str = "") -> str:
    for key in keys:
        if key in data and scalar(data[key]):
            return scalar(data[key])
    return default


def compact_text(text: str, limit: int = 180) -> str:
    text = re.sub(r"\s+", " ", scalar(text)).strip()
    return text[:limit]


def domain_from_url(url: str) -> str:
    try:
        return urlparse(url).netloc
    except Exception:
        return ""


def autosize(ws: Any, max_width: int = 60) -> None:
    for column in ws.columns:
        width = 10
        for cell in column:
            width = max(width, min(max_width, len(str(cell.value or "")) + 2))
        ws.column_dimensions[get_column_letter(column[0].column)].width = width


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
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 34


def style_header(ws: Any, row: int, last_col: int) -> None:
    fill = PatternFill("solid", fgColor="E2F0D9")
    for col in range(1, last_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = Font(name="Microsoft YaHei", bold=True, color="17365D")
        cell.fill = fill
        cell.alignment = Alignment(wrap_text=True, vertical="top")


def style_body(ws: Any) -> None:
    thin = Side(style="thin", color="D9E2F3")
    for row in ws.iter_rows():
        for cell in row:
            current = cell.font
            cell.font = Font(name="Microsoft YaHei", size=10, bold=current.bold, color=current.color)
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.border = Border(top=thin, bottom=thin, left=thin, right=thin)


@dataclass(frozen=True)
class FieldSpec:
    header: str
    keys: tuple[str, ...]
    default: str = ""
    transform: Callable[[Any], str] | None = None


@dataclass(frozen=True)
class AddonConfig:
    addon_id: str
    sheet_name: str
    title: str
    subtitle: str
    headers: list[str]
    source_batch_prefix: str
    summary_fields: tuple[str, ...]
    field_specs: tuple[FieldSpec, ...]
    template_item: dict[str, Any]
    template_source: dict[str, Any]
    input_name: str


def addon_configs() -> dict[str, AddonConfig]:
    return {
        "market_environment_analysis": AddonConfig(
            addon_id="market_environment_analysis",
            sheet_name="市场环境与机会分析",
            title="市场环境与机会分析 - 专项 Add-on",
            subtitle="适合市场环境、行业趋势、宏观机会、SWOT/PEST、区域机会与进入窗口的结构化分析。默认作为专项分析，不自动改变主评分。",
            headers=[
                "分析维度",
                "关键观察",
                "机会判断",
                "对业务/方案意义",
                "风险/不确定性",
                "建议动作",
                "可借鉴方向",
                "证据可信度",
                "来源链接/本地ID",
                "是否纳入主评分",
                "备注",
            ],
            source_batch_prefix="ADADDON-MARKET",
            summary_fields=("关键观察", "机会判断", "建议动作"),
            field_specs=(
                FieldSpec("分析维度", ("analysis_dimension", "dimension", "market_dimension", "分析维度"), "市场/行业环境"),
                FieldSpec("关键观察", ("key_observation", "observation", "洞察", "关键观察"), "请根据输入整理关键观察"),
                FieldSpec("机会判断", ("opportunity", "opportunity_judgment", "机会判断", "机会点"), "请根据观察判断机会"),
                FieldSpec("对业务/方案意义", ("business_significance", "impact", "对业务/方案意义", "意义"), "请说明与用户方案的关系"),
                FieldSpec("风险/不确定性", ("risk", "uncertainty", "风险", "不确定性"), "请补充风险与假设"),
                FieldSpec("建议动作", ("action", "recommendation", "建议动作", "建议"), "请给出可执行动作"),
                FieldSpec("可借鉴方向", ("reference_direction", "learning", "可借鉴方向", "启发"), "请写出可迁移的方向"),
                FieldSpec("证据可信度", ("evidence_confidence", "confidence", "证据可信度"), "medium"),
                FieldSpec("来源链接/本地ID", ("source_url", "source_id", "url", "链接", "本地ID"), ""),
                FieldSpec("是否纳入主评分", ("include_in_scoring", "是否纳入主评分"), "No", lambda v: "Yes" if truthy(v) else "No"),
                FieldSpec("备注", ("notes", "备注"), ""),
            ),
            template_item={
                "analysis_dimension": "行业趋势",
                "key_observation": "行业增长与内容需求同步扩大，但投放成本和获客效率成为关键约束。",
                "opportunity": "可围绕低门槛、可验证、可快速决策的传播角度切入。",
                "business_significance": "帮助用户明确方案的市场窗口、叙事重点和资源优先级。",
                "risk": "宏观判断容易过宽，需用具体行业与渠道证据校准。",
                "action": "补充 3-5 条可验证的市场证据，并映射到用户方案的阶段动作。",
                "reference_direction": "先定义问题，再定义机会点，最后落到执行路径。",
                "evidence_confidence": "medium",
                "source_url": "https://example.com/market-study",
                "include_in_scoring": False,
                "notes": "模板示例，可替换为真实研究材料。",
            },
            template_source={
                "source_type": "Web / Market Research",
                "search_stage": "专项分析",
                "search_query": "行业趋势 市场机会",
                "case_title": "市场机会研究示例",
                "brand_or_org": "Example Research",
                "source_url_or_id": "https://example.com/market-study",
                "reference_content": "行业趋势与机会判断示例",
                "reference_value": "专项参考，不直接改变主评分",
                "include_in_scoring": False,
                "exclusion_reason": "专项分析默认不纳入主评分",
                "evidence_type": "公开研究 / 报告摘要",
                "notes": "模板示例",
            },
            input_name="market_environment_analysis",
        ),
        "competitor_brand_product_analysis": AddonConfig(
            addon_id="competitor_brand_product_analysis",
            sheet_name="竞品品牌与产品分析",
            title="竞品品牌与产品分析 - 专项 Add-on",
            subtitle="适合竞品品牌、竞品产品、价格权益、卖点结构、渠道打法与差异化位置的结构化分析。默认作为专项分析，不自动改变主评分。",
            headers=[
                "竞品品牌",
                "品类/产品",
                "核心定位",
                "核心卖点",
                "价格/权益",
                "渠道/场景",
                "视觉/内容特点",
                "核心差异",
                "可借鉴方向",
                "不建议照搬",
                "证据可信度",
                "来源链接/本地ID",
                "是否纳入主评分",
                "备注",
            ],
            source_batch_prefix="ADADDON-COMPBRAND",
            summary_fields=("核心卖点", "核心差异", "可借鉴方向"),
            field_specs=(
                FieldSpec("竞品品牌", ("competitor_brand", "brand", "竞品品牌", "品牌"), "竞品A"),
                FieldSpec("品类/产品", ("product_category", "product", "品类", "产品"), "请填写竞品产品"),
                FieldSpec("核心定位", ("positioning", "core_positioning", "核心定位"), "请概括竞品定位"),
                FieldSpec("核心卖点", ("core_value_prop", "selling_point", "核心卖点"), "请概括竞品卖点"),
                FieldSpec("价格/权益", ("price_benefit", "price", "权益", "价格/权益"), "请补充价格或权益信息"),
                FieldSpec("渠道/场景", ("channel", "scenario", "渠道", "场景"), "请补充投放或销售场景"),
                FieldSpec("视觉/内容特点", ("visual_characteristics", "visual", "视觉", "内容特点"), "请概括视觉或内容特点"),
                FieldSpec("核心差异", ("difference", "differentiation", "核心差异"), "请说明与用户方案的差异"),
                FieldSpec("可借鉴方向", ("reference_direction", "learning", "可借鉴方向"), "请写出可借鉴点"),
                FieldSpec("不建议照搬", ("do_not_copy", "avoid_copying", "不建议照搬"), "请列出不可复制元素"),
                FieldSpec("证据可信度", ("evidence_confidence", "confidence", "证据可信度"), "medium"),
                FieldSpec("来源链接/本地ID", ("source_url", "source_id", "url", "链接", "本地ID"), ""),
                FieldSpec("是否纳入主评分", ("include_in_scoring", "是否纳入主评分"), "No", lambda v: "Yes" if truthy(v) else "No"),
                FieldSpec("备注", ("notes", "备注"), ""),
            ),
            template_item={
                "competitor_brand": "竞品A",
                "product_category": "示例产品",
                "positioning": "强调效率与低门槛",
                "core_value_prop": "快速解决用户的核心问题",
                "price_benefit": "提供试用或分层权益",
                "channel": "官网 / 广告 / 社媒",
                "visual_characteristics": "信息直给、利益点清晰",
                "difference": "更偏向成熟用户而非新手教育",
                "reference_direction": "提炼其利益点组织方式，不复制品牌表达",
                "do_not_copy": "品牌名、口号、视觉系统、角色与版式",
                "evidence_confidence": "medium",
                "source_url": "https://example.com/competitor",
                "include_in_scoring": False,
                "notes": "模板示例，可替换为真实竞品资料。",
            },
            template_source={
                "source_type": "Web / Competitor Research",
                "search_stage": "专项分析",
                "search_query": "竞品品牌 产品 卖点",
                "case_title": "竞品品牌与产品示例",
                "brand_or_org": "Example Competitor",
                "source_url_or_id": "https://example.com/competitor",
                "reference_content": "竞品卖点与差异化示例",
                "reference_value": "专项参考，不直接改变主评分",
                "include_in_scoring": False,
                "exclusion_reason": "专项分析默认不纳入主评分",
                "evidence_type": "公开网页 / 产品页 / 广告页",
                "notes": "模板示例",
            },
            input_name="competitor_brand_product_analysis",
        ),
        "consumer_insight_profile": AddonConfig(
            addon_id="consumer_insight_profile",
            sheet_name="消费者洞察与用户画像",
            title="消费者洞察与用户画像 - 专项 Add-on",
            subtitle="适合用户画像、消费动机、痛点、场景、决策链路与触达建议的结构化分析。默认作为专项分析，不自动改变主评分。",
            headers=[
                "目标人群",
                "画像名称",
                "关键特征",
                "核心动机",
                "主要痛点",
                "典型场景",
                "决策因素",
                "阻力/顾虑",
                "洞察句",
                "触达建议",
                "证据可信度",
                "来源链接/本地ID",
                "是否纳入主评分",
                "备注",
            ],
            source_batch_prefix="ADADDON-INSIGHT",
            summary_fields=("主要痛点", "洞察句", "触达建议"),
            field_specs=(
                FieldSpec("目标人群", ("target_audience", "audience", "目标人群", "人群"), "核心目标人群"),
                FieldSpec("画像名称", ("persona_name", "profile_name", "画像名称"), "示例画像"),
                FieldSpec("关键特征", ("characteristics", "traits", "关键特征"), "请概括关键特征"),
                FieldSpec("核心动机", ("motivation", "核心动机"), "请概括消费或行动动机"),
                FieldSpec("主要痛点", ("pain_point", "pain", "主要痛点"), "请概括痛点"),
                FieldSpec("典型场景", ("scenario", "use_case", "典型场景"), "请补充典型使用场景"),
                FieldSpec("决策因素", ("decision_factor", "decision", "决策因素"), "请补充影响决策的因素"),
                FieldSpec("阻力/顾虑", ("barrier", "concern", "阻力", "顾虑"), "请补充顾虑"),
                FieldSpec("洞察句", ("insight", "insight_statement", "洞察句"), "请将人群变化写成一句洞察"),
                FieldSpec("触达建议", ("reach_suggestion", "channel_suggestion", "触达建议"), "请补充触达建议"),
                FieldSpec("证据可信度", ("evidence_confidence", "confidence", "证据可信度"), "medium"),
                FieldSpec("来源链接/本地ID", ("source_url", "source_id", "url", "链接", "本地ID"), ""),
                FieldSpec("是否纳入主评分", ("include_in_scoring", "是否纳入主评分"), "No", lambda v: "Yes" if truthy(v) else "No"),
                FieldSpec("备注", ("notes", "备注"), ""),
            ),
            template_item={
                "target_audience": "核心目标人群",
                "persona_name": "示例画像",
                "characteristics": "时间有限、决策谨慎、重视可验证结果",
                "motivation": "希望快速看见收益或减少试错成本",
                "pain_point": "信息太多、决策门槛高、担心投入无回报",
                "scenario": "首次了解、比较方案、准备下单",
                "decision_factor": "可信度、效率、价格、服务体验",
                "barrier": "害怕复杂、害怕失败、害怕被过度营销",
                "insight": "用户不是不要方案，而是要一个能降低决策风险的方案。",
                "reach_suggestion": "先讲问题和结果，再讲过程与证明。",
                "evidence_confidence": "medium",
                "source_url": "https://example.com/user-research",
                "include_in_scoring": False,
                "notes": "模板示例，可替换为访谈或调研材料。",
            },
            template_source={
                "source_type": "Web / Research",
                "search_stage": "专项分析",
                "search_query": "用户画像 消费者洞察",
                "case_title": "消费者洞察示例",
                "brand_or_org": "Example Research",
                "source_url_or_id": "https://example.com/user-research",
                "reference_content": "用户画像与痛点洞察示例",
                "reference_value": "专项参考，不直接改变主评分",
                "include_in_scoring": False,
                "exclusion_reason": "专项分析默认不纳入主评分",
                "evidence_type": "公开研究 / 访谈摘要",
                "notes": "模板示例",
            },
            input_name="consumer_insight_profile",
        ),
        "concept_goal_summary": AddonConfig(
            addon_id="concept_goal_summary",
            sheet_name="痛点概念与营销目标",
            title="痛点概念与营销目标 - 专项 Add-on",
            subtitle="适合痛点提炼、传播概念、营销目标、主张表达与验证方式的结构化分析。默认作为专项分析，不自动改变主评分。",
            headers=[
                "痛点定义",
                "概念方向",
                "核心传播句",
                "营销目标",
                "目标人群",
                "目标动作",
                "关键承诺",
                "关键证明",
                "KPI/验证方式",
                "证据可信度",
                "来源链接/本地ID",
                "是否纳入主评分",
                "备注",
            ],
            source_batch_prefix="ADADDON-CONCEPT",
            summary_fields=("痛点定义", "概念方向", "营销目标"),
            field_specs=(
                FieldSpec("痛点定义", ("pain_point", "problem", "痛点定义", "痛点"), "请概括用户痛点"),
                FieldSpec("概念方向", ("concept_direction", "concept", "概念方向"), "请提炼传播概念"),
                FieldSpec("核心传播句", ("key_message", "message", "核心传播句"), "请写出一句传播主张"),
                FieldSpec("营销目标", ("marketing_goal", "goal", "营销目标"), "请描述营销目标"),
                FieldSpec("目标人群", ("target_audience", "audience", "目标人群"), "核心目标人群"),
                FieldSpec("目标动作", ("target_action", "action", "目标动作"), "请定义期望动作"),
                FieldSpec("关键承诺", ("promise", "key_promise", "关键承诺"), "请写出承诺"),
                FieldSpec("关键证明", ("proof", "reason_to_believe", "关键证明"), "请写出证明点"),
                FieldSpec("KPI/验证方式", ("kpi", "measurement", "KPI", "验证方式"), "请补充指标"),
                FieldSpec("证据可信度", ("evidence_confidence", "confidence", "证据可信度"), "medium"),
                FieldSpec("来源链接/本地ID", ("source_url", "source_id", "url", "链接", "本地ID"), ""),
                FieldSpec("是否纳入主评分", ("include_in_scoring", "是否纳入主评分"), "No", lambda v: "Yes" if truthy(v) else "No"),
                FieldSpec("备注", ("notes", "备注"), ""),
            ),
            template_item={
                "pain_point": "用户面临的问题是认知复杂、选择困难、行动成本高。",
                "concept_direction": "把复杂决策转化为一个简单、低风险的行动理由。",
                "key_message": "先解决问题，再解释为什么是现在。",
                "marketing_goal": "提升认知、增加咨询、带动转化。",
                "target_audience": "正在比较方案的核心目标人群",
                "target_action": "留资、试用、咨询或到店",
                "promise": "让用户更快做出更稳妥的决定",
                "proof": "案例、数据、机制、体验或口碑",
                "kpi": "点击、留资、试用、转化率",
                "evidence_confidence": "medium",
                "source_url": "https://example.com/concept",
                "include_in_scoring": False,
                "notes": "模板示例，可替换为真实提炼结果。",
            },
            template_source={
                "source_type": "Web / Research",
                "search_stage": "专项分析",
                "search_query": "痛点 概念 营销目标",
                "case_title": "痛点与概念示例",
                "brand_or_org": "Example Research",
                "source_url_or_id": "https://example.com/concept",
                "reference_content": "痛点定义与概念句示例",
                "reference_value": "专项参考，不直接改变主评分",
                "include_in_scoring": False,
                "exclusion_reason": "专项分析默认不纳入主评分",
                "evidence_type": "研究摘要 / 案例摘录",
                "notes": "模板示例",
            },
            input_name="concept_goal_summary",
        ),
        "strategy_stage_plan": AddonConfig(
            addon_id="strategy_stage_plan",
            sheet_name="策略推导与阶段规划",
            title="策略推导与阶段规划 - 专项 Add-on",
            subtitle="适合策略推导、阶段拆解、节奏规划、关键动作、KPI 与资源协同的结构化分析。默认作为专项分析，不自动改变主评分。",
            headers=[
                "策略阶段",
                "阶段主题",
                "核心目标",
                "关键动作",
                "内容/媒介",
                "节奏/周期",
                "预期产出",
                "KPI/验收",
                "资源/协同",
                "风险与备选",
                "证据可信度",
                "来源链接/本地ID",
                "是否纳入主评分",
                "备注",
            ],
            source_batch_prefix="ADADDON-STRATEGY",
            summary_fields=("核心目标", "关键动作", "KPI/验收"),
            field_specs=(
                FieldSpec("策略阶段", ("stage", "phase", "策略阶段"), "阶段 1"),
                FieldSpec("阶段主题", ("theme", "stage_theme", "阶段主题"), "请概括阶段主题"),
                FieldSpec("核心目标", ("core_goal", "goal", "核心目标"), "请概括阶段目标"),
                FieldSpec("关键动作", ("key_actions", "actions", "关键动作"), "请列出关键动作"),
                FieldSpec("内容/媒介", ("content_media", "media", "内容媒介"), "请补充内容或媒介"),
                FieldSpec("节奏/周期", ("timing", "cycle", "节奏", "周期"), "请补充节奏"),
                FieldSpec("预期产出", ("deliverables", "output", "预期产出"), "请补充阶段产出"),
                FieldSpec("KPI/验收", ("kpi", "acceptance", "KPI", "验收"), "请补充验收指标"),
                FieldSpec("资源/协同", ("resources", "collaboration", "资源", "协同"), "请补充协同资源"),
                FieldSpec("风险与备选", ("risk_plan", "risk", "风险与备选"), "请补充风险与备选"),
                FieldSpec("证据可信度", ("evidence_confidence", "confidence", "证据可信度"), "medium"),
                FieldSpec("来源链接/本地ID", ("source_url", "source_id", "url", "链接", "本地ID"), ""),
                FieldSpec("是否纳入主评分", ("include_in_scoring", "是否纳入主评分"), "No", lambda v: "Yes" if truthy(v) else "No"),
                FieldSpec("备注", ("notes", "备注"), ""),
            ),
            template_item={
                "stage": "阶段 1",
                "theme": "先建立认知，再推动转化",
                "core_goal": "明确传播主线与推进顺序",
                "key_actions": "内容铺垫、证据建立、转化承接",
                "content_media": "报告、短内容、案例、活动页",
                "timing": "按周拆解，持续 3-4 周",
                "deliverables": "阶段物料、页面、复盘",
                "kpi": "触达、互动、留资、转化",
                "resources": "内容、设计、投放、销售协同",
                "risk_plan": "如果前期认知不足，则先补证据型内容",
                "evidence_confidence": "medium",
                "source_url": "https://example.com/strategy",
                "include_in_scoring": False,
                "notes": "模板示例，可替换为真实策略拆解。",
            },
            template_source={
                "source_type": "Web / Strategy Research",
                "search_stage": "专项分析",
                "search_query": "策略 阶段 规划",
                "case_title": "策略阶段示例",
                "brand_or_org": "Example Research",
                "source_url_or_id": "https://example.com/strategy",
                "reference_content": "策略推导与阶段规划示例",
                "reference_value": "专项参考，不直接改变主评分",
                "include_in_scoring": False,
                "exclusion_reason": "专项分析默认不纳入主评分",
                "evidence_type": "研究摘要 / 案例摘录",
                "notes": "模板示例",
            },
            input_name="strategy_stage_plan",
        ),
        "media_schedule_budget": AddonConfig(
            addon_id="media_schedule_budget",
            sheet_name="媒介排期与预算",
            title="媒介排期与预算 - 专项 Add-on",
            subtitle="适合媒介组合、投放节奏、预算拆分、频次控制、KPI 预估与执行备注的结构化规划。默认作为专项分析，不自动改变主评分。",
            headers=[
                "阶段/周期",
                "媒介渠道",
                "投放目标",
                "内容/素材",
                "预算金额",
                "预算占比",
                "投放时间",
                "频次/量级",
                "预估KPI",
                "优化动作",
                "风险与备注",
                "证据可信度",
                "来源链接/本地ID",
                "是否纳入主评分",
            ],
            source_batch_prefix="ADADDON-MEDIA",
            summary_fields=("媒介渠道", "预算金额", "预估KPI"),
            field_specs=(
                FieldSpec("阶段/周期", ("phase", "stage", "period", "阶段", "周期"), "阶段 1"),
                FieldSpec("媒介渠道", ("media_channel", "channel", "platform", "媒介渠道", "渠道"), "请填写渠道"),
                FieldSpec("投放目标", ("objective", "goal", "投放目标"), "请填写投放目标"),
                FieldSpec("内容/素材", ("content_asset", "creative", "asset", "内容", "素材"), "请填写内容或素材"),
                FieldSpec("预算金额", ("budget_amount", "budget", "预算金额", "预算"), "0"),
                FieldSpec("预算占比", ("budget_share", "share", "预算占比"), "请填写占比"),
                FieldSpec("投放时间", ("flight_time", "timing", "date_range", "投放时间", "排期"), "请填写时间"),
                FieldSpec("频次/量级", ("frequency_volume", "frequency", "volume", "频次", "量级"), "请填写频次或量级"),
                FieldSpec("预估KPI", ("estimated_kpi", "kpi", "预估KPI", "KPI"), "请填写预估 KPI"),
                FieldSpec("优化动作", ("optimization_action", "optimization", "action", "优化动作"), "请填写优化动作"),
                FieldSpec("风险与备注", ("risk_notes", "risk", "notes", "风险与备注", "备注"), ""),
                FieldSpec("证据可信度", ("evidence_confidence", "confidence", "证据可信度"), "medium"),
                FieldSpec("来源链接/本地ID", ("source_url", "source_id", "url", "链接", "本地ID"), ""),
                FieldSpec("是否纳入主评分", ("include_in_scoring", "是否纳入主评分"), "No", lambda v: "Yes" if truthy(v) else "No"),
            ),
            template_item={
                "phase": "预热期",
                "media_channel": "小红书 / 抖音 / 微信生态",
                "objective": "建立核心认知并测试高响应人群",
                "content_asset": "种草笔记、短视频、活动页承接",
                "budget_amount": "30000",
                "budget_share": "30%",
                "flight_time": "第 1-2 周",
                "frequency_volume": "每周 2-3 轮素材测试",
                "estimated_kpi": "曝光、互动率、点击率、留资成本",
                "optimization_action": "按 CTR/CVR 淘汰低效素材并集中预算",
                "risk_notes": "若冷启动素材不足，先降低预算并增加 A/B 测试。",
                "evidence_confidence": "medium",
                "source_url": "https://example.com/media-plan",
                "include_in_scoring": False,
            },
            template_source={
                "source_type": "Web / Media Planning Research",
                "search_stage": "专项分析",
                "search_query": "媒介排期 预算 拆分 投放节奏",
                "case_title": "媒介排期与预算示例",
                "brand_or_org": "Example Research",
                "source_url_or_id": "https://example.com/media-plan",
                "reference_content": "媒介排期、预算拆分与 KPI 估算示例",
                "reference_value": "专项参考，不直接改变主评分",
                "include_in_scoring": False,
                "exclusion_reason": "专项分析默认不纳入主评分",
                "evidence_type": "媒介计划 / 案例摘录 / 公开研究",
                "notes": "模板示例",
            },
            input_name="media_schedule_budget",
        ),
        "questionnaire_design": AddonConfig(
            addon_id="questionnaire_design",
            sheet_name="问卷设计",
            title="问卷设计 - 专项 Add-on",
            subtitle="适合调研目标、问卷题目、选项、题型、逻辑跳转、变量编码与分析用途的结构化设计。默认作为专项分析，不自动改变主评分。",
            headers=[
                "题号",
                "模块",
                "题目",
                "题型",
                "选项/量表",
                "是否必答",
                "跳转/展示逻辑",
                "变量名",
                "分析用途",
                "质量控制",
                "证据可信度",
                "来源链接/本地ID",
                "是否纳入主评分",
                "备注",
            ],
            source_batch_prefix="ADADDON-SURVEY",
            summary_fields=("题目", "题型", "分析用途"),
            field_specs=(
                FieldSpec("题号", ("question_no", "qid", "题号"), "Q1"),
                FieldSpec("模块", ("module", "section", "模块"), "基础筛选"),
                FieldSpec("题目", ("question", "title", "题目"), "请填写题目"),
                FieldSpec("题型", ("question_type", "type", "题型"), "单选"),
                FieldSpec("选项/量表", ("options", "scale", "选项", "量表"), "请填写选项或量表"),
                FieldSpec("是否必答", ("required", "是否必答"), "Yes", lambda v: "Yes" if truthy(v) else "No"),
                FieldSpec("跳转/展示逻辑", ("logic", "skip_logic", "display_logic", "跳转逻辑", "展示逻辑"), ""),
                FieldSpec("变量名", ("variable_name", "variable", "变量名"), ""),
                FieldSpec("分析用途", ("analysis_use", "purpose", "分析用途"), "请填写分析用途"),
                FieldSpec("质量控制", ("quality_control", "qc", "质量控制"), ""),
                FieldSpec("证据可信度", ("evidence_confidence", "confidence", "证据可信度"), "medium"),
                FieldSpec("来源链接/本地ID", ("source_url", "source_id", "url", "链接", "本地ID"), ""),
                FieldSpec("是否纳入主评分", ("include_in_scoring", "是否纳入主评分"), "No", lambda v: "Yes" if truthy(v) else "No"),
                FieldSpec("备注", ("notes", "备注"), ""),
            ),
            template_item={
                "question_no": "Q1",
                "module": "人群筛选",
                "question": "过去 3 个月内，您是否购买或主动了解过该品类产品？",
                "question_type": "单选",
                "options": "A. 是；B. 否",
                "required": True,
                "logic": "选择否可结束或进入低意向样本分组",
                "variable_name": "category_recent_interest",
                "analysis_use": "识别有效目标样本与潜在人群差异",
                "quality_control": "加入时长、重复选项和注意力题控制",
                "evidence_confidence": "medium",
                "source_url": "https://example.com/survey-design",
                "include_in_scoring": False,
                "notes": "模板示例，可替换为真实调研题目。",
            },
            template_source={
                "source_type": "Research / Survey Design",
                "search_stage": "专项分析",
                "search_query": "问卷设计 消费者调研 题目 量表",
                "case_title": "问卷设计示例",
                "brand_or_org": "Example Research",
                "source_url_or_id": "https://example.com/survey-design",
                "reference_content": "问卷题目、变量编码与质量控制示例",
                "reference_value": "专项参考，不直接改变主评分",
                "include_in_scoring": False,
                "exclusion_reason": "专项分析默认不纳入主评分",
                "evidence_type": "调研方法 / 问卷模板 / 访谈整理",
                "notes": "模板示例",
            },
            input_name="questionnaire_design",
        ),
        "short_video_script_design": AddonConfig(
            addon_id="short_video_script_design",
            sheet_name="短视频脚本设计",
            title="短视频脚本设计 - 专项 Add-on",
            subtitle="适合短视频主题、分镜、口播、画面、字幕、互动引导、转化承接与拍摄备注的结构化脚本设计。默认作为专项分析，不自动改变主评分。",
            headers=[
                "视频编号",
                "视频主题",
                "目标人群",
                "时长",
                "镜头/段落",
                "画面设计",
                "口播/字幕",
                "情绪节奏",
                "产品/利益点",
                "互动/CTA",
                "拍摄与剪辑备注",
                "证据可信度",
                "来源链接/本地ID",
                "是否纳入主评分",
            ],
            source_batch_prefix="ADADDON-VIDEO",
            summary_fields=("视频主题", "口播/字幕", "互动/CTA"),
            field_specs=(
                FieldSpec("视频编号", ("video_no", "script_no", "视频编号"), "V1"),
                FieldSpec("视频主题", ("theme", "video_theme", "视频主题"), "请填写视频主题"),
                FieldSpec("目标人群", ("target_audience", "audience", "目标人群"), "请填写目标人群"),
                FieldSpec("时长", ("duration", "length", "时长"), "30s"),
                FieldSpec("镜头/段落", ("shot", "scene", "segment", "镜头", "段落"), "开场"),
                FieldSpec("画面设计", ("visual", "visual_design", "画面设计"), "请填写画面"),
                FieldSpec("口播/字幕", ("voiceover", "subtitle", "copy", "口播", "字幕"), "请填写口播或字幕"),
                FieldSpec("情绪节奏", ("emotional_rhythm", "rhythm", "情绪节奏"), "请填写节奏"),
                FieldSpec("产品/利益点", ("benefit", "product_point", "利益点", "产品"), "请填写利益点"),
                FieldSpec("互动/CTA", ("cta", "interaction", "互动", "CTA"), "请填写 CTA"),
                FieldSpec("拍摄与剪辑备注", ("production_notes", "editing_notes", "notes", "拍摄备注", "剪辑备注"), ""),
                FieldSpec("证据可信度", ("evidence_confidence", "confidence", "证据可信度"), "medium"),
                FieldSpec("来源链接/本地ID", ("source_url", "source_id", "url", "链接", "本地ID"), ""),
                FieldSpec("是否纳入主评分", ("include_in_scoring", "是否纳入主评分"), "No", lambda v: "Yes" if truthy(v) else "No"),
            ),
            template_item={
                "video_no": "V1",
                "theme": "痛点开场 + 解决方案演示",
                "target_audience": "高意向但仍在比较方案的用户",
                "duration": "30s",
                "shot": "0-3s 开场钩子；4-18s 场景演示；19-27s 利益点证明；28-30s CTA",
                "visual": "真实使用场景、前后对比、关键界面或产品特写",
                "voiceover": "你是不是也遇到过这个问题？用一个简单方法，把决策成本降下来。",
                "emotional_rhythm": "先共鸣，再给答案，最后制造行动理由",
                "benefit": "降低试错成本、提高效率、结果可验证",
                "cta": "评论区领取清单 / 点击了解活动详情",
                "production_notes": "开场 3 秒必须出现痛点和结果提示，字幕保持短句。",
                "evidence_confidence": "medium",
                "source_url": "https://example.com/short-video-script",
                "include_in_scoring": False,
            },
            template_source={
                "source_type": "Content / Short Video Research",
                "search_stage": "专项分析",
                "search_query": "短视频脚本 分镜 口播 CTA",
                "case_title": "短视频脚本示例",
                "brand_or_org": "Example Research",
                "source_url_or_id": "https://example.com/short-video-script",
                "reference_content": "短视频主题、分镜、口播和 CTA 示例",
                "reference_value": "专项参考，不直接改变主评分",
                "include_in_scoring": False,
                "exclusion_reason": "专项分析默认不纳入主评分",
                "evidence_type": "内容案例 / 脚本模板 / 平台观察",
                "notes": "模板示例",
            },
            input_name="short_video_script_design",
        ),
    }


def normalize_source_record(
    record: dict[str, Any],
    config: AddonConfig,
    index: int,
    item_row: dict[str, str] | None = None,
    search_batch: str | None = None,
) -> list[str]:
    source_url = first_value(record, ("source_url", "source_url_or_id", "url", "链接", "本地ID", "source"))
    brand = first_value(record, ("brand_or_org", "brand", "org", "organization", "品牌", "组织", "竞品品牌"), "")
    title = first_value(record, ("case_title", "title", "name", "页面标题", "案例名称", "项目名称"), "")
    query = first_value(record, ("search_query", "query", "检索词", "关键词"), "")
    source_type = first_value(record, ("source_type", "type", "来源类型"), "Web / Research")
    stage = first_value(record, ("search_stage", "stage", "检索阶段"), "专项分析")
    reference_content = first_value(record, ("reference_content", "summary", "参考内容", "可参考内容"), "")
    if not reference_content and item_row:
        reference_content = "；".join(item_row.get(header, "") for header in config.summary_fields if item_row.get(header))
    if not reference_content:
        reference_content = compact_text(first_value(record, ("notes", "备注", "summary"), "专项分析参考"))
    return [
        f"{search_batch or config.source_batch_prefix}-{index:02d}",
        source_type,
        stage,
        query,
        title,
        brand,
        source_url,
        first_value(record, ("source_domain", "domain", "来源域名", "来源域名/本地库"), domain_from_url(source_url)),
        reference_content,
        config.sheet_name,
        first_value(record, ("reference_value", "参考价值"), "专项参考，不直接改变主评分"),
        "Yes" if truthy(record.get("include_in_scoring", record.get("是否纳入评分"))) else "No",
        first_value(record, ("exclusion_reason", "排除原因"), "专项分析默认不纳入主评分"),
        first_value(record, ("evidence_type", "证据类型"), "文本资料 / 网页 / 截图"),
        first_value(record, ("notes", "备注"), ""),
    ]


def normalize_item_row(record: dict[str, Any], config: AddonConfig) -> list[str]:
    row: list[str] = []
    for field in config.field_specs:
        value = first_value(record, field.keys, field.default)
        if field.transform is not None:
            value = field.transform(value)
        row.append(value)
    return row


def read_records(path: Path) -> dict[str, list[dict[str, Any]]]:
    suffix = path.suffix.lower()
    if suffix == ".json":
        data = json.loads(path.read_text(encoding="utf-8"))
        if isinstance(data, list):
            return {"items": [item for item in data if isinstance(item, dict)]}
        if isinstance(data, dict):
            items = data.get("items") or data.get("rows") or data.get("records") or data.get("analysis") or []
            sources = data.get("sources") or data.get("references") or data.get("source_rows") or []
            if not isinstance(items, list):
                items = []
            if not isinstance(sources, list):
                sources = []
            return {
                "items": [item for item in items if isinstance(item, dict)],
                "sources": [item for item in sources if isinstance(item, dict)],
            }
        raise ValueError("JSON input must be a list or a dict with items/sources arrays.")
    if suffix == ".csv":
        with path.open("r", encoding="utf-8-sig", newline="") as handle:
            return {"items": [row for row in csv.DictReader(handle)]}
    raise ValueError("Input must be .json or .csv.")


def write_template(path: Path, config: AddonConfig) -> None:
    payload = {
        "addon": config.addon_id,
        "sheet_name": config.sheet_name,
        "proposal": {
            "name": "用户策划案名称",
            "owner": "用户品牌/公司",
            "industry": "行业",
        },
        "scope": {
            "search_query": config.template_source.get("search_query", ""),
            "sources": [config.template_source],
        },
        "items": [config.template_item],
        "sources": [config.template_source],
    }
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def ensure_addon_sheet(wb: Workbook, config: AddonConfig, replace: bool) -> Any:
    if config.sheet_name in wb.sheetnames:
        if not replace:
            raise ValueError(f"Workbook already has `{config.sheet_name}`. Use --replace to overwrite it.")
        del wb[config.sheet_name]
    ws = wb.create_sheet(config.sheet_name)
    style_title(ws, len(config.headers), config.title, config.subtitle)
    ws.append([])
    ws.append(config.headers)
    style_header(ws, 4, len(config.headers))
    return ws


def append_addon_rows(ws: Any, config: AddonConfig, items: list[dict[str, Any]]) -> int:
    start_row = ws.max_row + 1
    for record in items:
        ws.append(normalize_item_row(record, config))
    if ws.max_row >= 4:
        ws.freeze_panes = "A5"
        ws.auto_filter.ref = f"A4:{get_column_letter(len(config.headers))}{ws.max_row}"
    style_body(ws)
    autosize(ws)
    return max(0, ws.max_row - start_row + 1)


def ensure_source_sheet(wb: Workbook, config: AddonConfig) -> Any:
    if "可参考案例" in wb.sheetnames:
        return wb["可参考案例"]
    ws = wb.create_sheet("可参考案例")
    style_title(
        ws,
        len(SOURCE_HEADERS),
        "可参考案例 - 专项分析来源记录",
        "记录本次 Add-on 使用的公开网页、研究材料、截图或本地来源，并保持主评分边界清晰。",
    )
    ws.append([])
    ws.append(SOURCE_HEADERS)
    style_header(ws, 4, len(SOURCE_HEADERS))
    return ws


def find_header_row(ws: Any) -> int | None:
    markers = ["来源链接", "本地id", "案例名称", "页面标题", "品牌", "组织", "可参考内容"]
    for row in range(1, min(ws.max_row, 20) + 1):
        values = [scalar(ws.cell(row=row, column=col).value).lower() for col in range(1, ws.max_column + 1)]
        joined = "|".join(values)
        if sum(1 for marker in markers if marker in joined) >= 2:
            return row
    return None


def append_source_rows(
    ws: Any,
    config: AddonConfig,
    sources: list[dict[str, Any]],
    items: list[dict[str, Any]],
    search_batch: str | None = None,
) -> int:
    header_row = find_header_row(ws)
    if header_row is None:
        if ws.max_row:
            ws.append([])
        ws.append(SOURCE_HEADERS)
        header_row = ws.max_row
        style_header(ws, header_row, len(SOURCE_HEADERS))

    item_lookup = []
    for item in items:
        item_lookup.append({field.header: normalize_item_row(item, config)[index] for index, field in enumerate(config.field_specs)})

    appended = 0
    start_row = ws.max_row + 1
    source_records = sources or items
    next_row = ws.max_row + 1
    for index, record in enumerate(source_records, start=1):
        item_row = item_lookup[index - 1] if index - 1 < len(item_lookup) else None
        row = normalize_source_record(record, config, index, item_row, search_batch=search_batch)
        for col, value in enumerate(row, start=1):
            ws.cell(row=next_row, column=col, value=value)
        next_row += 1
        appended += 1
    if ws.max_row >= start_row:
        style_body(ws)
        autosize(ws)
    return appended


def build_standalone_workbook(output_dir: Path, config: AddonConfig, items: list[dict[str, Any]], sources: list[dict[str, Any]]) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    workbook_path = output_dir / f"{config.addon_id}.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = config.sheet_name
    style_title(ws, len(config.headers), config.title, config.subtitle)
    ws.append([])
    ws.append(config.headers)
    style_header(ws, 4, len(config.headers))
    for record in items:
        ws.append(normalize_item_row(record, config))
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:{get_column_letter(len(config.headers))}{ws.max_row}"
    style_body(ws)
    autosize(ws)

    source_ws = wb.create_sheet("可参考案例")
    style_title(
        source_ws,
        len(SOURCE_HEADERS),
        "可参考案例 - 专项分析来源记录",
        "记录本次 Add-on 使用的公开网页、研究材料、截图或本地来源，并保持主评分边界清晰。",
    )
    source_ws.append([])
    source_ws.append(SOURCE_HEADERS)
    style_header(source_ws, 4, len(SOURCE_HEADERS))
    source_records = sources or items
    for index, record in enumerate(source_records, start=1):
        item_row = {field.header: normalize_item_row(items[min(index - 1, len(items) - 1)], config)[idx] for idx, field in enumerate(config.field_specs)} if items else None
        source_ws.append(normalize_source_record(record, config, index, item_row))
    source_ws.freeze_panes = "A5"
    source_ws.auto_filter.ref = f"A4:{get_column_letter(len(SOURCE_HEADERS))}{source_ws.max_row}"
    style_body(source_ws)
    autosize(source_ws)

    wb.save(workbook_path)
    manifest = {
        "addon": config.addon_id,
        "sheet_name": config.sheet_name,
        "workbook": str(workbook_path),
        "items_written": len(items),
        "source_rows_written": len(source_records),
    }
    (output_dir / f"{config.addon_id}_manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    return workbook_path


def apply_to_report(report_xlsx: Path, config: AddonConfig, items: list[dict[str, Any]], sources: list[dict[str, Any]], out: Path, replace: bool, no_evidence_sync: bool, search_batch: str) -> dict[str, Any]:
    if not report_xlsx.is_file():
        raise FileNotFoundError(f"Report workbook not found: {report_xlsx}")
    if out != report_xlsx:
        out.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(report_xlsx, out)
    wb = openpyxl.load_workbook(out)
    addon_ws = ensure_addon_sheet(wb, config, replace=replace)
    appended_items = append_addon_rows(addon_ws, config, items)
    evidence_rows = 0
    if not no_evidence_sync:
        evidence_ws = ensure_source_sheet(wb, config)
        evidence_rows = append_source_rows(evidence_ws, config, sources, items, search_batch=search_batch)
    wb.save(out)
    return {
        "output": str(out),
        "addon_sheet": config.sheet_name,
        "items": appended_items,
        "evidence_rows_appended": evidence_rows,
        "main_score_changed": any(truthy(item.get("include_in_scoring", item.get("是否纳入主评分"))) for item in items),
        "search_batch": search_batch,
    }


def parse_args(config: AddonConfig) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=f"Build or append the {config.sheet_name} add-on workbook.")
    parser.add_argument("report_xlsx", nargs="?", help="Existing AdPlan Auditor workbook.")
    parser.add_argument("--input", "-i", help="Structured JSON or CSV input.")
    parser.add_argument("--out", "-o", help="Output workbook path. Defaults to overwriting report_xlsx or <output-dir>/<addon_id>.xlsx.")
    parser.add_argument("--output-dir", help="Build a standalone workbook in this folder when no report workbook is supplied.")
    parser.add_argument("--template", help="Write an input JSON template and exit.")
    parser.add_argument("--replace", action="store_true", default=True, help=f"Replace existing {config.sheet_name} sheet.")
    parser.add_argument("--no-replace", dest="replace", action="store_false", help=f"Fail if {config.sheet_name} already exists.")
    parser.add_argument("--no-evidence-sync", action="store_true", help="Do not append sources to 可参考案例.")
    parser.add_argument("--search-batch", default=config.source_batch_prefix, help="Prefix for appended 可参考案例 rows.")
    return parser.parse_args()


def run(config: AddonConfig) -> int:
    args = parse_args(config)
    if args.template:
        write_template(Path(args.template).expanduser().resolve(), config)
        print(json.dumps({"ok": True, "template": str(Path(args.template).expanduser().resolve())}, ensure_ascii=False, indent=2))
        return 0

    if not args.input:
        print("--input is required unless --template is used.", file=sys.stderr)
        return 2

    input_path = Path(args.input).expanduser().resolve()
    if not input_path.is_file():
        print(f"Input file not found: {input_path}", file=sys.stderr)
        return 2

    try:
        payload = read_records(input_path)
    except Exception as exc:
        print(str(exc), file=sys.stderr)
        return 2

    items = payload.get("items", [])
    sources = payload.get("sources", [])
    if not items:
        print("No analysis items found in input.", file=sys.stderr)
        return 1

    if args.report_xlsx:
        report = Path(args.report_xlsx).expanduser().resolve()
        out = Path(args.out).expanduser().resolve() if args.out else report
        try:
            result = apply_to_report(report, config, items, sources, out, replace=args.replace, no_evidence_sync=args.no_evidence_sync, search_batch=args.search_batch)
        except Exception as exc:
            print(str(exc), file=sys.stderr)
            return 1
        print(json.dumps({"ok": True, **result}, ensure_ascii=False, indent=2))
        return 0

    if not args.output_dir:
        print("Provide report_xlsx or --output-dir.", file=sys.stderr)
        return 2

    out_dir = Path(args.output_dir).expanduser().resolve()
    try:
        workbook_path = build_standalone_workbook(out_dir, config, items, sources)
    except Exception as exc:
        print(str(exc), file=sys.stderr)
        return 1
    print(
        json.dumps(
            {
                "ok": True,
                "output_dir": str(out_dir),
                "workbook": str(workbook_path),
                "addon_sheet": config.sheet_name,
                "items": len(items),
                "source_rows": len(sources or items),
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0
