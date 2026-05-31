#!/usr/bin/env python3
"""Theme-specific prompt profiles for specialized creative-design Add-ons."""
from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class SpecializedDesignProfile:
    profile_id: str
    addon_name: str
    worksheet_title: str
    design_topic: str
    philosophy_name: str
    canvas_brief: str
    visual_direction: str
    color_material: str
    composition: str
    text_rule: str
    do_not_copy: str
    image_prompt: str
    image_basename: str


COMMON_SAFETY = (
    "Use an original fictional brand system. Do not include real logos, existing brand names, copied slogans, "
    "trademarked characters, protected packaging, copied layouts, watermarks, or legible promotional copy."
)


PROFILES = {
    "ip_character_design_reference": SpecializedDesignProfile(
        profile_id="ip_character_design_reference",
        addon_name="IP形象设计参考图",
        worksheet_title="IP形象设计参考图BRIEF汇总",
        design_topic="原创品牌 IP 形象设计参考",
        philosophy_name="Friendly Modular Companion",
        canvas_brief=(
            "Create an original brand-character reference sheet, not a finished trademark asset. The character must "
            "have a clear silhouette, a simple emotional role, and a modular construction that can extend into poses, "
            "expressions, stickers, packaging accents, and small spatial installations. Show the logic of the character "
            "through a restrained concept sheet: hero pose, front/side/back turnarounds, expression variations, gesture "
            "studies, and a few material notes. Keep the anatomy and accessories easy to reproduce across media. "
            + COMMON_SAFETY
        ),
        visual_direction="角色设定参考板：主形象、三视图、表情组、动作组、材质与延展提示。",
        color_material="使用可控的 3-5 色原创配色；材质适配平面印刷、软胶摆件、毛绒与空间装置。",
        composition="角色主姿态作为视觉中心，周边排列三视图、表情、动作与局部材质放大。",
        text_rule="只允许极少量中性微标签；不生成真实品牌名、口号或大段可读文字。",
        do_not_copy="不得模仿现有品牌吉祥物、动漫角色、游戏角色、潮玩轮廓、标志性服装或受保护配色。",
        image_prompt=(
            "Original fictional brand mascot character design reference sheet, friendly modular companion, clear unique "
            "silhouette, hero pose, front side back turnarounds, six expression studies, four gesture variations, small "
            "material callouts for vinyl toy plush sticker and retail display adaptation, controlled 3-to-5 color palette, "
            "professional character bible layout, clean white studio background, premium commercial concept art, "
            "highly reproducible design, no scenery overload. " + COMMON_SAFETY
        ),
        image_basename="设计参考_原创品牌_Add-on_IP形象设计参考图",
    ),
    "key_visual_design_reference": SpecializedDesignProfile(
        profile_id="key_visual_design_reference",
        addon_name="平面广告_KV_海报设计参考图",
        worksheet_title="平面广告KV海报BRIEF汇总",
        design_topic="原创平面广告 / KV / 海报设计参考",
        philosophy_name="Focused Campaign Signal",
        canvas_brief=(
            "Create an original campaign key-visual reference, designed for fast recognition across poster, social feed, "
            "and outdoor adaptation. Use one dominant visual idea, a disciplined hierarchy, a stable safe area, and enough "
            "negative space for later copy placement. Show a presentation-ready hero poster with two small format "
            "adaptation thumbnails. The generated image should demonstrate composition and art direction without relying "
            "on readable copy. " + COMMON_SAFETY
        ),
        visual_direction="主 KV 海报参考板：核心视觉、留白区、竖版与方形适配缩略图、材质与灯光说明。",
        color_material="使用原创多色层次，控制主色、辅助色和强调色比例；根据主题选择摄影或高完成度插画质感。",
        composition="单一视觉锚点，明确标题安全区、产品或概念焦点、CTA 预留区，并展示跨尺寸适配。",
        text_rule="以无文字或占位块表达信息层级；不生成真实品牌文案、口号或伪造小字。",
        do_not_copy="不得照搬现有海报构图、品牌主视觉、摄影风格组合、口号、Logo、包装或活动版式。",
        image_prompt=(
            "Original fictional campaign key visual poster design reference board, one dominant memorable visual idea, "
            "premium commercial art direction, strong visual hierarchy, spacious copy-safe zones, hero portrait poster "
            "plus two small square and vertical adaptation thumbnails, sophisticated lighting, refined material details, "
            "balanced multicolor palette, clean presentation-ready layout, placeholder blocks only, no readable marketing "
            "copy. " + COMMON_SAFETY
        ),
        image_basename="设计参考_原创品牌_Add-on_平面广告KV海报设计参考图",
    ),
    "merchandise_design_reference": SpecializedDesignProfile(
        profile_id="merchandise_design_reference",
        addon_name="周边产品设计参考图",
        worksheet_title="周边产品设计参考图BRIEF汇总",
        design_topic="原创周边产品系列设计参考",
        philosophy_name="Useful Collectible System",
        canvas_brief=(
            "Create an original merchandise-system reference board that treats every object as both useful and collectible. "
            "Show a coherent small family of products with clear scale, finish, production logic, and packaging relationship. "
            "Prioritize realistic objects suitable for sampling: tote bag, cup or bottle, badge or sticker set, desk object, "
            "and one hero collectible. Keep graphics generic and original so the board can guide later branded development. "
            + COMMON_SAFETY
        ),
        visual_direction="周边产品系列参考板：主周边、实用物料、桌面小物、贴纸徽章、包装与材质细节。",
        color_material="展示布料、软胶、金属、纸张、磨砂塑料等可落地材质，并保持系列化原创配色。",
        composition="使用产品家族陈列，标明尺度关系；主产品居中，其余物件以整齐网格和材质切片辅助。",
        text_rule="仅使用无语义图形、色块和中性占位符；避免任何可读品牌文案。",
        do_not_copy="不得复制现有联名商品、潮玩、包装结构、品牌图形、IP 角色或标志性产品外观。",
        image_prompt=(
            "Original fictional campaign merchandise collection design reference board, practical collectible system, "
            "hero collectible object, tote bag, reusable cup, desk accessory, badge and sticker set, compact packaging, "
            "realistic manufacturable materials including fabric soft-touch vinyl metal paper and frosted plastic, coherent "
            "original multicolor identity, clean product-family layout, scale relationships, material close-ups, premium "
            "industrial design presentation, neutral graphic placeholders only. " + COMMON_SAFETY
        ),
        image_basename="设计参考_原创品牌_Add-on_周边产品设计参考图",
    ),
    "retail_terminal_design_reference": SpecializedDesignProfile(
        profile_id="retail_terminal_design_reference",
        addon_name="终端店面_快闪_展陈设计参考图",
        worksheet_title="终端店面快闪展陈BRIEF汇总",
        design_topic="原创终端店面 / 快闪 / 展陈设计参考",
        philosophy_name="Navigable Brand Moment",
        canvas_brief=(
            "Create an original retail-terminal and pop-up exhibition reference board. The space should communicate a "
            "clear customer journey: attraction from a distance, entry threshold, hero display, interaction or trial, "
            "conversion counter, and a photo-friendly memory point. Show one believable perspective view plus a small "
            "plan diagram and material details. Keep circulation, visibility, modular fabrication, and operational needs "
            "clear. " + COMMON_SAFETY
        ),
        visual_direction="空间设计参考板：主透视图、平面动线、门头识别、展陈模块、互动点、收银或转化承接点。",
        color_material="使用可搭建的模块化材料：金属框架、板材、织物、半透明亚克力、灯箱和可替换图形面板。",
        composition="主透视图占据大面积，辅以俯视动线图、模块拆解和材质样本；强调入口到转化点的完整路径。",
        text_rule="使用无语义占位 signage；不得生成真实门店 Logo、品牌名、活动口号或不可读长文本。",
        do_not_copy="不得复制现有品牌店装、快闪主题、门头结构、活动装置、空间动线或标志性陈列语言。",
        image_prompt=(
            "Original fictional retail pop-up and exhibition design reference board, believable modular buildable space, "
            "large hero perspective view, small top-down customer journey plan, entrance threshold, modular hero display, "
            "interaction trial point, conversion counter, photo-friendly memory point, operational circulation clarity, "
            "metal frame plywood textile translucent acrylic lightbox and replaceable graphic panels, premium spatial "
            "design presentation, neutral signage placeholders only. " + COMMON_SAFETY
        ),
        image_basename="设计参考_原创品牌_Add-on_终端店面快闪展陈设计参考图",
    ),
}

