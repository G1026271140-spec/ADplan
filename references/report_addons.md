# Report Add-ons

Report Add-ons are optional worksheets added to the default AdPlan Auditor workbook when the user asks for a concrete专项分析. They do not replace the default three-sheet report.

In the A/B/C routing model, Add-ons are primarily Flow B outputs. They may also be produced in Flow C when the user explicitly requests only a custom Add-on or a non-standard combination.

Use `references/report_addon_registry.md` as the routing registry for all planned Add-ons. Before offering or running a linked external Skill, run `python scripts/check_addon_skill_availability.py` to verify that the local Skill folder, project integration, or required assets are available.

Default sheets remain:

1. `策划参考值评估`
2. `可参考案例`
3. `创意修改建议`

Add-ons run only after the user provides an auditable proposal or after a report already exists. Do not run add-ons during onboarding.

Flow B required confirmation prompt:

```text
检测到您在默认报告之外还希望增加专项分析，建议进入 B 半固定流程。此类追加内容会生成新的工作表附在分析报告之后，是否需要进行追加专项分析？
```

## General Rules

- Trigger an Add-on only when the user explicitly asks for a focused analysis, such as竞品分析、文案优化、视觉方向、渠道投放、创意机制诊断、SHIFT/ROTATE分析 or评分模型说明.
- Also treat `还能生成点别的什么吗` or similar follow-up questions as B flow candidates and explain available Add-ons.
- When the user asks what can be added, summarize the stable registry categories instead of exposing every internal Skill name.
- Add-on findings may update or inform `创意修改建议`, but they do not change the main score by default.
- After any Add-on generation finishes, immediately enter the preview confirmation page.
- If the user asks to include an Add-on in scoring, record the changed scoring口径 in the workbook.
- All URLs, local sources, screenshots, or extracted materials used by the Add-on must be logged in `可参考案例` or in the Add-on sheet's own source columns.
- Same-company and same-brand materials remain excluded from score calculation unless the user explicitly asks otherwise.

## Add-on 1: 竞品广告分析

Use this Add-on when the user says the competitor analysis is weak or asks for竞品广告、广告库、竞品投放、平台广告素材、竞品文案、竞品视觉 or similar专项分析.

External skill:

```text
competitive-ads-extractor
```

Workbook sheet:

```text
竞品广告分析
```

Recommended command after the external skill has produced structured JSON or CSV:

```powershell
python scripts/apply_competitive_ads_addon.py <report.xlsx> --input <competitive_ads.json>
```

To create a JSON input template:

```powershell
python scripts/apply_competitive_ads_addon.py --template outputs/competitive_ads_addon_template.json
```

The Add-on script:

- Adds or replaces the `竞品广告分析` sheet.
- Records competitor brand, platform, ad title, source URL, messaging, audience, pain point, visual direction, activity mechanic, similarity, differentiation gap, reference direction, and copy-risk notes.
- Appends sources to `可参考案例` unless `--no-evidence-sync` is used.
- Defaults `是否纳入主评分` to `No`.

Expected input fields can be English or Chinese. Common fields include:

| Field | Meaning |
| --- | --- |
| `competitor_brand` / `竞品品牌` | Competitor or benchmark brand |
| `platform` / `平台` | Ad platform or channel |
| `ad_title` / `广告或案例标题` | Ad or case title |
| `source_url` / `来源链接` | Public URL or ad-library URL |
| `headline` | Ad headline |
| `body_copy` | Ad body copy summary |
| `cta` | Call to action |
| `core_value_prop` / `核心卖点` | Main selling point |
| `target_audience` / `目标人群` | Audience |
| `pain_point` / `痛点/需求` | Pain point or demand |
| `visual_direction` / `视觉方向` | Visual or creative pattern |
| `activity_mechanism` / `活动机制` | Offer, interaction, or campaign mechanic |
| `similarity_to_proposal` / `与本案相似点` | Similarity to the user's proposal |
| `differentiation_gap` / `与本案差异点` | Gap or difference |
| `recommended_reference` / `可借鉴方向` | Transferable learning |
| `do_not_copy` / `不建议照搬的元素` | Elements that must not be copied |
| `evidence_confidence` / `证据可信度` | High / medium / low confidence |
| `screenshot_path` / `素材截图/文件` | Local screenshot or asset path |
| `include_in_scoring` / `是否纳入主评分` | Defaults to false |

## Scoring Boundary

By default, `竞品广告分析` is a diagnostic extension. It can strengthen the recommendations in `创意修改建议`, but the existing `策划参考值` remains unchanged. In short: 默认不改变主评分.

If the user says "把竞品分析纳入评分" or equivalent, then:

1. Mark the Add-on rows with `是否纳入主评分 = Yes`.
2. Recalculate the affected main modules.
3. Add a note in `策划参考值评估` explaining that the scoring口径 has been expanded.
4. Keep all evidence traceable in `可参考案例`.

## Implemented Research Worksheet Add-ons

The following text-analysis Add-ons are implemented as Excel worksheet scripts. Most accept structured JSON or CSV from the main AdPlan Auditor analysis process, `content-research-writer`, manual research notes, or another upstream tool. `creative_mechanism_diagnosis` can also infer its rows directly from the existing report workbook. Each script can either append its worksheet to an existing report workbook or build a standalone previewable workbook with `--output-dir`.

The first eight structured-input worksheet scripts:

- Add or replace the named Add-on worksheet.
- Append sources to `可参考案例` unless `--no-evidence-sync` is used.
- Default `是否纳入主评分` to `No`; they do not automatically change the base score.
- Support `--template <path>` to write an example JSON input file.
- Support `--input <json_or_csv>`, `--out <xlsx>`, `--output-dir <folder>`, `--replace`, `--no-replace`, and `--search-batch`.

The `creative_mechanism_diagnosis` Add-on is report-inference-first: it can read the existing workbook directly and append the `创意机制诊断` sheet without needing a structured JSON file. It also supports optional `--input`, `--out`, and `--output-dir` for custom or standalone use.

Commands:

```powershell
python scripts/apply_market_environment_addon.py <report.xlsx> --input <market_environment.json>
python scripts/apply_competitor_brand_product_addon.py <report.xlsx> --input <competitor_brand_product.json>
python scripts/apply_consumer_insight_profile_addon.py <report.xlsx> --input <consumer_insight_profile.json>
python scripts/apply_concept_goal_summary_addon.py <report.xlsx> --input <concept_goal_summary.json>
python scripts/apply_strategy_stage_plan_addon.py <report.xlsx> --input <strategy_stage_plan.json>
python scripts/apply_media_schedule_budget_addon.py <report.xlsx> --input <media_schedule_budget.json>
python scripts/apply_questionnaire_design_addon.py <report.xlsx> --input <questionnaire_design.json>
python scripts/apply_short_video_script_design_addon.py <report.xlsx> --input <short_video_script_design.json>
python scripts/apply_creative_mechanism_diagnosis_addon.py <report.xlsx>
```

Standalone previewable workbook example:

```powershell
python scripts/apply_market_environment_addon.py --input <market_environment.json> --output-dir outputs/market_environment_addon
python scripts/preview_server.py outputs/market_environment_addon --report outputs/market_environment_addon/market_environment_analysis.xlsx --module-order report,design,ppt --background
```

Implemented worksheet names:

| Add-on ID | Script | Worksheet |
| --- | --- | --- |
| `market_environment_analysis` | `scripts/apply_market_environment_addon.py` | `市场环境与机会分析` |
| `competitor_brand_product_analysis` | `scripts/apply_competitor_brand_product_addon.py` | `竞品品牌与产品分析` |
| `consumer_insight_profile` | `scripts/apply_consumer_insight_profile_addon.py` | `消费者洞察与用户画像` |
| `concept_goal_summary` | `scripts/apply_concept_goal_summary_addon.py` | `痛点概念与营销目标` |
| `strategy_stage_plan` | `scripts/apply_strategy_stage_plan_addon.py` | `策略推导与阶段规划` |
| `media_schedule_budget` | `scripts/apply_media_schedule_budget_addon.py` | `媒介排期与预算` |
| `questionnaire_design` | `scripts/apply_questionnaire_design_addon.py` | `问卷设计` |
| `short_video_script_design` | `scripts/apply_short_video_script_design_addon.py` | `短视频脚本设计` |
| `creative_mechanism_diagnosis` | `scripts/apply_creative_mechanism_diagnosis_addon.py` | `创意机制诊断` |
| `report_to_ppt_reference` | `scripts/build_report_to_ppt_reference_addon.py` | `报告转PPT设计参考` |
| `addon_to_ppt_reference` | `scripts/build_addon_to_ppt_reference_addon.py` | `专项分析转PPT参考` |
| `design_images_to_ppt_reference` | `scripts/build_design_images_to_ppt_reference_addon.py` | `创意图整理成PPT参考` |
