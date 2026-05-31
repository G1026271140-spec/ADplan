# A/B/C Flow Routing Policy

AdPlan Auditor has three mutually exclusive flows for each single user request cycle. Detect the likely flow from the user's behavior, explain the flow briefly, and ask for confirmation when entering B or C.

## Flow A: A 固定流程

Use A when:

- The user is new or appears unfamiliar with the project.
- The user has no clear custom request.
- The user uploads/provides a proposal and asks for general evaluation.
- The user starts from onboarding.

Flow A steps:

1. Parse the user file or text.
2. Search cases.
   - If local MCP is available, use local cases and public web sources in the default balanced mode.
   - If the new user has not installed or enabled the local MCP database, use web search only and record the limitation.
3. Generate the default strategy/reference report as an Excel workbook.
4. After the report is complete, ask:

```text
当前已经生成策划参考报告，仍可继续进行创意设计参考图和 PPT 设计参考，是否需要？
```

5. If the user needs either optional branch, generate the requested creative design reference images and/or PPT design reference.
6. If the user does not need optional branches, go directly to preview confirmation.
7. When all requested A outputs are complete, start the preview confirmation page.

## Flow B: B 半固定流程

Use B when the user has already completed or has access to a default report and wants additional strategy-report content.

Typical B triggers:

- `市场环境与机会分析`
- `行业趋势 / 宏观环境 / PEST / SWOT`
- `竞品品牌与产品分析`
- `消费者洞察 / 用户画像 / 目标人群`
- `痛点概念 / 营销目标`
- `策略推导 / 阶段规划 / 活动阶段`
- `创意设计 / 设计参考图 / KV / 海报 / 快闪 / 物料视觉方向`
- `创意机制诊断 / SHIFT分析 / ROTATE分析 / 整体创意机制说明`

- `竞品分析不够`
- `还能生成点别的什么吗`
- `报告里还能加什么`
- `补充竞品广告分析`
- `追加一个专项分析`
- Multiple new report-extension requests in one message

Required B confirmation prompt:

```text
检测到您在默认报告之外还希望增加专项分析，建议进入 B 半固定流程。此类追加内容会生成新的工作表附在分析报告之后，是否需要进行追加专项分析？
```

If the user confirms:

1. Identify one or more Add-on needs.
2. Run the matching Add-on workflow(s).
3. Append one worksheet per Add-on or per clearly separate requested analysis to the strategy report.
4. Sync Add-on evidence into `可参考案例` when relevant.
5. After generation is complete, immediately enter the preview confirmation page.

If the user declines, open the preview confirmation page for the current available outputs.

Before running a linked external Skill in B, consult `references/report_addon_registry.md` and run `python scripts/check_addon_skill_availability.py`. Future Add-ons may produce workbook sheets, design-image modules, or PPT modules; choose the preview module order from the registry output type.

Current Add-ons:

- `竞品广告分析`

Additional implemented B-flow Add-ons:

- `市场环境与机会分析`
- `竞品品牌与产品分析`
- `消费者洞察与用户画像`
- `痛点概念与营销目标`
- `策略推导与阶段规划`
- `媒介排期与预算`
- `问卷设计`
- `短视频脚本设计`
- `创意机制诊断`
- `报告转PPT设计参考`
- `专项分析转PPT参考`
- `创意图整理成PPT参考`

Implemented Excel Add-on routing:

| User need | Add-on ID | Worksheet | Script |
| --- | --- | --- | --- |
| 市场环境、行业趋势、宏观环境、PEST、SWOT、机会点 | `market_environment_analysis` | `市场环境与机会分析` | `python scripts/apply_market_environment_addon.py <report.xlsx> --input <market_environment.json>` |
| 竞品品牌、竞品产品、竞品公司、相似概念、卖点差异 | `competitor_brand_product_analysis` | `竞品品牌与产品分析` | `python scripts/apply_competitor_brand_product_addon.py <report.xlsx> --input <competitor_brand_product.json>` |
| 消费者洞察、用户画像、目标人群、消费动机、痛点场景 | `consumer_insight_profile` | `消费者洞察与用户画像` | `python scripts/apply_consumer_insight_profile_addon.py <report.xlsx> --input <consumer_insight_profile.json>` |
| 痛点定义、传播概念、营销目标、核心传播句、KPI | `concept_goal_summary` | `痛点概念与营销目标` | `python scripts/apply_concept_goal_summary_addon.py <report.xlsx> --input <concept_goal_summary.json>` |
| 策略推导、阶段规划、活动阶段、执行节奏、关键动作 | `strategy_stage_plan` | `策略推导与阶段规划` | `python scripts/apply_strategy_stage_plan_addon.py <report.xlsx> --input <strategy_stage_plan.json>` |
| 媒介排期、媒介预算、投放节奏、预算拆分 | `media_schedule_budget` | `媒介排期与预算` | `python scripts/apply_media_schedule_budget_addon.py <report.xlsx> --input <media_schedule_budget.json>` |
| 调查问卷、问卷题目、调研设计、变量编码 | `questionnaire_design` | `问卷设计` | `python scripts/apply_questionnaire_design_addon.py <report.xlsx> --input <questionnaire_design.json>` |
| 短视频脚本、分镜、口播、视频创意、CTA | `short_video_script_design` | `短视频脚本设计` | `python scripts/apply_short_video_script_design_addon.py <report.xlsx> --input <short_video_script_design.json>` |
| 创意机制诊断、SHIFT分析、ROTATE分析、整体创意机制说明、差异化改造路线 | `creative_mechanism_diagnosis` | `创意机制诊断` | `python scripts/apply_creative_mechanism_diagnosis_addon.py <report.xlsx>` |
| 报告转PPT、PPT设计参考、将策略报告整理成PPT | `report_to_ppt_reference` | `PPT设计参考` | `python scripts/build_report_to_ppt_reference_addon.py <report_or_input> --out-dir <output_folder>` |
| 专项分析转PPT、竞品分析转PPT、专项整理成PPT | `addon_to_ppt_reference` | `专项分析PPT参考` | `python scripts/build_addon_to_ppt_reference_addon.py <addon_or_input> --out-dir <output_folder>` |
| 创意图整理成PPT、参考图做PPT、图片做成PPT | `design_images_to_ppt_reference` | `创意图PPT参考` | `python scripts/build_design_images_to_ppt_reference_addon.py <design_dir> --out-dir <output_folder>` |
For structured research worksheet Add-ons, first synthesize compact JSON or CSV from the existing report, compact proposal, search notes, or upstream research skill output. `creative_mechanism_diagnosis` can infer rows directly from the report workbook, with optional JSON input for manual overrides. Add-ons keep `是否纳入主评分 = No` unless the user explicitly asks to expand the scoring scope.

Future Add-ons may be added gradually. B must support multiple Add-ons in one request by dynamically adding worksheets.

The planned Add-on list lives in `references/report_addon_registry.md`.

## Implemented Design Add-on

- `creative_design_addon`
- `ip_character_design_reference`
- `key_visual_design_reference`
- `merchandise_design_reference`
- `retail_terminal_design_reference`

Use this Add-on when the user asks for creative design reference images, visual brief, design BRIEF, KV/poster/pop-up/material visual direction, or when a custom C flow explicitly wants an Excel-previewable creative design brief plus generated images.

Focused IP character, KV/poster, merchandise, and retail terminal/pop-up/exhibition requests route through the matching parameterized Creative Design Add-on script registered in `references/report_addon_registry.md`.

Default workflow:

1. Use `canvas-design` to create a visual philosophy / design brief.
2. Use `image-generation-sh-imgref-gpt-image-2` to generate and download images.
3. Write `创意设计BRIEF汇总` as an Excel worksheet and save generated images in the same output folder.
4. Open preview confirmation with both modules:

```powershell
python scripts/build_creative_design_addon.py --out-dir <output_folder> --timeout 180
python scripts/preview_server.py <output_folder> --report <output_folder>/creative_design_addon.xlsx --design-dir <output_folder> --module-order report,design,ppt --background
```

The preview page should show both the analysis-report workbook sheet and the creative design reference image module.

## Flow C: C 自定义流程

Use C when the user is familiar with the project and explicitly wants to skip or reshape the default complete report process.

Typical C triggers:

- `只做市场环境与机会分析`
- `只做竞品品牌与产品分析`
- `只做消费者洞察与用户画像`
- `只做痛点概念与营销目标`
- `只做策略推导与阶段规划`

- `只做竞品分析，不用完整报告`
- `不要生成完整策略报告`
- `只生成 PPT 参考`
- `只生成创意设计参考图`
- `跳过默认流程`
- `请根据我的想法看看竞品公司有没有相似概念，并找一些示例图`

Creative design C triggers:

- `只做创意设计`
- `只做设计参考图`
- `只做KV / 海报 / 快闪 / 物料视觉方向`
- `只做IP形象设计`

Before entering C, ask:

```text
检测到您希望跳过标准完整流程，直接执行定制内容，建议进入 C 自定义流程。是否按自定义方式处理？
```

If the user confirms:

1. Generate only the requested content.
2. Text or analysis output should be written as Excel workbook content so it can be previewed.
3. Image output uses the existing creative design reference module.
4. PPT output uses the PPT skill routing policy. Default to `guizang-ppt-skill-main`; use `ppt-master-main` when the user asks for multiple different PPT styles or broader design exploration. If the user does not specify page count, generate at most 30 pages for a single PPT request.
5. As soon as the requested C output is complete, immediately enter the preview confirmation page.

## Preview Rules

All flows end in the existing modular preview confirmation page.

- A default order: report, design, PPT.
- B default order: report first, because Add-ons are worksheets inside the report.
- C order: put the user's primary requested module first.

Use:

```powershell
python scripts/preview_server.py <output_folder> --module-order report,design,ppt --background
python scripts/preview_server.py <output_folder> --module-order ppt,report,design --background
python scripts/preview_server.py <output_folder> --module-order design,report,ppt --background
```

## Flow Transition Policy

Within a single user request cycle, A, B, and C are mutually exclusive as the active flow. Flow transitions are only upgrades:

```text
A -> B -> C
A -> C
```

Forbidden transitions:

```text
B -> A
C -> B
C -> A
```

At most two flow adjustments are allowed in one request cycle.

If the user starts in A and behavior later fits B, one adjustment to B is allowed. If behavior then fits C, finish the current requested work first, then ask whether the user wants to enter C for the next custom request. Do not silently switch from B to C mid-output.
