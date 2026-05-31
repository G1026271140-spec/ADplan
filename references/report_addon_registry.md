# Report Add-on Registry

This registry maps user follow-up needs to Add-on outputs and the skills that may be linked together. It is a routing registry, not a promise to force every skill call. Before running an Add-on that depends on external skills, check skill availability with:

```powershell
python scripts/check_addon_skill_availability.py
```

Status meanings:

- `implemented`: workbook wiring or script exists now.
- `planned`: suitable for the project, but the final Add-on script or sheet builder still needs to be implemented.
- `reserved`: keep as a future option; do not offer as a normal menu item yet.

## Output Categories

1. `excel`: text, research, formulas, schedules, budgets, and questionnaire output. Preview as workbook sheets.
2. `design_images`: static visual references. Preview through the creative design image module.
3. `ppt`: PPT/PPTX/HTML deck references. Preview through the PPT module. Default route is `guizang-ppt-skill-main`; use `ppt-master-main` when the user asks for multiple different PPT styles.

## Add-on Map

| Add-on ID | Status | User triggers | Output type | Workbook / module name | Skill linkage |
| --- | --- | --- | --- | --- | --- |
| `competitive_ads_analysis` | implemented | 竞品分析不够、补充竞品广告、竞品投放、竞品文案、广告库、平台素材 | excel | `竞品广告分析` | `competitive-ads-extractor` -> `scripts/apply_competitive_ads_addon.py`; optional `content-research-writer` for synthesis |
| `market_environment_analysis` | implemented | PEST、SWOT、市场环境、行业趋势、宏观环境 | excel | `市场环境与机会分析` | `scripts/apply_market_environment_addon.py`; optional `content-research-writer`, `helium-mcp` when real-time trends/news are needed |
| `competitor_brand_product_analysis` | implemented | 竞争品牌分析、竞争产品分析、竞品公司有没有相似概念 | excel | `竞品品牌与产品分析` | `scripts/apply_competitor_brand_product_addon.py`; optional `content-research-writer`, `lead-research-assistant`, `competitive-ads-extractor` for ad evidence |
| `consumer_insight_profile` | implemented | 消费者洞察、用户画像、痛点、目标人群、消费动机 | excel | `消费者洞察与用户画像` | `scripts/apply_consumer_insight_profile_addon.py`; optional `content-research-writer`, `meeting-insights-analyzer`, `meeting-notes-and-actions` when interview transcripts exist |
| `concept_goal_summary` | implemented | 消费者痛点、传播概念提炼、营销目标、小结 | excel | `痛点概念与营销目标` | `scripts/apply_concept_goal_summary_addon.py`; optional `content-research-writer`, `create-plan` |
| `strategy_stage_plan` | implemented | 策略推导、策略概述、策略详解、活动阶段一/二/三 | excel | `策略推导与阶段规划` | `scripts/apply_strategy_stage_plan_addon.py`; optional `content-research-writer`, `create-plan` |
| `creative_design_addon` | implemented | 创意设计、设计参考、视觉 brief、设计 BRIEF、创意设计参考图、KV/海报/快闪/物料视觉方向 | design_images, excel | `创意设计BRIEF汇总` + design image module | `scripts/build_creative_design_addon.py`; `canvas-design` -> `image-generation-sh-imgref-gpt-image-2` |
| `media_schedule_budget` | implemented | 媒介排期、媒介预算、投放节奏、预算拆分 | excel | `媒介排期与预算` | `scripts/apply_media_schedule_budget_addon.py`; optional `spreadsheet-formula-helper`, `content-research-writer` for channel rationale |
| `questionnaire_design` | implemented | 调查问卷、问卷题目、调研设计 | excel | `问卷设计` | `scripts/apply_questionnaire_design_addon.py`; optional `content-research-writer`, `spreadsheet-formula-helper` for coding and scoring fields |
| `ip_character_design_reference` | implemented | IP形象设计、吉祥物、角色视觉、品牌角色 | design_images, excel | `IP形象设计参考图` | `scripts/build_ip_character_design_reference_addon.py` -> creative design Add-on -> `image-generation-sh-imgref-gpt-image-2` |
| `key_visual_design_reference` | implemented | 平面广告设计、KV、海报、主视觉、广告画面 | design_images, excel | `平面广告设计参考图` | `scripts/build_key_visual_design_reference_addon.py` -> creative design Add-on -> `image-generation-sh-imgref-gpt-image-2` |
| `short_video_script_design` | implemented | 短视频脚本、分镜、口播、视频创意 | excel, design_images | `短视频脚本设计` plus optional storyboard images | `scripts/apply_short_video_script_design_addon.py`; optional `content-research-writer`, `canvas-design`, `imagegen` for storyboard images |
| `creative_mechanism_diagnosis` | implemented | SHIFT分析、ROTATE分析、创意机制诊断、整体创意机制说明、差异化改造路线 | excel | `创意机制诊断` | `scripts/apply_creative_mechanism_diagnosis_addon.py` |
| `merchandise_design_reference` | implemented | 周边产品设计、礼品、物料、衍生品 | design_images, excel | `周边产品设计参考图` | `scripts/build_merchandise_design_reference_addon.py` -> creative design Add-on -> `image-generation-sh-imgref-gpt-image-2` |
| `retail_terminal_design_reference` | implemented | 终端店面设计、快闪、展陈、门店、线下空间 | design_images, excel | `终端店面设计参考图` | `scripts/build_retail_terminal_design_reference_addon.py` -> creative design Add-on -> `image-generation-sh-imgref-gpt-image-2` |
| `report_to_ppt_reference` | implemented | 把策略报告做成PPT、生成PPT参考、PPT设计参考 | ppt | `PPT设计参考` | `scripts/build_report_to_ppt_reference_addon.py` -> external PPT skill route; default `guizang-ppt-skill-main`; `ppt-master-main` for multiple styles |
| `addon_to_ppt_reference` | implemented | 把专项分析做成PPT、将竞品分析转PPT | ppt | `专项分析PPT参考` | `scripts/build_addon_to_ppt_reference_addon.py` -> external PPT skill route; default `guizang-ppt-skill-main`; `ppt-master-main` for multiple styles |
| `design_images_to_ppt_reference` | implemented | 把参考图整理成PPT、图片做成PPT | ppt | `创意图PPT参考` | `scripts/build_design_images_to_ppt_reference_addon.py` -> external PPT skill route; default `guizang-ppt-skill-main`; `ppt-master-main` for multiple styles |

## User-Facing B Flow Menu

When the user asks `策略报告中还能生成点别的什么吗` or similar, offer only stable and planned categories, not every internal skill name:

```text
可以追加几类专项分析：市场环境与机会、竞品品牌/产品/广告、消费者洞察与用户画像、痛点概念与营销目标、策略阶段规划、媒介排期与预算、问卷设计、短视频脚本设计、创意机制诊断，以及创意设计参考图或 PPT 设计参考。追加内容会作为新的工作表或对应预览模块出现。您想先追加哪一类？
```


## Skill Availability Policy

- `competitive_ads_analysis` is the first implemented workbook Add-on. It may run when `competitive-ads-extractor` is available and structured JSON/CSV can be produced.
- Future `competitive_ads_analysis` requests should use the validated realtime ad-library flow when public access is available: extract public ad-library ads, save structured JSON/CSV with `screenshot_path`, write the Excel workbook output, then open preview confirmation. The preview page renders screenshot/image columns as a click-to-enlarge gallery below the active Excel sheet.
- Planned Excel Add-ons may initially be produced as workbook sheets through the main AdPlan Auditor analysis process, then later receive dedicated scripts.
- Visual Add-ons should reuse the existing creative design reference architecture and must not copy a competitor's logo, slogan, layout, trademarked character, or distinctive campaign asset.
- PPT Add-ons must follow `references/ppt_skill_routing_policy.md`; single PPT requests default to at most 30 pages when the user does not specify page count.
- All Add-on outputs must end in preview confirmation.

## Implemented Add-on: 创意设计

`creative_design_addon` is now an implemented Excel + design image Add-on.

Default workflow:

1. Use `canvas-design` to create a visual philosophy / design brief.
2. Use `image-generation-sh-imgref-gpt-image-2` for image generation and download.
3. Run `scripts/build_creative_design_addon.py` to write `创意设计BRIEF汇总`, `创意设计BRIEF.md`, `设计参考图_PROMPTS.txt`, `design_reference_manifest.json`, generated images, and a package zip.
4. Open preview confirmation with both modules:

```powershell
python scripts/preview_server.py <output_folder> --report <output_folder>/creative_design_addon.xlsx --design-dir <output_folder> --module-order report,design,ppt --background
```

Preview expectation: report module shows the `创意设计BRIEF汇总` workbook sheet, and the creative design image module shows generated design reference images.

## Implemented Specialized Design Add-ons

The following image Add-ons are parameterized entry points over the implemented Creative Design Add-on. Each one writes a theme-specific BRIEF workbook, `设计参考图_PROMPTS.txt`, one per-image `_PROMPT.txt`, `design_reference_manifest.json`, generated image downloads when available, and a package zip.

```powershell
python scripts/build_ip_character_design_reference_addon.py --out-dir <output_folder> --timeout 180
python scripts/build_key_visual_design_reference_addon.py --out-dir <output_folder> --timeout 180
python scripts/build_merchandise_design_reference_addon.py --out-dir <output_folder> --timeout 180
python scripts/build_retail_terminal_design_reference_addon.py --out-dir <output_folder> --timeout 180
```

Use `--dry-run` to package prompts, workbook, and manifests without calling image generation. Production runs reuse `image-generation-sh-imgref-gpt-image-2` for generation and download.

## Smoke Test Notes

2026-05-30 local-case smoke test used a real PPTX from the local case library: `【内容种草】快消品牌巧克力CNY抖音营销案.pptx`. Outputs are stored in `outputs/addon_skill_smoke_test_20260530/`.

Results:

- `content-research-writer`: passed as a research/synthesis workflow over compact PPTX extraction.
- `competitive-ads-extractor`: partial pass from the local-case smoke test. It can produce the structured JSON shape needed by `competitive_ads_analysis` when using a provided local case, and `scripts/apply_competitive_ads_addon.py` successfully appended `竞品广告分析`.
- `competitive-ads-extractor` realtime ad-library smoke test on 2026-05-30: passed for public web fetch, Meta Ad Library access, LinkedIn Ad Library access, screenshot saving, and multi-ad batch extraction. Evidence is stored in `outputs/competitive_ads_realtime_validation_20260530001415/`. The run extracted 8 Meta ads and 8 LinkedIn ads, saved 18 screenshots, and produced `competitive_ads_extracted.json` in the field shape expected by `scripts/apply_competitive_ads_addon.py`. Production use should still treat this as a smoke test because Meta returned HTTP 403 while rendering usable results, and selectors may need maintenance if either ad library changes its DOM.
- `spreadsheet-formula-helper`: passed for budget/schedule formula workbook generation.
- `canvas-design` + `theme-factory`: passed as a visual philosophy, theme, and image prompt brief. It did not by itself render final images.
- `imagegen`: script accepted a real prompt, but remote generation did not complete within 45 seconds and remained at `init`. Treat as script-available but remote-completion-unverified until a longer endpoint health check succeeds.
- `creative_design_addon` smoke test on 2026-05-30: passed. `scripts/build_creative_design_addon.py` created `创意设计BRIEF汇总`, wrote `创意设计BRIEF.md` and `设计参考图_PROMPTS.txt`, called `image-generation-sh-imgref-gpt-image-2`, downloaded one generated JPG, and opened preview with both report and design image modules. Evidence is stored in `outputs/creative_design_addon_test_20260530/`. Keep a longer timeout for production image generation.
- `guizang-ppt-skill-main`: passed a 4-page minimal HTML deck validation with `validate-swiss-deck.mjs`.
- `ppt-master-main`: failed on the real PPTX source-conversion path even after installing `python-pptx`; `ppt_to_md.py` hit `NotImplementedError: Shape instance of unrecognized shape type`. Treat PPTmaster as conditional for this project: prefer it when the source is already Markdown/compact JSON or after a source-conversion fallback is added.
- `helium-mcp`, Notion, and meeting-transcript Skills were not meaningfully testable from this local marketing PPT alone because they require live MCP/account/transcript context.
