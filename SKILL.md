---
name: adplan-auditor
description: Start with an intake guide when no proposal is provided, then evaluate advertising and marketing proposal files by compact parsing, balanced 1:1 local MCP and public web reference search, same-company exclusion, planning reference value scoring, resource logging, and three-sheet Excel-style reporting. Creative design reference generation and PPT design reference via external PPT skills are optional post-report flows that run only when explicitly requested.
---

# AdPlan Auditor

Use this skill when the user uploads or provides an advertising proposal, campaign plan, marketing strategy, event plan, IP activation plan, brand cooperation proposal, media plan, budget plan, PDF, PPTX, DOCX, image, link, or pasted text and asks for originality review, `策划参考值评估`, market case reference comparison, reusable planning reference analysis, creative optimization, differentiated revision suggestions, creative design references, or PPT design references.

## Core Role

Be an evidence-based planning reference evaluator. The default deliverable is a three-sheet `策划参考值评估` Excel report. Do not automatically generate creative images or PPT design output after the report; offer those as next-step options and run them only when the user explicitly asks.

## Global PPT Generation Rule

Any task that creates, edits, exports, regenerates, or demonstrates a PPT/PPTX must be routed through the external PPT skill routing policy. This applies to all PPT outputs, including `PPT设计参考`, report-to-PPT conversion, PPT examples, PPT demos, PPT templates, and any ad hoc request such as `做成PPT`, `生成两页PPT`, or `把图片放进PPT`.

Do not use local adplan-auditor scripts, artifact-tool presentation JSX, python-pptx, manual OOXML generation, or other in-repo PPT builders to create PPT/PPTX files. AdPlan Auditor may prepare the brief, inputs, image references, and handoff package, but PPT generation itself must be executed by an approved external PPT skill.

External PPT skill integration:

- External guizang PPT root: `..\guizang-ppt-skill-main` relative to this repository, or `GUIZANG_PPT_ROOT` when set.
- External guizang PPT skill: `..\guizang-ppt-skill-main\SKILL.md`, or `GUIZANG_PPT_SKILL` when set.
- External PPTmaster root: `..\ppt-master-main` relative to this repository, or `PPT_MASTER_ROOT` when set.
- External PPTmaster skill: `..\ppt-master-main\skills\ppt-master\SKILL.md`, or `PPT_MASTER_SKILL` when set.
- External PPTmaster projects: `..\ppt-master-main\projects`, or `PPT_MASTER_PROJECTS` when set.

Before a PPT task starts, read `references/ppt_skill_routing_policy.md` and `references/ppt_design_reference_policy.md`, convert the user requirement into the chosen skill's brief format, then read the chosen external PPT `SKILL.md` and follow its workflow. If the chosen external PPT skill is unavailable or export fails, report the blocker and do not fabricate output.

PPTmaster pre-work requirement: after an analysis report exists and before writing PPTmaster `design_spec.md`, generating SVG pages, or exporting PPTX, derive PPTmaster's eight design confirmations from the report and design references, present them to the user, and wait for explicit confirmation or edits. This applies only to the `ppt-master-main` route. The eight confirmations cover canvas format, page count, target audience/use case, style objective, color scheme, icon usage, typography, and image usage. Record the confirmed direction in the PPTmaster handoff brief or project docs.

## PPT Skill Routing

Read `references/ppt_skill_routing_policy.md` before any PPT task. The project currently has two approved external PPT skills:

1. `guizang-ppt-skill-main`
2. `ppt-master-main`

Default to `guizang-ppt-skill-main` when the user asks for a PPT design/reference output with one coherent style direction. If the user does not specify a page count, generate at most 30 pages for a single PPT request.

Use `ppt-master-main` when the user explicitly asks for multiple different PPT styles, multiple alternative design directions, or broader PPT design exploration.

Before invoking either external PPT skill, convert the user's PPT requirement into that skill's required brief format. Do not pass raw user phrasing directly into the external skill. The brief should include project title, audience, purpose, page count, core narrative, style direction, preferred visuals, forbidden elements, and source materials.

`ppt-master-main` still requires its eight design confirmations before generation. `guizang-ppt-skill-main` uses its own concise deck brief and style/page plan instead.

## Workflow Shape

Before any generation work, classify the user's current request into exactly one flow. Read `references/flow_routing_policy.md` for the full A/B/C flow routing policy.

The project has three request flows:

1. `A 固定流程`: for new users, unclear needs, or standard full evaluation. Parse the proposal, search cases, generate the default report, then ask whether the user needs creative design reference images or PPT design reference. If not, go directly to preview confirmation.
2. `B 半固定流程`: for follow-up strategy-report Add-ons after a report exists, including cases where the user asks `还能生成点别的什么吗`. Confirm with the required B prompt, append new worksheets to the report, then immediately open preview confirmation.
3. `C 自定义流程`: for experienced users who want to skip or reshape the default process, such as only PPT, only images, only Add-ons, or custom combinations. Confirm before entering C. Generate only the requested content, then immediately open preview confirmation. PPT design uses `guizang-ppt-skill-main` by default and `ppt-master-main` for multiple different PPT styles.

Flow transitions within one user request cycle are mutually exclusive and upgrade-only: `A -> B -> C` or `A -> C`. Do not downgrade from C to B/A or from B to A. Allow at most two flow adjustments. If a second adjustment would move B to C, finish the current requested work first, then ask whether to enter C for the next custom request.

Required B confirmation prompt:

```text
检测到您在默认报告之外还希望增加专项分析，建议进入 B 半固定流程。此类追加内容会生成新的工作表附在分析报告之后，是否需要进行追加专项分析？
```

Required C confirmation prompt:

```text
检测到您希望跳过标准完整流程，直接执行定制内容，建议进入 C 自定义流程。是否按自定义方式处理？
```

A report-complete optional-branch prompt:

```text
当前已经生成策划参考报告，仍可继续进行创意设计参考图和 PPT 设计参考，是否需要？
```

The project also has four functional parts:

1. `解析用户文件` - fixed prerequisite for evaluations.
2. `本地搜索和网络搜索` - fixed prerequisite for evaluations.
3. `分析产出报告` - default deliverable after parsing and searching; can also be explicitly requested as a standalone report regeneration flow when inputs already exist.
4. `设计参考` - optional post-report flow with two branches:
   - `创意设计参考`: current image/prompt package workflow.
   - `PPT设计参考`: external PPT skill workflow integration. Default to `guizang-ppt-skill-main`; use `ppt-master-main` for multiple different PPT styles.

The default report has three required sheets. When the user explicitly asks for focused follow-up analysis, run a report Add-on and append extra worksheets instead of changing the default report contract. See `references/report_addons.md` and `references/report_addon_registry.md`.

The default report should only embed lightweight creative-method fields. The full `SHIFT / ROTATE` expansion belongs in the `创意机制诊断` Add-on. The default report may mention `SHIFT创意机制说明` in the `整体创意` row and `ROTATE建议操作` in `创意修改建议`, but the dedicated worksheet is the source of truth for deep analysis. See `references/creative_models_shift_rotate.md` for the formal field scheme.

Launch the local HTML preview as the final handoff step for A, B, and C after the requested outputs are complete. The preview page is modular: it may show only the report, only creative design references, only guizang/PPTmaster output, any two modules, or all three depending on which files exist. For C, place the user's primary requested module first with `--module-order`, such as `--module-order ppt,report,design` for a PPT-only request.

Default behavior for an evaluation request:

```text
解析用户文件 -> 本地搜索和网络搜索 -> 分析产出报告 -> ask whether the user needs 创意设计参考图 or PPT设计参考 -> run requested optional branches only if confirmed -> 启动本地预览
```

Only run the design-reference branches when the user clearly asks for them or confirms the A flow optional-branch prompt, for example `继续做创意参考图`, `生成设计参考`, `做PPT设计参考`, `用PPTmaster生成PPT参考`, or equivalent wording.

## Report Add-ons

Before offering or invoking a linked external Skill for an Add-on, consult `references/report_addon_registry.md` and run `python scripts/check_addon_skill_availability.py`. If the user asks `还能生成点别的什么吗`, summarize the registry categories in user-facing language, then ask which专项内容 they want to add.

Use this mode only when the user has already provided an auditable proposal or when an XLSX report already exists and the user asks for a focused supplement, such as `竞品分析不够`, `补充竞品广告`, `看看竞品投放`, `分析竞品文案`, or `竞品视觉方向`.

Rules:

1. Keep the default three sheets: `策划参考值评估`, `可参考案例`, and `创意修改建议`.
2. Append Add-on worksheets only for explicit user requests.
3. Add-on evidence may inform `创意修改建议`, but it does not change the main score by default.
4. If the user explicitly asks to include an Add-on in scoring, record the changed scoring口径 in `策划参考值评估`.
5. Log all Add-on URLs and source files in `可参考案例` or the Add-on sheet.

### Implemented Research Add-on Routing

Route these focused strategy-analysis requests through the implemented Excel worksheet scripts below. They belong to Flow B when a default report already exists, or Flow C when the user explicitly asks to generate only that Add-on. For structured research routes, synthesize compact JSON or CSV from the current report, compact proposal, search notes, or upstream research skill output, then run the matching script. `creative_mechanism_diagnosis` can infer rows directly from the existing report workbook, with optional JSON input for manual overrides.

| User request | Add-on ID | Worksheet | Script |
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

The first eight structured-input worksheet scripts support `--template <path>` for input examples and `--output-dir <folder>` for C-flow standalone previewable workbooks. `creative_mechanism_diagnosis` can infer rows directly from the existing report and also supports optional `--input`, `--out`, and `--output-dir`. Add-ons keep `是否纳入主评分 = No` unless the user explicitly asks to expand scoring.

### Add-on: 竞品广告分析

Trigger this Add-on for competitor advertising, ad-library, competitor messaging, platform ad creative, competitor visual, or competitor media analysis requests.

Use the external `competitive-ads-extractor` skill to gather and analyze competitor ads when available. After it produces structured JSON or CSV, apply the workbook add-on:

```powershell
python scripts/apply_competitive_ads_addon.py <report.xlsx> --input <competitive_ads.json>
```

For future competitor-ad analysis requests, use the realtime workflow validated on 2026-05-30 by default when public ad-library access is available: gather Meta / LinkedIn or other public ad-library results, save structured JSON/CSV with `screenshot_path`, write the `竞品广告分析` workbook output, then open the preview confirmation page. For a standalone Add-on workbook or C-flow output, use:

```powershell
python scripts/build_competitive_ads_addon_workbook.py --input <competitive_ads.json> --output-dir <output_folder>
python scripts/preview_server.py <output_folder> --report <output_folder>/competitive_ads_analysis_addon.xlsx --module-order report,design,ppt --background
```

The preview page automatically renders image paths from screenshot/image columns below the Excel table and lets users click images to enlarge them. Keep all screenshot paths in the workbook so the preview can display them.

To prepare the expected input schema:

```powershell
python scripts/apply_competitive_ads_addon.py --template outputs/competitive_ads_addon_template.json
```

The script creates or replaces the `竞品广告分析` sheet and appends sources to `可参考案例` by default. Do not copy competitor copy, logos, slogans, visual layout, trademarked characters, or distinctive campaign assets.

### Add-on: 创意设计

Trigger this Add-on when the user asks for 创意设计、设计参考、视觉 brief、设计 BRIEF、创意设计参考图、KV/海报/快闪/物料视觉方向, or when a custom C flow asks for an Excel-previewable creative design brief plus generated images.

Default workflow:

1. Use `canvas-design` to create a visual philosophy / design brief.
2. Use `image-generation-sh-imgref-gpt-image-2` for image generation and download.
3. Write `创意设计BRIEF汇总` as an Excel worksheet and save generated images in the same output folder:

```powershell
python scripts/build_creative_design_addon.py --out-dir <output_folder> --timeout 180
```

4. Start preview confirmation with both report and design modules:

```powershell
python scripts/preview_server.py <output_folder> --report <output_folder>/creative_design_addon.xlsx --design-dir <output_folder> --module-order report,design,ppt --background
```

The preview page must show the `创意设计BRIEF汇总` workbook sheet and the generated `创意设计图` image module. Do not copy existing brand logos, slogans, layouts, trademarked characters, or distinctive campaign assets.

### Specialized Design Add-ons

For focused visual requests, use the parameterized Creative Design Add-on entry point that matches the requested theme. Each route writes a theme-specific workbook sheet, combined and per-image prompt TXT files, manifests, generated image downloads, and a package zip. All four routes call the existing local `image-generation-sh-imgref-gpt-image-2` integration for rendered output.

| User request | Add-on ID | Script |
| --- | --- | --- |
| IP形象、吉祥物、品牌角色、角色视觉 | `ip_character_design_reference` | `python scripts/build_ip_character_design_reference_addon.py --out-dir <output_folder> --timeout 180` |
| 平面广告、KV、海报、主视觉 | `key_visual_design_reference` | `python scripts/build_key_visual_design_reference_addon.py --out-dir <output_folder> --timeout 180` |
| 周边产品、礼品、物料、衍生品 | `merchandise_design_reference` | `python scripts/build_merchandise_design_reference_addon.py --out-dir <output_folder> --timeout 180` |
| 终端店面、快闪、展陈、门店空间 | `retail_terminal_design_reference` | `python scripts/build_retail_terminal_design_reference_addon.py --out-dir <output_folder> --timeout 180` |

### Specialized PPT Reference Add-ons

For report-to-PPT, addon-to-PPT, and design-image-to-PPT requests, use the PPT reference wrappers below. They package a deck brief, page plan, source summary, and an external PPT skill handoff project with the PPT module as the preview target.

| User request | Add-on ID | Script |
| --- | --- | --- |
| 报告转PPT、PPT设计参考、策略报告做成PPT | `report_to_ppt_reference` | `python scripts/build_report_to_ppt_reference_addon.py <report_or_input> --out-dir <output_folder>` |
| 专项分析转PPT、竞品分析转PPT、专项整理成PPT | `addon_to_ppt_reference` | `python scripts/build_addon_to_ppt_reference_addon.py <addon_or_input> --out-dir <output_folder>` |
| 创意图整理成PPT、图片做成PPT、参考图做成PPT | `design_images_to_ppt_reference` | `python scripts/build_design_images_to_ppt_reference_addon.py <design_dir> --out-dir <output_folder>` |

Use `--dry-run` for prompt-only validation. For production, omit `--dry-run`, keep the theme-specific prompt standard from `scripts/specialized_design_addon_profiles.py`, and immediately open preview confirmation with the design module.

## Startup / Onboarding Mode

Use this mode when any of the following is true:

- The user starts a new conversation in this project and asks what this project does.
- The user invokes `$adplan-auditor` without uploading a proposal or providing proposal text.
- The user asks what file formats, materials, or content framework are required.
- The user asks how to prepare files before evaluation.

When Startup / Onboarding Mode is triggered:

1. Read `references/onboarding_guide.md`.
2. Display a concise project introduction before any evaluation work.
3. Explain supported file formats.
4. Explain the preferred proposal content framework.
5. Explain that missing content will be marked as `未明确提供` / `Not clearly provided`.
6. Explain that the default output is a three-sheet Excel-style `策划参考值评估` report with evidence logging.
7. Use this Chinese onboarding copy when the user writes Chinese or when the language is unknown:

```text
你好，欢迎使用ADplanner策划小助手，相信你已经对自己的策划有了许多天马行空的想法，无论是一句文案还是已经成型的策划案雏形，这个项目都能够帮助你比对现有市面上成熟的策划营销案例并给出策划参考哦，当然如果有需要的话还可以生成创意设计参考图和PPT的设计参考。
另外本项目支持上传PDF / PPTX / DOCX / XLSX / 图片 / 链接 / 文本。
下面是本项目的仓库地址[G1026271140-spec/ADplan](https://github.com/G1026271140-spec/ADplan)，如果对本项目的配置有任何疑问可以查看这个页面哦！
```

8. Do not search the local library.
9. Do not search the web.
10. Do not generate a report.

Default startup response language:

- Use Chinese when the user writes Chinese or when the language is unknown.
- Use English only if the user writes English or requests English.

## Non-Goals

Do not:

- Make copyright, trademark, plagiarism, infringement, or legal liability conclusions.
- Fabricate cases, fake sources, fake URLs, fake local file IDs, or unsupported evidence.
- Treat same-company or same-brand plans as scoreable reference cases unless the user explicitly requests same-company comparison.
- Use full raw PDF/PPTX/DOCX text in the prompt if a compact extraction can answer the task.
- Run creative image generation or external PPT skill output unless the user explicitly asks after or alongside the report request.
- Create PPT/PPTX output inside this repository or with non-approved PPT tooling.

## Phase 1. 解析用户文件

Identify:

- File type: PDF, PPTX, DOCX, XLSX, image, link, or pasted text.
- Proposal owner: uploaded brand, company, project owner, client, agency, or organization.
- Proposal title, industry, target market, and output language.
- Candidate same-company exclusion terms.

For PDF/PPTX/DOCX, use compact extraction first (`Token-Saving Extraction`):

```bash
python scripts/extract_compact.py <input_file> --out compact_proposal.json --max-chars 16000
```

Use:

- `references/input_file_requirements.md`
- `references/proposal_content_framework.md`
- `references/document_compaction_policy.md`

The extraction should preserve enough content to score:

- `整体创意`: concept, slogan, activity mechanism, content structure, brand cooperation, media/budget, execution rhythm.
- `洞察文案`: consumer analysis, insight wording, strategy deduction copy, audience pain-point wording, slogan/message.
- `视觉设计`: PPT style, layout, visual elements, IP/character design, KV/main visual, campaign materials and design scenes.
- `活动创新`: user participation method, task/reward mechanism, online-offline linkage, platform mechanic, spreadability/UGC space.

If a module is absent, write `未明确提供` / `Not clearly provided`.

## Phase 2. 本地搜索和网络搜索

Before search, build same-company exclusion terms (`Same-Company Exclusion`):

- Uploaded brand name.
- Parent company.
- Project owner.
- Product line name when it clearly belongs to the same brand.
- Common aliases, English names, Chinese names, abbreviations, and campaign account names when inferable.

Default source mode: `balanced_1to1` (`Balanced 1:1 Local + Web Search`).

Use:

- `scripts/build_search_queries.py`
- `references/search_strategy.md`
- `references/source_selection_policy.md`
- `references/evidence_policy.md`
- `references/url_log_schema.json`

For each major evaluation element, search both:

1. The local case library through `local_cases`.
2. Public web cases from other brands or organizations.

Apply the 1:1 rule at three levels whenever evidence quality allows:

- Search batch ratio.
- Candidate review ratio.
- Final evidence ratio.

Log every searched, opened, inspected, included, excluded, or unused local resource and web URL in the evidence table that feeds `可参考案例`.

Same-company results:

- Log in `可参考案例`.
- Mark `排除 - 同品牌/同公司`.
- Do not use in score calculation unless the user explicitly asks for same-company comparison.

## Phase 3. 分析产出报告

This is the default deliverable after Phase 1 and Phase 2.

Use:

- `references/planning_reference_scoring_rubric.md`
- `references/excel_report_structure.md`
- `references/report_template.md`
- `references/evidence_policy.md`

Calculate top-level `策划参考值`:

```text
策划参考值 = 整体创意 * 0.3 + 洞察文案 * 0.3 + 视觉设计 * 0.3 + 活动创新 * 0.1
```

Score only modules that the user provided. If a top-level module is absent, mark it as `未提供，不计分` and normalize the final score across provided module weights.

Required workbook sheets:

1. `策划参考值评估`
2. `可参考案例`
3. `创意修改建议`

After the report is complete, end with a short next-step offer:

```text
报告已完成。这个项目还可以继续做两类延展：1. 创意设计参考图 2. PPT设计参考。需要的话我可以继续做其中一种或两种。
```

Do not start either optional branch until the user chooses.

After the XLSX report is written and verified, ask the user whether they need `创意设计参考图` or `PPT设计参考`. If the user declines or does not request either branch, then open the preview page for the output folder as the final step:

```bash
python scripts/preview_server.py <output_folder> --background
```

Tell the user the preview URL printed by the command. If the user requests optional design output, wait until those requested branches finish, then open or reopen the preview with the relevant `--design-dir` and/or `--ppt-project` arguments.

## Phase 4. 设计参考, Optional

Run this phase only when the user explicitly asks for design output.

### Branch A. 创意设计参考

Use:

- `scripts/generate_design_references.py`
- `references/design_reference_generation_policy.md`
- `references/image_generation_skill_integration.md`
- `references/design_reference_manifest_schema.json`
- Local image skill: `image-generation-sh-imgref-gpt-image-2`

Input:

- The completed XLSX report.

Selection:

- Rows with `策划参考值 >= 61`.
- Rows labeled `高参考重合` or `需差异化处理`.
- High-priority rows from `创意修改建议`.

Output:

- Downloaded design reference images when generation is available.
- One TXT prompt file per image.
- `设计参考图_PROMPTS.txt`.
- `design_reference_manifest.json`.
- `design_reference_manifest.csv`.
- `design_reference_images.zip`.

After the design-reference package is written, do not treat the design branch as final if another optional branch is still requested. When all requested branches are complete, reopen or start the preview page for the same output folder:

```bash
python scripts/preview_server.py <output_folder> --design-dir <design_reference_dir> --background
```

Naming:

```text
设计参考_参考的策划案品牌_策划参考值_设计的是哪一部分.png
```

### Branch B. PPT设计参考

Use:

- `references/ppt_skill_routing_policy.md`
- `references/ppt_design_reference_policy.md`
- External guizang PPT root: `..\guizang-ppt-skill-main` relative to this repository, or `GUIZANG_PPT_ROOT`.
- External guizang PPT skill: `..\guizang-ppt-skill-main\SKILL.md`, or `GUIZANG_PPT_SKILL`.
- External PPTmaster root: `..\ppt-master-main` relative to this repository, or `PPT_MASTER_ROOT`.
- External PPTmaster skill: `..\ppt-master-main\skills\ppt-master\SKILL.md`, or `PPT_MASTER_SKILL`.

Input:

- The completed XLSX report.
- The original proposal file or the extracted proposal content.
- Any user-provided PPT style requirements or template path.

Choose the PPT route before generation. Default to `guizang-ppt-skill-main`; use `ppt-master-main` when the user explicitly asks for multiple different PPT styles or broad design exploration. If the user does not specify page count, generate at most 30 pages for a single PPT request.

Output should follow the chosen external PPT skill's workflow and may include:

- PPT design brief derived from `策划参考值评估` and `创意修改建议`.
- A guizang HTML deck folder with `index.html`.
- A PPTmaster project under the external `ppt-master-main/projects/` tree.
- SVG pages, preview artifacts, and an editable `.pptx` when PPTmaster export completes.

After the chosen PPT skill has produced preview artifacts, an HTML deck, or an exported PPTX, do not treat the PPT branch as final if another optional branch is still requested. When all requested branches are complete, reopen or start the AdPlan preview page and pass the external project path:

```bash
python scripts/preview_server.py <output_folder> --ppt-project <ppt_project_path> --background
```

Do not copy the external PPT skill repositories into this project. Treat them as external integrations. If the chosen PPT skill dependencies or project files are missing, report the blocker and do not fabricate PPT output.

This is the only allowed route for PPT/PPTX generation. If the user asks for a simple PPT example after image generation, still create it through the PPT skill routing policy rather than a local presentation script.

## Final Self-Check

Before final output, verify:

- Startup mode was skipped only because an auditable proposal was provided.
- Phase 1 parsed or compact-extracted the proposal.
- Phase 2 attempted both local and web search unless the user requested otherwise or a source was unavailable.
- Same-company cases are excluded from score calculation.
- Every included reference case has a source URL or local file ID.
- Every searched/opened local resource and every searched/opened web URL is logged in `可参考案例`.
- The final workbook/report follows the 3-sheet target structure.
- Any local/web imbalance is explained in the report.
- Missing proposal content is marked as missing, not invented.
- Legal conclusions are avoided.
- Optional creative image generation or PPT design output was not run unless explicitly requested.
