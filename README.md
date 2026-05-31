# AdPlan Auditor Skill V7

AdPlan Auditor is a Codex Skill for advertising proposal `策划参考值评估`, balanced local/web case reference comparison, creative reference scoring, resource evidence logging, and compact three-sheet reporting. Creative design references and PPT design references are optional post-report flows. PPT output is routed through external PPT skills, with `guizang-ppt-skill-main` as the default and `ppt-master-main` used for multi-style PPT exploration.

## V7 Changes

This version keeps the `策划参考值评估` framing and changes the workflow shape:

1. Default evaluation now runs: `解析用户文件 -> 本地搜索和网络搜索 -> 分析产出报告 -> 询问是否需要创意设计参考图或PPT设计参考 -> 启动本地预览`.
2. The default deliverable remains the three-sheet Excel report: `策划参考值评估`, `可参考案例`, `创意修改建议`.
3. Creative generation is no longer automatic. After the report, ask whether the user wants `创意设计参考图` or `PPT设计参考`.
4. `创意设计参考` uses the existing prompt/image package workflow.
5. `PPT设计参考` routes through external PPT skills: default `..\guizang-ppt-skill-main`, or `..\ppt-master-main` when the user asks for multiple different PPT styles.
6. Any PPT/PPTX output request, including examples, demos, report-to-PPT conversion, and image-to-PPT assembly, must call the PPT skill routing policy rather than local presentation tooling.
7. Local MCP search and public web search still follow the balanced 1:1 policy.
8. Same-company or same-brand cases are still excluded from score calculation unless the user explicitly requests otherwise.

## A/B/C Flow Routing

Each single user request cycle uses exactly one active flow:

1. `A 固定流程`: for new users, unclear needs, or standard full evaluation. It parses the proposal, searches cases, generates the default Excel strategy/reference report, then asks: `当前已经生成策划参考报告，仍可继续进行创意设计参考图和 PPT 设计参考，是否需要？` If the user declines, it goes directly to preview confirmation.
2. `B 半固定流程`: for report Add-ons after a default report exists, including when the user asks `还能生成点别的什么吗`. Use the confirmation prompt: `检测到您在默认报告之外还希望增加专项分析，建议进入 B 半固定流程。此类追加内容会生成新的工作表附在分析报告之后，是否需要进行追加专项分析？` Add-on output is appended as new worksheet content, then preview confirmation starts immediately.
3. `C 自定义流程`: for experienced users who want to skip or reshape the default process, such as only PPT, only images, only a specific Add-on, or a custom combination. Confirm C before running it. Requested text analysis should be generated as Excel content; image and PPT outputs keep their existing preview modules. PPT routes through `guizang-ppt-skill-main` by default and switches to `ppt-master-main` when the user asks for multiple different PPT styles or broader design exploration.

Allowed transitions in one request cycle are upgrade-only: `A -> B -> C` or `A -> C`. Do not downgrade from C to B/A or from B to A. Allow at most two flow adjustments.

All flows end in the modular preview confirmation page. C uses `--module-order` to put the user's primary requested module first, for example:

```powershell
python scripts/preview_server.py outputs/<folder> --module-order ppt,report,design --background
```

## Recommended Structure

```text
.agents/
  skills/
    adplan-auditor/
      SKILL.md
      README.md
      START_HERE.md
      AGENTS.md
      references/
        onboarding_guide.md
        input_file_requirements.md
        proposal_content_framework.md
        excel_report_structure.md
        document_compaction_policy.md
        search_strategy.md
        source_selection_policy.md
        planning_reference_scoring_rubric.md
        evidence_policy.md
        report_template.md
        url_log_schema.json
        design_reference_generation_policy.md
        ppt_design_reference_policy.md
      scripts/
        extract_compact.py
        build_search_queries.py
        print_onboarding_message.py
        validate_adplan_auditor.mjs
        generate_design_references.py
      agents/
        openai.yaml
```

## Project-Start Onboarding

Use this when the user has not uploaded a proposal yet:

```text
$adplan-auditor 请先说明这个项目的用途、支持的文件格式和策划案内容框架，然后等待我上传文件。
```

You can also print the startup message locally:

```bash
python scripts/print_onboarding_message.py --lang zh
```

Codex Skills cannot force an automatic first message before invocation. If you need stronger project-level onboarding, place the included `AGENTS.md` at the project root.

## Balanced 1:1 Search Policy

Default behavior:

1. Extract the proposal using compact extraction.
2. Build paired local and web search queries for each major planning element.
3. Search the local MCP case library using `local_cases`.
4. Search public web cases for the paired query.
5. Keep search batches, inspected candidates, and final evidence roughly balanced between Local and Web when evidence quality allows.
6. Exclude same-brand, same-company, same-group, and same-agency cases from score calculation.
7. Log every local hit and web URL in `可参考案例`.

Do not force the ratio with weak evidence. If one source is weak, state the limitation in the report.

## Default and Optional Flow

Default flow:

```text
解析用户文件 -> 本地搜索和网络搜索 -> 分析产出报告 -> 询问是否需要创意设计参考图或PPT设计参考 -> 启动本地预览
```

After the report is complete, ask the user whether to continue:

```text
报告已完成。这个项目还可以继续做两类延展：1. 创意设计参考图 2. PPT设计参考。需要的话我可以继续做其中一种或两种。
```

Do not run creative image generation or external PPT skills unless the user explicitly asks.

Hard rule for PPT output: if a task creates, edits, exports, regenerates, or demonstrates a PPT/PPTX, use the external PPT skill routing policy. Default to `guizang-ppt-skill-main`; use `ppt-master-main` for multiple different PPT styles. Do not create PPT/PPTX files with local adplan-auditor scripts, artifact-tool presentation JSX, python-pptx, or manual OOXML in this repository. If page count is unspecified, generate at most 4 pages for a single PPT request.

## Report Add-ons

The default report remains the stable three-sheet workbook. Focused follow-up requests can append optional Add-on worksheets without changing the base report contract.

Use `references/report_addon_registry.md` as the Add-on registry. It groups planned Add-ons into Excel worksheets, creative design reference images, and PPT/HTML deck outputs, and records which Skills can be linked for each one.

Before running linked Add-on Skills, check local availability:

```powershell
python scripts/check_addon_skill_availability.py
```

Implemented Excel Add-ons:

| Add-on ID | Worksheet | Script |
| --- | --- | --- |
| `competitive_ads_analysis` | `竞品广告分析` | `scripts/apply_competitive_ads_addon.py` |
| `market_environment_analysis` | `市场环境与机会分析` | `scripts/apply_market_environment_addon.py` |
| `competitor_brand_product_analysis` | `竞品品牌与产品分析` | `scripts/apply_competitor_brand_product_addon.py` |
| `consumer_insight_profile` | `消费者洞察与用户画像` | `scripts/apply_consumer_insight_profile_addon.py` |
| `concept_goal_summary` | `痛点概念与营销目标` | `scripts/apply_concept_goal_summary_addon.py` |
| `strategy_stage_plan` | `策略推导与阶段规划` | `scripts/apply_strategy_stage_plan_addon.py` |
| `media_schedule_budget` | `媒介排期与预算` | `scripts/apply_media_schedule_budget_addon.py` |
| `questionnaire_design` | `问卷设计` | `scripts/apply_questionnaire_design_addon.py` |
| `short_video_script_design` | `短视频脚本设计` | `scripts/apply_short_video_script_design_addon.py` |

The eight research worksheet scripts accept structured JSON/CSV from the report, compact proposal, search notes, or an upstream research skill. They can append to an existing report workbook or build a standalone C-flow workbook with `--output-dir`. All default to `是否纳入主评分 = No` and append sources to `可参考案例`.

Implemented design Add-on:

| Add-on ID | Worksheet / module | Script |
| --- | --- | --- |
| `creative_design_addon` | `创意设计BRIEF汇总` + design image module | `scripts/build_creative_design_addon.py` |

Implemented specialized design Add-ons reuse the same Creative Design Add-on generation, download, workbook, prompt-package, and preview architecture:

| Add-on ID | Theme | Script |
| --- | --- | --- |
| `ip_character_design_reference` | `IP形象设计参考图` | `scripts/build_ip_character_design_reference_addon.py` |
| `key_visual_design_reference` | `平面广告 / KV / 海报设计参考图` | `scripts/build_key_visual_design_reference_addon.py` |
| `merchandise_design_reference` | `周边产品设计参考图` | `scripts/build_merchandise_design_reference_addon.py` |
| `retail_terminal_design_reference` | `终端店面 / 快闪 / 展陈设计参考图` | `scripts/build_retail_terminal_design_reference_addon.py` |

Implemented specialized PPT Add-ons package a deck brief, page plan, source summary, and an external PPT skill handoff project, with the PPT module used for preview:

| Add-on ID | Theme | Script |
| --- | --- | --- |
| `report_to_ppt_reference` | `报告转PPT设计参考` | `scripts/build_report_to_ppt_reference_addon.py` |
| `addon_to_ppt_reference` | `专项分析转PPT参考` | `scripts/build_addon_to_ppt_reference_addon.py` |
| `design_images_to_ppt_reference` | `创意图整理成PPT参考` | `scripts/build_design_images_to_ppt_reference_addon.py` |

Use it when the user asks for creative design reference images, visual brief, design BRIEF, KV/poster/pop-up/material visual direction, or a custom C flow wants an Excel-previewable creative design brief plus generated images.

Competitive Ads Add-on:

```text
竞品广告分析
```

Use it when the user asks for competitor ads, competitor messaging, ad-library research, platform ad creative, competitor visual analysis, or says that the competitor analysis is weak.

Workflow:

1. Use the external `competitive-ads-extractor` skill to gather competitor ad evidence when available.
2. Save the extracted result as JSON or CSV.
3. Apply the workbook Add-on:

```powershell
python scripts/apply_competitive_ads_addon.py <report.xlsx> --input <competitive_ads.json>
```

Realtime ad-library output is now the default route for future `竞品广告分析` requests when public ad-library access is available. The validated flow is: gather public ad-library results, save structured JSON/CSV with `screenshot_path`, write the Excel Add-on output, and immediately start preview confirmation. For a standalone C-flow workbook:

```powershell
python scripts/build_competitive_ads_addon_workbook.py --input <competitive_ads.json> --output-dir <output_folder>
python scripts/preview_server.py <output_folder> --report <output_folder>/competitive_ads_analysis_addon.xlsx --module-order report,design,ppt --background
```

The preview page reads screenshot/image columns from the active Excel sheet and displays the captured ad images below the table. Users can click each image to enlarge it. Long URLs and long copy are wrapped in the preview table to avoid text overlap.

Create a JSON template:

```powershell
python scripts/apply_competitive_ads_addon.py --template outputs/competitive_ads_addon_template.json
```

The script adds or replaces `竞品广告分析` and appends sources to `可参考案例` by default. Add-on findings do not change the main `策划参考值` unless the user explicitly asks to include the Add-on in scoring.

## Basic Usage

```text
$adplan-auditor 请评估我上传的营销策划案，本地案例库和网络公开案例按 1:1 的比例检索和参考，输出 Excel 策划参考值评估报告。只参考其他品牌案例，不要把同品牌案例纳入评分。
```

## Token-Saving Extraction

For long PPTX/DOCX/PDF files, first run:

```bash
python scripts/extract_compact.py input.pptx --out compact_proposal.json --max-chars 16000
python scripts/build_search_queries.py compact_proposal.json --out search_queries.json
```

Then use `compact_proposal.json` for the evaluation and only reopen specific original slides/pages when needed.

## Validation

```bash
node scripts/validate_adplan_auditor.mjs /path/to/adplan-auditor
```

Expected output:

```json
{
  "ok": true
}
```

## Output Requirement

Preferred final artifact: `.xlsx` workbook with sheets:

1. `策划参考值评估`
2. `可参考案例`
3. `创意修改建议`

If XLSX creation is unavailable, output the same structure as Markdown tables and state the limitation.

## Optional Design Reference

Design reference has two branches.

### Branch A: 创意设计参考图

After the XLSX evaluation report is complete, the skill can read high reference-overlap rows from the report and generate design-reference prompts for the parts that need differentiated redesign. When the local `image-generation-sh-imgref-gpt-image-2` skill is available, the workflow can render the images, download them, and package everything into a zip.

Default behavior:

1. Read the XLSX evaluation report.
2. Select rows from `策划参考值评估` / `创意修改建议` where planning reference value is >= 61 or the label indicates high reference overlap.
3. Generate differentiated image prompts based on the report's optimization suggestions.
4. Do not copy the referenced case, logo, slogan, layout, campaign visual, or trademarked character.
5. Call the image generation skill when available.
6. Download generated images.
7. Package the images and prompt TXT files together.

Naming rule for images:

```text
设计参考_参考的策划案品牌_策划参考值_设计的是哪一部分.png
```

Required prompt artifacts in the final zip:

```text
设计参考图_PROMPTS.txt
每张图对应的 *_PROMPT.txt
```

Recommended command:

```bash
python scripts/generate_design_references.py audit_report.xlsx --out-dir outputs/design_reference_images
```

Prompt-only mode:

```bash
python scripts/generate_design_references.py audit_report.xlsx --out-dir outputs/design_reference_images --dry-run
```

If the image-generation skill is installed at a different path, set:

```powershell
$env:IMAGE_GENERATION_SCRIPT = "C:\path\to\generate_image.py"
```

### Branch B: PPT设计参考

### Add-on: 创意设计

For requests such as 创意设计、设计参考、视觉 brief、设计 BRIEF、创意设计参考图、KV/海报/快闪/物料视觉方向, use the implemented Creative Design Add-on.

Default route:

1. Use `canvas-design` to create a visual philosophy / design brief.
2. Use `image-generation-sh-imgref-gpt-image-2` to generate and download images.
3. Write an Excel-previewable `创意设计BRIEF汇总` worksheet and a design image package:

```powershell
python scripts/build_creative_design_addon.py --out-dir outputs/<creative_design_folder> --timeout 180
```

4. Open preview confirmation with both modules:

```powershell
python scripts/preview_server.py outputs/<creative_design_folder> --report outputs/<creative_design_folder>/creative_design_addon.xlsx --design-dir outputs/<creative_design_folder> --module-order report,design,ppt --background
```

The preview page should show both the analysis-report workbook sheet and the creative design reference image module.

The migrated layout keeps all integrations as siblings of this repository:

```text
<workspace>\
  adplan-auditor-agent\
  adplan-local-cases-mcp\
  image-generation-sh-imgref-gpt-image-2\
  ppt-master-main\
  策划案数据库\
```

The default PPT skill locations are:

```text
GUIZANG_PPT_ROOT = ..\guizang-ppt-skill-main
GUIZANG_PPT_SKILL = ..\guizang-ppt-skill-main\SKILL.md
PPT_MASTER_ROOT = ..\ppt-master-main
PPT_MASTER_SKILL = ..\ppt-master-main\skills\ppt-master\SKILL.md
```

This branch turns the report and original proposal into a PPT design brief, then routes to `guizang-ppt-skill-main` by default or to `ppt-master-main` when the user asks for multiple different PPT styles. Do not copy either external PPT skill into this repo.

This is the only approved route for PPT/PPTX generation. For any user request phrased as `生成PPT`, `做PPT示例`, `把图片放进PPT`, `导出PPTX`, or similar, prepare the routed PPT-skill brief and execute the chosen external PPT workflow.

When the sibling layout is not used, set `ADPLAN_EXTERNAL_ROOT`, `GUIZANG_PPT_ROOT`, `GUIZANG_PPT_SKILL`, `PPT_MASTER_ROOT`, `PPT_MASTER_SKILL`, `PPT_MASTER_PROJECTS`, `IMAGE_GENERATION_SCRIPT`, `LOCAL_CASES_MCP_ROOT`, `LOCAL_CASE_LIBRARY_ROOT`, or `LOCAL_CASE_INDEX` before running scripts. Verify all integrations after relocation with:

```powershell
python scripts/check_integrations.py
```

If a copied `local_cases.sqlite` still stores source paths from the old computer, rebuild the relocated index from the sibling case library. The default runtime index is `..\adplan-local-cases-mcp\index\local_cases_relocated.sqlite`:

```powershell
python ..\adplan-local-cases-mcp\scripts\index_local_library.py --source ..\策划案数据库 --index ..\adplan-local-cases-mcp\index\local_cases_relocated.sqlite
python scripts/check_integrations.py
```

For a fast path-only migration of an existing copied database, `scripts/relocate_local_case_index.py --apply` is also available. Prefer the full rebuild when files were added or removed during migration.

## Preview and Final Packaging

After the user declines optional branches, or after all requested optional branches are complete, use the local preview server as the final handoff step to review and package the available modules:

```bash
python scripts/preview_server.py outputs/qianwen-test-20260523 --background
```

Agents should run this automatically at the end of the selected flow. The server opens the browser by default, writes a small lock file in the output folder, and reopens the existing preview URL if that folder is already being served.

The preview page supports independent modules:

1. `分析报告预览` from an XLSX report.
2. `创意设计图预览` from a design-reference image/prompt folder.
3. `PPT设计参考预览` from a PPTmaster project folder or a guizang HTML deck folder.

The three modules do not need to exist together. The page scans the selected output directory and only shows modules that are actually present. You can also pass explicit paths:

```bash
python scripts/preview_server.py outputs/qianwen-test-20260523 `
  --report outputs/qianwen-test-20260523/千问测试_策划参考值评估报告.xlsx `
  --design-dir outputs/qianwen-test-20260523/design_refs_v3 `
  --ppt-project "..\ppt-master-main\projects\qianwen_zhiyuyi_creative_plan_ppt169_20260519" `
  --background
```

Clicking `确认生成统一产出文件夹` copies only the checked modules into:

```text
outputs/final_packages/<source-name>-final-YYYYMMDD-HHMMSS
```

The final folder includes `final_manifest.json`, which records source paths, included modules, copied files, and optional confirmation notes. The preview server does not generate reports, images, or PPTX files; PPT creation still belongs to the external PPT-skill workflow.
