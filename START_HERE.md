# Start Here: AdPlan Auditor

This project is for advertising and marketing proposal `策划参考值评估`.

## What It Does

AdPlan Auditor reviews campaign proposals by extracting high-value planning content, comparing it with both local case-library resources and public web cases, calculating planning reference value, logging all searched resources, and producing a compact Excel-style evaluation report.

The user-facing goal is not to criticize a proposal. The goal is to identify:

- which external cases are useful references,
- where the proposal has high reference overlap,
- which ideas can be transformed into differentiated creative assets,
- and which modules need clearer originality or execution detail.

## Search Policy

Default search policy: local MCP resources and public web resources are searched in a balanced 1:1 ratio.

- Local source: `local_cases` MCP.
- Web source: public web search.
- Same-company and same-brand cases are excluded from score calculation unless explicitly requested.

## Default Flow

Default evaluation is now `A 固定流程` for new users or unclear requests. It runs:

```text
解析用户文件 -> 本地搜索和网络搜索 -> 分析产出报告 -> 询问是否需要创意设计参考图或PPT设计参考 -> 启动本地预览
```

After the report is complete, ask the user whether the project should continue with:

- `创意设计参考图`
- `PPT设计参考` via external PPT skills

These optional branches run only when requested. The local preview is the final handoff step after the user declines optional branches or after requested optional branches finish.

Any PPT/PPTX generation task must use the external PPT skill routing policy. Default to `guizang-ppt-skill-main`; use `ppt-master-main` when the user asks for multiple different PPT styles. This includes PPT design references, examples, demos, report-to-PPT conversion, and image-to-PPT assembly. Do not generate PPT/PPTX inside AdPlan Auditor with local scripts or other presentation tooling.

## What To Upload

Preferred:

- PDF campaign proposal
- PPTX proposal deck
- DOCX written proposal

Also supported:

- XLSX budget/media plan
- Images or screenshots
- Public links
- Pasted text

## Recommended Proposal Content

Include as much as available:

- Brand/project name
- Industry and target market
- Target audience
- Campaign objective
- Core concept and slogan
- Activity mechanism
- User participation flow
- Campaign stages
- Brand cooperation
- Visual/IP direction
- Short-video/social content
- Offline activation/store design
- Media schedule
- Budget or resource plan

## How To Start

Use:

```text
$adplan-auditor 请先说明这个项目的用途和所需文件，然后等待我上传方案。
```

Or upload a proposal and say:

```text
$adplan-auditor 请评估这个策划案的策划参考值，本地和网络案例按1:1检索，只参考其他品牌，输出 Excel 评估报告。
```

## Note

A Codex Skill cannot force an automatic first message before it is invoked. To make the project show guidance more consistently, place the included `AGENTS.md` at the project root or set the included onboarding prompt as the project's opening instruction.

## Optional Design Reference

After the evaluation report is complete, this skill can also generate creative design-reference prompts/images for high reference-overlap parts, or create PPT design reference output through the external PPT skill routing policy. The default report flow does not start these branches automatically. PPT output uses `guizang-ppt-skill-main` by default and `ppt-master-main` for multi-style requests.

## Preview and Packaging

Use `scripts/preview_server.py` after one or more output branches are available:

```bash
python scripts/preview_server.py outputs/<project-output-folder> --background
```

The preview page is modular. It can show only the Excel report, only creative design images, only a guizang HTML deck or PPTmaster project, any two of them, or all three. The confirmation button packages only the checked modules into `outputs/final_packages/...` and writes a `final_manifest.json`.

Agents should launch this preview automatically at the end of the selected flow. If the preview is already running for the output folder, the command reopens the existing URL instead of starting a duplicate server.

## A/B/C Flow Routing

- `A 固定流程`: standard evaluation for new users or unclear requests. After the Excel report is complete, ask: `当前已经生成策划参考报告，仍可继续进行创意设计参考图和 PPT 设计参考，是否需要？` If the user declines, open preview confirmation.
- `B 半固定流程`: follow-up Add-on mode after a report exists. Use when the user asks for extra专项分析 or asks `还能生成点别的什么吗`. Required prompt: `检测到您在默认报告之外还希望增加专项分析，建议进入 B 半固定流程。此类追加内容会生成新的工作表附在分析报告之后，是否需要进行追加专项分析？` Add-on output is appended as new worksheets, then preview confirmation starts immediately.
- Add-on routing uses `references/report_addon_registry.md`; run `python scripts/check_addon_skill_availability.py` before relying on linked external Skills.
- `C 自定义流程`: custom mode for experienced users who want only a subset, such as only PPT, only images, only Add-ons, or custom combinations. Confirm before entering C. Generated text/analysis should be previewable as Excel content; image and PPT modules keep the current architecture. PPT uses `guizang-ppt-skill-main` by default and `ppt-master-main` for multiple different styles.

In one request cycle, flow transitions are upgrade-only (`A -> B -> C` or `A -> C`), never downgrade, and allow at most two adjustments. Use `--module-order` in C to place the requested module first in preview.
