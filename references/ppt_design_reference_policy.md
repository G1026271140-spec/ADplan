# PPT Design Reference Policy

This file defines how AdPlan Auditor routes optional PPT design reference output and every other PPT/PPTX generation request.

In the A/B/C routing model, PPT design output may appear in Flow A after the user confirms the post-report optional branch, or in Flow C when the user asks for PPT-only or custom PPT output.

Read `references/ppt_skill_routing_policy.md` before any PPT task. Current external PPT skills:

1. `guizang-ppt-skill-main` - default route for a normal single-style PPT or HTML deck.
2. `ppt-master-main` - use when the user explicitly wants multiple different PPT styles or broader design-direction exploration.

Before calling either external skill, convert the user's PPT request into that skill's required brief format. Do not pass raw user phrasing directly into the external PPT skill. If the user does not specify page count, generate at most 30 pages for a single PPT request.

## External Integration

Use PPT skills as external workflows, not as copied source code.

```text
GUIZANG_PPT_ROOT = ..\guizang-ppt-skill-main
GUIZANG_PPT_SKILL = ..\guizang-ppt-skill-main\SKILL.md
PPT_MASTER_ROOT = ..\ppt-master-main
PPT_MASTER_SKILL = ..\ppt-master-main\skills\ppt-master\SKILL.md
PPT_MASTER_PROJECTS = ..\ppt-master-main\projects
```

These defaults are resolved relative to the AdPlan Auditor repository because the migrated projects share one parent directory. Use environment variables with the same names, or `ADPLAN_EXTERNAL_ROOT`, to override the defaults.

Before running this branch, verify the chosen PPT route:

- For default route:
  - `GUIZANG_PPT_ROOT` exists.
  - `GUIZANG_PPT_SKILL` exists.
- For multi-style / PPTmaster route:
- `PPT_MASTER_ROOT` exists.
- `PPT_MASTER_SKILL` exists.
- `PPT_MASTER_ROOT\requirements.txt` exists.
- The user explicitly asked for PPT design reference output.

## PPT Skill Selection

Default to `guizang-ppt-skill-main` for normal PPT design needs. Use `ppt-master-main` only when the user asks for multiple different PPT styles, multiple design alternatives, or an explicitly richer PPTmaster-style exploration.

Before invoking `guizang-ppt-skill-main`, prepare a concise deck brief:

- title
- target audience
- presentation scenario
- page count, max 30 pages unless fewer pages are requested
- style A/B recommendation if inferable
- page-by-page outline
- assets and image handling notes
- forbidden copy/visual elements

Before invoking `ppt-master-main`, prepare the richer PPTmaster handoff brief and confirmations below.

## Required PPTmaster Pre-Handoff Confirmation

Before executing PPTmaster beyond project/source preparation, AdPlan Auditor must derive and present PPTmaster's Eight Confirmations from the completed analysis report and available design references:

1. Canvas format.
2. Page count range.
3. Target audience and use case.
4. Style objective.
5. Color scheme.
6. Icon usage approach.
7. Typography plan.
8. Image usage approach.

This confirmation is part of the PPTmaster pre-work, not an optional courtesy. Use `策划参考值评估`, `可参考案例`, `创意修改建议`, the original proposal summary, and generated design reference images to make concrete recommendations. Then wait for explicit user confirmation or modification before writing PPTmaster `design_spec.md`, generating SVG pages, or exporting PPTX.

## Global PPT Rule

The approved routes for PPT design output are `guizang-ppt-skill-main` and `ppt-master-main`.

Route all of the following through the PPT skill routing policy:

- `PPT设计参考`
- report-to-PPT conversion
- PPT examples or demo slides
- image-to-PPT assembly
- PPT template generation
- PPTX editing, regeneration, preview, or export
- any user wording such as `生成PPT`, `做一版PPT`, `生成两页PPT`, `把图片放进PPT`, `导出PPTX`

Do not use local AdPlan Auditor scripts, artifact-tool presentation JSX, python-pptx, manual OOXML, PowerPoint COM automation, or any other non-approved route to create PPT/PPTX files.

## Trigger

Run this branch only when the user asks for one of:

- `PPT设计参考`
- `PPT设计`
- `PPTmaster`
- `生成PPT参考`
- `做一版PPT`
- `生成PPT`
- `生成两页PPT`
- `做PPT示例`
- `把图片放进PPT`
- `导出PPTX`
- `把报告转成PPT设计参考`

Do not run this branch automatically after the report. After the report, only ask whether the user wants `创意设计参考图` or `PPT设计参考`.

In Flow C, if PPT is the user's primary requested output, start preview confirmation immediately after the chosen PPT skill output is available and put the PPT module first:

```powershell
python scripts/preview_server.py <output_folder> --ppt-project <pptmaster_project_path> --module-order ppt,report,design --background
```

## Inputs

Preferred inputs:

1. Completed `策划参考值评估` XLSX report.
2. Original user proposal file or compact extraction JSON.
3. User PPT style preferences, if provided.
4. Optional explicit PPTmaster template directory path, if the user provides one.

If no style preference is provided, derive a PPT design brief from:

- `策划参考值评估`: module scores and visual design findings.
- `可参考案例`: usable reference cases and source notes.
- `创意修改建议`: differentiated creative direction.

## Output Intent

PPTmaster output should be treated as `PPT设计参考`, not the primary evaluation report.

Possible output artifacts:

- PPT design brief.
- PPTmaster project folder under `PPT_MASTER_PROJECTS`.
- `design_spec.md` and `spec_lock.md`.
- SVG pages.
- Live preview artifacts if PPTmaster starts preview.
- Editable `.pptx` when export completes.

## Handoff Brief Requirements

When preparing a PPTmaster request from an AdPlan report, include:

- The Eight Confirmations derived from the analysis report, with the user's approval state once confirmed.
- Project title and brand.
- Target audience and presentation purpose.
- Recommended page count or deck scope.
- Core narrative from the report.
- Visual design findings from `视觉设计`.
- Differentiation priorities from `创意修改建议`.
- Things not to copy from reference cases.
- Any allowed brand colors, fonts, logos, or template paths.
- Required output format, usually `ppt169` unless the user requests otherwise.
- Any generated design reference images that should be used as source assets.

## Safety and Boundary

- Do not ask PPTmaster to copy a reference case's logo, layout, slogan, trademarked character, or exact visual system.
- Do not use same-company excluded materials as the design model unless the user explicitly asks for internal style reuse.
- Do not fabricate a PPTX if PPTmaster export fails.
- Keep PPTmaster project files under `PPT_MASTER_ROOT\projects`; do not create a duplicate PPTmaster tree inside AdPlan Auditor.
- Do not create fallback PPTX output with local tooling when PPTmaster is blocked. Report the blocker instead.

## Operational Notes

PPTmaster is a strict workflow when the routed choice is `ppt-master-main`. Its own `SKILL.md` controls project initialization, strategist confirmation, SVG generation, preview, quality checks, and PPTX export.

When executing the PPT branch, read the chosen external PPT skill first and follow its gates. If the chosen workflow requires user confirmation, stop and wait for explicit user approval before proceeding.
