# Design Reference Policy

This file defines optional post-report design reference flows for AdPlan Auditor.

Design reference is not part of the default evaluation. It runs only when the user explicitly asks, confirms the Flow A optional-branch prompt, or enters Flow C with an image/design-only custom request.

## Branches

There are two design-reference branches:

1. `创意设计参考`: generate differentiated campaign design prompts/images from high reference-overlap report rows.
2. `PPT设计参考`: use the external PPT skill routing policy to create PPT design reference output.

The two branches may be run separately or together when requested.

All PPT/PPTX output must use the external PPT skill routing policy. If a user asks to turn creative reference images into PPT pages, create the routed PPT-skill brief and run the chosen external PPT skill; do not assemble PPT/PPTX inside AdPlan Auditor.

## Branch A: 创意设计参考

### Purpose

After the XLSX `策划参考值评估` report is produced, generate design-reference image prompts and optional rendered reference images for the high reference-overlap parts of the report.

The images are not meant to copy the reference case. They are meant to provide differentiated design directions that transform useful references into more original campaign assets.

### Trigger

Run this branch when the user asks for:

- 创意设计参考
- 设计参考图
- visual references
- image prompts
- rendered design reference images
- prompt package

Do not run this branch during onboarding mode or immediately after report generation unless the user explicitly requested it.

In Flow A, run this branch only after the user confirms the post-report prompt: `当前已经生成策划参考报告，仍可继续进行创意设计参考图和 PPT 设计参考，是否需要？`

In Flow C, if the user's primary requested output is creative design images, generate the requested image outputs and immediately start preview confirmation with the design module first:

```powershell
python scripts/preview_server.py <output_folder> --design-dir <design_reference_dir> --module-order design,report,ppt --background
```

### Input

Primary input:

- The generated XLSX evaluation report.

Preferred source sheets:

1. `策划参考值评估`
2. `创意修改建议`
3. `可参考案例`

Required extraction fields when available:

- High reference-overlap part / proposal element.
- Reference campaign brand or case brand.
- Planning reference value.
- SHIFT creative mechanism, if the report already explains `整体创意` through a mechanism layer.
- ROTATE differentiation operation, if the report already proposes a transformation route.
- Reference-overlap reason.
- Judgment label.
- Optimization suggestion.
- Revised direction.
- Evidence URL or local file ID.

### Selection Rules

Generate prompts for rows that meet at least one condition:

- `策划参考值` is >= 61.
- Judgment label contains `高参考重合`, `高可参考`, `中等偏高可参考`, `需差异化处理`, `High`, or `Reference overlap`.
- The row appears in a high-priority modification section.

Default limits:

- Generate at most 8 design reference prompts per report.
- Prioritize the highest planning reference values first.
- Prefer varied design parts instead of producing many images for the same part.

### Prompt Principles

Every generated image prompt should:

1. Use the evaluation report's optimization direction, not the high-overlap reference case design.
2. Avoid direct copying of the referenced case.
3. Avoid existing brand logos, copyrighted characters, trademarks, or exact campaign names unless the user explicitly provides rights and asks to use them.
4. Use `SHIFT` as the intended creative effect, and use `ROTATE` as the concrete transformation method.
5. Describe an original design direction that reduces high reference overlap.
6. Specify the design object, composition, atmosphere, visual elements, and intended marketing scenario.

Recommended prompt pattern:

```text
SHIFT目标：提升 Frame Shift 与 Transformation。
ROTATE操作：Take away 剥离。
Prompt指令：不要直接展示完整产品或外部案例结构，只保留一个与品牌核心价值相关的象征物；通过留白、局部符号和用户动作暗示品牌价值，避免复制参考案例的视觉布局、口号、角色或空间动线。
```

### Naming Rule

Each generated design reference image must use this naming pattern:

```text
设计参考_参考的策划案品牌_策划参考值_设计的是哪一部分.png
```

### Prompt Packaging Rule

Always include the prompts in the final package.

Required prompt artifacts:

1. One combined TXT file:
   - `设计参考图_PROMPTS.txt`
2. One prompt TXT file per image:
   - Same base name as the image, with `_PROMPT.txt` suffix.

The final image zip should contain:

- All downloaded design reference images.
- All per-image prompt TXT files.
- The combined prompt TXT file.
- A manifest file recording planning reference value, design part, reference brand, prompt, image URL, local filename, and generation status.

### Failure Handling

If image generation fails:

- Still output the prompt TXT files.
- Record failed generations in the manifest.
- Do not fabricate a local image file.
- Report which prompts failed and why.

If the image-generation skill is unavailable:

- Generate and package prompt TXT files only.
- State that image rendering was skipped because the generation script was unavailable.

## Branch B: PPT设计参考

Use `references/ppt_design_reference_policy.md`.

The PPT branch is an external integration with approved PPT skills:

```text
GUIZANG_PPT_ROOT = ..\guizang-ppt-skill-main
GUIZANG_PPT_SKILL = ..\guizang-ppt-skill-main\SKILL.md
PPT_MASTER_ROOT = ..\ppt-master-main
PPT_MASTER_SKILL = ..\ppt-master-main\skills\ppt-master\SKILL.md
```

The paths above use the sibling-directory migration layout and can be overridden with `PPT_MASTER_ROOT`, `PPT_MASTER_SKILL`, or `ADPLAN_EXTERNAL_ROOT`.

Do not copy external PPT skill files into this project. Use them as separate projects/workflows.

For any PPT/PPTX generation, including simple example slides from generated images, follow `references/ppt_skill_routing_policy.md`, `references/ppt_design_reference_policy.md`, and the chosen external skill's own `SKILL.md`. Do not use local presentation scripts or fallback PPT builders.
