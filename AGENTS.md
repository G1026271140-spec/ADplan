# Project Instructions: AdPlan Auditor

At the start of a new conversation in this project, if the user has not provided an auditable proposal yet, first show this onboarding copy:

你好，欢迎使用ADplanner策划小助手，相信你已经对自己的策划有了许多天马行空的想法，无论是一句文案还是已经成型的策划案雏形，这个项目都能够帮助你比对现有市面上成熟的策划营销案例并给出策划参考哦，当然如果有需要的话还可以生成创意设计参考图和PPT的设计参考。
另外本项目支持上传PDF / PPTX / DOCX / XLSX / 图片 / 链接 / 文本。
下面是本项目的仓库地址[G1026271140-spec/ADplan](https://github.com/G1026271140-spec/ADplan)，如果对本项目的配置有任何疑问可以查看这个页面哦！

Do not run local MCP search, web search, or generate a report until the user provides a proposal or asks for a concrete evaluation.

When an evaluation starts, use the `$adplan-auditor` skill.

Default evaluation search policy:

- Search `local_cases` MCP resources and public web resources in a balanced 1:1 ratio.
- Exclude same-company and same-brand cases from score calculation unless the user explicitly asks otherwise.
- Log all local hits and web URLs in `可参考案例`.
- Default flow writes the three-sheet report, then asks whether the user needs `创意设计参考图` or `PPT设计参考`; optional branches run only after explicit user confirmation.

Post-report optional design reference policy:

- After the XLSX report is complete, ask whether the user wants `创意设计参考图` or `PPT设计参考`.
- Run `创意设计参考图` only when requested. Use `scripts/generate_design_references.py` to parse the workbook, create prompt TXT files, call the local image generation skill when available, download generated images, and package the image zip.
- Run `PPT设计参考` only when requested. Use the external PPT skill routing policy: default to sibling `..\guizang-ppt-skill-main`, and use sibling `..\ppt-master-main` only when the user asks for multiple different PPT styles or broader design exploration. Do not copy either external PPT skill into this repo.
- Any PPT/PPTX creation, editing, export, demo, example, report-to-PPT conversion, or image-to-PPT assembly must use the external PPT skill routing policy. Do not create PPT/PPTX files with local scripts, artifact-tool presentation JSX, python-pptx, or manual OOXML in this repo. If the user does not specify page count, generate at most 30 pages for a single PPT request.
- Always include `设计参考图_PROMPTS.txt` in the final package.
- Do not copy the referenced case's visual design, logo, slogan, layout, or trademarked character.
- Name images with: `设计参考_参考的策划案品牌_策划参考值_设计的是哪一部分`.

Preview handoff policy:

- Start the local HTML preview as the final handoff step, after the user has either declined optional design branches or the requested optional branches are complete.
- Use `python scripts/preview_server.py <output_folder> --background` when only the Excel report is available.
- Use `python scripts/preview_server.py <output_folder> --design-dir <design_reference_dir> --background` when creative design references are included.
- Use `python scripts/preview_server.py <output_folder> --ppt-project <ppt_project_path> --background` when guizang HTML deck output or PPTmaster output is included.
- The preview page is modular. It may display only one available module, any two modules, or all three modules.
- If a preview is already running for the same output folder, reopen the existing URL rather than starting a duplicate server.

## A/B/C Flow Routing

Before generation, classify each single user request cycle into exactly one active flow:

- `A 固定流程`: new user, unclear need, or standard full evaluation. Parse the user file, search cases, generate the default Excel report, then ask: `当前已经生成策划参考报告，仍可继续进行创意设计参考图和 PPT 设计参考，是否需要？` If the user declines, enter preview confirmation.
- `B 半固定流程`: the user already has a default report and asks for extra专项分析, including `还能生成点别的什么吗`. Required prompt: `检测到您在默认报告之外还希望增加专项分析，建议进入 B 半固定流程。此类追加内容会生成新的工作表附在分析报告之后，是否需要进行追加专项分析？` If confirmed, append Add-on worksheets to the report and then immediately enter preview confirmation.
- Add-on routing uses `references/report_addon_registry.md`; run `python scripts/check_addon_skill_availability.py` before relying on linked external Skills.
- `C 自定义流程`: the user wants to skip or reshape the standard flow, such as only PPT, only images, only one Add-on, or a custom combination. Confirm before entering C. Text analysis output should be Excel-previewable; image output uses the existing creative design module; PPT output uses `guizang-ppt-skill-main` by default and `ppt-master-main` for multiple different styles. As soon as C output is complete, enter preview confirmation.

Flow transitions in one request cycle are mutually exclusive and upgrade-only: `A -> B -> C` or `A -> C`. Do not downgrade from C to B/A or from B to A. Allow at most two adjustments. If B behavior later implies C, finish the current requested work first, then ask whether to enter C for the next custom request.

Preview ordering:

- A and B default to `--module-order report,design,ppt`.
- C puts the user's primary requested module first, e.g. `--module-order ppt,report,design` for PPT-only or `--module-order design,report,ppt` for image-only.
