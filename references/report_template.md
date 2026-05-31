# Report Template

Use the workbook structure in `excel_report_structure.md`.

If generating Markdown instead of XLSX, output one Markdown section per sheet:

1. `策划参考值评估`
2. `可参考案例`
3. `创意修改建议`

The preferred final artifact is `.xlsx`.

## Flow-Specific Output Rules

- `A 固定流程`: generate the default three-sheet workbook, then ask whether the user needs creative design reference images or PPT design reference. If declined, enter preview confirmation.
- `B 半固定流程`: keep the existing report and append Add-on worksheets after the default sheets. Add-on output must be previewable in the report module. Enter preview confirmation immediately after the Add-on output is written.
- `C 自定义流程`: generate only the requested content. Any text or analysis output should be written as Excel workbook content so the existing preview page can show it. If the requested content is image or PPT output, keep the existing design/PPT preview modules and put the requested module first with `--module-order`.

When the user asks for `创意机制诊断`, `SHIFT分析`, or `ROTATE分析`, keep the default three sheets and append the `创意机制诊断` worksheet as a B-flow Add-on. The embedded default-report fields remain lightweight; the Add-on carries the full diagnosis.

## Filling Rules

- Match the report's requested level of specificity.
- Use concise but complete cells.
- Do not overfill cells with long paragraphs.
- Use labels `高参考重合`, `可借鉴但需转化`, `低参考接近`, `原创性较强`, `未提供，不计分`, and `需人工复核` consistently.
- Put all public links as plain URLs in source columns.
- Put local evidence as local file IDs or safe local identifiers.
- Use both local and web evidence with a target 1:1 ratio when quality allows.
- Do not include same-company cases in score calculation.
- Include same-company discovered local hits or URLs only in `可参考案例`, marked as excluded.
- If local/web balance cannot be achieved, explain why in `策划参考值评估` and in `可参考案例` notes.
- Keep final language oriented around reference value, differentiated transformation, and creative improvement.
