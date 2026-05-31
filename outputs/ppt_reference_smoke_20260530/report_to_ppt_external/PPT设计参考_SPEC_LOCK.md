# PPT Reference Spec Lock

route: guizang-ppt-skill-main
module: ppt
max_pages: 4
success_condition: external_ppt_project_collected

page_focus:
P1: 标题、品牌、deck 目标和使用场景
P2: 关键结论、评分变化和最重要的发现
P3: 分模块讲解关键证据与结论
P4: 下一步建议、执行路径和待确认事项

required_external_outputs:
- guizang route: index.html and related assets
- ppt-master route: exports/*.pptx and svg_final/*.svg or svg_output/*.svg

forbidden:
- local PPTX generation inside AdPlan Auditor
- treating a handoff-only folder as final output
- copying reference-case layouts, logos, slogans, or trademarked assets
