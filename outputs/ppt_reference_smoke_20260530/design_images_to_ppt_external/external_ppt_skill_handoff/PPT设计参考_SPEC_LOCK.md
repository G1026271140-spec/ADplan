# PPT Reference Spec Lock

route: guizang-ppt-skill-main
module: ppt
max_pages: 4
success_condition: external_ppt_project_collected

page_focus:
P1: 主题图像与 deck 风格方向
P2: 从素材到页面的顺序建议
P3: PPT 模块中的收尾页与注释

required_external_outputs:
- guizang route: index.html and related assets
- ppt-master route: exports/*.pptx and svg_final/*.svg or svg_output/*.svg

forbidden:
- local PPTX generation inside AdPlan Auditor
- treating a handoff-only folder as final output
- copying reference-case layouts, logos, slogans, or trademarked assets
