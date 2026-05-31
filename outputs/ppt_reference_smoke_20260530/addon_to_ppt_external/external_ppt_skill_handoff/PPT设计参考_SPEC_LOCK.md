# PPT Reference Spec Lock

route: guizang-ppt-skill-main
module: ppt
max_pages: 4
success_condition: external_ppt_project_collected

page_focus:
P1: 专项主题、deck 目标和适合受众
P2: 核心发现与可讲述的结构
P3: 如何把专项分析转成 PPT 叙事

required_external_outputs:
- guizang route: index.html and related assets
- ppt-master route: exports/*.pptx and svg_final/*.svg or svg_output/*.svg

forbidden:
- local PPTX generation inside AdPlan Auditor
- treating a handoff-only folder as final output
- copying reference-case layouts, logos, slogans, or trademarked assets
