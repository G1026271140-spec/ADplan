# 专项分析转PPT参考

将专项 Add-on 结果整理为外部 PPT skill 可接手的 deck brief、页纲和素材清单；外部生成后收拢到 PPT 模块预览。

## 外部 PPT Skill 路由

- 指定 Skill: `guizang-ppt-skill-main`
- 最大页数: `4`
- 输入来源: `E:\智能体作业\adplan-auditor-agent\outputs\addon_smoke_new_excel_20260530\base_report_with_new_addons.xlsx`
- AdPlan 回收目录: `E:\智能体作业\adplan-auditor-agent\outputs\ppt_reference_smoke_20260530\addon_to_ppt_external`

## 推荐页纲

- P1｜封面与定位：专项主题、deck 目标和适合受众
- P2｜专项结论：核心发现与可讲述的结构
- P3｜落地建议：如何把专项分析转成 PPT 叙事

## 输入摘要

- BaseReport：2 行 / 2 列
- 媒介排期与预算：5 行 / 14 列
- 可参考案例：7 行 / 15 列
- 问卷设计：5 行 / 14 列
- 短视频脚本设计：5 行 / 14 列

## 生产约束

- PPT 内容、PPTX、HTML deck、SVG 预览页必须由外部 PPT skill 生成。
- AdPlan Auditor 只负责准备 brief、收拢外部产物、启动预览和最终打包。
- 不得在 AdPlan Auditor 内使用 python-pptx、OOXML、PowerPoint COM 或本地脚本生成 PPT/PPTX。
- 不复制参考案例的视觉设计、logo、slogan、版式或商标角色。
- 单次未指定页数时最多 4 页。
