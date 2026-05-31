# 创意图整理成PPT参考

将创意设计参考图整理为外部 PPT skill 可接手的 deck brief，强调图片编排、页序和最终 PPT 模块预览。

## 外部 PPT Skill 路由

- 指定 Skill: `guizang-ppt-skill-main`
- 最大页数: `4`
- 输入来源: `E:\智能体作业\adplan-auditor-agent\outputs\design_addon_smoke_20260530\kv_live`
- AdPlan 回收目录: `E:\智能体作业\adplan-auditor-agent\outputs\ppt_reference_smoke_20260530\design_images_to_ppt_external`

## 推荐页纲

- P1｜封面与风格锚点：主题图像与 deck 风格方向
- P2｜图片整理：从素材到页面的顺序建议
- P3｜叙事收束：PPT 模块中的收尾页与注释

## 输入摘要

- 设计图：1 张
- Prompt 文件：1 个
- 设计参考_原创品牌_Add-on_平面广告KV海报设计参考图.jpg

## 生产约束

- PPT 内容、PPTX、HTML deck、SVG 预览页必须由外部 PPT skill 生成。
- AdPlan Auditor 只负责准备 brief、收拢外部产物、启动预览和最终打包。
- 不得在 AdPlan Auditor 内使用 python-pptx、OOXML、PowerPoint COM 或本地脚本生成 PPT/PPTX。
- 不复制参考案例的视觉设计、logo、slogan、版式或商标角色。
- 单次未指定页数时最多 4 页。
