# 报告转PPT设计参考

将策划报告整理为外部 PPT skill 可接手的 deck brief、页纲和素材清单；外部生成后收拢到 PPT 模块预览。

## 外部 PPT Skill 路由

- 指定 Skill: `guizang-ppt-skill-main`
- 最大页数: `4`
- 输入来源: `E:\智能体作业\adplan-auditor-agent\outputs\full_function_test_changzhi_20260531\长治文旅策划_完整功能测试报告.xlsx`
- AdPlan 回收目录: `E:\智能体作业\adplan-auditor-agent\outputs\full_function_test_changzhi_20260531\ppt_report_ref`

## 推荐页纲

- P1｜封面与主题：标题、品牌、deck 目标和使用场景
- P2｜报告要点：关键结论、评分变化和最重要的发现
- P3｜结构化展开：分模块讲解关键证据与结论
- P4｜行动与收束：下一步建议、执行路径和待确认事项

## 输入摘要

- 策划参考值评估：11 行 / 11 列
- 可参考案例：14 行 / 15 列
- 创意修改建议：9 行 / 10 列
- 市场环境与机会分析：7 行 / 11 列
- 竞品品牌与产品分析：7 行 / 11 列
- 消费者洞察与用户画像：7 行 / 11 列
- 痛点概念与营销目标：7 行 / 8 列
- 策略推导与阶段规划：8 行 / 10 列
- 媒介排期与预算：9 行 / 9 列
- 问卷设计：9 行 / 9 列

## 生产约束

- PPT 内容、PPTX、HTML deck、SVG 预览页必须由外部 PPT skill 生成。
- AdPlan Auditor 只负责准备 brief、收拢外部产物、启动预览和最终打包。
- 不得在 AdPlan Auditor 内使用 python-pptx、OOXML、PowerPoint COM 或本地脚本生成 PPT/PPTX。
- 不复制参考案例的视觉设计、logo、slogan、版式或商标角色。
- 单次未指定页数时最多 4 页。
