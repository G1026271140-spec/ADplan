# Excel Planning Reference Value Report Structure

The final output should be a compact `.xlsx` workbook with three sheets. Use Chinese sheet names when the user writes in Chinese.

The three sheets below are the required default report for Flow A. Optional专项 Add-ons in Flow B, or custom Excel outputs in Flow C, may append extra worksheets when the user explicitly asks for focused analysis. See `references/flow_routing_policy.md` and `references/report_addons.md`.

## Workbook Sheets

1. `策划参考值评估`
2. `可参考案例`
3. `创意修改建议`

Optional Add-on example:

- `竞品广告分析` - added only when the user asks for competitor ad, ad-library, competitor messaging, competitor creative, or platform advertising analysis.

## 1. 策划参考值评估

Purpose: Give the top-level planning reference value, module scores, weighted calculation, and differentiation judgment.

Recommended layout:

- Row 1: Title, e.g. `策划参考值评估 - 总览与模块评分`
- Row 2: Scope note, e.g. `基于用户上传方案、本地案例库与公开市场案例的策划参考值评估`
- Rows 4-10: KPI-style summary fields.
- Rows 12 onward: Module scoring table.

Summary fields:

| Field | Meaning |
| ----- | ------- |
| 项目名称 | Proposal title / brand / campaign name |
| 核心判断 | Overall planning reference value and differentiation judgment |
| 总策划参考值 | Normalized final score across provided modules |
| 已评分模块 | Provided modules that were scored |
| 未评分模块 | Missing modules marked as `未提供，不计分` |
| 高参考重合点数量 | Count of high reference-overlap items |
| 主要可借鉴方向 | External reference directions worth learning from |
| 本地/网络证据比例 | Actual local vs web evidence ratio, target 1:1 |
| 优先修改方向 | Highest-priority differentiation actions |

Module scoring table columns:

| 一级模块 | 二级维度 | 用户方案内容 | 可参考案例/来源 | 参考接近点 | 策划参考值 | 模块权重 | 加权得分 | 判断标签 | 差异化说明 | SHIFT创意机制说明 |
| -------- | -------- | ------------ | --------------- | ---------- | ---------: | -------: | --------: | -------- | ---------- | ---------------- |

Required top-level modules:

- `整体创意`
- `洞察文案`
- `视觉设计`
- `活动创新`

Lightweight embedded fields for the `整体创意` rows:

- `SHIFT创意机制说明`
- `机制完整度判断`

Fill rules:

- Score only modules that the user actually provided.
- If a module is missing, write `未提供，不计分` and do not include its weight in the final denominator.
- Use `高参考重合`, `可借鉴但需转化`, `低参考接近`, `原创性较强`, `未提供，不计分`, or `需人工复核`.
- Keep source identifiers compact; detailed source logging belongs in `可参考案例`.
- Do not use same-company cases as score evidence.
- If local/web evidence could not maintain 1:1, explain why in the summary.

## 2. 可参考案例

Purpose: Combine case-reference and source-log functions into one sheet. It records usable reference cases, searched local resources, searched web URLs, excluded same-company materials, and candidates that were not used.

Title row:

`可参考案例 - 本地与公开案例记录`

Subtitle row:

`默认按本地案例库与公开网络案例 1:1 检索；同品牌/同公司材料只记录为排除项，不纳入策划参考值评分`

Table columns:

| Search Batch | 来源类型 | 检索阶段 | 检索词 | 案例名称/页面标题 | 品牌/组织 | 来源链接/本地ID | 来源域名/本地库 | 可参考内容 | 对应用户方案模块 | 参考价值 | 是否纳入评分 | 排除原因 | 证据类型 | 备注 |
| ------------ | -------- | -------- | ------ | ----------------- | --------- | --------------- | --------------- | ---------- | ---------------- | -------- | ------------ | -------- | -------- | ---- |

Source values:

- `Local`
- `Web`

Include values:

- `Yes`
- `No`

Exclusion/status examples:

- blank for included rows
- `排除 - 同品牌/同公司`
- `排除 - 不相关`
- `排除 - 弱证据`
- `Candidate - not used`

Fill rules:

- Log every searched, opened, inspected, excluded, or used local resource and web URL.
- Same-company results may appear here but must be excluded from scoring.
- Each included web row must have a URL.
- Each included local row must have a local file ID or safe local source identifier.
- Explain concrete reference value, not only category resemblance.
- Record source imbalance notes when 1:1 cannot be achieved.

## 3. 创意修改建议

Purpose: Turn reference findings into concrete differentiated revisions.

Title row:

`创意修改建议 - 可参考内容的差异化转化`

Subtitle row:

`把可参考案例转化为用户自己的创意资产，避免直接复用外部案例的表达、视觉、机制或品牌符号`

Table columns:

| 修改模块 | 当前问题 | 可参考方向 | 不建议直接复用的部分 | 建议改法 | ROTATE建议操作 | SHIFT优化目标 | 示例表达/玩法 | 对应策划参考值模块 | 优先级 |
| -------- | -------- | ---------- | -------------------- | -------- | --------------- | ------------- | ------------- | ------------------ | ------ |

Recommended modification modules:

- 核心概念修改
- 洞察文案修改
- 活动机制修改
- 视觉设计修改
- IP / KV 修改
- 内容传播修改
- 线下/门店修改
- 媒介节奏修改

Recommended ROTATE labels:

- Replace 替换
- Opposite 颠倒
- Twist 扭曲
- Add 添加
- Take away 剥离
- Exchange 交换

Fill rules:

- Be concrete and executable.
- Explain what can be learned from the reference case and what should not be copied.
- Prioritize high reference-overlap rows first.
- Avoid legal conclusions.
- Use wording such as `差异化处理`, `可转化借鉴`, `重构表达`, `强化品牌自有资产`.
- Do not use wording that encourages directly copying a case.

## Optional Add-on Sheet: 创意机制诊断

Purpose: Add a focused SHIFT / ROTATE diagnostic worksheet when the user asks for `创意机制诊断`, `SHIFT分析`, `ROTATE分析`, `整体创意机制说明`, or a deeper explanation of how the `整体创意` score is formed.

This sheet expands the lightweight embedded `SHIFT创意机制说明` field used in the default report.

Recommended columns:

| 诊断对象 | 对应主评分模块 | 当前策划内容 | 策划参考值 | SHIFT主机制 | SHIFT机制说明 | SHIFT薄弱环节 | ROTATE当前操作 | ROTATE建议操作 | 差异化改造建议 | 设计参考Prompt提示 | 是否纳入主评分 | 优先级 | 备注 |
| -------- | -------- | ------------ | ---------: | -------- | ------------ | ------------ | ------------ | --------------- | -------------- | ---------------- | -------------- | ------ | ---- |

Fill rules:

- Keep `整体创意` as the first diagnostic target.
- Use `SHIFT` to explain the creative mechanism, not to replace the main planning-reference score.
- Use `ROTATE` to turn the diagnosis into a specific transformation route.
- Set `是否纳入主评分` to `No` by default.
- If the user explicitly asks to expand the scoring scope, record that in the report and set the affected rows to `Yes`.
- Make the `设计参考Prompt提示` column concrete enough to guide `创意设计参考图` prompt generation.

## Optional Add-on Sheet: 竞品广告分析

Purpose: Add a focused competitor advertising analysis when the user says the competitor analysis is weak or asks for竞品广告、广告库、竞品投放、竞品文案 or竞品视觉专项分析.

This sheet is generated by `scripts/apply_competitive_ads_addon.py` after `competitive-ads-extractor` or an equivalent workflow produces structured JSON/CSV.

Recommended columns:

| 竞品品牌 | 平台/渠道 | 广告或案例标题 | 来源链接 | 来源域名 | 核心卖点 | 目标人群 | 痛点/需求 | 文案钩子 | CTA | 视觉方向 | 活动机制 | 与本案相似点 | 与本案差异点 | 可借鉴方向 | 不建议照搬的元素 | 证据可信度 | 素材截图/文件 | 是否纳入主评分 | 备注 |
| -------- | -------- | -------------- | -------- | -------- | -------- | -------- | ---------- | -------- | --- | -------- | -------- | ------------ | ------------ | ---------- | ---------------- | ------------ | -------------- | ---------------- | ---- |

Fill rules:

- Add this sheet only on explicit user request.
- Append all public URLs and ad-library sources to `可参考案例`.
- Default `是否纳入主评分` to `No`.
- If the user explicitly asks to include this Add-on in scoring, update the affected module scores and record the changed scoring口径 in `策划参考值评估`.
- Do not copy competitor copy, visual layout, logo, character, slogan, or trademarked assets.
- After adding this or any future Add-on sheet, start preview confirmation. Add-on sheets are previewed inside the report module.
