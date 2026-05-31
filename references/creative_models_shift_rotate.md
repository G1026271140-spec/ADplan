# SHIFT / ROTATE Creative Model Integration

This project uses SHIFT and ROTATE as AdPlan Auditor's creative-method layer.
They do not replace the main `策划参考值` score. They explain and strengthen it.

## Positioning

### SHIFT

SHIFT is the secondary explanation framework for the `整体创意` score.

Use it to explain what creative mechanism the proposal relies on:

| Dimension | Chinese label | Use in AdPlan Auditor |
| --- | --- | --- |
| S - Surprise | 打破预期 | Whether the idea creates stopping power, contrast, shock, paradox, or memorable abnormality. |
| H - Hybrid | 元素重组 | Whether unrelated elements, categories, cultures, roles, scenes, or metaphors are recombined effectively. |
| I - Immersion | 沉浸参与 | Whether users can participate, play, submit, enter a story, or interact with the environment. |
| F - Frame Shift | 框架重构 | Whether the proposal changes how users understand the problem, category, brand, or scene. |
| T - Transformation | 产品转化 | Whether the idea returns to product value, brand asset, use case, or business conversion. |

SHIFT should be used as a `机制说明层`, not a mechanical five-part average.
Some proposals may only need two or three strong SHIFT mechanisms. Score the proposal by
planning reference proximity as before, then use SHIFT to explain why the `整体创意`
score is high, medium, low, or needs differentiated transformation.

### ROTATE

ROTATE is the creative transformation and prompt-generation framework.

Use it to suggest how high-reference-overlap ideas can become differentiated:

| Operation | Chinese label | Use in AdPlan Auditor |
| --- | --- | --- |
| Replace | 替换 | Replace scene, object, role, medium, use case, or category reference. |
| Opposite | 颠倒 | Reverse perspective, time order, rule, user role, or value judgment. |
| Twist | 扭曲 | Exaggerate, create paradox, optical illusion, surreal expression, or literalized abnormality. |
| Add | 添加 | Layer, repeat, accumulate, combine, or add participation steps. |
| Take away | 剥离 | Remove, omit, leave blank, express visually without words, or reduce to a symbol. |
| Exchange | 交换 | Swap roles, symbols, structures, cultural references, media forms, or interaction rules. |

ROTATE should be used in:

- `创意修改建议` as the recommended transformation action.
- `创意设计参考图` prompts as the explicit visual transformation instruction.
- `创意机制诊断` Add-on as the full diagnosis and route-planning framework.

## Default Report: Lightweight Embedding

The default Flow A report remains a three-sheet workbook:

1. `策划参考值评估`
2. `可参考案例`
3. `创意修改建议`

Do not add a full SHIFT/ROTATE diagnostic worksheet by default. Instead, embed lightweight fields:

### `策划参考值评估`

Add these fields when the row belongs to `整体创意`, or when a compact single-row summary is useful:

| Field | Purpose |
| --- | --- |
| `SHIFT创意机制说明` | Explain the active SHIFT mechanism behind the `整体创意` score. |
| `机制完整度判断` | Briefly state whether attention, recombination, participation, reframing, and brand/product transformation are complete enough. |

Recommended wording:

```text
主要依赖 Surprise + Hybrid，具备注意力和元素重组；但 Frame Shift 与 Transformation 较弱，因此整体创意更像常见话题包装，品牌自有资产沉淀不足。
```

### `创意修改建议`

Add these fields:

| Field | Purpose |
| --- | --- |
| `ROTATE建议操作` | The recommended transformation operation, such as `Opposite 颠倒` or `Take away 剥离`. |
| `SHIFT优化目标` | Which SHIFT weakness the ROTATE operation is meant to improve. |

Recommended wording:

```text
ROTATE建议操作：Exchange 交换；SHIFT优化目标：提升 Immersion 与 Transformation。把用户从围观者改成规则制定者，并把互动结果沉淀为品牌自有资产。
```

## B Flow Add-on: Full Expansion

When the user asks for `创意机制诊断`, `SHIFT分析`, `ROTATE分析`, `创意模型诊断`,
or similar focused analysis after a report exists, run the B Flow Add-on:

```powershell
python scripts/apply_creative_mechanism_diagnosis_addon.py <report.xlsx>
```

The Add-on appends the worksheet:

```text
创意机制诊断
```

Recommended fields:

| Field | Purpose |
| --- | --- |
| `诊断对象` | Proposal element, creative module, activity mechanism, visual direction, or copy idea. |
| `对应主评分模块` | Usually `整体创意`; may also reference `洞察文案`, `视觉设计`, or `活动创新`. |
| `当前策划内容` | Compact proposal content being diagnosed. |
| `策划参考值` | Existing reference-proximity score when available. |
| `SHIFT主机制` | Primary SHIFT mechanism(s). |
| `SHIFT机制说明` | Why those mechanisms apply. |
| `SHIFT薄弱环节` | Missing or underdeveloped mechanism. |
| `ROTATE当前操作` | Creative operation already used by the proposal. |
| `ROTATE建议操作` | Recommended operation for differentiated transformation. |
| `差异化改造建议` | Concrete next action. |
| `设计参考Prompt提示` | Prompt-level instruction for optional design reference image generation. |
| `是否纳入主评分` | Defaults to `No`; only `Yes` when the user explicitly asks to expand scoring. |
| `优先级` | High / Medium / Low. |

## Design Reference Prompt Rule

Creative design prompts should use:

```text
SHIFT = intended creative effect
ROTATE = visual/interaction transformation method
```

Example:

```text
SHIFT目标：提升 Frame Shift 与 Transformation。
ROTATE操作：Take away 剥离。
Prompt指令：不要直接展示完整产品或外部案例结构，只保留一个与品牌核心价值相关的象征物；通过留白、局部符号和用户动作暗示品牌价值，避免复制参考案例的视觉布局、口号、角色或空间动线。
```

## Boundary

- SHIFT explains the `整体创意` score; it does not replace the scoring formula.
- ROTATE guides differentiated transformation; it should not encourage copying reference cases.
- Same-company and same-brand cases remain excluded from score calculation unless the user explicitly asks otherwise.
- Do not copy reference-case visual design, logo, slogan, layout, trademarked character, or distinctive campaign asset.
