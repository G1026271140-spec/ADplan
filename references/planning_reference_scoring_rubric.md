# Planning Reference Value Scoring Rubric

This rubric defines the user-facing metric `策划参考值`: how close a proposal is to usable market references, which parts can be learned from, and which parts need differentiated transformation.

## Score Scale

| Score | Meaning |
| ----- | ------- |
| 0-20 | Very low reference proximity. No strong match or only broad category overlap. |
| 21-40 | Low reference proximity. Some common market patterns, but no major structure or wording overlap. |
| 41-60 | Medium reference proximity. Several comparable structures, messages, design elements, or mechanics. |
| 61-80 | High reference overlap. Differentiated revision is recommended before reuse or presentation. |
| 81-100 | Very high reference overlap. Major reconstruction is recommended across multiple modules. |

## Top-Level Formula

```text
策划参考值 = 整体创意 * 0.3 + 洞察文案 * 0.3 + 视觉设计 * 0.3 + 活动创新 * 0.1
```

Score only the top-level modules that the user provides. If a module is absent, mark `未提供，不计分` and normalize the final score across the provided module weights.

Example:

```text
用户未提供视觉设计:
最终策划参考值 = (整体创意 * 0.3 + 洞察文案 * 0.3 + 活动创新 * 0.1) / 0.7
```

## Module 1: 整体创意, Weight 0.3

Use the existing creative structure inside this module.

| Internal Dimension | Internal Weight | What to Compare |
| ------------------ | --------------: | --------------- |
| Core concept / theme | 25% | Core idea, slogan logic, emotional hook, communication theme |
| Activity mechanism | 25% | Participation flow, challenge format, reward/game mechanism, offline interaction |
| Creative content structure | 20% | Content angles, creative modules, video/social structure, proposal narrative |
| Brand collaboration model | 10% | Cooperation model, partner selection, resource exchange, cross-industry partnership |
| Media and budget structure | 10% | Channel mix, launch rhythm, media schedule, KOL/KOC structure, budget allocation |
| Execution rhythm / conversion path | 10% | Campaign phases, launch path, online-offline integration, conversion funnel |

### SHIFT explanation layer

Use the SHIFT model as the explanation layer for `整体创意`, especially when the report needs to explain why the score is high, medium, or requires transformation.

The scoring question is not whether all five SHIFT dimensions are equally strong. The scoring question is whether the proposal shows a coherent creative mechanism:

- `Surprise` explains stopping power and abnormality.
- `Hybrid` explains recombination and cross-element novelty.
- `Immersion` explains participation and user involvement.
- `Frame Shift` explains reframing and conceptual change.
- `Transformation` explains product / brand / use-case redefinition.

Recommended wording in the report:

```text
主要依赖 Surprise + Hybrid，具备注意力和元素重组，但 Frame Shift 与 Transformation 较弱，因此整体创意更像常见话题包装，品牌自有资产沉淀不足。
```

Do not convert SHIFT into a separate top-level score unless the user explicitly requests an expanded diagnostic Add-on.

### ROTATE linkage

ROTATE is the differentiated transformation layer paired with `整体创意`.
Use it to explain how a common-looking idea can be turned into an ownable proposal:

- `Replace` for scene, object, role, or category replacement.
- `Opposite` for reversed perspective or reversed rule.
- `Twist` for exaggeration, paradox, or surreal expression.
- `Add` for layered accumulation or repeated participation.
- `Take away` for omission, blankness, or minimal expression.
- `Exchange` for role swap, symbol swap, or structural swap.

ROTATE should appear in the report as a recommendation, not as a reason to copy reference-case execution.

## Module 2: 洞察文案, Weight 0.3

Score this module when the user provides consumer analysis, dedicated insight pages, strategy copy, audience wording, or campaign message copy.

| Internal Dimension | Internal Weight | What to Compare |
| ------------------ | --------------: | --------------- |
| Consumer analysis expression | 25% | Segment description, consumer motivation, category behavior explanation |
| Core insight wording and logic | 30% | Insight sentence structure, emotional turn, problem-to-solution logic |
| Strategic deduction copy | 20% | How the proposal moves from market/user observation to campaign strategy |
| Audience pain point / emotional wording | 15% | Pain-point phrase, mood, empathy language, social identity framing |
| Slogan / campaign message | 10% | Tagline, campaign message, repeated key phrase |

Do not score this module if the proposal only lists a target audience without insight or copywriting.

## Module 3: 视觉设计, Weight 0.3

Score this module when the user provides PPT pages, visual descriptions, KV, IP/mascot drafts, posters, store displays, product visuals, or other design-related images.

| Internal Dimension | Internal Weight | What to Compare |
| ------------------ | --------------: | --------------- |
| PPT overall style / layout language | 20% | Page structure, typography hierarchy, layout rhythm, presentation visual system |
| KV / main visual direction | 25% | Hero image logic, focal composition, key visual metaphor |
| Visual elements / graphic symbols | 20% | Shapes, icons, patterns, props, color logic, repeated symbols |
| IP image / character setting | 20% | Mascot, character role, visual personality, character-scene relation |
| Materials, scenes, and other design images | 15% | Posters, merchandise, pop-up/store renderings, badges, stickers, packaging |

Do not score this module if the user only provides plain text and no visual direction.

## Module 4: 活动创新, Weight 0.1

Score this module when the proposal includes an activation, event, task, game, check-in, challenge, reward, or platform mechanic.

| Internal Dimension | Internal Weight | What to Compare |
| ------------------ | --------------: | --------------- |
| User participation method | 30% | How users enter, act, submit, share, or complete the experience |
| Incentive / task / check-in mechanism | 25% | Reward loop, task design, check-in rhythm, gamified interaction |
| Online-offline linkage | 20% | Digital-to-store path, pop-up/event integration, conversion handoff |
| Platform mechanic fit | 15% | Xiaohongshu, Douyin, WeChat, TikTok, Instagram, livestream, community mechanic |
| Spreadability / UGC space | 10% | Secondary creation, social sharing, challenge propagation, creator participation |

This module intentionally has a smaller top-level weight because part of activity structure is already covered under `整体创意`.

## Labels

| Label | Use When |
| ----- | -------- |
| 高参考重合 | Score is usually 61+ and the overlap is supported by concrete external evidence. |
| 可借鉴但需转化 | A useful reference exists, but direct reuse would look generic, close, or under-differentiated. |
| 低参考接近 | Only light or category-level reference proximity is present. |
| 原创性较强 | The proposal element is clearly differentiated or turns common patterns into ownable assets. |
| 未提供，不计分 | The proposal did not provide this top-level module or enough detail to judge it. |
| 需人工复核 | Evidence is indirect, conflicting, or insufficient for a confident score. |

## Confidence

Add confidence when useful:

- High: source directly supports the reference-overlap point.
- Medium: source supports a comparable structure but not exact execution.
- Low: weak or indirect source; use cautious language.

## Evidence Requirements

High reference-overlap claims require specific evidence from another brand or organization. Do not mark a module as high overlap based only on same-company material, broad category patterns, or unsupported inference.

## Final Evaluation

Use these final bands:

- 0-40: Low planning reference overlap.
- 41-60: Medium planning reference overlap.
- 61-80: High planning reference overlap; differentiated revision recommended.
- 81-100: Very high planning reference overlap; major reconstruction recommended.

The final result is a planning reference and differentiation evaluation, not a legal conclusion.
