# Search Strategy

Flow note: In `A 固定流程`, new users may not have installed or enabled the local MCP database. When `local_cases` is unavailable, continue with public web search only, record the limitation in the report and `可参考案例`, and do not block report generation solely because local MCP is missing.

## Default Search Mode

Default mode: `balanced_1to1`.

The evaluation should search local MCP resources and public web resources in a balanced 1:1 ratio.

The goal is not to search local first and stop if local is sufficient. The goal is to search both sources by default and keep their search effort and evidence mix approximately balanced.

## Goals

Find cases from local resources and public web sources that are meaningfully useful as planning references for the uploaded proposal's overall creative idea, insight copy, visual design, activity innovation, collaboration model, media plan, or budget structure.

The final evaluation should benefit from both:

- Local resource memory: internal or historical case references.
- Public web evidence: externally verifiable market references.

## 1:1 Source Ratio Rule

Apply the 1:1 ratio at three levels whenever possible.

### 1. Search Batch Ratio

For every local search batch, create a corresponding web search batch for the same proposal element.

Example:

| Element | Local Search | Web Search |
| ------- | ------------ | ---------- |
| 洞察文案 | local query for consumer insight / strategy copy | web query for consumer insight / strategy copy |
| 视觉设计 | local query for PPT style / KV / IP | web query for PPT style / KV / IP |
| 活动创新 | local query for participation mechanic | web query for participation mechanic |

### 2. Candidate Review Ratio

Inspect roughly the same number of useful local candidates and useful web candidates.

Default target:

- Local candidates inspected: 8-15.
- Web candidates inspected: 8-15.
- Keep the count close to 1:1 if evidence is available.

### 3. Final Evidence Ratio

When source quality allows, include a balanced mix in the final report.

Default target:

- Reference cases in `可参考案例`: roughly half local and half web.
- Score evidence in `策划参考值评估`: supported by both local and web sources where quality allows.

If one source has weaker evidence, do not force low-quality rows just to satisfy the ratio. Use the strongest evidence and state the limitation.

## Same-Company Exclusion

Before searching, infer the uploaded proposal owner and build exclusion terms.

Example exclusion terms:

- Brand Chinese name.
- Brand English name.
- Parent company.
- Product line names owned by the same brand.
- Campaign account names clearly owned by the same brand.

Do not score or cite same-company cases as planning reference value evidence.

If same-company resources are found:

- Log them in `可参考案例`.
- Mark `Include Status = 排除 - 同品牌/同公司`.
- Do not use them in score calculation unless the user explicitly requested same-company comparison.

## Query Generation

Generate search queries from each high-value module.

For each major module, create paired local and web queries:

- 1 direct query with campaign keywords.
- 1 mechanism query.
- 1 industry/category query.
- 1 platform query when relevant, e.g. 小红书, TikTok, Douyin, Instagram, YouTube.
- English query if the brand/category may have international cases.

Recommended query components:

- Industry + campaign mechanism.
- Consumer insight phrase + category.
- Strategy copy + audience pain point.
- Visual/IP idea + pop-up/store/activation.
- PPT style / KV / mascot / graphic elements.
- KOL/KOC + product category.
- Media schedule/budget + campaign proposal/case study.

## Local MCP Search Rules

Use `local_cases` MCP tools when available.

Local search should return concise results only:

- `top_k = 10` by default.
- Snippets should stay compact, ideally no more than 800 characters each.
- Do not open full local files unless a hit is likely to be useful.
- Open only the relevant page, slide, or chunk when local detail is needed.

Local results should be logged with:

- `Source Type = Local`.
- `Search Stage = Balanced Local Search`.
- `URL / Local File ID = local://...` or the MCP file ID.
- `Source Domain / Local Library = local_cases`.

## Public Web Search Rules

Use public web search for the paired web side of the 1:1 search plan.

Prefer:

- Official brand case pages.
- Campaign case study platforms.
- Advertising/marketing media.
- Agency portfolio pages.
- Platform marketing case pages.
- Event activation writeups.
- Public media budget or media plan references when available.

Use cautiously:

- Social posts without context.
- Reposted case summaries.
- Unsourced listicles.
- AI-generated pages.
- Forum comments.

Web results should be logged with:

- `Source Type = Web`.
- `Search Stage = Balanced Web Search`.
- The full URL.
- Source domain.

## Search Depth

Default minimum for a full proposal:

- At least 8 local search queries.
- At least 8 web search queries.
- At least 3 paired local/web query clusters for each major creative cluster when the proposal is complex.
- Inspect at least 8 local candidates and 8 web candidates when available.
- Include 3-8 final comparable reference cases in the report, aiming for local/web balance.

If sources are weak, state evidence limitations.

## Ratio Exception Handling

Do not force a bad 1:1 ratio with weak evidence.

If local evidence is insufficient:

- Use available local evidence.
- Use stronger web evidence.
- State in `策划参考值评估` that local evidence was limited.
- Record the limitation in `可参考案例` notes.

If web evidence is insufficient:

- Use available web evidence.
- Use stronger local evidence.
- State in `策划参考值评估` that public evidence was limited.
- Record the limitation in `可参考案例` notes.

If one source is unavailable:

- Continue with the available source if the user wants the evaluation to proceed.
- Clearly state the source limitation.
- Do not pretend the missing source was searched.

## Case Selection

A case may be included only if it has at least one concrete reference point:

- Similar concept logic or emotional hook.
- Similar consumer insight or strategy copy.
- Similar user participation mechanism.
- Similar challenge, test, game, or reward mechanism.
- Similar online-offline integration.
- Similar KOL/KOC structure.
- Similar visual/IP/store/product idea.
- Similar media schedule or budget model.

Do not include cases that are merely in the same category but lack concrete execution or expression overlap.

## Resource Logging

Every local hit and every web URL that is searched, opened, inspected, excluded, or used must be logged using the resource schema in `SKILL.md` and `excel_report_structure.md`.

Even excluded same-company results must be logged.
