# PPT Skill Routing Policy

AdPlan Auditor uses two external PPT skills:

1. `guizang-ppt-skill-main`
2. `ppt-master-main`

The user's PPT requirement must be converted into the input format required by the chosen skill before the skill is called. Do not pass raw user phrasing straight through without a brief PPT design brief, page plan, and asset/constraint summary.

## Default Routing

- Default choice: `guizang-ppt-skill-main`
- Use it when the user asks for a normal PPT, a single PPT style, a single coherent deck direction, or a standard presentation derived from the report.
- Keep single-request PPT output to at most 30 pages unless the user explicitly asks for fewer pages.

## Escalation Routing

Use `ppt-master-main` when the user explicitly asks for:

- multiple different PPT styles
- multiple alternative design directions
- a stronger design exploration split
- report-to-PPT conversion that needs broader deck synthesis

If the request is still simple and one-directional, stay with `guizang-ppt-skill-main`.

## Conversion Before Call

Before invoking either PPT skill, convert the request into a brief that includes:

- project title
- audience
- purpose
- recommended page count
- core narrative
- style direction
- preferred visuals
- forbidden elements
- source materials

For `guizang-ppt-skill-main`, keep the brief concise and presentation-oriented.

For `ppt-master-main`, use the richer PPTmaster pre-handoff brief and the eight confirmations when applicable.

## Flow Interaction

- In Flow A, after the report is complete, ask whether the user wants PPT design reference.
- In Flow B, if the Add-on request includes PPT work, still route through the PPT skill policy above.
- In Flow C, if the user asks only for PPT output, route directly to the appropriate PPT skill and then open preview confirmation immediately.

## Preview

- `guizang-ppt-skill-main` outputs an HTML deck. Preview it with the PPT module first.
- `ppt-master-main` outputs the PPTmaster project/preview/export bundle. Preview it with the PPT module first as well.

Use the existing modular preview page; only the underlying PPT route changes.
