# Source Selection Policy

Flow note: In `A 固定流程`, if a new user does not have the local MCP database installed or available, use public web resources only and mark the local-source limitation. When local MCP is available, keep the default balanced local/web policy.

## Available Source Modes

### balanced_1to1

Search local resources and public web resources in an approximately 1:1 ratio.

This is the default mode.

Use when:

- The user asks for `策划参考值评估`, reference case evaluation, creative reference comparison, or differentiated revision.
- The user does not specify source preference.
- Both local MCP and web search are available.

### local_only

Search only the local case library.

Use when:

- The user explicitly requests local-only search.
- The task is internal case reuse checking.
- Public market verification is not needed.

### web_only

Search only public web resources.

Use when:

- The user explicitly requests web-only search.
- The local MCP tool is unavailable.
- The task requires only publicly verifiable market cases.

### local_first

Search local resources first and search the web only if local evidence is insufficient.

Use only when the user explicitly requests local-first fallback behavior.

## Default Rule

Default source mode: `balanced_1to1`.

In `balanced_1to1` mode:

1. Build paired local and web search queries for each major planning element.
2. Search the local MCP library using `local_cases`.
3. Search the public web for the paired query.
4. Keep local and web search batch counts approximately equal.
5. Inspect roughly equal numbers of useful local and web candidates when available.
6. Merge evidence and remove repeated records.
7. Apply same-company exclusion.
8. Log all local hits and web URLs in `可参考案例`.
9. Explain any imbalance when one source has insufficient usable evidence.

## Same-Company Exclusion

For all source modes:

- Exclude same-brand cases.
- Exclude same-company cases.
- Exclude same-group cases.
- Exclude same-agency internal proposals when identifiable.
- Excluded results may be logged, but must not be used as score evidence unless the user explicitly asks for same-company comparison.

## Evidence Priority

When both local and web evidence exist:

1. Public web evidence is stronger for externally verifiable market references.
2. Local evidence is stronger for internal historical memory and case-library references.
3. The report should use both when available, with a target 1:1 ratio.
4. Do not mark high reference overlap based only on weak or generic local snippets.
5. Do not mark high reference overlap based only on web sources that lack concrete execution details.

## Failure and Limitation Notes

If one source is unavailable or weak, do not fabricate balance.

Write a limitation note such as:

- `本地案例库可用证据不足，因此公开网络案例占比高于本地案例。`
- `公开网络可核验证据不足，因此本地案例库证据占比高于网络案例。`
- `local_cases MCP 未可用，本次仅基于公开网络检索。`
