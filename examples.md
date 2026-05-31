# Examples

## Startup / Onboarding Request

```text
$adplan-auditor 请先告诉我这个项目可以做什么、支持什么文件格式、策划案最好包含哪些内容。
```

Expected behavior: show the onboarding guide only. Do not search the local library, search the web, or generate an audit report.

## Chinese Audit Request

```text
$adplan-auditor 请审查这个小红书整合营销策划案。本地案例库和网络公开案例按 1:1 的比例检索和参考。最终输出 Excel 审核报告，结构参考模板：执行摘要、提案内容提取、相似案例研究、相似度对比、创新分析、优化方案、修订创意方向、风险评估、URL汇总。只对比其他品牌案例，不要把同品牌/同公司的策划案纳入查重。
```

## English Audit Request

```text
Use $adplan-auditor to audit this campaign proposal. Search the local case library and public web cases in a balanced 1:1 ratio. Produce an Excel-style similarity audit report. Compare only against cases from other brands, log all local hits and web URLs, and use compact extraction before reading full PPTX/PDF/DOCX content.
```

## Local-Only Request

```text
$adplan-auditor 这次只检索本地案例库，不做网络搜索。请审查这个策划案并输出 Excel 风格报告。
```

## Web-Only Request

```text
$adplan-auditor 这次只看网络公开案例，不检索本地案例库。请审查这个策划案并输出 Excel 风格报告。
```

## Compact Extraction

```bash
python scripts/extract_compact.py proposal.pptx --out compact_proposal.json --max-chars 16000
python scripts/build_search_queries.py compact_proposal.json --out search_queries.json --max-queries 24
```

## Audit + Design Reference Images

```text
$adplan-auditor 请审查这个策划案，本地案例库和网络公开案例按 1:1 的比例检索和参考。完成 XLSX 审核报告后，请针对查重分数较高的部分生成设计参考图，并把图片、每张图的 Prompt TXT、以及总 Prompt TXT 一起打包成 zip。图片命名格式为：设计参考+参考的策划案品牌+查重分数+设计的是哪一部分。
```

## Prompt-Only Design References

```text
$adplan-auditor 请基于审核报告中高相似部分生成设计参考图 Prompt，先不要生图。请把所有 Prompt 打包为 TXT。
```
