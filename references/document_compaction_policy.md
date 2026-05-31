# Document Compaction Policy

The goal is to reduce token usage while preserving enough evidence to evaluate advertising proposals.

## Principle

Never feed the full raw PDF/PPTX/DOCX text to the model when the document is long. First create a compact, structured extraction and evaluate that extraction. Reopen original pages/slides/sections only when a specific evidence check is needed.

## Target Output

`compact_proposal.json` should contain:

```json
{
  "metadata": {
    "source_file": "...",
    "file_type": "pptx|docx|pdf|text",
    "proposal_title": "...",
    "brand_or_project_name": "...",
    "company_or_owner": "...",
    "industry": "...",
    "target_market": "..."
  },
  "exclusion_terms": ["brand", "company", "aliases"],
  "extracted_modules": {
    "core_campaign_concept": {"value": "...", "evidence_locations": ["slide 5"]},
    "campaign_objective": {"value": "...", "evidence_locations": []},
    "target_audience": {"value": "...", "evidence_locations": []},
    "insight_copy": {"value": "...", "evidence_locations": []},
    "activity_mechanism": {"value": "...", "evidence_locations": []},
    "campaign_stages": {"value": "...", "evidence_locations": []},
    "brand_cooperation": {"value": "...", "evidence_locations": []},
    "visual_or_ip_design": {"value": "...", "evidence_locations": []},
    "ppt_style_or_layout": {"value": "...", "evidence_locations": []},
    "short_video_or_social_content": {"value": "...", "evidence_locations": []},
    "offline_activation_or_store_design": {"value": "...", "evidence_locations": []},
    "peripheral_product_design": {"value": "...", "evidence_locations": []},
    "media_schedule": {"value": "...", "evidence_locations": []},
    "budget_structure": {"value": "...", "evidence_locations": []}
  },
  "high_signal_blocks": [
    {"location": "slide 8", "heading": "...", "text": "...", "reason": "activity mechanism"}
  ],
  "omitted_low_signal_sections": [
    {"location": "slide 2-4", "reason": "market background"}
  ]
}
```

## High-Signal Sections

Prioritize sections containing:

- Campaign slogan.
- Campaign theme.
- Creative concept.
- Strategy derivation summary.
- Consumer analysis and insight copy.
- Campaign phases.
- Activity mechanism.
- User participation flow.
- KOL/KOC mechanism.
- Brand cooperation.
- IP / mascot / KV / visual idea.
- PPT style / layout language.
- Short video scripts.
- Poster / print / social content ideas.
- Peripheral product design.
- Terminal store / pop-up / offline activation design.
- Media schedule.
- Budget allocation.
- KPI and conversion assumptions.

## Low-Signal Sections

Compress or omit unless the user explicitly requests them:

- Market analysis.
- PEST.
- SWOT.
- Competitor analysis.
- Generic consumer analysis that does not support a specific insight or copywriting direction.
- User persona.
- Questionnaire appendix.
- Long raw screenshots.
- Repeated headers and footers.
- Legal disclaimers.

## Token Budget

Default maximum compact JSON length: 16,000 characters.

Recommended caps:

- Metadata: 1,500 characters.
- Extracted modules: 8,000 characters.
- High-signal blocks: 5,000 characters.
- Omitted-section notes: 1,500 characters.

If still too long:

1. Keep module values.
2. Keep evidence locations.
3. Shorten high-signal blocks.
4. Remove low-signal notes.
5. Never remove proposal title, brand, owner, core concept, mechanism, stages, media, or budget fields.

## Visual Content

For PPTX/images, do not convert all images to base64 or feed all images to the model.

Instead:

- Extract slide titles and text around images.
- Record image count per slide.
- Record image alt text or filename when available.
- Only inspect high-reference-overlap visual slides with image understanding if the visual idea is central and not recoverable from text.

## Cache Rule

When possible, hash the input file and reuse the compact extraction if the file has not changed.
