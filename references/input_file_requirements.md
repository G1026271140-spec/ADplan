# Input File Requirements

## Supported Input Types

The skill can work with:

- PDF: campaign decks, proposal exports, planning documents.
- PPTX: presentation decks and creative proposals.
- DOCX: written proposals, strategy documents, campaign plans.
- XLSX: budget plans, media schedules, structured proposal data, final report templates.
- Images: key visuals, posters, screenshots, IP/mascot drafts, store design mockups.
- Links: public proposal pages, brand campaign pages, marketing case pages.
- Pasted text: short proposal drafts, briefs, campaign notes.

## Preferred Input

A complete PDF/PPTX/DOCX proposal is preferred because it usually preserves the proposal sequence, stage logic, visual context, and section structure.

## Minimum Input Required

The planning reference value evaluation can start if at least one of the following is available:

1. A proposal file.
2. A compact extraction JSON generated from a proposal file.
3. A pasted proposal brief containing brand/project name and campaign idea.
4. A public proposal link that can be read.

## Helpful Optional Materials

These materials improve evaluation quality but are not mandatory:

- Brand background.
- Target audience definition.
- Campaign budget or resource plan.
- Media schedule.
- Visual references.
- Competitor list.
- Previous campaign cases from the same brand, for exclusion only.
- User's preferred report template.

## Missing Content Rule

If information is missing, write:

- `未明确提供` in Chinese reports.
- `Not clearly provided` in English reports.

Do not invent missing proposal content.

## Same-Company Rule

Same-brand, same-company, same-group, and same-agency internal materials should not be used as score evidence unless the user explicitly asks for internal reuse checking. They may be logged as excluded resources.
