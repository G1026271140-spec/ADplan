# Image Generation Skill Integration

This AdPlan Auditor skill can call the local `image-generation-sh-imgref-gpt-image-2` skill after the planning reference value report is complete.

## External Skill

Expected skill name:

```text
image-generation-sh-imgref-gpt-image-2
```

Default helper script in the relocatable sibling-directory layout:

```text
..\image-generation-sh-imgref-gpt-image-2\scripts\generate_image.py
```

The path is resolved relative to the AdPlan Auditor repository. Override it when needed:

```text
ADPLAN_EXTERNAL_ROOT
IMAGE_GENERATION_ROOT
IMAGE_GENERATION_SCRIPT
```

## Supported Modes

Use text-to-image by default for post-report design references.

The image-generation helper supports:

- Text-to-image with `--prompt`.
- Image-to-image with 1-4 local reference images using repeated `--image` arguments.
- Video-reference mode with one local video using `--media`.

For this post-report workflow, use text-to-image unless the user explicitly provides reference images or video materials.

## Command Pattern

```powershell
python "..\image-generation-sh-imgref-gpt-image-2\scripts\generate_image.py" --prompt "<prompt>" --timeout 120 --output json
```

If reference images are explicitly provided:

```powershell
python "..\image-generation-sh-imgref-gpt-image-2\scripts\generate_image.py" --prompt "<prompt>" --image "C:\path\ref1.jpg" --image "C:\path\ref2.jpg" --timeout 120 --output json
```

## Rules Inherited From The Image Skill

- Keep the prompt close to the requested image intent.
- Pass at most four `--image` files.
- Do not mix `--image` and `--media` in one request.
- Let the script generate a unique `uuid` unless reuse is required.
- Increase timeout for slow jobs.
- On success, read `msg.dst_url` from the result.
- On timeout or failure, record the failure and keep the prompt artifact.

## Safety For Design Reference Generation

The image prompt should not copy the high reference-overlap case.

Do not request:

- Existing brand logos.
- Exact campaign slogans from the referenced case.
- Trademarked characters.
- A replica of the referenced campaign visual.
- A layout that intentionally matches a known case.

Generate alternative visual directions that help the user revise away from the high reference-overlap point.
