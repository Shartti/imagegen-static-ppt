---
name: imagegen-static-ppt
description: Create premium non-editable PowerPoint decks by turning a storyboard into full-slide imagegen pages, saving numbered slide images, and packaging them into a static 16:9 PPTX. Use when the user wants beautiful image-rich PPTs, preview-like slides, raster/imagegen-generated slide pages, or complains that HTML/editable slides look too plain.
---

# Imagegen Static PPT

## Core Idea

Use this skill when design quality matters more than editability. Build the deck as a sequence of finished 16:9 images, then package those images into a PPTX where each page is one full-slide picture.

Prefer this workflow for:
- executive training decks, keynote-style visual decks, and polished concept explainers
- storyboards with many visual pages
- decks that need consistent imagegen style across all pages
- cases where editable PPT conversion is less important than visual impact

Do not use this as the first choice when the user needs editable text/shapes, speaker notes, animations, or strict brand template compliance.

## Workflow

1. Confirm source order.
   - Use the user's storyboard, outline, DOCX/PPTX source, or confirmed page list.
   - Do not reorder pages unless the user asks.
   - If a page references placeholders but the user requested a finished deck, convert the placeholder concept into a completed example.

2. Create an image plan.
   - One storyboard row equals one final slide image.
   - Track page number, title, core message, required visual, constraints, and generated image path.
   - Generate in batches of 3-5 pages, saving each accepted image immediately.

3. Generate each slide with `imagegen`.
   - Ask for a complete final static 16:9 PowerPoint slide.
   - Keep the style consistent across pages.
   - Make every page visually dense enough for a PPT: charts, diagrams, process flows, screenshots, dashboards, maps, scenario panels, or hero visuals.
   - Include "no logo placeholder, no empty placeholder, no watermark" unless the user explicitly requests placeholders.

4. Save generated images.
   - Create an output folder such as `imagegen_official_slides`.
   - Copy each generated image to `NN.png`, for example `01.png`, `02.png`.
   - Never rely only on temporary imagegen paths.

5. Package into PPTX.
   - Use `scripts/build_static_pptx.py` to create a widescreen static PPTX.
   - Validate the image count and PPTX slide count.

6. Report caveats.
   - Tell the user that text is rasterized and not editable.
   - For imagegen text-heavy pages, mention that small Chinese text/model names may need page-level regeneration.

## Prompt Pattern

Use this shape for each slide:

```text
Use case: productivity-visual
Asset type: complete final static 16:9 PowerPoint slide, official page NN
Primary request: Create a finished premium PowerPoint slide. Title: "...". Main message: "...". Show ... Do NOT include any logo, logo placeholder, brand placeholder, or empty placeholder.
Scene/backdrop: ...
Style/medium: cinematic 3D infographic plus polished consulting deck typography, Future Atlas style, finished PPT design.
Composition/framing: 16:9, title top left, [specific layout], page number NN. No logo area.
Lighting/mood: ...
Color palette: deep navy, cobalt, electric cyan, emerald, amber, white.
Text: Chinese text may be imperfect; prioritize visual design and overall PPT effect.
Constraints: no real logos, no logo placeholders, no "YOUR LOGO", no empty placeholders, no watermark, avoid clutter, presentation-ready.
```

## Design Rules

- Make each slide self-contained and finished, not a template.
- Favor one strong visual system per page: matrix, funnel, radar, layered stack, ecosystem map, workflow, six-card scenario grid, or cinematic hero.
- Use a consistent deck language: deep navy background, luminous cyan/emerald accents, glass panels, realistic 3D objects, polished consulting typography.
- Keep repeated page furniture consistent: title top-left, page number bottom-right, no logo area unless provided.
- Avoid sparse text-only slides. If a slide is abstract, add a diagram or scenario visual that teaches the idea.
- For players/ecosystem pages, use name cards and abstract icons instead of official logos unless the user provides licensed assets.
- For "latest" or SOTA claims, browse or use authoritative current sources before writing precise model/version claims. If not browsing, frame as examples or landscape, not rankings.

## Packaging

Run:

```bash
python path/to/imagegen-static-ppt/scripts/build_static_pptx.py --images path/to/slides --output path/to/deck.pptx
```

Useful options:
- `--count 49` requires exactly 49 numbered images from `01.png` to `49.png`.
- `--title "Deck title"` writes a simple document title in metadata.

Validate:

```bash
python path/to/imagegen-static-ppt/scripts/build_static_pptx.py --images path/to/slides --output path/to/deck.pptx --count 49
```

Then check the output file exists and, if needed, count `ppt/slides/slide*.xml` inside the PPTX zip.

## References

Read `references/storyboard-and-prompts.md` when creating a new multi-page deck, adapting a storyboard, or writing imagegen prompts for this style.
