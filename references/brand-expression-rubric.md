# Brand Expression Rubric

This rubric defines what "excellent brand expression" means for a generated
deck. It is intentionally brand-first: the source template, brand book, sample
slides, and compiled template profile outrank any portable design prior.

## Principle

Brand design language has priority. A deck should not import foreign style
language merely to look more polished. Portable design priors are allowed only
when the brand template does not answer a content-organization or image-text
decision.

## Review Dimensions

Score each dimension from 1 to 5.

| Dimension | What To Look For |
| --- | --- |
| Brand consistency | Fonts, colours, footer/logo, spacing, safe regions, and image ratios obey the template. |
| Brand distinctiveness | The deck feels like this brand's own presentation language rather than a generic consulting deck. |
| Language design | Titles, bullets, captions, and labels are shaped as presentation language, not raw notes. |
| Image-text relationship | Images contribute to meaning, hierarchy, and emotion instead of merely filling slots. |
| Information rhythm | The sequence alternates density, emphasis, and purpose rather than making every page equally flat. |
| Editability and reuse | Output remains native, editable, and reusable as a brand skill artifact. |

## How To Use

1. Generate and validate the deck mechanically.
2. Render the deck to images.
3. Run `scripts/evaluate_brand_expression.py` to create an evaluation scaffold.
   When `--render-dir` points to rendered slides and Pillow is available, the
   scaffold includes simple pixel statistics such as luminance, contrast, and
   dark/light ratios.
4. Optionally add `--agent-score` to fill a deterministic heuristic score for
   triage. Treat this as agent evidence, not final brand approval.
5. Fill or revise scores and evidence after inspecting the rendered deck and the brand
   template's own sample pages.
6. Turn low scores into concrete changes: content editing, layout choice,
   image selection/crop, or missing contract/rubric rules.

The evaluator does not assign final aesthetic scores automatically in v0.4. It
gathers observable evidence and makes the review repeatable.
