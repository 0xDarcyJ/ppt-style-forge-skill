# Quality Checklist

## P0 — must pass

- Generated deck is based on the supplied template, not recreated freehand.
- Every slide uses a real named layout from the template.
- Theme fonts and colours are preserved from the source template.
- Master/footer/logo/identity elements are preserved and not duplicated.
- No empty visible text/title placeholders.
- No leftover sample text from template slides.
- Tables/charts/images are actually populated, not silently dropped.
- Active slide count equals intended slide count; no orphan template slides.
- No off-brand colours introduced by default Office themes.

## P1 — strongly recommended

- Preflight passes against `references/layout-contracts.json`; no required fields are missing.
- Layout safety rules in `references/layout-safety-contracts.json` are reviewed for footer/logo clearance and low-margin layouts.
- Freeform diagrams use slots from `references/grid-layout-contracts.json` instead of ad hoc coordinates.
- Layout choice is checked against `references/template-profile.json`; guidance-only, blank, and locked-brand-visual layouts are not used as normal content slides.
- Body placeholder fields do not contain blank paragraphs (`\n\n`) that would render as empty bullets or abnormal vertical gaps.
- Copy fits the compiled placeholder capacity estimates, or the overflow is intentionally accepted and visually verified.
- Template family matches communication mode: report/dense vs live/keynote.
- One idea per slide; split density instead of shrinking type.
- Chart slides are uncluttered and use brand palette deliberately.
- Icons/assets are approved or clearly labelled custom/non-official.
- Brand guidance exceptions are documented.

## P2 — visual polish

- Render the full deck to images or inspect in the canonical renderer.
- Check overlaps, overflow, footer collisions, bad wrapping, and alignment.
- Create a brand-expression evaluation scaffold with
  `scripts/evaluate_brand_expression.py` and record evidence for low scores.
- Complete at least one fix-and-verify cycle before delivery.

See `references/qa-rubric.md` for the visual QA severity rubric used by the
design-compiler repair loop.
