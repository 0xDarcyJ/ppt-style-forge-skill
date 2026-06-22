# Design Compiler

v0.4 turns ppt-style-forge into a compiler for self-contained brand skills. The
forge output is not a deck; it is a new skill directory that bundles runtime
scripts plus a design-compiler layer.

## Layer 1: Layout Contracts

`references/layout-contracts.json` is generated from the actual `.pptx`
template by `scripts/compile_contracts.py`.

Contract shape:

```json
{
  "template": "templates/source.pptx",
  "slide_size": [13.333, 7.5],
  "layouts": {
    "Title Slide": {
      "part": "ppt/slideLayouts/slideLayout1.xml",
      "placeholders": [
        {
          "key": "ctrTitle",
          "idx": "",
          "type": "ctrTitle",
          "required": true,
          "fillable": true,
          "consumable": true,
          "box_in": [0.75, 2.33, 8.5, 1.608],
          "capacity": {"chars": 96, "lines": 3, "chars_per_line": 32},
          "capacity_basis": "geometry-estimate"
        }
      ]
    }
  }
}
```

The capacity estimate is a soft geometry heuristic. It reads placeholder font
sizes where available, otherwise falls back to master text styles or conservative
defaults.

## Layer 2: Archetypes

`references/archetypes.json` maps author-friendly slide patterns to real
template layouts. A spec may use `archetype: cover`; `preflight.py` resolves it
to the mapped `layout` before generation.

Unmapped patterns are listed under `_unmapped` so a human can decide whether the
template supports them.

## Layer 3: Layout Safety Contracts

`references/layout-safety-contracts.json` records the brand-safe vertical
contract for each layout:

- `identity_band`: footer/date/slide-number placeholders and their top/bottom.
- `sample_slides`: active template sample slides using the layout, if present.
- `content_safety`: declared content bottom, bottom limit, bottom margin,
  measurement basis, and QA policy.
- `placeholder_margins`: per-fillable-placeholder distance to the safe bottom.

This layer makes footer/logo bands first-class. It avoids treating every ink
pixel as content and gives future preflight/visual QA passes a stable contract
to compare against.

## Layer 4: Grid Layout Contracts

`references/grid-layout-contracts.json` records reusable grid slots derived from
fillable placeholder geometry. Each layout gets a 12-column / 6-row logical grid
with a safe bottom and named slots such as `title`, `content`, `idx1`, or
`idx2`.

Use this layer for diagrams or freeform content that cannot be expressed by
plain placeholder filling. Placeholder filling remains the default path.

## Layer 5: Template Profile

`references/template-profile.json` records what each layout is safe to do in a
deliverable deck:

- `role`: `content`, `image_text`, `image_only`, `contact_social`,
  `guidance_only`, `guidance_or_blank`, or `locked_brand_visual`.
- `deliverable_default`: whether normal generation should consider this layout.
- `editability`: counts and field refs for fillable text and image slots.
- `paragraph_policy`: field-level rules such as forbidding blank paragraphs in
  body placeholders.
- `identity_policy`: native identity/footer/logo layer detected from layout
  safety contracts.
- `risk_tags`: machine-readable warnings such as
  `exclude-from-default-generation` or `requires-media-assets`.

This layer is the v0.4 hardening bridge between template inspection and real
deck generation. It prevents the compiler from treating blank layouts, guidance
slides, or locked brand visuals as ordinary content layouts.

## Layer 6: Fit / Preflight

Run preflight before generation:

```bash
python3 scripts/preflight.py deck-spec.json \
  --contracts references/layout-contracts.json \
  --archetypes references/archetypes.json \
  --profile references/template-profile.json
```

Preflight fails on unknown layouts, unknown archetypes, typoed field keys,
fields targeting non-fillable placeholders, missing required fields, and hard
capacity overflow. It also fails when body fields contain blank paragraphs,
because bullet-style placeholders render those as empty bullet paragraphs with
large visual gaps. Media placeholders such as picture slots remain in the
contract for layout awareness and are valid deck-spec `fields` when marked
fillable. It warns when copy exceeds the soft estimate but stays under the hard
ratio. It writes:

- `<spec>.resolved.json`: generator-ready spec with archetypes expanded.
- `<spec>.preflight-report.json`: PASS/FAIL/WARN findings with suggested edits.

## Layer 7: Visual QA Rubric

`references/qa-rubric.md` and `references/qa-rubric.json` define the human/agent
visual inspection checklist: overlap, overflow, footer collision, contrast,
wrapping, density, and repeated-element alignment.

## Layer 8: Brand Expression Review

`references/brand-expression-rubric.md` and
`references/brand-expression-rubric.json` define a brand-first rubric for
judging the final PPT, not just the mechanics of generation. It scores:

- brand consistency;
- brand distinctiveness;
- language design;
- image-text relationship;
- information rhythm;
- editability and reuse.

Run the evaluator after generation, validation, and render:

```bash
python3 scripts/evaluate_brand_expression.py deck-spec.resolved.json \
  --profile references/template-profile.json \
  --rubric references/brand-expression-rubric.json \
  --generation-report out/deck.generation-report.json \
  --render-dir out/deck_pages \
  --out out/deck.brand-expression-eval.json
```

The v0.4 evaluator is deliberately semi-automatic. It gathers observable
evidence and creates score slots. With `--render-dir` and Pillow available, it
also records simple rendered-slide pixel statistics: luminance, contrast,
dark/light ratios, red-pixel ratio, and color spread. These are evidence for
triage, not final aesthetic judgment. The first closed loop is: evaluate final
PPT -> diagnose weak brand expression -> decide whether the fix belongs in
language editing, layout choice, image selection, or a new contract.

## Layer 9: Repair Loop

`scripts/repair_loop.py` orchestrates the pipeline:

```bash
python3 scripts/repair_loop.py deck-spec.json \
  --template templates/source.pptx \
  --profile references/template-profile.json
```

It runs preflight, generation, validation, and optional render QA. It then
aggregates raw reports into `repair-diagnosis.json`, ranked by severity, with
concrete `suggested_edit` strings.

The loop does not rewrite the deck-spec by itself and runs one pass per
invocation. Apply the suggested edits, then run the loop again until preflight
and validation pass. `--max-iters` is accepted only for command-line
compatibility with agent-mediated retry wrappers.
