---
name: ppt-style-forge
description: Compile a self-contained PowerPoint brand skill from a PPT template plus brand book/guidance. Bundles runtime scripts, layout contracts, archetypes, preflight, visual QA rubric, and repair-loop diagnostics.
version: 0.4.0
author: Hermes Agent
license: MIT
platforms: [linux, macos, windows]
metadata:
  hermes:
    tags: [PowerPoint, brand, design-system, templates, slides, skill-generation]
    related_skills: [powerpoint, github]
---

# PPT Style Forge

Use this skill when the user asks to turn a **PowerPoint template, brand book,
brand guidance site, or design-system deck** into a reusable PPT generation
style skill.

The output is a new, self-contained brand skill directory. It is not a one-off
deck. The compiled skill bundles the PowerPoint runtime scripts, the source
template, reference skeletons, and the v0.4 design-compiler layer needed to
author, preflight, generate, validate, render, and repair brand-native decks.

## Core principle

**Do not recreate the brand from memory.** Start from the actual `.pptx`
template, then extract and preserve its masters, layouts, placeholders, theme,
footer/logo bands, fonts, colours, and built-in assets. Brand guidance calibrates
the rules; the PowerPoint file supplies the mechanical truth.

## When to use

- A user provides a PPT template and asks for a deck-generation skill.
- A user provides a brand book and wants pixel/brand fidelity in generated PPTs.
- A user wants a Claude/Hermes design-system-like workflow for PowerPoint.
- A user wants to package a brand-specific PPT skill for reuse or GitHub release.

## Inputs to collect

1. Source `.pptx` template(s): report, live, pitch, divider, etc.
2. Brand book / PDF / guidance URLs.
3. Reference decks or screenshots, if available.
4. Intended deck types and audience.
5. Known hard rules: colours, fonts, logo/footer usage, chart/icon rules,
   accessibility, legal text.

## Required workflow

### 0. Compile the brand skill

Run the forge compiler against the source template:

```bash
python3 scripts/compile_skill.py templates/source.pptx --brand "Brand Name" --out out/skills
```

The compiler creates `<brand>-ppt-style/` and bundles its own runtime:

```text
<brand>-ppt-style/
├── SKILL.md
├── manifest.json
├── templates/
│   └── source.pptx
├── references/
│   ├── layout-contracts.json
│   ├── archetypes.json
│   ├── layout-safety-contracts.json
│   ├── grid-layout-contracts.json
│   ├── template-profile.json
│   ├── brand-expression-rubric.md
│   ├── brand-expression-rubric.json
│   ├── brand-expression-eval.example.json
│   ├── qa-rubric.md
│   ├── qa-rubric.json
│   ├── design-compiler.md
│   ├── style-analysis.md
│   ├── layouts.md
│   ├── components.md
│   ├── quality-checklist.md
│   └── color-tokens.json
├── scripts/
│   ├── compile_contracts.py
│   ├── preflight.py
│   ├── repair_loop.py
│   ├── generate_deck.py
│   ├── validate_deck.py
│   ├── render_qa.py
│   ├── evaluate_brand_expression.py
│   ├── extract_pptx_inventory.py
│   └── pptx_io.py
├── examples/
└── assets/
```

After this step, work inside the compiled skill. It must not depend on the
parent forge checkout.

The compiled skill embeds the source template. Do not share, publish, or
redistribute it unless the user owns or explicitly approves redistribution of
the template, fonts, brand assets, and any bundled proprietary materials.

### 1. Inventory every template

Inside the compiled skill, run:

```bash
python3 scripts/extract_pptx_inventory.py templates/source.pptx > references/template-inventory.txt
```

Capture:

- slide size
- layouts and placeholder types
- placeholder coordinates
- theme fonts and colours
- footer/logo/identity elements
- sample placeholder text that must never leak into output

### 2. Extract brand rules

Read all brand guidance. Separate:

- mechanical facts from template XML;
- brand policy from guidance;
- visual calibration from screenshots;
- assets that are available vs merely referenced.

If an official asset library is not available, do **not** pretend it is. Use no
asset, or clearly label generated/custom assets as non-official.

### 3. Complete the compiled skill references

Fill in the generated skeleton files:

- `references/style-analysis.md`
- `references/layouts.md`
- `references/components.md`
- `references/quality-checklist.md`
- `references/color-tokens.json`
- `assets/README.md`

Document exact layout names, placeholder fields, archetype choices, intended
use, do/don't rules, and any unavailable proprietary assets.

### 4. Author a deck-spec using layouts or archetypes

For each slide, choose either:

- `layout`: an exact named PowerPoint layout from `layout-contracts.json`; or
- `archetype`: a mapped intent from `archetypes.json`, such as `cover`,
  `content`, `two-column`, `section`, or `closing`.

The deck-spec is the layout lock: page -> archetype/layout -> fields. The
generated skill's `preflight.py` resolves archetypes into layouts before
generation.

Use `references/layout-safety-contracts.json` to understand each layout's
identity band, safe bottom limit, and declared margin between fillable content
and footer/logo elements. Use `references/grid-layout-contracts.json` only when
a slide needs diagram/freeform placement that cannot be expressed by filling
placeholders alone.
Use `references/template-profile.json` to avoid guidance-only, blank, or locked
brand-visual layouts in normal deliverables and to check paragraph policies
such as whether body placeholders allow blank paragraphs.
Use `references/brand-expression-rubric.md` after rendering to judge whether
the final PPT expresses the brand well, not merely whether it passes mechanical
layout checks.

### 5. Preflight fit and resolve archetypes

Run:

```bash
python3 scripts/preflight.py examples/deck-spec.json \
  --contracts references/layout-contracts.json \
  --archetypes references/archetypes.json \
  --profile references/template-profile.json
```

Preflight fails on unknown layouts, unknown archetypes, missing required fields,
typoed field keys, blank paragraphs in body placeholders, and hard capacity
overflow. It writes a resolved spec that `generate_deck.py` consumes.

### 6. Generate from placeholders, not freehand geometry

Run from the compiled skill:

```bash
python3 scripts/generate_deck.py examples/deck-spec.resolved.json \
  --template templates/source.pptx \
  --out out/deck.pptx
```

Rules enforced by the generator:

- Add fresh slides from named layouts.
- Fill placeholders; do not duplicate populated sample slides.
- Fill every text/title content placeholder or choose a simpler layout.
- Preserve masters, theme, footers, logos, and relationship parts.
- Use manual coordinates only for genuine diagrams, and document them.

### 7. Validate mechanically

Run:

```bash
python3 scripts/validate_deck.py out/deck.pptx \
  --spec examples/deck-spec.resolved.json \
  --template templates/source.pptx
```

The checks map to `references/quality-checklist.md`. Exit code is non-zero on
any P0 failure; a JSON report is written next to the deck.

### 8. Render and visually QA

Run:

```bash
python3 scripts/render_qa.py out/deck.pptx
```

Use `references/qa-rubric.md` and `references/qa-rubric.json` to inspect for:

- overlap;
- text overflow;
- wrapped titles colliding with decorative elements;
- footer/logo collisions;
- inconsistent gaps;
- low contrast;
- bad placeholder ordering;
- leftover sample content.

`render_qa.py` uses LibreOffice (`soffice`) if present, else PowerPoint via COM
(Windows). If no renderer is available it prints a clear notice and exits 0;
state the limitation and continue with manual QA.

### 9. Evaluate brand expression

Run after render:

```bash
python3 scripts/evaluate_brand_expression.py examples/deck-spec.resolved.json \
  --profile references/template-profile.json \
  --rubric references/brand-expression-rubric.json \
  --generation-report out/deck.generation-report.json \
  --render-dir out/deck_pages \
  --out out/deck.brand-expression-eval.json
```

The v0.4 evaluator creates a review scaffold. It gathers layout roles, text
density, image fields, generation evidence, rendered-slide paths, and, when
Pillow is available, simple rendered-slide pixel statistics such as luminance,
contrast, and dark/light ratios. It leaves the six brand-expression scores blank
for human/agent review.
Add `--agent-score` only when you want a deterministic heuristic triage score;
do not treat it as final brand approval.

### 10. Diagnose and repair by editing the spec

Run the repair loop when preflight, generation, validation, or visual QA needs a
single prioritized diagnosis:

```bash
python3 scripts/repair_loop.py examples/deck-spec.json \
  --template templates/source.pptx \
  --profile references/template-profile.json
```

The loop aggregates reports into suggested spec edits. It does not rewrite the
deck-spec by itself. Apply the suggested edits, then rerun preflight/generate/
validate/render. Do not hand-patch the `.pptx`.

## Design Compiler

v0.4 extends the design-compiler layer in every generated brand skill:

| Artifact | File | Role |
|----------|------|------|
| Layout contracts | `references/layout-contracts.json` | Machine contract for real layouts, placeholders, geometry, required fields, and soft capacity estimates. |
| Archetypes | `references/archetypes.json` | Author-friendly slide intents mapped to real template layouts. |
| Layout safety contracts | `references/layout-safety-contracts.json` | Identity-band, safe-bottom, sample-coverage, and bottom-margin rules derived from template geometry and sample slides. |
| Grid layout contracts | `references/grid-layout-contracts.json` | Placeholder-derived 12-column/6-row slots for diagram or freeform content that must still obey template-safe regions. |
| Template profile | `references/template-profile.json` | Layout roles, deliverable defaults, editability, paragraph policies, identity policy, and risk tags used to reproduce brand-skill choices. |
| Fit / preflight | `scripts/preflight.py` | Static check before generation; resolves archetypes and catches missing fields, typoed keys, and capacity overflow. |
| Visual QA rubric | `references/qa-rubric.md`, `references/qa-rubric.json` | Severity-tagged human/agent visual inspection rules. |
| Brand expression rubric | `references/brand-expression-rubric.md`, `references/brand-expression-rubric.json` | Brand-first scoring dimensions for final PPT expression quality. |
| Repair loop | `scripts/repair_loop.py` | Orchestrates preflight -> generate -> validate -> optional render and emits ranked suggested edits. |

`generate_deck.py` remains the only python-pptx consumer. The compiler layer
feeds it a resolved, generator-ready spec instead of changing the generator's
boundary.

## Output quality bar

A good generated style skill should let a future agent produce a deck that:

- looks native to the supplied template;
- passes preflight and mechanical validation;
- has documented layout and archetype choices;
- avoids hallucinated assets;
- can be fixed by editing a spec and regenerating, not by manually patching
  slides;
- runs without the original forge repository present.

## Pitfalls

- Brand book only is insufficient for pixel fidelity; the `.pptx` template is
  needed.
- Using brand colours on freehand slides is not enough.
- Empty placeholders and sample copy are common template-generation failures.
- Default Office chart colours often leak into decks.
- Icon libraries are often referenced in guidance but not actually available;
  do not crop website screenshots as production icons.
- Multi-column placeholder order can be wrong if inherited layout coordinates
  are ignored.
- A compiled skill that reuses parent forge scripts is not self-contained.

## Scripts quick reference

| Script | Role | Deps | In -> Out |
|--------|------|------|-----------|
| `compile_skill.py` | Compile a self-contained brand skill from a template | stdlib plus `compile_contracts.py` | `.pptx` + brand -> `<brand>-ppt-style/` |
| `compile_contracts.py` | Build layout, archetype, safety, and grid contracts from a template | stdlib | `.pptx` -> compiler contract JSON files |
| `preflight.py` | Resolve archetypes and check fields/capacity before generation | stdlib | deck-spec + contracts/archetypes -> resolved spec + report |
| `repair_loop.py` | Run pipeline reports into prioritized suggested edits | stdlib orchestrator | deck-spec + template -> diagnosis JSON |
| `extract_pptx_inventory.py` | Read-only template inventory | stdlib | `.pptx` -> stdout |
| `generate_deck.py` | Producer: fill named-layout placeholders from a resolved deck-spec | **python-pptx** | resolved deck-spec + template -> `.pptx` + generation report |
| `validate_deck.py` | Checker: P0 rules vs template + deck-spec | stdlib | `.pptx` (+ optional template/spec) -> report JSON; exit!=0 on failure |
| `render_qa.py` | Visual QA: render each slide to an image | soffice or PowerPoint/COM | `.pptx` -> `slideN.png` per page |
| `evaluate_brand_expression.py` | Create a brand-expression review scaffold | stdlib; optional Pillow for rendered-slide pixel statistics | resolved deck-spec + profile/rubric -> review JSON |
| `pptx_io.py` | Shared OOXML parse helpers | stdlib | imported by scripts |
| `build_skill_skeleton.py` | Compatibility entrypoint for older scaffold command | stdlib | delegates to the compiler/scaffold path |

Typical forge command:

```bash
python3 scripts/compile_skill.py templates/source.pptx --brand "Brand Name" --out out/skills
```

Typical compiled-skill loop:

```bash
python3 scripts/preflight.py examples/deck-spec.json \
  --contracts references/layout-contracts.json \
  --archetypes references/archetypes.json \
  --profile references/template-profile.json
python3 scripts/generate_deck.py examples/deck-spec.resolved.json --template templates/source.pptx --out out/deck.pptx
python3 scripts/validate_deck.py out/deck.pptx --spec examples/deck-spec.resolved.json --template templates/source.pptx
python3 scripts/render_qa.py out/deck.pptx
python3 scripts/evaluate_brand_expression.py examples/deck-spec.resolved.json --profile references/template-profile.json --rubric references/brand-expression-rubric.json --generation-report out/deck.generation-report.json --render-dir out/deck_pages --out out/deck.brand-expression-eval.json
```

## Linked references

- `references/brand-extraction.md`
- `references/ppt-template-analysis.md`
- `references/design-compiler.md`
- `references/quality-checklist.md`
- `references/qa-rubric.md`
- `references/brand-expression-rubric.md`
- `templates/generated-skill-outline.md`
