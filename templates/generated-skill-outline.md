---
name: <brand>-ppt-style
description: Generate <brand>-native PowerPoint decks from bundled templates, layout contracts, and brand guidance.
platforms: [linux, macos, windows]
---

# <Brand> PPT Style

## Source of truth

- `templates/` contains the actual PowerPoint source templates.
- `references/layout-contracts.json` is compiled from the template's layouts and placeholders.
- `references/archetypes.json` maps slide intents to real named layouts.
- `references/layout-safety-contracts.json` defines safe-bottom and margin rules.
- `references/grid-layout-contracts.json` defines reusable grid slots.
- `references/template-profile.json` classifies layout roles, deliverable defaults, editability, paragraph policy, and identity policy.
- `references/brand-expression-rubric.md` and `.json` define brand-first expression review dimensions.
- `references/style-analysis.md` captures brand rules from template XML and brand guidance.
- `references/layouts.md` maps slide purposes to named PowerPoint layouts.
- `references/components.md` defines reusable PPT-native components.
- `references/quality-checklist.md` and `qa-rubric.md` define mechanical and visual gates.

## Directory tree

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
│   ├── pptx_io.py
│   ├── extract_pptx_inventory.py
│   ├── compile_contracts.py
│   ├── preflight.py
│   ├── generate_deck.py
│   ├── validate_deck.py
│   ├── render_qa.py
│   ├── repair_loop.py
│   └── evaluate_brand_expression.py
├── examples/
│   └── sample-deck-spec.json
└── assets/
```

## Non-negotiables

1. Start from the bundled `.pptx` template.
2. Use named layouts/placeholders or mapped archetypes.
3. Preserve master, theme, footer, logos, and brand assets.
4. Do not freehand deck geometry unless a documented diagram grid is explicitly required.
5. Preflight, validate structure, and render visually before delivery.
6. Do not share or publish the skill unless redistribution of the bundled template, fonts, brand assets, and proprietary materials is approved.

## Workflow

1. Pick archetypes/layouts from `references/archetypes.json` and `layout-contracts.json`.
2. Check `references/template-profile.json` to avoid guidance-only, blank, or locked-brand layouts in normal deliverables.
3. Author a deck-spec in `examples/` with `slides[].archetype` or `slides[].layout`.
4. Preflight and resolve: `python3 scripts/preflight.py examples/deck-spec.json --contracts references/layout-contracts.json --archetypes references/archetypes.json --profile references/template-profile.json`
5. Generate: `python3 scripts/generate_deck.py examples/deck-spec.resolved.json --template templates/source.pptx --out out/deck.pptx`
6. Validate: `python3 scripts/validate_deck.py out/deck.pptx --spec examples/deck-spec.resolved.json --template templates/source.pptx`
7. Render/inspect/fix: `python3 scripts/render_qa.py out/deck.pptx`
8. Create brand-expression review scaffold: `python3 scripts/evaluate_brand_expression.py examples/deck-spec.resolved.json --profile references/template-profile.json --rubric references/brand-expression-rubric.json --generation-report out/deck.generation-report.json --render-dir out/deck_pages --out out/deck.brand-expression-eval.json`; with Pillow installed, rendered pages add simple pixel statistics for evidence.
9. Diagnose failures: `python3 scripts/repair_loop.py examples/deck-spec.json --template templates/source.pptx --profile references/template-profile.json`
10. Iterate by editing the deck-spec and rerunning the loop.
