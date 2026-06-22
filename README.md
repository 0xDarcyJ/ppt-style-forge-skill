# PPT Style Forge Skill

A Hermes skill for compiling a PowerPoint template plus brand guidance / brand
book into a reusable, self-contained PPT generation style skill.

It captures a repeatable workflow for building brand-native PowerPoint
generators: compile the template into a brand skill, derive layout contracts and
archetypes, derive layout safety, grid, and template-profile contracts, add
brand rules, package runtime scripts and reference assets, then preflight,
generate, validate, render, and repair decks inside the compiled skill.

## What it is for

Use when you have:

- a `.pptx` template, master deck, or design system deck;
- a brand book / brand guidance pages / reference PDFs;
- a need to compile a reusable brand skill that generates new decks that stay
  template-native, not merely "brand-coloured".

## Core principle

Do not ask an LLM to freehand a deck from brand colours. Build the compiled
skill around the actual PowerPoint master, layouts, placeholders, theme XML,
layout contracts, archetypes, and visual QA loop.

## Install

```bash
pip install python-pptx          # required by generate_deck.py ONLY;
                                 # validate_deck.py is stdlib-only
# optional, for visual QA per-slide PNG rendering:
pip install pywin32              # Windows: PowerPoint COM (best per-slide output)
#   OR install LibreOffice + poppler:  https://www.libreoffice.org
#      (LibreOffice -> PDF -> pdftoppm gives per-slide PNG cross-platform)
```

Copy `SKILL.md` and the `references/`, `scripts/`, `templates/`, and
`examples/` folders into a Hermes skill directory, or load this repository as a
skill source.

## Quickstart

The forge output is a new skill directory, not a deck:

```bash
# 1. Compile a self-contained brand skill from a source template.
python3 scripts/compile_skill.py templates/source.pptx --brand "Acme" --out out/skills

# 2. Work inside the compiled skill.
cd out/skills/acme-ppt-style

# 3. Inventory the bundled template and complete the generated references.
python3 scripts/extract_pptx_inventory.py templates/source.pptx > references/template-inventory.txt

# 4. Author a deck-spec using either exact layouts or archetypes.
#    Preflight resolves archetype -> layout and checks field fit.
python3 scripts/preflight.py examples/deck-spec.json \
  --contracts references/layout-contracts.json \
  --archetypes references/archetypes.json \
  --profile references/template-profile.json

# 5. Generate from the resolved spec + template.
python3 scripts/generate_deck.py examples/deck-spec.resolved.json \
  --template templates/source.pptx \
  --out out/deck.pptx

# 6. Validate mechanically (stdlib-only; exit code non-zero on P0 failure).
python3 scripts/validate_deck.py out/deck.pptx \
  --spec examples/deck-spec.resolved.json \
  --template templates/source.pptx

# 7. Render each slide to an image for visual QA.
python3 scripts/render_qa.py out/deck.pptx
#    -> slide1.png, slide2.png, ...  (PowerPoint COM, or LibreOffice + pdftoppm)
#    Without a renderer, it prints a clear notice and exits 0 — the deck is
#    still valid; open it manually for visual QA.
```

Use `scripts/repair_loop.py` inside the compiled skill to aggregate preflight,
generation, validation, and render findings into ranked suggested spec edits:

```bash
python3 scripts/repair_loop.py examples/deck-spec.json \
  --template templates/source.pptx \
  --profile references/template-profile.json
```

> **About the two example specs:** `input-spec.example.yaml` describes the
> forge skill's *inputs* (templates + brand book → a new brand skill);
> `deck-spec.example.yaml` is the *generator's* input (per-slide layout +
> fields → one `.pptx`). They operate at different levels — see each file's
> header.

Fix issues by editing the deck-spec and re-running preflight/generate/validate/
render, never by hand-patching the `.pptx`. See `SKILL.md` for the full
workflow and the Scripts quick-reference table.

## Design compiler layer

Compiled brand skills carry nine design-compiler artifacts:

- `references/layout-contracts.json`: real template layouts, placeholders,
  geometry, required fields, and soft capacity estimates.
- `references/archetypes.json`: author-friendly slide patterns mapped to real
  layout names.
- `references/layout-safety-contracts.json`: identity-band, safe-bottom,
  sample-coverage, and bottom-margin rules for each layout.
- `references/grid-layout-contracts.json`: reusable placeholder-derived grid
  slots for diagram/freeform content that still obeys template-safe regions.
- `references/template-profile.json`: layout role, deliverability, editability,
  paragraph policy, identity policy, and risk tags for choosing safe layouts.
- `references/brand-expression-rubric.md` and `.json`: brand-first evaluation
  dimensions for judging final PPT expression quality after render.
- `scripts/preflight.py`: static field, archetype, and fit checks before
  generation, including blank-paragraph checks for body placeholders.
- `references/qa-rubric.md` and `references/qa-rubric.json`: severity-tagged
  visual QA rules.
- `scripts/repair_loop.py`: diagnosis orchestration with concrete suggested
  spec edits.

See `references/design-compiler.md` for schemas and the repair-loop runbook.

## Self-test

A brand-flavoured test template + an automated end-to-end smoke test live under
`tests/`. The smoke test builds the fixture, runs inventory → generate →
validate, and asserts each step succeeds (validate PASSES with python-pptx
blocked, proving it is truly stdlib-only):

```bash
bash tests/smoke_test.sh
```

The v0.4 compiler regression test compiles a self-contained skill, verifies the
bundled scripts and design-compiler artifacts, checks archetype resolution and
preflight fit failures, rejects blank body paragraphs, runs the copied
generator/validator from inside the compiled skill, creates a brand-expression
review scaffold with rendered-slide visual features, and checks repair-loop
suggested edits:

```bash
bash tests/compiler_test.sh
```

To rebuild the fixture by hand:

```bash
python3 scripts/_make_test_template.py tests/fixtures/sample.pptx
```
