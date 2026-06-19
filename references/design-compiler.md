# Design Compiler

v0.3 turns ppt-style-forge into a compiler for self-contained brand skills. The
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

## Layer 3: Fit / Preflight

Run preflight before generation:

```bash
python3 scripts/preflight.py deck-spec.json \
  --contracts references/layout-contracts.json \
  --archetypes references/archetypes.json
```

Preflight fails on unknown layouts, unknown archetypes, typoed field keys,
fields targeting non-fillable placeholders, missing required fields, and hard
capacity overflow. Media placeholders such as picture slots remain in the
contract for layout awareness but are not valid deck-spec `fields` unless the
generator marks them fillable. It warns when copy exceeds the soft estimate but
stays under the hard ratio. It writes:

- `<spec>.resolved.json`: generator-ready spec with archetypes expanded.
- `<spec>.preflight-report.json`: PASS/FAIL/WARN findings with suggested edits.

## Layer 4: Visual QA Rubric

`references/qa-rubric.md` and `references/qa-rubric.json` define the human/agent
visual inspection checklist: overlap, overflow, footer collision, contrast,
wrapping, density, and repeated-element alignment.

## Layer 5: Repair Loop

`scripts/repair_loop.py` orchestrates the pipeline:

```bash
python3 scripts/repair_loop.py deck-spec.json --template templates/source.pptx
```

It runs preflight, generation, validation, and optional render QA. It then
aggregates raw reports into `repair-diagnosis.json`, ranked by severity, with
concrete `suggested_edit` strings.

The loop does not rewrite the deck-spec by itself and runs one pass per
invocation. Apply the suggested edits, then run the loop again until preflight
and validation pass. `--max-iters` is accepted only for command-line
compatibility with agent-mediated retry wrappers.
