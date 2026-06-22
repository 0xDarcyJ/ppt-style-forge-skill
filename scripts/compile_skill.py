#!/usr/bin/env python3
"""Compile a self-contained brand PPT style skill from a source template."""
from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import compile_contracts  # noqa: E402

RUNTIME_SCRIPTS = [
    "pptx_io.py",
    "extract_pptx_inventory.py",
    "generate_deck.py",
    "validate_deck.py",
    "render_qa.py",
    "preflight.py",
    "repair_loop.py",
    "evaluate_brand_expression.py",
    "compile_contracts.py",
]

SKILL_MD = """---
name: {name}
description: Generate {brand}-native PowerPoint decks from bundled templates, layout contracts, and brand guidance.
platforms: [linux, macos, windows]
---

# {brand} PPT Style

This is a self-contained brand PowerPoint skill compiled by ppt-style-forge.
Use it to generate decks from the bundled template, preflight content against
layout contracts, validate the generated deck, and run visual QA.

## Source of truth

- `templates/` contains the PowerPoint source template.
- `references/layout-contracts.json` is the machine contract for named layouts and placeholders.
- `references/archetypes.json` maps common slide intents to real template layouts.
- `references/layout-safety-contracts.json` defines identity-band, safe-bottom, and margin rules.
- `references/grid-layout-contracts.json` defines reusable placeholder-derived grid slots.
- `references/template-profile.json` classifies layout roles, editability, paragraph rules, and identity policy.
- `references/brand-expression-rubric.md` and `.json` define the v0.4 brand-first expression review.
- `references/style-analysis.md`, `layouts.md`, and `components.md` capture brand rules.
- `references/qa-rubric.md` and `qa-rubric.json` define visual QA checks.
- `references/quality-checklist.md` defines mechanical P0/P1/P2 gates.

## Workflow

1. Choose a slide archetype or exact template layout for every slide.
2. Author a deck-spec in `examples/` with `slides[].archetype` or `slides[].layout` and `fields`.
3. Preflight and resolve archetypes:
   `python3 scripts/preflight.py examples/sample-deck-spec.json --contracts references/layout-contracts.json --archetypes references/archetypes.json --profile references/template-profile.json`
4. Generate from the resolved spec:
   `python3 scripts/generate_deck.py examples/sample-deck-spec.resolved.json --template templates/{template_name} --out out/deck.pptx`
5. Validate mechanically:
   `python3 scripts/validate_deck.py out/deck.pptx --spec examples/sample-deck-spec.resolved.json --template templates/{template_name}`
6. Render and inspect visually:
   `python3 scripts/render_qa.py out/deck.pptx`
7. Create a brand-expression review scaffold:
   `python3 scripts/evaluate_brand_expression.py examples/sample-deck-spec.resolved.json --profile references/template-profile.json --rubric references/brand-expression-rubric.json --generation-report out/deck.generation-report.json --render-dir out/deck_pages --out out/deck.brand-expression-eval.json`
   Add `--agent-score` for deterministic heuristic triage before human review.
   With Pillow installed, `--render-dir` also records simple rendered-slide
   pixel statistics for evidence.
8. Iterate by editing the deck-spec and rerunning the pipeline. Use
   `python3 scripts/repair_loop.py examples/sample-deck-spec.json --template templates/{template_name} --profile references/template-profile.json`
   to aggregate failures into suggested spec edits.

## Non-negotiables

- Start from the bundled `.pptx` template.
- Use named layouts/placeholders or mapped archetypes.
- Preserve master, theme, footer, logos, and relationship parts.
- Do not freehand slide geometry unless a documented diagram grid requires it.
- Validate structure and perform visual QA before delivery.
- Do not share or publish this skill unless redistribution of the bundled
  template, fonts, brand assets, and proprietary materials is approved.
"""

SKELETON_FILES = {
    "references/style-analysis.md": "# Style Analysis\n\nFill from template XML + brand guidance.\n",
    "references/layouts.md": "# Layout Library\n\nDocument exact named layouts, placeholders, archetypes, and use cases.\n",
    "references/components.md": "# Components\n\nDocument typography, footer/logo band, charts, tables, images, icons, and diagrams.\n",
    "references/quality-checklist.md": (
        "# Quality Checklist\n\n"
        "Use the bundled mechanical checks, `references/layout-safety-contracts.json`, "
        "`references/grid-layout-contracts.json`, `references/template-profile.json`, "
        "`references/brand-expression-rubric.md`, and `references/qa-rubric.md` "
        "as the starting point.\n"
    ),
    "references/color-tokens.json": "{}\n",
    "examples/sample-deck-spec.json": (
        '{\n'
        '  "_comment": "Deck-spec: use archetype or layout plus placeholder fields. Run scripts/preflight.py before generation.",\n'
        '  "slides": []\n'
        '}\n'
    ),
    "assets/README.md": "# Assets\n\nStore approved redistributable assets here. Do not store proprietary assets unless approved.\n",
    "templates/README.md": (
        "# Templates\n\n"
        "Bundled source .pptx templates used by this skill. Do not share or "
        "publish this skill unless redistribution of the template is approved.\n"
    ),
    "scripts/README.md": (
        "# Scripts\n\n"
        "This brand skill ships its own runtime; it does not depend on the parent "
        "ppt-style-forge checkout.\n\n"
        "- `preflight.py` - resolves archetypes and checks fields/capacity (stdlib)\n"
        "- `generate_deck.py` - deck-spec + template -> .pptx (needs python-pptx)\n"
        "- `validate_deck.py` - mechanical checks vs template (stdlib)\n"
        "- `render_qa.py` - .pptx -> per-slide PNG/PDF render if a renderer is available\n"
        "- `repair_loop.py` - runs preflight/generate/validate/render and emits suggested edits\n"
        "- `evaluate_brand_expression.py` - creates a brand-first expression review scaffold; optional Pillow reads rendered-slide pixel statistics\n"
        "- `compile_contracts.py` - rebuilds layout contracts from a template (stdlib)\n"
        "- `extract_pptx_inventory.py` - read-only template inventory (stdlib)\n"
        "- `pptx_io.py` - shared OOXML parse helpers (stdlib)\n"
    ),
}


def compile_skill(template: Path, out_dir: Path, brand: str, name: str | None = None) -> Path:
    skill_name = name or slugify(brand) + "-ppt-style"
    root = scaffold_skill(out_dir, brand, skill_name, template_name=template.name)
    _copy_runtime(root)
    template_dest = root / "templates" / template.name
    template_dest.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(template, template_dest)

    contracts, archetypes, safety, grids, profile = compile_contracts.build_all_contracts(
        template_dest,
        f"templates/{template.name}",
    )
    compile_contracts.write_json(root / "references/layout-contracts.json", contracts)
    compile_contracts.write_json(root / "references/archetypes.json", archetypes)
    compile_contracts.write_json(root / "references/layout-safety-contracts.json", safety)
    compile_contracts.write_json(root / "references/grid-layout-contracts.json", grids)
    compile_contracts.write_json(root / "references/template-profile.json", profile)
    _copy_reference("qa-rubric.md", root)
    _copy_reference("qa-rubric.json", root)
    _copy_reference("design-compiler.md", root)
    _copy_reference("brand-expression-rubric.md", root)
    _copy_reference("brand-expression-rubric.json", root)
    _copy_reference("brand-expression-eval.example.json", root)

    manifest = {
        "skill": str(root),
        "template": str(template_dest.relative_to(root)),
        "scripts": [str(Path("scripts") / script) for script in RUNTIME_SCRIPTS],
        "references": [
            "references/layout-contracts.json",
            "references/archetypes.json",
            "references/layout-safety-contracts.json",
            "references/grid-layout-contracts.json",
            "references/template-profile.json",
            "references/brand-expression-rubric.md",
            "references/brand-expression-rubric.json",
            "references/brand-expression-eval.example.json",
            "references/qa-rubric.md",
            "references/qa-rubric.json",
            "references/design-compiler.md",
        ],
        "redistribution_notice": (
            "The compiled skill embeds the source template. Do not share or publish it "
            "unless redistribution of the template, fonts, brand assets, and proprietary "
            "materials is approved."
        ),
    }
    (root / "manifest.json").write_text(json.dumps(manifest, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return root


def scaffold_skill(out_dir: Path, brand: str, name: str | None = None, template_name: str = "source.pptx") -> Path:
    skill_name = name or slugify(brand) + "-ppt-style"
    root = out_dir / skill_name
    root.mkdir(parents=True, exist_ok=True)
    (root / "SKILL.md").write_text(
        SKILL_MD.format(name=skill_name, brand=brand, template_name=template_name),
        encoding="utf-8",
    )
    for rel, content in SKELETON_FILES.items():
        path = root / rel
        if path.exists():
            continue
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(content, encoding="utf-8")
    return root


def _copy_runtime(root: Path) -> None:
    source_dir = Path(__file__).resolve().parent
    target_dir = root / "scripts"
    target_dir.mkdir(parents=True, exist_ok=True)
    for script in RUNTIME_SCRIPTS:
        shutil.copy2(source_dir / script, target_dir / script)


def _copy_reference(filename: str, root: Path, required: bool = True) -> None:
    source = Path(__file__).resolve().parent.parent / "references" / filename
    if not source.exists():
        if required:
            raise FileNotFoundError(f"required reference missing: {source}")
        return
    dest = root / "references" / filename
    dest.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(source, dest)


def slugify(value: str) -> str:
    slug = re.sub(r"[^a-z0-9]+", "-", value.lower()).strip("-")
    return slug or "brand"


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("template", type=Path, help="source .pptx template")
    parser.add_argument("--brand", required=True, help="brand name for generated skill")
    parser.add_argument("--name", default=None, help="skill directory/name; default: <brand>-ppt-style")
    parser.add_argument("--out", type=Path, default=Path("."), help="parent output directory")
    args = parser.parse_args()

    if not args.template.exists():
        print(f"ABORT: template not found: {args.template}", file=sys.stderr)
        return 2
    root = compile_skill(args.template, args.out, args.brand, args.name)
    manifest = json.loads((root / "manifest.json").read_text(encoding="utf-8"))
    print(f"compiled skill -> {root}")
    print(f"notice: {manifest['redistribution_notice']}")
    print("bundled:")
    print(f"  template: {manifest['template']}")
    for script in manifest["scripts"]:
        print(f"  script: {script}")
    for ref in manifest["references"]:
        print(f"  reference: {ref}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
