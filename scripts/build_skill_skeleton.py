#!/usr/bin/env python3
"""Compatibility shim for the v0.4 skill compiler.

For a self-contained compiled skill, use:

    python3 scripts/compile_skill.py template.pptx --brand "Brand" --out out/

This legacy entrypoint still creates a documentation skeleton, but the generated
`scripts/README.md` now states the correct compiler model: compiled skills ship
their own runtime instead of reusing the parent forge checkout.
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import compile_skill  # noqa: E402


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("out_dir", type=Path)
    parser.add_argument("--brand", required=True)
    parser.add_argument("--name", help="Skill directory/name, defaults to slugified brand + -ppt-style")
    parser.add_argument("--template", type=Path, default=None,
                        help="optional .pptx template; when supplied, delegates to compile_skill.py")
    args = parser.parse_args()

    if args.template is not None:
        root = compile_skill.compile_skill(args.template, args.out_dir, args.brand, args.name)
    else:
        root = compile_skill.scaffold_skill(args.out_dir, args.brand, args.name)
    print(root)
    return 0


if __name__ == "__main__":
    sys.exit(main())
