#!/usr/bin/env python3
"""Compile template layout contracts and starter archetypes from a .pptx.

This is the first layer of the v0.3 design compiler. It reads a template using
the stdlib OOXML parser in pptx_io.py and emits:

  - references/layout-contracts.json
  - references/archetypes.json

The capacity estimates are intentionally soft. They are geometry/font heuristics
used by preflight.py to catch obvious overflow before generation; visual QA is
still required for final layout quality.
"""
from __future__ import annotations

import argparse
import json
import math
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import pptx_io  # noqa: E402

TEXT_PLACEHOLDER_TYPES = {"title", "ctrTitle", "subTitle", "body"}
FOOTER_PLACEHOLDER_TYPES = {"dt", "ftr", "sldNum"}
DEFAULT_FONT_PT = {
    "title": 28.0,
    "ctrTitle": 32.0,
    "subTitle": 20.0,
    "body": 18.0,
    "dt": 9.0,
    "ftr": 9.0,
    "sldNum": 9.0,
}
DEFAULT_BOX_IN = {
    "title": (0.5, 0.3, 12.0, 1.0),
    "ctrTitle": (0.8, 2.1, 11.7, 1.4),
    "subTitle": (1.5, 4.0, 10.3, 1.0),
    "body": (0.8, 1.6, 11.7, 4.8),
    "dt": (0.5, 7.0, 2.3, 0.4),
    "ftr": (3.4, 7.0, 6.0, 0.4),
    "sldNum": (10.5, 7.0, 2.3, 0.4),
}


def build_contracts(template: Path, template_label: str | None = None) -> tuple[dict, dict]:
    """Return (layout_contracts, archetypes) for `template`."""
    with zipfile.ZipFile(template) as zf:
        inv = pptx_io.inventory(zf)
        slide_w, slide_h = inv["slide_size"]
        contracts: dict = {
            "template": template_label or str(template),
            "slide_size": [slide_w, slide_h],
            "layouts": {},
        }

        for layout in inv["layouts"]:
            layout_part = layout["part"]
            root = ET.fromstring(zf.read(layout_part))
            master_part = _layout_master_part(zf, layout_part)
            master_root = ET.fromstring(zf.read(master_part)) if master_part else None
            master_sizes = _master_style_sizes(master_root) if master_root is not None else {}
            raw_placeholders = []
            for shape in pptx_io.shapes_of(root):
                info = pptx_io.placeholder_info(shape)
                if info["ph_type"] == "shape" and not info["text"]:
                    continue
                raw_placeholders.append((shape, info))

            type_counts: dict[str, int] = {}
            for _, info in raw_placeholders:
                type_counts[info["ph_type"]] = type_counts.get(info["ph_type"], 0) + 1

            placeholders = []
            for shape, info in raw_placeholders:
                ph_type = info["ph_type"]
                idx = str(info["ph_idx"])
                box, source = _resolve_box(info, master_root, slide_w, slide_h)
                font_pt, font_source = _resolve_font_pt(shape, ph_type, master_sizes)
                cap = _capacity(box, font_pt)
                key = _contract_key(ph_type, idx, type_counts)
                aliases = sorted(_field_aliases(ph_type, idx))
                if key not in aliases:
                    aliases.insert(0, key)
                fillable = ph_type in TEXT_PLACEHOLDER_TYPES
                placeholders.append(
                    {
                        "key": key,
                        "idx": idx,
                        "type": ph_type,
                        "required": ph_type in TEXT_PLACEHOLDER_TYPES,
                        "fillable": fillable,
                        "consumable": fillable,
                        "box_in": list(box),
                        "box_source": source,
                        "font_pt": font_pt,
                        "font_source": font_source,
                        "capacity": cap,
                        "capacity_basis": "geometry-estimate",
                        "aliases": aliases,
                    }
                )

            contracts["layouts"][layout["name"]] = {
                "part": layout_part,
                "placeholders": placeholders,
            }

        archetypes = build_archetypes(contracts)
    return contracts, archetypes


def build_archetypes(contracts: dict) -> dict:
    """Derive a starter archetype map from placeholder signatures."""
    layouts = contracts.get("layouts", {})
    mapped: dict[str, dict] = {}
    targets = {
        "cover": lambda phs: "ctrTitle" in _types(phs) and "subTitle" in _types(phs),
        "content": lambda phs: "title" in _types(phs) and _count_type(phs, "body") == 1,
        "section": lambda phs: "title" in _types(phs) and _count_type(phs, "body") == 0,
        "two-column": lambda phs: _count_type(phs, "body") == 2,
    }
    name_hints = {
        "cover": ("title slide", "cover"),
        "content": ("title and content", "content"),
        "section": ("section", "title only"),
        "two-column": ("two content", "two-column", "two column"),
    }

    for archetype, predicate in targets.items():
        candidates = []
        for layout_name, layout in layouts.items():
            phs = layout.get("placeholders", [])
            if not predicate(phs):
                continue
            score = _name_score(layout_name, name_hints[archetype])
            candidates.append((score, layout_name, phs))
        if not candidates:
            continue
        _, layout_name, phs = sorted(candidates, key=lambda item: (-item[0], item[1]))[0]
        fields = {
            ph["key"]: {
                "type": ph["type"],
                "idx": ph["idx"],
                "required": ph["required"],
                "capacity": ph["capacity"],
            }
            for ph in phs
            if ph.get("required")
        }
        mapped[archetype] = {
            "layout": layout_name,
            "fields": fields,
            "description": _archetype_description(archetype),
        }

    expected = ["cover", "section", "content", "two-column", "quote", "closing"]
    unmapped = [name for name in expected if name not in mapped]
    return {
        "template": contracts.get("template", ""),
        "archetypes": mapped,
        "_unmapped": unmapped,
    }


def _layout_master_part(zf: zipfile.ZipFile, layout_part: str) -> str | None:
    for target in pptx_io.rel_targets(zf, layout_part).values():
        if "slideMasters/" in target:
            return pptx_io.resolve(layout_part, target)
    return None


def _resolve_box(
    info: dict,
    master_root: ET.Element | None,
    slide_w: float | None,
    slide_h: float | None,
) -> tuple[tuple[float, float, float, float], str]:
    if _complete_box(info.get("box")):
        return tuple(info["box"]), "layout"  # type: ignore[return-value]
    if master_root is not None:
        match = _matching_master_placeholder(master_root, info["ph_type"], str(info["ph_idx"]))
        if match and _complete_box(match.get("box")):
            return tuple(match["box"]), "master"  # type: ignore[return-value]
    fallback = DEFAULT_BOX_IN.get(info["ph_type"], (0.0, 0.0, slide_w or 10.0, slide_h or 7.5))
    x, y, w, h = fallback
    if slide_w and x + w > slide_w:
        w = max(1.0, slide_w - x)
    if slide_h and y + h > slide_h:
        h = max(0.3, slide_h - y)
    return (round(x, 3), round(y, 3), round(w, 3), round(h, 3)), "fallback"


def _complete_box(box: object) -> bool:
    return isinstance(box, (list, tuple)) and len(box) == 4 and all(v is not None for v in box)


def _matching_master_placeholder(master_root: ET.Element, ph_type: str, idx: str) -> dict | None:
    candidates = []
    for shape in pptx_io.shapes_of(master_root):
        info = pptx_io.placeholder_info(shape)
        if info["ph_type"] == ph_type:
            candidates.append(info)
            if idx and str(info["ph_idx"]) == idx:
                return info
    if len(candidates) == 1:
        return candidates[0]
    return None


def _resolve_font_pt(shape: ET.Element, ph_type: str, master_sizes: dict[str, float]) -> tuple[float, str]:
    direct = _font_size_from_shape(shape)
    if direct:
        return direct, "placeholder"
    style_key = "titleStyle" if ph_type in {"title", "ctrTitle"} else "bodyStyle"
    if ph_type == "subTitle":
        style_key = "bodyStyle"
    if style_key in master_sizes:
        return master_sizes[style_key], "master"
    return DEFAULT_FONT_PT.get(ph_type, 12.0), "default"


def _font_size_from_shape(shape: ET.Element) -> float | None:
    for el in shape.findall(".//a:defRPr", pptx_io.NS):
        size = el.attrib.get("sz")
        if size:
            return round(int(size) / 100, 2)
    for el in shape.findall(".//a:rPr", pptx_io.NS):
        size = el.attrib.get("sz")
        if size:
            return round(int(size) / 100, 2)
    return None


def _master_style_sizes(master_root: ET.Element) -> dict[str, float]:
    sizes = {}
    for style in ("titleStyle", "bodyStyle", "otherStyle"):
        el = master_root.find(f".//p:txStyles/p:{style}/a:lvl1pPr/a:defRPr", pptx_io.NS)
        if el is not None and el.attrib.get("sz"):
            sizes[style] = round(int(el.attrib["sz"]) / 100, 2)
    return sizes


def _capacity(box: tuple[float, float, float, float], font_pt: float) -> dict[str, int]:
    _, _, width, height = box
    char_width_in = max(font_pt * 0.5 / 72, 0.01)
    line_height_in = max(font_pt * 1.2 / 72, 0.01)
    chars_per_line = max(1, math.floor(width / char_width_in))
    lines = max(1, math.floor(height / line_height_in))
    return {
        "chars": int(chars_per_line * lines),
        "lines": int(lines),
        "chars_per_line": int(chars_per_line),
    }


def _contract_key(ph_type: str, idx: str, type_counts: dict[str, int]) -> str:
    if ph_type in FOOTER_PLACEHOLDER_TYPES:
        return f"idx{idx}" if idx else ph_type
    if type_counts.get(ph_type, 0) > 1 and idx:
        return f"idx{idx}"
    return ph_type


def _field_aliases(ph_type: str, idx: str) -> set[str]:
    aliases = {ph_type}
    low = ph_type.lower()
    aliases.add(low)
    if ph_type == "ctrTitle":
        aliases.update({"ctitle", "ctrtitle", "ctr_title", "center_title"})
    elif ph_type == "subTitle":
        aliases.update({"subtitle", "sub_title"})
    if idx:
        aliases.add(f"idx{idx}")
        aliases.add(str(idx))
    return aliases


def _types(placeholders: list[dict]) -> set[str]:
    return {ph.get("type", "") for ph in placeholders if ph.get("required")}


def _count_type(placeholders: list[dict], ph_type: str) -> int:
    return sum(1 for ph in placeholders if ph.get("required") and ph.get("type") == ph_type)


def _name_score(layout_name: str, hints: tuple[str, ...]) -> int:
    low = layout_name.lower()
    return sum(10 for hint in hints if hint in low)


def _archetype_description(archetype: str) -> str:
    descriptions = {
        "cover": "Opening slide with title and subtitle.",
        "section": "Section divider or transition slide.",
        "content": "Single-message content slide with title and body.",
        "two-column": "Comparison or two-lane content slide.",
    }
    return descriptions.get(archetype, "Starter archetype derived from template placeholders.")


def write_json(path: Path, payload: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(payload, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("template", type=Path, help="source .pptx template")
    parser.add_argument("--out-dir", type=Path, default=Path("references"),
                        help="directory for layout-contracts.json and archetypes.json")
    parser.add_argument("--template-label", default=None,
                        help="template path label to embed in JSON, e.g. templates/source.pptx")
    args = parser.parse_args()

    if not args.template.exists():
        print(f"ABORT: template not found: {args.template}", file=sys.stderr)
        return 2
    contracts, archetypes = build_contracts(args.template, args.template_label)
    contracts_path = args.out_dir / "layout-contracts.json"
    archetypes_path = args.out_dir / "archetypes.json"
    write_json(contracts_path, contracts)
    write_json(archetypes_path, archetypes)
    print(f"contracts -> {contracts_path}")
    print(f"archetypes -> {archetypes_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
