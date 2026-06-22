#!/usr/bin/env python3
"""Compile template layout contracts and starter archetypes from a .pptx.

This is the first layer of the v0.4 design compiler. It reads a template using
the stdlib OOXML parser in pptx_io.py and emits:

  - references/layout-contracts.json
  - references/archetypes.json
  - references/layout-safety-contracts.json
  - references/grid-layout-contracts.json
  - references/template-profile.json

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
MEDIA_PLACEHOLDER_TYPES = {"pic"}
FILLABLE_PLACEHOLDER_TYPES = TEXT_PLACEHOLDER_TYPES | MEDIA_PLACEHOLDER_TYPES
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
                autofit = _autofit_info(shape)
                cap = _capacity(box, font_pt, autofit)
                key = _contract_key(ph_type, idx, type_counts)
                aliases = sorted(_field_aliases(ph_type, idx))
                if key not in aliases:
                    aliases.insert(0, key)
                fillable = ph_type in FILLABLE_PLACEHOLDER_TYPES
                placeholders.append(
                    {
                        "key": key,
                        "idx": idx,
                        "type": ph_type,
                        "required": ph_type in FILLABLE_PLACEHOLDER_TYPES,
                        "fillable": fillable,
                        "consumable": fillable,
                        "box_in": list(box),
                        "box_source": source,
                        "font_pt": font_pt,
                        "font_source": font_source,
                        "autofit": autofit,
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


def build_all_contracts(template: Path, template_label: str | None = None) -> tuple[dict, dict, dict, dict, dict]:
    """Return all compiler contracts for `template`.

    `build_contracts()` stays as the stable v0.3 interface. New compiler
    entrypoints should call this aggregate so the generated skill receives the
    safety and grid layers alongside the original layout/archetype contracts.
    """
    contracts, archetypes = build_contracts(template, template_label)
    with zipfile.ZipFile(template) as zf:
        sample_slides = _sample_slide_map(zf)
    safety = build_safety_contracts(contracts, sample_slides)
    grids = build_grid_contracts(contracts, safety)
    profile = build_template_profile(contracts, safety)
    return contracts, archetypes, safety, grids, profile


def build_safety_contracts(contracts: dict, sample_slides: dict[str, list[dict]] | None = None) -> dict:
    """Build layout-level safety margins from placeholder and identity geometry."""
    sample_slides = sample_slides or {}
    slide_w, slide_h = contracts.get("slide_size", [None, None])
    layouts = {}
    for layout_name, layout in contracts.get("layouts", {}).items():
        placeholders = layout.get("placeholders", [])
        identity = _identity_band(placeholders, slide_h)
        fillable = [ph for ph in placeholders if ph.get("fillable") and _complete_box(ph.get("box_in"))]
        content_bottom = _max_bottom(fillable)
        bottom_limit = identity.get("top_in") if identity.get("present") else slide_h
        bottom_margin = _distance(bottom_limit, content_bottom)
        samples = sample_slides.get(layout_name, [])
        basis = "sample-slide-geometry" if samples else "placeholder-geometry"
        if bottom_margin is None:
            qa_policy = "visual-review-required"
        elif bottom_margin < 0:
            qa_policy = "blocks-generation"
        elif bottom_margin < 0.15:
            qa_policy = "visual-review-required"
        else:
            qa_policy = "contract-check"
        layouts[layout_name] = {
            "part": layout.get("part"),
            "sample_slides": {
                "count": len(samples),
                "slides": samples,
            },
            "identity_band": identity,
            "content_safety": {
                "content_bottom_in": content_bottom,
                "bottom_limit_in": bottom_limit,
                "bottom_margin_in": bottom_margin,
                "basis": basis,
                "qa_policy": qa_policy,
            },
            "placeholder_margins": _placeholder_margins(fillable, bottom_limit),
        }
    return {
        "contract_type": "layout-safety-contracts",
        "template": contracts.get("template", ""),
        "slide_size": [slide_w, slide_h],
        "layouts": layouts,
    }


def build_grid_contracts(contracts: dict, safety: dict | None = None) -> dict:
    """Build reusable grid slots from fillable placeholder geometry."""
    safety_layouts = (safety or {}).get("layouts", {})
    slide_w, slide_h = contracts.get("slide_size", [None, None])
    layouts = {}
    for layout_name, layout in contracts.get("layouts", {}).items():
        fillable = [ph for ph in layout.get("placeholders", []) if ph.get("fillable") and _complete_box(ph.get("box_in"))]
        if not fillable:
            continue
        content_area = _union_boxes([ph["box_in"] for ph in fillable])
        safety_entry = safety_layouts.get(layout_name, {})
        content_safety = safety_entry.get("content_safety", {})
        layouts[layout_name] = {
            "part": layout.get("part"),
            "grid": {
                "basis": "fillable-placeholder-geometry",
                "columns": 12,
                "rows": 6,
                "gutter_in": 0.1,
                "content_area_in": content_area,
                "safe_bottom_in": content_safety.get("bottom_limit_in", slide_h),
            },
            "slots": _grid_slots(fillable),
        }
    return {
        "contract_type": "grid-layout-contracts",
        "template": contracts.get("template", ""),
        "slide_size": [slide_w, slide_h],
        "layouts": layouts,
    }


def build_template_profile(contracts: dict, safety: dict | None = None) -> dict:
    """Build a deliverability/editability profile for each layout.

    This is a mechanical compiler layer, not a brand-book interpretation. It
    classifies what the generator can safely *do* with a layout: whether it has
    editable text/image slots, whether it should be a default deliverable
    layout, and which paragraph policies preflight should enforce.
    """
    safety_layouts = (safety or {}).get("layouts", {})
    slide_w, slide_h = contracts.get("slide_size", [None, None])
    layouts = {}
    for layout_name, layout in contracts.get("layouts", {}).items():
        placeholders = layout.get("placeholders", [])
        fillable = [ph for ph in placeholders if ph.get("fillable")]
        text_slots = [ph for ph in fillable if ph.get("type") in TEXT_PLACEHOLDER_TYPES]
        image_slots = [ph for ph in fillable if ph.get("type") in MEDIA_PLACEHOLDER_TYPES]
        role = _layout_role(layout_name, text_slots, image_slots)
        deliverable_default = _deliverable_default(role)
        safety_entry = safety_layouts.get(layout_name, {})
        layouts[layout_name] = {
            "part": layout.get("part"),
            "role": role,
            "deliverable_default": deliverable_default,
            "editability": {
                "text_slots": len(text_slots),
                "image_slots": len(image_slots),
                "fillable_slots": len(fillable),
                "text_fields": [_placeholder_ref(ph) for ph in text_slots],
                "image_fields": [_placeholder_ref(ph) for ph in image_slots],
            },
            "paragraph_policy": _paragraph_policy(text_slots),
            "identity_policy": _identity_policy(safety_entry),
            "risk_tags": _layout_risk_tags(role, text_slots, image_slots, safety_entry),
        }
    return {
        "contract_type": "template-profile",
        "template": contracts.get("template", ""),
        "slide_size": [slide_w, slide_h],
        "layouts": layouts,
    }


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


def _autofit_info(shape: ET.Element) -> dict:
    """Read the placeholder's <a:bodyPr> autofit mode.

    OOXML autofit modes and what they mean for overflow:
      - normAutofit WITH fontScale  -> PowerPoint scales text down to fit; safe.
      - normAutofit WITHOUT fontScale -> on first render, text is laid out at the
        declared size and may overflow the placeholder box (this is the common
        ACCA case and the root cause of text colliding with the footer band).
      - spAutoFit -> the shape resizes to fit the text (rare for body).
      - noAutofit / none -> text is fixed; overflow is visible but deterministic.

    Returns {mode, font_scale (0-1 or None), lnSpcReduction (or None)}.
    """
    bodypr = shape.find(".//a:bodyPr", pptx_io.NS)
    if bodypr is None:
        return {"mode": "none", "font_scale": None, "ln_spc_reduction": None}
    norm = bodypr.find("a:normAutofit", pptx_io.NS)
    if norm is not None:
        fs = norm.attrib.get("fontScale")
        ln = norm.attrib.get("lnSpcReduction")
        return {
            "mode": "normAutofit",
            "font_scale": (round(int(fs) / 1000, 3) if fs else None),
            "ln_spc_reduction": (round(int(ln) / 1000, 3) if ln else None),
        }
    if bodypr.find("a:spAutoFit", pptx_io.NS) is not None:
        return {"mode": "spAutoFit", "font_scale": None, "ln_spc_reduction": None}
    if bodypr.find("a:noAutofit", pptx_io.NS) is not None:
        return {"mode": "noAutofit", "font_scale": None, "ln_spc_reduction": None}
    return {"mode": "none", "font_scale": None, "ln_spc_reduction": None}


def _capacity(
    box: tuple[float, float, float, float],
    font_pt: float,
    autofit: dict | None = None,
) -> dict[str, int]:
    _, _, width, height = box
    # Effective font size: normAutofit WITH fontScale pre-shrinks text, so the
    # real capacity uses the scaled size. Without fontScale (or for noAutofit),
    # text renders at the declared size and capacity is the raw estimate.
    eff_pt = font_pt
    if autofit and autofit.get("font_scale"):
        eff_pt = font_pt * autofit["font_scale"]
    char_width_in = max(eff_pt * 0.5 / 72, 0.01)
    line_height_in = max(eff_pt * 1.2 / 72, 0.01)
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


def _sample_slide_map(zf: zipfile.ZipFile) -> dict[str, list[dict]]:
    known_layout_parts = set(pptx_io.layout_parts(zf))
    samples: dict[str, list[dict]] = {}
    for index, slide_part in enumerate(pptx_io.active_slide_parts(zf), start=1):
        layout_name = pptx_io.slide_layout_name(zf, slide_part, known_layout_parts)
        if not layout_name:
            continue
        samples.setdefault(layout_name, []).append({"index": index, "part": slide_part})
    return samples


def _identity_band(placeholders: list[dict], slide_h: float | None) -> dict:
    identity = [
        ph for ph in placeholders
        if ph.get("type") in FOOTER_PLACEHOLDER_TYPES and _complete_box(ph.get("box_in"))
    ]
    if not identity:
        return {
            "present": False,
            "top_in": None,
            "bottom_in": slide_h,
            "placeholders": [],
        }
    top = min(float(ph["box_in"][1]) for ph in identity)
    bottom = max(float(ph["box_in"][1]) + float(ph["box_in"][3]) for ph in identity)
    return {
        "present": True,
        "top_in": round(top, 3),
        "bottom_in": round(bottom, 3),
        "placeholders": [_placeholder_ref(ph) for ph in identity],
    }


def _placeholder_ref(placeholder: dict) -> dict:
    return {
        "key": placeholder.get("key"),
        "idx": placeholder.get("idx"),
        "type": placeholder.get("type"),
        "box_in": placeholder.get("box_in"),
    }


def _max_bottom(placeholders: list[dict]) -> float | None:
    if not placeholders:
        return None
    return round(max(float(ph["box_in"][1]) + float(ph["box_in"][3]) for ph in placeholders), 3)


def _distance(top: float | None, bottom: float | None) -> float | None:
    if top is None or bottom is None:
        return None
    return round(float(top) - float(bottom), 3)


def _placeholder_margins(placeholders: list[dict], bottom_limit: float | None) -> dict:
    margins = {}
    for ph in placeholders:
        box = ph.get("box_in")
        if not _complete_box(box):
            continue
        bottom = round(float(box[1]) + float(box[3]), 3)
        margins[str(ph.get("key"))] = {
            "type": ph.get("type"),
            "idx": ph.get("idx"),
            "bottom_in": bottom,
            "bottom_margin_in": _distance(bottom_limit, bottom),
        }
    return margins


def _union_boxes(boxes: list[list[float]]) -> list[float]:
    left = min(float(box[0]) for box in boxes)
    top = min(float(box[1]) for box in boxes)
    right = max(float(box[0]) + float(box[2]) for box in boxes)
    bottom = max(float(box[1]) + float(box[3]) for box in boxes)
    return [round(left, 3), round(top, 3), round(right - left, 3), round(bottom - top, 3)]


def _grid_slots(placeholders: list[dict]) -> dict:
    type_counts: dict[str, int] = {}
    for ph in placeholders:
        ph_type = str(ph.get("type", ""))
        type_counts[ph_type] = type_counts.get(ph_type, 0) + 1

    slots = {}
    for ph in placeholders:
        name = _grid_slot_name(ph, type_counts)
        slots[name] = {
            "placeholder": ph.get("key"),
            "type": ph.get("type"),
            "idx": ph.get("idx"),
            "box_in": ph.get("box_in"),
        }
    return slots


def _grid_slot_name(placeholder: dict, type_counts: dict[str, int]) -> str:
    ph_type = str(placeholder.get("type", ""))
    key = str(placeholder.get("key", ""))
    if ph_type == "title":
        return "title"
    if ph_type == "ctrTitle":
        return "center_title"
    if ph_type == "subTitle":
        return "subtitle"
    if ph_type == "body" and type_counts.get("body", 0) == 1:
        return "content"
    return key or ph_type


def _layout_role(layout_name: str, text_slots: list[dict], image_slots: list[dict]) -> str:
    low = layout_name.lower()
    if "blank" in low:
        return "guidance_or_blank"
    if any(token in low for token in ("guidance", "instruction", "how to", "sample", "template guide", "user guide")):
        return "guidance_only"
    if any(token in low for token in ("contact", "social")):
        return "contact_social"
    if not text_slots and not image_slots:
        return "locked_brand_visual"
    if image_slots and text_slots:
        return "image_text"
    if image_slots:
        return "image_only"
    return "content"


def _deliverable_default(role: str) -> bool:
    return role not in {"guidance_only", "guidance_or_blank", "locked_brand_visual"}


def _paragraph_policy(text_slots: list[dict]) -> dict:
    policies = {}
    for ph in text_slots:
        ph_type = str(ph.get("type", ""))
        key = str(ph.get("key") or ph_type)
        policy = {
            "field": key,
            "placeholder": _placeholder_ref(ph),
            "blank_paragraphs": "forbid" if ph_type == "body" else "warn",
            "consecutive_newlines": "collapse-or-split" if ph_type == "body" else "avoid",
        }
        if ph_type == "body":
            policy["paragraph_mode"] = "bullet-or-body"
        policies[key] = policy
        policies.setdefault(ph_type, policy)
    return policies


def _identity_policy(safety_entry: dict) -> dict:
    identity = safety_entry.get("identity_band", {})
    if not identity.get("present"):
        return {
            "identity_layer": "none-detected",
            "footer": "none",
            "logo": "unknown",
            "confidential": "unknown",
            "copyright": "unknown",
            "strapline": "unknown",
        }
    return {
        "identity_layer": "native",
        "footer": "native",
        "logo": "native-or-layout",
        "confidential": "native-or-layout",
        "copyright": "native-or-layout",
        "strapline": "native-or-layout",
        "identity_band": identity,
    }


def _layout_risk_tags(
    role: str,
    text_slots: list[dict],
    image_slots: list[dict],
    safety_entry: dict,
) -> list[str]:
    tags = []
    if role in {"guidance_only", "guidance_or_blank", "locked_brand_visual"}:
        tags.append("exclude-from-default-generation")
    if role == "locked_brand_visual":
        tags.append("no-editable-content-slots")
    if image_slots:
        tags.append("requires-media-assets")
    if any(ph.get("type") == "body" for ph in text_slots):
        tags.append("body-text-needs-paragraph-sanitization")
    qa_policy = (safety_entry.get("content_safety") or {}).get("qa_policy")
    if qa_policy and qa_policy != "contract-check":
        tags.append(str(qa_policy))
    return tags


def write_json(path: Path, payload: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(payload, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("template", type=Path, help="source .pptx template")
    parser.add_argument("--out-dir", type=Path, default=Path("references"),
                        help="directory for compiler contract JSON artifacts")
    parser.add_argument("--template-label", default=None,
                        help="template path label to embed in JSON, e.g. templates/source.pptx")
    args = parser.parse_args()

    if not args.template.exists():
        print(f"ABORT: template not found: {args.template}", file=sys.stderr)
        return 2
    contracts, archetypes, safety, grids, profile = build_all_contracts(args.template, args.template_label)
    contracts_path = args.out_dir / "layout-contracts.json"
    archetypes_path = args.out_dir / "archetypes.json"
    safety_path = args.out_dir / "layout-safety-contracts.json"
    grids_path = args.out_dir / "grid-layout-contracts.json"
    profile_path = args.out_dir / "template-profile.json"
    write_json(contracts_path, contracts)
    write_json(archetypes_path, archetypes)
    write_json(safety_path, safety)
    write_json(grids_path, grids)
    write_json(profile_path, profile)
    print(f"contracts -> {contracts_path}")
    print(f"archetypes -> {archetypes_path}")
    print(f"safety -> {safety_path}")
    print(f"grids -> {grids_path}")
    print(f"profile -> {profile_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
