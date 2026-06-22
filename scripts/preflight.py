#!/usr/bin/env python3
"""Preflight a deck-spec against compiled layout contracts before generation.

Checks:
  - every slide resolves to a real layout, directly or through an archetype
  - required placeholders are present and non-empty
  - field keys match the target layout contract
  - field keys target placeholders the generator can consume
  - text length/line estimates fit placeholder capacity

Writes a JSON report and a generator-ready resolved spec. Exit code is non-zero
when a hard failure is found.
"""
from __future__ import annotations

import argparse
import copy
import json
import math
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from pptx_io import load_spec  # noqa: E402

TEXT_PLACEHOLDER_TYPES = {"title", "ctrTitle", "subTitle", "body"}
MEDIA_PLACEHOLDER_TYPES = {"pic"}
FILLABLE_PLACEHOLDER_TYPES = TEXT_PLACEHOLDER_TYPES | MEDIA_PLACEHOLDER_TYPES


class Result:
    def __init__(self) -> None:
        self.passed: list[str] = []
        self.failed: list[str] = []
        self.warned: list[str] = []
        self.findings: list[dict] = []

    @property
    def ok(self) -> bool:
        return not self.failed

    def pass_(self, message: str) -> None:
        self.passed.append(message)

    def fail(self, code: str, message: str, **details) -> None:
        self.failed.append(message)
        self.findings.append({"severity": "FAIL", "code": code, "message": message, **details})

    def warn(self, code: str, message: str, **details) -> None:
        self.warned.append(message)
        self.findings.append({"severity": "WARN", "code": code, "message": message, **details})


def preflight(
    spec: dict,
    contracts: dict,
    archetypes: dict | None,
    hard_ratio: float = 1.3,
    spec_base: Path | None = None,
    profile: dict | None = None,
) -> tuple[Result, dict]:
    result = Result()
    resolved = copy.deepcopy(spec)
    slides = resolved.get("slides", [])
    layouts = contracts.get("layouts", {})
    archetype_map = _archetype_map(archetypes or {})
    profile_layouts = (profile or {}).get("layouts", {})

    if not isinstance(slides, list):
        result.fail("bad-spec", "deck-spec must contain a top-level slides list")
        return result, resolved

    for slide_idx, slide in enumerate(slides, start=1):
        if not isinstance(slide, dict):
            result.fail("bad-slide", f"slide {slide_idx}: slide entry must be an object", slide=slide_idx)
            continue
        layout_name = _resolve_layout(slide, slide_idx, archetype_map, result)
        if not layout_name:
            continue
        slide["layout"] = layout_name
        if "archetype" in slide:
            slide["_archetype"] = slide.pop("archetype")
        if layout_name not in layouts:
            result.fail(
                "unknown-layout",
                f"slide {slide_idx}: layout {layout_name!r} is not in layout-contracts.json",
                slide=slide_idx,
                layout=layout_name,
                suggested_edit="Use a layout name present in references/layout-contracts.json, or map an archetype to one.",
            )
            continue
        _check_deliverable_layout(slide_idx, slide, layout_name, profile_layouts, result)
        fields = slide.get("fields", {}) or {}
        if not isinstance(fields, dict):
            result.fail(
                "bad-fields",
                f"slide {slide_idx}: fields must be an object",
                slide=slide_idx,
                layout=layout_name,
                suggested_edit="Replace fields with a mapping from placeholder key to text.",
            )
            continue
        _check_slide(slide_idx, layout_name, layouts[layout_name], fields, hard_ratio, result, spec_base)

    if result.ok:
        result.pass_(f"preflight passed for {len(slides)} slide(s)")
    return result, resolved


def _archetype_map(archetypes: dict) -> dict:
    if "archetypes" in archetypes and isinstance(archetypes["archetypes"], dict):
        return archetypes["archetypes"]
    return {k: v for k, v in archetypes.items() if not k.startswith("_")}


def _resolve_layout(slide: dict, slide_idx: int, archetypes: dict, result: Result) -> str | None:
    layout = slide.get("layout")
    archetype = slide.get("archetype")
    if layout and archetype:
        mapped = archetypes.get(str(archetype), {}).get("layout") if isinstance(archetypes.get(str(archetype)), dict) else None
        if mapped and mapped != layout:
            result.warn(
                "layout-archetype-mismatch",
                f"slide {slide_idx}: layout {layout!r} overrides archetype {archetype!r} mapped to {mapped!r}",
                slide=slide_idx,
                layout=layout,
                archetype=archetype,
                suggested_edit=f"Remove either layout or archetype, or map {archetype!r} to {layout!r}.",
            )
        return str(layout)
    if layout:
        return str(layout)
    if not archetype:
        result.fail(
            "missing-layout",
            f"slide {slide_idx}: missing layout or archetype",
            slide=slide_idx,
            suggested_edit="Add layout: <exact template layout> or archetype: <mapped archetype>.",
        )
        return None
    entry = archetypes.get(str(archetype))
    if not isinstance(entry, dict) or not entry.get("layout"):
        result.fail(
            "unknown-archetype",
            f"slide {slide_idx}: archetype {archetype!r} is unknown or unmapped",
            slide=slide_idx,
            archetype=archetype,
            suggested_edit="Add the archetype to references/archetypes.json or use an explicit layout.",
        )
        return None
    return str(entry["layout"])


def _check_deliverable_layout(
    slide_idx: int,
    slide: dict,
    layout_name: str,
    profile_layouts: dict,
    result: Result,
) -> None:
    if not profile_layouts or slide.get("allow_non_deliverable"):
        return
    entry = profile_layouts.get(layout_name)
    if not isinstance(entry, dict):
        return
    if entry.get("deliverable_default", True):
        return
    role = entry.get("role", "unknown")
    result.fail(
        "non-deliverable-layout",
        f"slide {slide_idx}: layout {layout_name!r} is marked non-deliverable by template-profile.json",
        slide=slide_idx,
        layout=layout_name,
        role=role,
        risk_tags=entry.get("risk_tags", []),
        suggested_edit=(
            "Choose a deliverable layout from references/template-profile.json, "
            "or set allow_non_deliverable: true for intentional coverage, guidance, "
            "or locked-brand benchmark slides."
        ),
    )


def _check_slide(
    slide_idx: int,
    layout_name: str,
    layout_contract: dict,
    fields: dict,
    hard_ratio: float,
    result: Result,
    spec_base: Path | None,
) -> None:
    placeholders = layout_contract.get("placeholders", [])
    field_matches: dict[str, list[dict]] = {}
    for key in fields:
        matches = [ph for ph in placeholders if _field_matches_placeholder(str(key), ph)]
        if not matches:
            result.fail(
                "unknown-field",
                f"slide {slide_idx}: field {key!r} does not exist on layout {layout_name!r}",
                slide=slide_idx,
                layout=layout_name,
                field=str(key),
                suggested_edit="Remove the field or rename it to a placeholder key from layout-contracts.json.",
            )
        else:
            non_fillable = [ph for ph in matches if not _placeholder_fillable(ph)]
            if non_fillable:
                placeholder_ids = ", ".join(_placeholder_id(ph) for ph in non_fillable)
                result.fail(
                    "non-fillable-field",
                    f"slide {slide_idx}: field {key!r} targets non-fillable placeholder(s) {placeholder_ids}",
                    slide=slide_idx,
                    layout=layout_name,
                    field=str(key),
                    placeholders=[_placeholder_id(ph) for ph in non_fillable],
                    suggested_edit=(
                        f"Remove fields.{key}; this generator only fills placeholders "
                        "marked fillable in layout-contracts.json. Use a supported text/media "
                        "field, or choose a layout without unsupported placeholders."
                    ),
                )
                continue
            field_matches[str(key)] = matches

    for ph in placeholders:
        if not ph.get("required"):
            continue
        matching_values = [
            str(fields[key])
            for key in fields
            if _field_matches_placeholder(str(key), ph)
        ]
        if not matching_values or all(not value.strip() for value in matching_values):
            placeholder_id = _placeholder_id(ph)
            result.fail(
                "missing-required",
                f"slide {slide_idx}: required placeholder {placeholder_id} is missing or empty",
                slide=slide_idx,
                layout=layout_name,
                placeholder=placeholder_id,
                field=ph.get("key"),
                suggested_edit=f"Add fields.{ph.get('key')}: <text> or choose a layout without that placeholder.",
            )

    for key, matches in field_matches.items():
        value = str(fields.get(key, ""))
        for ph in matches:
            if ph.get("type") in MEDIA_PLACEHOLDER_TYPES:
                media_path = _check_media_field(slide_idx, layout_name, key, value, ph, result, spec_base)
                if media_path is not None:
                    fields[key] = str(media_path)
            else:
                _check_paragraph_policy(slide_idx, layout_name, key, value, ph, result)
                _check_capacity(slide_idx, layout_name, key, value, ph, hard_ratio, result)
                _check_autofit_risk(slide_idx, layout_name, key, value, ph, result)
        if len(matches) > 1:
            result.warn(
                "field-matches-multiple-placeholders",
                f"slide {slide_idx}: field {key!r} matches {len(matches)} placeholders on {layout_name!r}",
                slide=slide_idx,
                layout=layout_name,
                field=key,
                suggested_edit="Use idx<N> field keys when each placeholder needs different text.",
            )


def _check_autofit_risk(
    slide_idx: int,
    layout_name: str,
    field: str,
    value: str,
    placeholder: dict,
    result: Result,
) -> None:
    """Flag placeholders whose text will likely overflow their box on render.

    Root cause this catches: a body placeholder with normAutofit and NO
    fontScale renders text at the declared font size and lets it flow past the
    declared box bottom (often into the footer/identity band). This is a
    deterministic OOXML fact, not an estimate. We FAIL when the text's
    estimated height exceeds the box height AND the placeholder cannot scale
    text down to fit.
    """
    autofit = placeholder.get("autofit") or {}
    mode = autofit.get("mode")
    # Only normAutofit-without-fontScale and noAutofit cannot shrink-to-fit.
    can_shrink = mode == "normAutofit" and autofit.get("font_scale") is not None
    if can_shrink or mode == "spAutoFit":
        return

    box = placeholder.get("box_in")
    font_pt = placeholder.get("font_pt") or 18.0
    if not box or len(box) != 4:
        return
    _, _, width, height = box
    if width <= 0 or height <= 0:
        return

    # Estimate rendered height of the supplied text at the declared font size.
    char_width_in = max(font_pt * 0.5 / 72, 0.01)
    line_height_in = max(font_pt * 1.2 / 72, 0.01)
    chars_per_line = max(1, math.floor(width / char_width_in))
    logical_lines = sum(
        max(1, math.ceil(len(line) / chars_per_line))
        for line in (value.splitlines() or [value])
    )
    rendered_height_in = logical_lines * line_height_in
    overflow_in = rendered_height_in - height
    if overflow_in <= 0.05:  # negligible
        return

    pid = _placeholder_id(placeholder)
    details = {
        "slide": slide_idx,
        "layout": layout_name,
        "field": field,
        "placeholder": pid,
        "autofit": autofit,
        "box_height_in": round(height, 3),
        "rendered_height_in": round(rendered_height_in, 3),
        "overflow_in": round(overflow_in, 3),
        "logical_lines": logical_lines,
        "suggested_edit": (
            f"Slide {slide_idx} {pid} text will overflow its box by ~{overflow_in:.2f} in on render "
            f"({mode} with no fontScale; PowerPoint won't shrink it). Shorten the text, "
            "split the slide, or choose a layout whose body placeholder has normAutofit WITH "
            "fontScale (or a taller body box)."
        ),
    }
    # Hard overflow (>~1 line past the box) is a FAIL; marginal is a WARN.
    if overflow_in > line_height_in:
        result.fail("overflow-risk", details["suggested_edit"], **details)
    else:
        result.warn("overflow-risk", details["suggested_edit"], **details)


def _check_paragraph_policy(
    slide_idx: int,
    layout_name: str,
    field: str,
    value: str,
    placeholder: dict,
    result: Result,
) -> None:
    """Reject empty paragraphs in body placeholders.

    Body placeholders often carry the template's bullet paragraph style. A
    blank line in the raw deck-spec becomes an empty bullet paragraph in
    PowerPoint, which creates a visible gap even though there is no text. This
    is a content-structure error, so preflight fails instead of silently
    normalising author intent.
    """
    if placeholder.get("type") != "body":
        return
    lines = value.splitlines()
    if len(lines) <= 1:
        return
    blank_positions = [i + 1 for i, line in enumerate(lines) if not line.strip()]
    if not blank_positions:
        return
    result.fail(
        "blank-paragraph",
        f"slide {slide_idx}: field {field!r} contains blank paragraph(s) in body placeholder",
        slide=slide_idx,
        layout=layout_name,
        field=field,
        placeholder=_placeholder_id(placeholder),
        blank_lines=blank_positions,
        suggested_edit=(
            "Remove empty lines from body fields. If the slide needs a lead sentence, "
            "section label, and bullets, split the content into separate placeholders "
            "or choose a layout designed for that structure."
        ),
    )


def _check_media_field(
    slide_idx: int,
    layout_name: str,
    field: str,
    value: str,
    placeholder: dict,
    result: Result,
    spec_base: Path | None,
) -> Path | None:
    value = value.strip()
    if not value:
        result.fail(
            "missing-media",
            f"slide {slide_idx}: media field {field!r} is empty",
            slide=slide_idx,
            layout=layout_name,
            field=field,
            placeholder=_placeholder_id(placeholder),
            suggested_edit=f"Set fields.{field} to a PNG/JPEG path.",
        )
        return None
    resolved = _resolve_media_path(value, spec_base)
    if resolved is None:
        result.fail(
            "media-not-found",
            f"slide {slide_idx}: media field {field!r} path {value!r} was not found",
            slide=slide_idx,
            layout=layout_name,
            field=field,
            placeholder=_placeholder_id(placeholder),
            media=value,
            suggested_edit=f"Use an existing image path for fields.{field}, relative to the deck-spec or current working directory.",
        )
        return None
    return resolved.resolve()


def _check_capacity(
    slide_idx: int,
    layout_name: str,
    field: str,
    value: str,
    placeholder: dict,
    hard_ratio: float,
    result: Result,
) -> None:
    capacity = placeholder.get("capacity") or {}
    cap_chars = int(capacity.get("chars") or 0)
    cap_lines = int(capacity.get("lines") or 0)
    chars_per_line = int(capacity.get("chars_per_line") or (math.ceil(cap_chars / cap_lines) if cap_lines else 0))
    if cap_chars <= 0 or cap_lines <= 0:
        return
    actual_chars = len(value)
    actual_lines = _estimated_lines(value, chars_per_line)
    char_hard = actual_chars > cap_chars * hard_ratio
    line_hard = actual_lines > cap_lines * hard_ratio
    char_soft = actual_chars > cap_chars
    line_soft = actual_lines > cap_lines
    if not (char_soft or line_soft):
        return

    overflow = {
        "chars": actual_chars,
        "capacity_chars": cap_chars,
        "lines": actual_lines,
        "capacity_lines": cap_lines,
        "hard_ratio": hard_ratio,
    }
    trim = max(0, actual_chars - cap_chars)
    suggestion = (
        f"Shorten slide {slide_idx} field {field!r} by about {trim} character(s), "
        "split the content across slides, or choose a roomier layout."
    )
    message = (
        f"slide {slide_idx}: field {field!r} exceeds {_placeholder_id(placeholder)} capacity "
        f"({actual_chars}/{cap_chars} chars, {actual_lines}/{cap_lines} lines)"
    )
    details = {
        "slide": slide_idx,
        "layout": layout_name,
        "field": field,
        "placeholder": _placeholder_id(placeholder),
        "overflow": overflow,
        "suggested_edit": suggestion,
    }
    if char_hard or line_hard:
        result.fail("capacity-overflow", message, **details)
    else:
        result.warn("capacity-warning", message, **details)


def _estimated_lines(value: str, chars_per_line: int) -> int:
    chars_per_line = max(1, chars_per_line)
    lines = value.splitlines() or [""]
    return sum(max(1, math.ceil(len(line) / chars_per_line)) for line in lines)


def _field_matches_placeholder(field: str, placeholder: dict) -> bool:
    normalized = _normalize_field(field)
    aliases = {_normalize_field(str(alias)) for alias in placeholder.get("aliases", [])}
    aliases.add(_normalize_field(str(placeholder.get("key", ""))))
    idx = str(placeholder.get("idx", ""))
    if idx:
        aliases.add(_normalize_field(f"idx{idx}"))
        aliases.add(_normalize_field(idx))
    return normalized in aliases


def _placeholder_fillable(placeholder: dict) -> bool:
    default = placeholder.get("type") in FILLABLE_PLACEHOLDER_TYPES
    return bool(placeholder.get("fillable", placeholder.get("consumable", default)))


def _resolve_media_path(value: str, spec_base: Path | None) -> Path | None:
    path = Path(value)
    candidates = [path]
    if not path.is_absolute() and spec_base is not None:
        candidates.insert(0, spec_base / path)
    for candidate in candidates:
        if candidate.exists():
            return candidate
    return None


def _normalize_field(field: str) -> str:
    stripped = field.strip()
    lowered = stripped.lower().replace("_", "")
    aliases = {
        "ctrtitle": "ctitle",
        "centertitle": "ctitle",
        "subTitle": "subtitle",
        "subtitle": "subtitle",
    }
    return aliases.get(lowered, lowered)


def _placeholder_id(placeholder: dict) -> str:
    return f"{placeholder.get('type')}#{placeholder.get('idx')}"


def _default_report_path(spec_path: Path) -> Path:
    return spec_path.with_suffix(".preflight-report.json")


def _default_resolved_path(spec_path: Path) -> Path:
    return spec_path.with_suffix(".resolved.json")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("spec", type=Path, help="deck-spec .json/.yaml")
    parser.add_argument("--contracts", type=Path, default=Path("references/layout-contracts.json"))
    parser.add_argument("--archetypes", type=Path, default=Path("references/archetypes.json"))
    parser.add_argument("--profile", type=Path, default=None,
                        help="optional template-profile.json; when supplied, non-deliverable layouts fail unless allow_non_deliverable is true")
    parser.add_argument("--report", type=Path, default=None)
    parser.add_argument("--out-resolved", type=Path, default=None)
    parser.add_argument("--hard-ratio", type=float, default=1.3)
    args = parser.parse_args()

    if not args.contracts.exists():
        print(f"ABORT: contracts not found: {args.contracts}", file=sys.stderr)
        return 2
    spec = load_spec(args.spec)
    contracts = json.loads(args.contracts.read_text(encoding="utf-8"))
    archetypes = json.loads(args.archetypes.read_text(encoding="utf-8")) if args.archetypes.exists() else {}
    profile = json.loads(args.profile.read_text(encoding="utf-8")) if args.profile and args.profile.exists() else None

    result, resolved = preflight(spec, contracts, archetypes, args.hard_ratio, args.spec.parent, profile)
    report_path = args.report or _default_report_path(args.spec)
    resolved_path = args.out_resolved or _default_resolved_path(args.spec)
    resolved_path.parent.mkdir(parents=True, exist_ok=True)
    resolved_path.write_text(json.dumps(resolved, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")

    payload = {
        "spec": str(args.spec),
        "contracts": str(args.contracts),
        "archetypes": str(args.archetypes) if args.archetypes else None,
        "profile": str(args.profile) if args.profile else None,
        "resolved_spec": str(resolved_path),
        "passed": result.passed,
        "failed": result.failed,
        "warnings": result.warned,
        "findings": result.findings,
        "status": "PASS" if result.ok else "FAIL",
    }
    report_path.parent.mkdir(parents=True, exist_ok=True)
    report_path.write_text(json.dumps(payload, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")

    print(f"\n=== {payload['status']} ===  ({len(result.passed)} passed, {len(result.failed)} failed, {len(result.warned)} warnings)")
    for line in result.failed:
        print("  FAIL  " + line)
    for line in result.warned:
        print("  WARN  " + line)
    for line in result.passed:
        print("  ok    " + line)
    print(f"resolved -> {resolved_path}")
    print(f"report -> {report_path}")
    return 0 if result.ok else 1


if __name__ == "__main__":
    sys.exit(main())
