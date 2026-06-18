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
) -> tuple[Result, dict]:
    result = Result()
    resolved = copy.deepcopy(spec)
    slides = resolved.get("slides", [])
    layouts = contracts.get("layouts", {})
    archetype_map = _archetype_map(archetypes or {})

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
        _check_slide(slide_idx, layout_name, layouts[layout_name], fields, hard_ratio, result)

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


def _check_slide(
    slide_idx: int,
    layout_name: str,
    layout_contract: dict,
    fields: dict,
    hard_ratio: float,
    result: Result,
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
                        f"Remove fields.{key}; this generator only fills text placeholders "
                        "(title, ctrTitle, subTitle, body). Use a text field such as body "
                        "for captions, or choose a layout without unsupported media placeholders."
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
            _check_capacity(slide_idx, layout_name, key, value, ph, hard_ratio, result)
        if len(matches) > 1:
            result.warn(
                "field-matches-multiple-placeholders",
                f"slide {slide_idx}: field {key!r} matches {len(matches)} placeholders on {layout_name!r}",
                slide=slide_idx,
                layout=layout_name,
                field=key,
                suggested_edit="Use idx<N> field keys when each placeholder needs different text.",
            )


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
    default = placeholder.get("type") in TEXT_PLACEHOLDER_TYPES
    return bool(placeholder.get("fillable", placeholder.get("consumable", default)))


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

    result, resolved = preflight(spec, contracts, archetypes, args.hard_ratio)
    report_path = args.report or _default_report_path(args.spec)
    resolved_path = args.out_resolved or _default_resolved_path(args.spec)
    resolved_path.parent.mkdir(parents=True, exist_ok=True)
    resolved_path.write_text(json.dumps(resolved, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")

    payload = {
        "spec": str(args.spec),
        "contracts": str(args.contracts),
        "archetypes": str(args.archetypes) if args.archetypes else None,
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
