#!/usr/bin/env python3
"""Create a brand-expression review scaffold for a generated deck.

The evaluator is deliberately semi-automatic in v0.4. It gathers observable
evidence from a resolved deck spec, template profile, optional generation
report, and optional render directory, then emits a JSON scaffold for a human or
agent reviewer to score. If Pillow is installed, rendered slides are also
summarized with simple pixel statistics. It does not pretend to assign aesthetic
scores.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from pptx_io import load_spec  # noqa: E402


DEFAULT_DIMENSION_IDS = [
    "brand_consistency",
    "brand_distinctiveness",
    "language_design",
    "image_text_relationship",
    "information_rhythm",
    "editability_reuse",
]


def evaluate(
    spec: dict,
    profile: dict,
    rubric: dict,
    generation_report: dict | None = None,
    render_dir: Path | None = None,
) -> dict:
    slides = spec.get("slides", []) or []
    profile_layouts = (profile or {}).get("layouts", {})
    generation_by_slide = _generation_by_slide(generation_report or {})
    rendered = _rendered_slide_map(render_dir)
    visual_features = _visual_features_for_rendered(rendered)
    visual_summary = _visual_summary(visual_features)

    slide_reviews = []
    role_counter: Counter[str] = Counter()
    layout_counter: Counter[str] = Counter()
    total_text_chars = 0
    total_media_fields = 0

    for index, slide in enumerate(slides, start=1):
        layout = str(slide.get("layout", ""))
        layout_profile = profile_layouts.get(layout, {})
        role = layout_profile.get("role", "unknown")
        role_counter[role] += 1
        layout_counter[layout] += 1
        fields = slide.get("fields", {}) or {}
        field_stats = {str(key): _field_stats(value) for key, value in fields.items()}
        title_candidates = _title_candidates(fields)
        text_chars = sum(stats["chars"] for stats in field_stats.values() if not stats["looks_like_media"])
        media_fields = [key for key, stats in field_stats.items() if stats["looks_like_media"]]
        total_text_chars += text_chars
        total_media_fields += len(media_fields)
        slide_reviews.append(
            {
                "slide": index,
                "layout": layout,
                "layout_role": role,
                "purpose": slide.get("purpose", ""),
                "rendered_image": str(rendered.get(index)) if index in rendered else None,
                "visual_features": visual_features.get(index),
                "field_stats": field_stats,
                "title_candidates": title_candidates,
                "text_density": _density_bucket(text_chars),
                "media_fields": media_fields,
                "template_profile": {
                    "deliverable_default": layout_profile.get("deliverable_default"),
                    "risk_tags": layout_profile.get("risk_tags", []),
                    "text_slots": (layout_profile.get("editability") or {}).get("text_slots"),
                    "image_slots": (layout_profile.get("editability") or {}).get("image_slots"),
                },
                "generation": generation_by_slide.get(index, {}),
                "review_prompts": _slide_prompts(role, fields, media_fields, text_chars),
            }
        )

    dimensions = _dimension_scaffold(rubric)
    return {
        "contract_type": "brand-expression-evaluation",
        "status": (rubric.get("review_policy") or {}).get("default_status", "NEEDS_REVIEW"),
        "source": {
            "slides": len(slides),
            "rubric": rubric.get("contract_type", "brand-expression-rubric"),
            "profile": profile.get("contract_type", "template-profile") if profile else None,
            "generation_report": bool(generation_report),
            "render_dir": str(render_dir) if render_dir else None,
            "visual_features": bool(visual_summary["feature_count"]),
        },
        "scoring": rubric.get("scoring", {"scale": {"min": 1, "max": 5}}),
        "dimensions": dimensions,
        "summary": {
            "slide_count": len(slides),
            "slides_by_layout_role": dict(sorted(role_counter.items())),
            "slides_by_layout": dict(sorted(layout_counter.items())),
            "total_text_chars": total_text_chars,
            "average_text_chars_per_slide": round(total_text_chars / len(slides), 1) if slides else 0,
            "media_field_count": total_media_fields,
            "rendered_slide_count": len(rendered),
            "visual": visual_summary,
        },
        "slides": slide_reviews,
        "next_review_step": (
            "Inspect rendered slides against the source brand template samples, "
            "then fill each dimension's score, evidence, and notes."
        ),
    }


def apply_agent_scores(payload: dict) -> dict:
    """Fill the review scaffold with deterministic v0.4 heuristic scores.

    This is not a visual model. It is a traceable first-pass reviewer that uses
    only evidence already present in the scaffold, so its scores should be read
    as "agent triage" rather than final aesthetic truth.
    """
    slides = payload.get("slides", []) or []
    summary = payload.get("summary", {}) or {}
    dimensions = {dim.get("id"): dim for dim in payload.get("dimensions", []) or []}
    recommendations: list[dict] = []

    def set_score(dim_id: str, score: int, evidence: list[str], notes: str) -> None:
        dim = dimensions.get(dim_id)
        if not dim:
            return
        dim["score"] = max(1, min(5, int(score)))
        dim["evidence"] = evidence
        dim["notes"] = notes
        if dim["score"] <= 3:
            recommendations.append(
                {
                    "dimension": dim_id,
                    "priority": "P1" if dim["score"] <= 2 else "P2",
                    "suggested_action": _dimension_action(dim_id),
                    "evidence": evidence[:3],
                }
            )

    slide_count = int(summary.get("slide_count") or 0)
    rendered_count = int(summary.get("rendered_slide_count") or 0)
    role_counts = summary.get("slides_by_layout_role", {}) or {}
    layout_counts = summary.get("slides_by_layout", {}) or {}
    media_count = int(summary.get("media_field_count") or 0)
    avg_chars = float(summary.get("average_text_chars_per_slide") or 0)
    non_deliverable = [
        slide["slide"]
        for slide in slides
        if slide.get("template_profile", {}).get("deliverable_default") is False
    ]
    generation_issues = [
        slide["slide"]
        for slide in slides
        if (slide.get("generation", {}).get("warnings")
            or slide.get("generation", {}).get("empty_required")
            or slide.get("generation", {}).get("unmatched_field_keys"))
    ]
    generic_titles = _generic_title_slides(slides)
    high_density = [slide["slide"] for slide in slides if slide.get("text_density") == "high"]
    image_role_slides = sum(role_counts.get(role, 0) for role in ("image_text", "image_only"))
    media_gap = max(0, image_role_slides - media_count)
    density_variety = len({slide.get("text_density") for slide in slides if slide.get("text_density")})
    role_variety = len(role_counts)
    layout_variety = len(layout_counts)
    visual = summary.get("visual", {}) or {}
    visual_feature_count = int(visual.get("feature_count") or 0)
    visual_variation = float(visual.get("luminance_range") or 0)

    brand_consistency_score = 5
    if rendered_count and rendered_count < slide_count:
        brand_consistency_score -= 1
    if non_deliverable:
        brand_consistency_score -= 2
    if generation_issues:
        brand_consistency_score -= 1
    set_score(
        "brand_consistency",
        brand_consistency_score,
        [
            f"rendered_slide_count={rendered_count}/{slide_count}",
            f"non_deliverable_slides={non_deliverable}",
            f"generation_issue_slides={generation_issues}",
        ],
        "Checks whether generated output stays inside the brand template's safe, deliverable surface.",
    )

    distinctiveness_score = 3
    if role_variety >= 3 and layout_variety >= max(3, slide_count // 2):
        distinctiveness_score += 1
    if image_role_slides >= max(1, slide_count // 3):
        distinctiveness_score += 1
    set_score(
        "brand_distinctiveness",
        distinctiveness_score,
        [
            f"layout_roles={role_counts}",
            f"unique_layouts={layout_variety}",
            f"image_role_slides={image_role_slides}",
            f"luminance_range={visual_variation}",
        ],
        "Uses template-specific roles and varied ACCA layouts instead of one generic content pattern.",
    )

    language_score = 5
    if generic_titles:
        language_score -= 1
    if high_density:
        language_score -= 1
    if avg_chars > 240:
        language_score -= 1
    set_score(
        "language_design",
        language_score,
        [
            f"generic_or_meta_title_slides={generic_titles}",
            f"high_density_slides={high_density}",
            f"average_text_chars_per_slide={avg_chars}",
        ],
        "Flags headings that read like labels/test notes and slides whose copy may need tighter presentation language.",
    )

    image_text_score = 3
    if media_count >= image_role_slides and image_role_slides:
        image_text_score += 1
    if media_gap == 0 and media_count:
        image_text_score += 1
    set_score(
        "image_text_relationship",
        image_text_score,
        [
            f"media_field_count={media_count}",
            f"image_role_slides={image_role_slides}",
            f"media_gap={media_gap}",
            f"visual_feature_count={visual_feature_count}",
        ],
        "Checks whether image-capable layouts are supplied with images and rendered-slide evidence; semantic image quality still needs visual review.",
    )

    rhythm_score = 3
    if density_variety >= 2:
        rhythm_score += 1
    if role_variety >= 3:
        rhythm_score += 1
    if high_density and len(high_density) > max(2, slide_count // 3):
        rhythm_score -= 1
    set_score(
        "information_rhythm",
        rhythm_score,
        [
            f"density_variety={density_variety}",
            f"role_variety={role_variety}",
            f"high_density_slides={high_density}",
            f"low_contrast_slides={visual.get('low_contrast_slides', [])}",
        ],
        "Looks for alternation between content, image-led, big-number, quote, and closing moments.",
    )

    editability_score = 5
    if not payload.get("source", {}).get("generation_report"):
        editability_score -= 1
    if generation_issues:
        editability_score -= 1
    set_score(
        "editability_reuse",
        editability_score,
        [
            f"generation_report={payload.get('source', {}).get('generation_report')}",
            f"generation_issue_slides={generation_issues}",
            f"media_field_count={media_count}",
        ],
        "Rewards native placeholder filling and generation-report traceability over one-off visual patches.",
    )

    for slide in slides:
        slide["agent_observations"] = _slide_observations(slide)

    scores = [dim.get("score") for dim in payload.get("dimensions", []) if isinstance(dim.get("score"), int)]
    summary["overall_score"] = round(sum(scores) / len(scores), 2) if scores else None
    payload["status"] = "AGENT_SCORED"
    payload["agent_scoring"] = {
        "method": "heuristic-v0.4",
        "warning": "Scores are deterministic agent triage, not a substitute for human brand review.",
        "warnings": [
            "Rendered-slide visual features are simple pixel statistics, not semantic assessment of crop quality, image mood, or typographic polish.",
            "Language scoring uses simple heuristics and should be checked against brand voice examples.",
        ],
    }
    payload["recommendations"] = recommendations or [
        {
            "dimension": "overall",
            "priority": "P3",
            "suggested_action": "Run visual review against brand sample pages; agent scoring found no low heuristic scores.",
            "evidence": [f"overall_score={summary['overall_score']}"],
        }
    ]
    return payload


def _dimension_scaffold(rubric: dict) -> list[dict]:
    dimensions = rubric.get("dimensions") or [{"id": item} for item in DEFAULT_DIMENSION_IDS]
    out = []
    for dim in dimensions:
        out.append(
            {
                "id": dim.get("id"),
                "name": dim.get("name", dim.get("id", "")),
                "question": dim.get("question", ""),
                "score": None,
                "evidence": [],
                "notes": "",
            }
        )
    return out


def _generation_by_slide(report: dict) -> dict[int, dict]:
    by_slide = {}
    for slide in report.get("slides", []) or []:
        try:
            number = int(slide.get("slide"))
        except (TypeError, ValueError):
            continue
        by_slide[number] = {
            "filled": slide.get("filled", {}),
            "inserted_media": slide.get("inserted_media", {}),
            "warnings": slide.get("warnings", []),
            "empty_required": slide.get("empty_required", []),
            "unmatched_field_keys": slide.get("unmatched_field_keys", []),
        }
    return by_slide


def _rendered_slide_map(render_dir: Path | None) -> dict[int, Path]:
    if render_dir is None or not render_dir.exists():
        return {}
    rendered: dict[int, Path] = {}
    for path in render_dir.iterdir():
        if path.suffix.lower() not in {".png", ".jpg", ".jpeg"}:
            continue
        match = re.search(r"(\d+)", path.stem)
        if match:
            rendered[int(match.group(1))] = path
    return rendered


def _visual_features_for_rendered(rendered: dict[int, Path]) -> dict[int, dict]:
    return {index: _read_visual_features(path) for index, path in sorted(rendered.items())}


def _read_visual_features(path: Path) -> dict:
    try:
        from PIL import Image
    except Exception as exc:  # pragma: no cover - exercised only without Pillow
        return {
            "available": False,
            "path": str(path),
            "reason": f"Pillow unavailable: {type(exc).__name__}",
        }

    try:
        with Image.open(path) as image:
            width, height = image.size
            sample = image.convert("RGB")
            sample.thumbnail((256, 256))
            raw = sample.tobytes()
            pixels = list(zip(raw[0::3], raw[1::3], raw[2::3]))
    except Exception as exc:
        return {
            "available": False,
            "path": str(path),
            "reason": f"image read failed: {type(exc).__name__}",
        }

    if not pixels:
        return {
            "available": False,
            "path": str(path),
            "reason": "image has no readable pixels",
        }

    luminance = [(0.2126 * red) + (0.7152 * green) + (0.0722 * blue) for red, green, blue in pixels]
    mean_luminance = sum(luminance) / len(luminance)
    min_luminance = min(luminance)
    max_luminance = max(luminance)
    dark_pixels = sum(1 for value in luminance if value <= 50)
    light_pixels = sum(1 for value in luminance if value >= 230)
    red_pixels = sum(1 for red, green, blue in pixels if red >= 150 and green <= 110 and blue <= 130)
    channel_spread = [max(red, green, blue) - min(red, green, blue) for red, green, blue in pixels]

    return {
        "available": True,
        "path": str(path),
        "width": width,
        "height": height,
        "sampled_pixels": len(pixels),
        "mean_luminance": round(mean_luminance, 1),
        "contrast": round((max_luminance - min_luminance) / 255, 3),
        "dark_pixel_ratio": round(dark_pixels / len(pixels), 3),
        "light_pixel_ratio": round(light_pixels / len(pixels), 3),
        "red_pixel_ratio": round(red_pixels / len(pixels), 3),
        "color_spread": round(sum(channel_spread) / len(channel_spread), 1),
    }


def _visual_summary(features_by_slide: dict[int, dict]) -> dict:
    available = {
        index: features
        for index, features in features_by_slide.items()
        if features.get("available") is True
    }
    if not available:
        return {
            "feature_count": 0,
            "average_luminance": None,
            "average_contrast": None,
            "luminance_range": 0,
            "dark_slides": [],
            "light_slides": [],
            "low_contrast_slides": [],
            "unavailable_slides": [
                {"slide": index, "reason": features.get("reason", "unknown")}
                for index, features in sorted(features_by_slide.items())
            ],
        }

    luminance = [float(features["mean_luminance"]) for features in available.values()]
    contrast = [float(features["contrast"]) for features in available.values()]
    return {
        "feature_count": len(available),
        "average_luminance": round(sum(luminance) / len(luminance), 1),
        "average_contrast": round(sum(contrast) / len(contrast), 3),
        "luminance_range": round(max(luminance) - min(luminance), 1),
        "dark_slides": [
            index for index, features in available.items() if float(features.get("dark_pixel_ratio") or 0) >= 0.55
        ],
        "light_slides": [
            index for index, features in available.items() if float(features.get("light_pixel_ratio") or 0) >= 0.55
        ],
        "low_contrast_slides": [
            index for index, features in available.items() if float(features.get("contrast") or 0) <= 0.08
        ],
        "unavailable_slides": [
            {"slide": index, "reason": features.get("reason", "unknown")}
            for index, features in sorted(features_by_slide.items())
            if features.get("available") is not True
        ],
    }


def _field_stats(value: object) -> dict:
    text = "" if value is None else str(value)
    lines = text.splitlines() or [text]
    return {
        "chars": len(text),
        "lines": len(lines),
        "words": len(text.split()),
        "average_line_chars": round(sum(len(line) for line in lines) / len(lines), 1) if lines else 0,
        "blank_lines": sum(1 for line in lines if not line.strip()),
        "looks_like_media": _looks_like_media(text),
    }


def _looks_like_media(value: str) -> bool:
    suffix = Path(value.strip()).suffix.lower()
    return suffix in {".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp", ".tif", ".tiff"}


def _density_bucket(chars: int) -> str:
    if chars <= 90:
        return "low"
    if chars <= 260:
        return "medium"
    return "high"


def _slide_prompts(role: str, fields: dict, media_fields: list[str], text_chars: int) -> list[str]:
    prompts = [
        "Does this slide use the brand template's own composition language instead of a generic arrangement?",
        "Is the title phrased as presentation language rather than a file-heading label?",
    ]
    if role in {"image_text", "image_only"} or media_fields:
        prompts.append("Does the image carry meaning, hierarchy, or mood rather than merely filling a picture slot?")
    if text_chars > 260:
        prompts.append("Can the text be tightened into a clearer lead statement, evidence, and implication?")
    if len(fields) > 4:
        prompts.append("Are repeated fields parallel and intentionally grouped, or does the slide read as a form fill?")
    return prompts


def _generic_title_slides(slides: list[dict]) -> list[int]:
    generic_markers = (
        "what this",
        "next steps",
        "corner case",
        "point",
        "agenda",
        "contents",
        "compiler cover",
    )
    hits = []
    for slide in slides:
        title_values = [str(value).lower() for value in slide.get("title_candidates", [])]
        generation = slide.get("generation", {}) or {}
        filled = generation.get("filled", {}) or {}
        for key, value in filled.items():
            if any(token in str(key).lower() for token in ("title", "ctitle", "subtitle")):
                title_values.append(str(value).lower())
        text = " ".join(title_values).lower()
        if any(marker in text for marker in generic_markers):
            hits.append(int(slide.get("slide")))
    return hits


def _title_candidates(fields: dict) -> list[str]:
    candidates = []
    title_keys = {"title", "ctrtitle", "ctitle", "subtitle", "subtitle"}
    for key, value in fields.items():
        normalized = str(key).replace("_", "").lower()
        if normalized in title_keys:
            candidates.append(str(value))
    return candidates


def _slide_observations(slide: dict) -> list[str]:
    observations = []
    if slide.get("text_density") == "high":
        observations.append("High text density; consider tightening or splitting the message.")
    if slide.get("layout_role") in {"image_text", "image_only"} and not slide.get("media_fields"):
        observations.append("Image-oriented layout has no detected media field.")
    if slide.get("template_profile", {}).get("deliverable_default") is False:
        observations.append("Layout is marked non-deliverable by template profile.")
    if slide.get("generation", {}).get("warnings"):
        observations.append("Generation report contains warnings.")
    if not observations:
        observations.append("No heuristic issue detected; inspect visually for crop, hierarchy, and brand voice.")
    return observations


def _dimension_action(dim_id: str) -> str:
    return {
        "brand_consistency": "Check layout profile, rendered pages, and generation warnings before editing content.",
        "brand_distinctiveness": "Use more brand-native layout roles and avoid collapsing the deck into generic content slides.",
        "language_design": "Rewrite labels and dense bullets into sharper presentation titles, parallel points, and implications.",
        "image_text_relationship": "Choose or crop images so they carry meaning instead of merely occupying picture placeholders.",
        "information_rhythm": "Add contrast between dense proof pages and lower-density image, quote, big-number, or transition moments.",
        "editability_reuse": "Keep edits inside native placeholders and regenerate from spec rather than patching the PPTX manually.",
    }.get(dim_id, "Inspect this dimension and add evidence-backed fixes.")


def _read_json(path: Path | None) -> dict:
    if path is None or not path.exists():
        return {}
    return json.loads(path.read_text(encoding="utf-8"))


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("spec", type=Path, help="resolved deck-spec .json/.yaml")
    parser.add_argument("--profile", type=Path, required=True, help="template-profile.json")
    parser.add_argument("--rubric", type=Path, default=Path("references/brand-expression-rubric.json"))
    parser.add_argument("--generation-report", type=Path, default=None)
    parser.add_argument("--render-dir", type=Path, default=None)
    parser.add_argument("--agent-score", action="store_true",
                        help="fill scores with deterministic v0.4 agent heuristics")
    parser.add_argument("--out", type=Path, default=None)
    args = parser.parse_args()

    spec = load_spec(args.spec)
    profile = _read_json(args.profile)
    rubric = _read_json(args.rubric)
    generation_report = _read_json(args.generation_report)
    payload = evaluate(spec, profile, rubric, generation_report, args.render_dir)
    if args.agent_score:
        payload = apply_agent_scores(payload)

    out_path = args.out or args.spec.with_suffix(".brand-expression-eval.json")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(payload, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")

    print(f"brand expression evaluation -> {out_path}")
    print(f"status: {payload['status']}")
    print(f"slides: {payload['summary']['slide_count']}")
    if args.agent_score:
        print(f"overall_score: {payload['summary']['overall_score']}")
    else:
        print("scores: pending reviewer evidence")
    return 0


if __name__ == "__main__":
    sys.exit(main())
