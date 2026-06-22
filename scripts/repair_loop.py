#!/usr/bin/env python3
"""Run the design-compiler repair loop and emit a prioritized diagnosis.

The loop orchestrates:
  preflight -> generate -> validate -> optional render

It does not rewrite slide copy. It diagnoses failures with concrete suggested
spec edits, then re-runs cleanly after a human or agent applies those edits.
"""
from __future__ import annotations

import argparse
import json
import subprocess
import sys
from pathlib import Path


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("spec", type=Path, help="deck-spec .json/.yaml")
    parser.add_argument("--template", type=Path, required=True, help="source template .pptx")
    parser.add_argument("--contracts", type=Path, default=Path("references/layout-contracts.json"))
    parser.add_argument("--archetypes", type=Path, default=Path("references/archetypes.json"))
    parser.add_argument("--profile", type=Path, default=None,
                        help="optional template-profile.json passed through to preflight")
    parser.add_argument("--out", type=Path, default=None, help="generated deck path")
    parser.add_argument("--work-dir", type=Path, default=None, help="directory for intermediate reports")
    parser.add_argument("--diagnosis", type=Path, default=None, help="diagnosis JSON path")
    parser.add_argument("--max-iters", type=int, default=3)
    parser.add_argument("--hard-ratio", type=float, default=1.3)
    parser.add_argument("--render", action="store_true", help="run render_qa.py after validation")
    args = parser.parse_args()

    script_dir = Path(__file__).resolve().parent
    work_dir = args.work_dir or args.spec.parent / f"{args.spec.stem}.repair"
    work_dir.mkdir(parents=True, exist_ok=True)
    diagnosis_path = args.diagnosis or work_dir / "repair-diagnosis.json"
    deck_path = args.out or work_dir / f"{args.spec.stem}.pptx"

    commands = []
    findings: list[dict] = []
    status = "FAIL"
    resolved_path = work_dir / f"{args.spec.stem}.resolved.json"
    preflight_report = work_dir / "preflight-report.json"
    generation_report = deck_path.with_suffix(".generation-report.json")
    validation_report = work_dir / "validation-report.json"

    # Single pass by design: apply suggested edits externally, then invoke again.
    # --max-iters is retained only for command-line compatibility.
    iteration = 1
    preflight_cmd = [
        sys.executable,
        str(script_dir / "preflight.py"),
        str(args.spec),
        "--contracts",
        str(args.contracts),
        "--archetypes",
        str(args.archetypes),
        "--report",
        str(preflight_report),
        "--out-resolved",
        str(resolved_path),
        "--hard-ratio",
        str(args.hard_ratio),
    ]
    if args.profile:
        preflight_cmd.extend(["--profile", str(args.profile)])
    preflight_result = _run(preflight_cmd)
    commands.append({"step": "preflight", "iteration": iteration, **preflight_result})
    findings.extend(_diagnose_preflight(_read_json(preflight_report)))

    if preflight_result["returncode"] == 0:
        generate_cmd = [
            sys.executable,
            str(script_dir / "generate_deck.py"),
            str(resolved_path),
            "--template",
            str(args.template),
            "--out",
            str(deck_path),
        ]
        generate_result = _run(generate_cmd)
        commands.append({"step": "generate", "iteration": iteration, **generate_result})
        findings.extend(_diagnose_generation(_read_json(generation_report)))

        if generate_result["returncode"] == 0:
            validate_cmd = [
                sys.executable,
                str(script_dir / "validate_deck.py"),
                str(deck_path),
                "--spec",
                str(resolved_path),
                "--template",
                str(args.template),
                "--report",
                str(validation_report),
            ]
            validate_result = _run(validate_cmd)
            commands.append({"step": "validate", "iteration": iteration, **validate_result})
            findings.extend(_diagnose_validation(_read_json(validation_report)))

            if validate_result["returncode"] == 0:
                if args.render:
                    render_cmd = [
                        sys.executable,
                        str(script_dir / "render_qa.py"),
                        str(deck_path),
                        "--out",
                        str(work_dir / "rendered"),
                    ]
                    render_result = _run(render_cmd)
                    commands.append({"step": "render", "iteration": iteration, **render_result})
                status = "PASS"
        elif not findings:
            findings.append(_generic_finding("generate", generate_result))

    ranked = sorted(findings, key=_finding_rank)
    if any(finding.get("severity") == "FAIL" for finding in ranked):
        status = "FAIL"
    payload = {
        "status": status,
        "spec": str(args.spec),
        "template": str(args.template),
        "profile": str(args.profile) if args.profile else None,
        "resolved_spec": str(resolved_path),
        "deck": str(deck_path),
        "max_iters": args.max_iters,
        "iterations_run": 1,
        "note": "single-pass diagnosis; apply suggested edits externally, then invoke repair_loop.py again",
        "commands": commands,
        "diagnosis": ranked,
    }
    diagnosis_path.parent.mkdir(parents=True, exist_ok=True)
    diagnosis_path.write_text(json.dumps(payload, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")

    print(f"repair_loop status: {status}")
    print(f"diagnosis -> {diagnosis_path}")
    for finding in ranked[:10]:
        print(f"  {finding['severity']} {finding['source']} {finding['message']}")
        print(f"    edit: {finding.get('suggested_edit', 'inspect the report and adjust the spec')}")
    return 0 if status == "PASS" else 1


def _run(cmd: list[str]) -> dict:
    proc = subprocess.run(cmd, capture_output=True, text=True)
    return {
        "cmd": cmd,
        "returncode": proc.returncode,
        "stdout": proc.stdout[-4000:],
        "stderr": proc.stderr[-4000:],
    }


def _read_json(path: Path) -> dict:
    if not path.exists():
        return {}
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError:
        return {}


def _diagnose_preflight(report: dict) -> list[dict]:
    out = []
    for finding in report.get("findings", []) or []:
        out.append(
            {
                "severity": finding.get("severity", "FAIL"),
                "source": "preflight",
                "code": finding.get("code", "preflight"),
                "slide": finding.get("slide"),
                "field": finding.get("field"),
                "layout": finding.get("layout"),
                "message": finding.get("message", ""),
                "suggested_edit": finding.get("suggested_edit") or _suggest_for_preflight(finding),
                "raw": finding,
            }
        )
    return out


def _diagnose_generation(report: dict) -> list[dict]:
    out = []
    for slide in report.get("slides", []) or []:
        n = slide.get("slide")
        layout = slide.get("layout")
        for key in slide.get("empty_required", []) or []:
            out.append(
                {
                    "severity": "FAIL",
                    "source": "generate",
                    "code": "empty-required",
                    "slide": n,
                    "layout": layout,
                    "message": f"slide {n}: required placeholder {key} was empty during generation",
                    "suggested_edit": f"Add a field for {key} on slide {n}, or choose a layout without that placeholder.",
                    "raw": slide,
                }
            )
        for key in slide.get("unmatched_field_keys", []) or []:
            out.append(
                {
                    "severity": "FAIL",
                    "source": "generate",
                    "code": "unmatched-field",
                    "slide": n,
                    "layout": layout,
                    "field": key,
                    "message": f"slide {n}: field {key!r} did not match a placeholder during generation",
                    "suggested_edit": f"Rename or remove field {key!r} on slide {n}.",
                    "raw": slide,
                }
            )
        for warning in slide.get("warnings", []) or []:
            out.append(
                {
                    "severity": "WARN",
                    "source": "generate",
                    "code": "generation-warning",
                    "slide": n,
                    "layout": layout,
                    "message": f"slide {n}: {warning}",
                    "suggested_edit": "Adjust the deck-spec field keys to remove ambiguous placeholder targeting.",
                    "raw": slide,
                }
            )
    return out


def _diagnose_validation(report: dict) -> list[dict]:
    out = []
    for failure in report.get("failed", []) or []:
        out.append(
            {
                "severity": "FAIL",
                "source": "validate",
                "code": "validation-failure",
                "message": failure,
                "suggested_edit": _suggest_for_validation(failure),
                "raw": failure,
            }
        )
    for warning in report.get("warnings", []) or []:
        out.append(
            {
                "severity": "WARN",
                "source": "validate",
                "code": "validation-warning",
                "message": warning,
                "suggested_edit": _suggest_for_validation(warning),
                "raw": warning,
            }
        )
    return out


def _suggest_for_preflight(finding: dict) -> str:
    code = finding.get("code")
    if code == "capacity-overflow":
        overflow = finding.get("overflow", {})
        extra = max(0, int(overflow.get("chars", 0)) - int(overflow.get("capacity_chars", 0)))
        return f"Trim about {extra} character(s), split the slide, or switch to a roomier layout."
    if code == "missing-required":
        return "Add the required field to the slide spec or choose a simpler layout."
    if code == "unknown-field":
        return "Rename the field to a placeholder key in layout-contracts.json."
    if code == "blank-paragraph":
        return "Remove blank lines inside the body field, or split content across separate placeholders or slides."
    if code == "non-deliverable-layout":
        return "Choose a deliverable layout from references/template-profile.json, or set allow_non_deliverable only for intentional guidance/archive slides."
    return "Edit the deck-spec and rerun repair_loop.py."


def _suggest_for_validation(message: str) -> str:
    if "empty visible text placeholders" in message:
        return "Add missing field text in the deck-spec, then regenerate."
    if "leftover sample text" in message:
        return "Replace leaked template sample text in the spec or pick a layout without unused sample placeholders."
    if "active slides" in message:
        return "Check the slide list in the spec and regenerate from the resolved spec."
    if "off-brand colours" in message:
        return "Remove direct formatting or use theme colours from the template."
    return "Inspect the validation report and adjust the deck-spec or template choice."


def _generic_finding(source: str, command_result: dict) -> dict:
    stderr = command_result.get("stderr") or command_result.get("stdout") or ""
    return {
        "severity": "FAIL",
        "source": source,
        "code": "command-failed",
        "message": stderr.strip().splitlines()[-1] if stderr.strip() else f"{source} failed",
        "suggested_edit": "Inspect the command output and adjust the spec or template path.",
        "raw": command_result,
    }


def _finding_rank(finding: dict) -> tuple[int, str, str]:
    severity_rank = 0 if finding.get("severity") == "FAIL" else 1
    source_rank = {"preflight": "0", "generate": "1", "validate": "2"}.get(finding.get("source"), "9")
    return (severity_rank, source_rank, finding.get("message", ""))


if __name__ == "__main__":
    sys.exit(main())
