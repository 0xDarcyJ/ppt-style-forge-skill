#!/usr/bin/env bash
# End-to-end regression test for the v0.4 design compiler layer.
#
# Run from the repo root:
#
#   bash tests/compiler_test.sh
#
# Requires python-pptx for the copied generate_deck.py self-containment check.
set -euo pipefail

ROOT="$(cd "$(dirname "$0")/.." && pwd)"
cd "$ROOT"
export PYTHONIOENCODING=utf-8
if [ -n "${PYTHON:-}" ]; then
  PY="$PYTHON"
elif command -v python3 >/dev/null 2>&1; then
  PY=python3
else
  PY=python
fi
TMP="$(mktemp -d)"
trap 'rm -rf "$TMP"' EXIT

FIXTURE="tests/fixtures/sample.pptx"
OUT_ROOT="$TMP/skills"
SKILL="$OUT_ROOT/acme-ppt-style"
GOOD="$TMP/good.deck-spec.json"
GOOD_RESOLVED="$TMP/good.resolved.json"
BAD="$TMP/overflow.deck-spec.json"
BAD_REPORT="$TMP/overflow.preflight-report.json"
BAD_BLANK="$TMP/blank-paragraph.deck-spec.json"
BAD_BLANK_REPORT="$TMP/blank-paragraph.preflight-report.json"
BAD_LAYOUT="$TMP/non-deliverable-layout.deck-spec.json"
BAD_LAYOUT_REPORT="$TMP/non-deliverable-layout.preflight-report.json"
PIC_GOOD="$TMP/picture-field.deck-spec.json"
PIC_GOOD_RESOLVED="$TMP/picture-field.resolved.json"
PIC_GOOD_REPORT="$TMP/picture-field.preflight-report.json"
PIC_MISSING="$TMP/picture-missing.deck-spec.json"
PIC_MISSING_REPORT="$TMP/picture-missing.preflight-report.json"
PIC_IMG="$TMP/picture.png"
PIC_DECK="$TMP/picture-field.pptx"
PIC_DIAG="$TMP/repair-picture/diagnosis.json"
STALE_SECTION_DECK="$TMP/stale-section.pptx"
STALE_SECTION_REPORT="$TMP/stale-section.validation-report.json"
BRAND_EVAL="$TMP/brand-expression-eval.json"
BRAND_PURPOSE_SPEC="$TMP/brand-expression-purpose.deck-spec.json"
BRAND_RENDER_DIR="$TMP/brand-render"
DECK="$TMP/self-contained.pptx"
DECK_REPORT="${DECK%.pptx}.generation-report.json"
DIAG="$TMP/repair/diagnosis.json"
GOOD_DIAG="$TMP/repair-good/diagnosis.json"

echo "== 1. compile self-contained skill =="
$PY scripts/compile_skill.py "$FIXTURE" --brand "Acme" --out "$OUT_ROOT" > "$TMP/compile.log"
[ -d "$SKILL" ] || { echo "FAIL: compiled skill missing"; cat "$TMP/compile.log"; exit 1; }
for script in \
  pptx_io.py \
  extract_pptx_inventory.py \
  generate_deck.py \
  validate_deck.py \
  render_qa.py \
  preflight.py \
  repair_loop.py \
  evaluate_brand_expression.py \
  compile_contracts.py
do
  [ -f "$SKILL/scripts/$script" ] || { echo "FAIL: missing copied script $script"; exit 1; }
done
for ref in \
  layout-contracts.json \
  archetypes.json \
  layout-safety-contracts.json \
  grid-layout-contracts.json \
  template-profile.json \
  brand-expression-rubric.md \
  brand-expression-rubric.json \
  brand-expression-eval.example.json \
  qa-rubric.md \
  qa-rubric.json \
  design-compiler.md
do
  [ -f "$SKILL/references/$ref" ] || { echo "FAIL: missing reference $ref"; exit 1; }
done
echo "ok"

echo "== 2. contracts contain capacities, safety margins, and grids =="
$PY - \
  "$SKILL/references/layout-contracts.json" \
  "$SKILL/references/layout-safety-contracts.json" \
  "$SKILL/references/grid-layout-contracts.json" \
  "$SKILL/references/template-profile.json" <<'PY'
import json, sys
contracts = json.load(open(sys.argv[1], encoding="utf-8"))
safety = json.load(open(sys.argv[2], encoding="utf-8"))
grids = json.load(open(sys.argv[3], encoding="utf-8"))
profile = json.load(open(sys.argv[4], encoding="utf-8"))
data = contracts
assert data.get("layouts"), "no layouts"
for lname, layout in data["layouts"].items():
    for ph in layout.get("placeholders", []):
        cap = ph.get("capacity", {})
        assert isinstance(cap.get("chars"), int) and cap["chars"] > 0, (lname, ph)
        assert isinstance(cap.get("lines"), int) and cap["lines"] > 0, (lname, ph)
assert safety.get("contract_type") == "layout-safety-contracts", safety
content_safety = safety["layouts"]["Title and Content"]
assert content_safety["identity_band"]["top_in"] == 6.951, content_safety
assert content_safety["content_safety"]["bottom_margin_in"] == 0.251, content_safety
assert content_safety["content_safety"]["basis"] == "placeholder-geometry", content_safety
assert content_safety["sample_slides"]["count"] == 0, content_safety
assert grids.get("contract_type") == "grid-layout-contracts", grids
content_grid = grids["layouts"]["Title and Content"]
assert content_grid["grid"]["columns"] == 12, content_grid
assert content_grid["grid"]["rows"] == 6, content_grid
assert content_grid["slots"]["content"]["box_in"] == [0.5, 1.75, 9.0, 4.95], content_grid
assert profile.get("contract_type") == "template-profile", profile
title_content = profile["layouts"]["Title and Content"]
assert title_content["role"] == "content", title_content
assert title_content["deliverable_default"] is True, title_content
assert title_content["editability"]["text_slots"] == 2, title_content
assert title_content["paragraph_policy"]["body"]["blank_paragraphs"] == "forbid", title_content
blank = profile["layouts"]["Blank"]
assert blank["role"] == "guidance_or_blank", blank
assert blank["deliverable_default"] is False, blank
print("ok")
PY

echo "== 3. archetypes map to real layouts =="
$PY - "$SKILL/references/layout-contracts.json" "$SKILL/references/archetypes.json" <<'PY'
import json, sys
contracts = json.load(open(sys.argv[1], encoding="utf-8"))
arch = json.load(open(sys.argv[2], encoding="utf-8"))
layouts = set(contracts["layouts"])
for name in ("cover", "content"):
    assert name in arch["archetypes"], f"missing {name}"
    assert arch["archetypes"][name]["layout"] in layouts, name
assert arch["archetypes"]["cover"]["layout"] == "Title Slide"
assert arch["archetypes"]["content"]["layout"] == "Title and Content"
print("ok")
PY

echo "== 4. preflight PASS and archetype resolution =="
cat > "$GOOD" <<'JSON'
{
  "slides": [
    {"archetype": "cover", "fields": {"ctrTitle": "Compiler Cover", "subTitle": "v0.4 test"}},
    {"archetype": "content", "fields": {"title": "Point", "body": "one\ntwo"}}
  ]
}
JSON
$PY "$SKILL/scripts/preflight.py" "$GOOD" \
  --contracts "$SKILL/references/layout-contracts.json" \
  --archetypes "$SKILL/references/archetypes.json" \
  --out-resolved "$GOOD_RESOLVED" \
  --report "$TMP/good.preflight-report.json" > "$TMP/good.preflight.log"
[ -f "$GOOD_RESOLVED" ] || { echo "FAIL: resolved spec not written"; exit 1; }
$PY - "$GOOD_RESOLVED" <<'PY'
import json, sys
spec = json.load(open(sys.argv[1], encoding="utf-8"))
assert spec["slides"][0]["layout"] == "Title Slide"
assert spec["slides"][0]["_archetype"] == "cover"
assert spec["slides"][1]["layout"] == "Title and Content"
print("ok")
PY

echo "== 5. preflight FAILS on capacity overflow =="
$PY - "$BAD" <<'PY'
import json, sys
blob = "overflow " * 250
spec = {
    "slides": [
        {"archetype": "content", "fields": {"title": "Point", "body": blob}}
    ]
}
open(sys.argv[1], "w", encoding="utf-8").write(json.dumps(spec, indent=2))
PY
if $PY "$SKILL/scripts/preflight.py" "$BAD" \
  --contracts "$SKILL/references/layout-contracts.json" \
  --archetypes "$SKILL/references/archetypes.json" \
  --report "$BAD_REPORT" \
  --out-resolved "$TMP/overflow.resolved.json" > "$TMP/bad.preflight.log" 2>&1
then
  echo "FAIL: overflow preflight unexpectedly passed"
  cat "$TMP/bad.preflight.log"
  exit 1
fi
$PY - "$BAD_REPORT" <<'PY'
import json, sys
report = json.load(open(sys.argv[1], encoding="utf-8"))
assert report["status"] == "FAIL"
assert any(f.get("code") == "capacity-overflow" for f in report.get("findings", [])), report
print("ok")
PY

echo "== 6. copied runtime generates and validates from inside compiled skill =="
(
  cd "$SKILL"
  $PY scripts/generate_deck.py "$GOOD_RESOLVED" --template templates/sample.pptx --out "$DECK" > "$TMP/generate.log"
  $PY scripts/validate_deck.py "$DECK" --spec "$GOOD_RESOLVED" --template templates/sample.pptx --report "$TMP/validation-report.json" > "$TMP/validate.log"
)
grep -q "PASS" "$TMP/validate.log" || { echo "FAIL: validation did not PASS"; cat "$TMP/validate.log"; exit 1; }
echo "ok"

echo "== 7. manifest lists copied design compiler reference =="
$PY - "$SKILL/manifest.json" <<'PY'
import json, sys
manifest = json.load(open(sys.argv[1], encoding="utf-8"))
assert "references/design-compiler.md" in manifest.get("references", []), manifest
assert "references/layout-safety-contracts.json" in manifest.get("references", []), manifest
assert "references/grid-layout-contracts.json" in manifest.get("references", []), manifest
assert "references/template-profile.json" in manifest.get("references", []), manifest
assert "references/brand-expression-rubric.md" in manifest.get("references", []), manifest
assert "references/brand-expression-rubric.json" in manifest.get("references", []), manifest
assert "references/brand-expression-eval.example.json" in manifest.get("references", []), manifest
assert manifest.get("redistribution_notice"), manifest
print("ok")
PY

echo "== 8. repair_loop happy path runs generate and validate =="
(
  cd "$SKILL"
  $PY scripts/repair_loop.py "$GOOD" \
    --template templates/sample.pptx \
    --contracts references/layout-contracts.json \
    --archetypes references/archetypes.json \
    --profile references/template-profile.json \
    --work-dir "$TMP/repair-good" \
    --diagnosis "$GOOD_DIAG" > "$TMP/repair-good.log" 2>&1
)
$PY - "$GOOD_DIAG" <<'PY'
import json, sys
data = json.load(open(sys.argv[1], encoding="utf-8"))
assert data["status"] == "PASS", data
assert data["profile"].replace("\\", "/").endswith("references/template-profile.json"), data
assert data["iterations_run"] == 1, data
assert "single-pass" in data.get("note", ""), data
steps = [cmd.get("step") for cmd in data.get("commands", [])]
assert steps == ["preflight", "generate", "validate"], steps
assert all(cmd.get("returncode") == 0 for cmd in data.get("commands", [])), data
print("ok")
PY

echo "== 9. repair_loop emits suggested edit for overflow =="
if (
  cd "$SKILL"
  $PY scripts/repair_loop.py "$BAD" \
    --template templates/sample.pptx \
    --contracts references/layout-contracts.json \
    --archetypes references/archetypes.json \
    --profile references/template-profile.json \
    --work-dir "$TMP/repair" \
    --diagnosis "$DIAG" > "$TMP/repair.log" 2>&1
)
then
  echo "FAIL: repair_loop unexpectedly passed overflow spec"
  cat "$TMP/repair.log"
  exit 1
fi
$PY - "$DIAG" <<'PY'
import json, sys
data = json.load(open(sys.argv[1], encoding="utf-8"))
assert data["status"] == "FAIL"
assert data["profile"].replace("\\", "/").endswith("references/template-profile.json"), data
assert data["iterations_run"] == 1, data
assert "single-pass" in data.get("note", ""), data
hits = [
    d for d in data.get("diagnosis", [])
    if d.get("code") == "capacity-overflow" and d.get("suggested_edit")
]
assert hits, data
print("ok")
PY

echo "== 10. Picture with Caption fields.pic preflights, generates, and validates =="
$PY - "$PIC_IMG" <<'PY'
from pathlib import Path
from PIL import Image, ImageDraw
path = Path(__import__("sys").argv[1])
img = Image.new("RGB", (900, 520), "#D8001F")
draw = ImageDraw.Draw(img)
draw.polygon([(540, 0), (900, 0), (900, 520), (310, 520)], fill="#E50068")
draw.rectangle((0, 360, 900, 520), fill="#A6A6A6")
img.save(path)
PY
$PY - "$PIC_GOOD" <<'PY'
import json, sys
spec = {
    "slides": [
        {
            "layout": "Picture with Caption",
            "fields": {
                "title": "Picture slot",
                "pic": "picture.png",
                "body": "Caption text"
            }
        }
    ]
}
open(sys.argv[1], "w", encoding="utf-8").write(json.dumps(spec, indent=2))
PY
$PY "$SKILL/scripts/preflight.py" "$PIC_GOOD" \
  --contracts "$SKILL/references/layout-contracts.json" \
  --archetypes "$SKILL/references/archetypes.json" \
  --report "$PIC_GOOD_REPORT" \
  --out-resolved "$PIC_GOOD_RESOLVED" > "$TMP/picture-field.preflight.log"
$PY - "$PIC_GOOD_REPORT" <<'PY'
import json, sys
report = json.load(open(sys.argv[1], encoding="utf-8"))
assert report["status"] == "PASS", report
print("ok")
PY
$PY - "$PIC_GOOD_RESOLVED" <<'PY'
import json, sys
from pathlib import Path
resolved = json.load(open(sys.argv[1], encoding="utf-8"))
image = Path(resolved["slides"][0]["fields"]["pic"])
assert image.is_absolute(), resolved
assert image.exists(), image
print("ok")
PY
(
  cd "$SKILL"
  $PY scripts/generate_deck.py "$PIC_GOOD_RESOLVED" --template templates/sample.pptx --out "$PIC_DECK" > "$TMP/picture-generate.log"
  $PY scripts/validate_deck.py "$PIC_DECK" --spec "$PIC_GOOD_RESOLVED" --template templates/sample.pptx --report "$TMP/picture-validation-report.json" > "$TMP/picture-validate.log"
)
grep -q "PASS" "$TMP/picture-validate.log" || { echo "FAIL: picture validation did not PASS"; cat "$TMP/picture-validate.log"; exit 1; }
$PY - "$PIC_DECK" <<'PY'
import sys, zipfile
import xml.etree.ElementTree as ET
sys.path.insert(0, "scripts")
import pptx_io
with zipfile.ZipFile(sys.argv[1]) as zf:
    parts = [name for name in zf.namelist() if name.startswith("ppt/media/")]
    active = pptx_io.active_slide_parts(zf)
    empty_pic_placeholders = []
    for part in active:
        root = ET.fromstring(zf.read(part))
        for shape in pptx_io.shapes_of(root):
            info = pptx_io.placeholder_info(shape)
            if info["ph_type"] == "pic":
                empty_pic_placeholders.append((part, info))
assert parts, "no media parts were embedded"
assert not empty_pic_placeholders, empty_pic_placeholders
print("ok")
PY
(
  cd "$SKILL"
  $PY scripts/repair_loop.py "$PIC_GOOD" \
    --template templates/sample.pptx \
    --contracts references/layout-contracts.json \
    --archetypes references/archetypes.json \
    --profile references/template-profile.json \
    --work-dir "$TMP/repair-picture" \
    --diagnosis "$PIC_DIAG" > "$TMP/repair-picture.log" 2>&1
)
$PY - "$PIC_DIAG" <<'PY'
import json, sys
data = json.load(open(sys.argv[1], encoding="utf-8"))
assert data["status"] == "PASS", data
assert data["profile"].replace("\\", "/").endswith("references/template-profile.json"), data
assert any(cmd.get("step") == "generate" and cmd.get("returncode") == 0 for cmd in data.get("commands", [])), data
print("ok")
PY

echo "== 11. Missing picture path fails preflight =="
cat > "$PIC_MISSING" <<'JSON'
{
  "slides": [
    {
      "layout": "Picture with Caption",
      "fields": {
        "title": "Picture slot",
        "pic": "missing-image.png",
        "body": "Caption text"
      }
    }
  ]
}
JSON
if $PY "$SKILL/scripts/preflight.py" "$PIC_MISSING" \
  --contracts "$SKILL/references/layout-contracts.json" \
  --archetypes "$SKILL/references/archetypes.json" \
  --report "$PIC_MISSING_REPORT" \
  --out-resolved "$TMP/picture-missing.resolved.json" > "$TMP/picture-missing.preflight.log" 2>&1
then
  echo "FAIL: missing picture preflight unexpectedly passed"
  cat "$TMP/picture-missing.preflight.log"
  exit 1
fi
$PY - "$PIC_MISSING_REPORT" <<'PY'
import json, sys
report = json.load(open(sys.argv[1], encoding="utf-8"))
assert report["status"] == "FAIL"
assert any(f.get("code") == "media-not-found" and f.get("field") == "pic" for f in report.get("findings", [])), report
print("ok")
PY

echo "== 12. Blank paragraph in body placeholder fails preflight =="
cat > "$BAD_BLANK" <<'JSON'
{
  "slides": [
    {
      "layout": "Title and Content",
      "fields": {
        "title": "Bullet gap",
        "body": "First point\n\nSecond point"
      }
    }
  ]
}
JSON
if $PY "$SKILL/scripts/preflight.py" "$BAD_BLANK" \
  --contracts "$SKILL/references/layout-contracts.json" \
  --archetypes "$SKILL/references/archetypes.json" \
  --report "$BAD_BLANK_REPORT" \
  --out-resolved "$TMP/blank-paragraph.resolved.json" > "$TMP/blank-paragraph.preflight.log" 2>&1
then
  echo "FAIL: blank paragraph preflight unexpectedly passed"
  cat "$TMP/blank-paragraph.preflight.log"
  exit 1
fi
$PY - "$BAD_BLANK_REPORT" <<'PY'
import json, sys
report = json.load(open(sys.argv[1], encoding="utf-8"))
assert report["status"] == "FAIL"
assert any(f.get("code") == "blank-paragraph" and f.get("field") == "body" for f in report.get("findings", [])), report
print("ok")
PY

echo "== 13. render QA prepares stale output directories safely =="
$PY - "$SKILL/scripts/render_qa.py" "$TMP/render-out" <<'PY'
import importlib.util
import sys
from pathlib import Path

script = Path(sys.argv[1])
out_dir = Path(sys.argv[2])
out_dir.mkdir()
(out_dir / "slide1.png").write_text("old", encoding="utf-8")
(out_dir / "Slide2.PNG").write_text("old", encoding="utf-8")
(out_dir / "keep.txt").write_text("keep", encoding="utf-8")

spec = importlib.util.spec_from_file_location("render_qa", script)
module = importlib.util.module_from_spec(spec)
spec.loader.exec_module(module)
removed = module._prepare_output_dir(out_dir, "png")
assert sorted(path.name for path in removed) == ["Slide2.PNG", "slide1.png"], removed
assert not (out_dir / "slide1.png").exists()
assert not (out_dir / "Slide2.PNG").exists()
assert (out_dir / "keep.txt").read_text(encoding="utf-8") == "keep"
print("ok")
PY

echo "== 14. Non-deliverable layouts fail when template profile is enforced =="
cat > "$BAD_LAYOUT" <<'JSON'
{
  "slides": [
    {
      "layout": "Blank",
      "fields": {}
    }
  ]
}
JSON
if $PY "$SKILL/scripts/preflight.py" "$BAD_LAYOUT" \
  --contracts "$SKILL/references/layout-contracts.json" \
  --archetypes "$SKILL/references/archetypes.json" \
  --profile "$SKILL/references/template-profile.json" \
  --report "$BAD_LAYOUT_REPORT" \
  --out-resolved "$TMP/non-deliverable-layout.resolved.json" > "$TMP/non-deliverable-layout.preflight.log" 2>&1
then
  echo "FAIL: non-deliverable layout preflight unexpectedly passed"
  cat "$TMP/non-deliverable-layout.preflight.log"
  exit 1
fi
$PY - "$BAD_LAYOUT_REPORT" <<'PY'
import json, sys
report = json.load(open(sys.argv[1], encoding="utf-8"))
assert report["status"] == "FAIL"
assert any(f.get("code") == "non-deliverable-layout" and f.get("layout") == "Blank" for f in report.get("findings", [])), report
print("ok")
PY
$PY - "$BAD_LAYOUT" <<'PY'
import json, sys
spec = json.load(open(sys.argv[1], encoding="utf-8"))
spec["slides"][0]["allow_non_deliverable"] = True
open(sys.argv[1], "w", encoding="utf-8").write(json.dumps(spec, indent=2))
PY
$PY "$SKILL/scripts/preflight.py" "$BAD_LAYOUT" \
  --contracts "$SKILL/references/layout-contracts.json" \
  --archetypes "$SKILL/references/archetypes.json" \
  --profile "$SKILL/references/template-profile.json" \
  --report "$BAD_LAYOUT_REPORT" \
  --out-resolved "$TMP/non-deliverable-layout.resolved.json" > "$TMP/non-deliverable-layout.allowed.log"

echo "== 15. Stale PowerPoint sections are stripped and validated =="
$PY - "$DECK" "$STALE_SECTION_DECK" <<'PY'
import shutil
import sys
import tempfile
import zipfile
import os
import xml.etree.ElementTree as ET
from pathlib import Path

src = Path(sys.argv[1])
dst = Path(sys.argv[2])
shutil.copyfile(src, dst)
p14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
with zipfile.ZipFile(dst, "r") as zin:
    entries = []
    root = ET.fromstring(zin.read("ppt/presentation.xml"))
    section_lst = ET.SubElement(root, f"{{{p14}}}sectionLst")
    section = ET.SubElement(section_lst, f"{{{p14}}}section", {"name": "User guidance", "id": "{00000000-0000-0000-0000-000000000001}"})
    sld_id_lst = ET.SubElement(section, f"{{{p14}}}sldIdLst")
    ET.SubElement(sld_id_lst, f"{{{p14}}}sldId", {"id": "999999"})
    ET.register_namespace("p14", p14)
    updated = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    for info in zin.infolist():
        entries.append((info, updated if info.filename == "ppt/presentation.xml" else zin.read(info.filename)))
fd, tmp_name = tempfile.mkstemp(suffix=".pptx", dir=dst.parent)
os.close(fd)
tmp = Path(tmp_name)
try:
    with zipfile.ZipFile(tmp, "w") as zout:
        for info, data in entries:
            zout.writestr(info, data)
    tmp.replace(dst)
finally:
    tmp.unlink(missing_ok=True)
PY
if $PY "$SKILL/scripts/validate_deck.py" "$STALE_SECTION_DECK" \
  --spec "$GOOD_RESOLVED" \
  --template "$SKILL/templates/sample.pptx" \
  --report "$STALE_SECTION_REPORT" > "$TMP/stale-section.validate.log" 2>&1
then
  echo "FAIL: stale section validation unexpectedly passed"
  cat "$TMP/stale-section.validate.log"
  exit 1
fi
$PY - "$STALE_SECTION_REPORT" <<'PY'
import json, sys
report = json.load(open(sys.argv[1], encoding="utf-8"))
assert report["status"] == "FAIL"
assert any("stale presentation sections" in failure for failure in report.get("failed", [])), report
print("ok")
PY
$PY - "$SKILL/scripts/generate_deck.py" "$STALE_SECTION_DECK" <<'PY'
import importlib.util
import sys
import zipfile
from pathlib import Path

script = Path(sys.argv[1])
deck = Path(sys.argv[2])
spec = importlib.util.spec_from_file_location("generate_deck", script)
module = importlib.util.module_from_spec(spec)
spec.loader.exec_module(module)
removed = module.strip_presentation_sections(deck)
assert removed == 1, removed
with zipfile.ZipFile(deck) as zf:
    xml = zf.read("ppt/presentation.xml").decode("utf-8", "ignore")
assert "sectionLst" not in xml and "User guidance" not in xml, xml[:500]
print("ok")
PY
$PY "$SKILL/scripts/validate_deck.py" "$STALE_SECTION_DECK" \
  --spec "$GOOD_RESOLVED" \
  --template "$SKILL/templates/sample.pptx" \
  --report "$STALE_SECTION_REPORT" > "$TMP/stale-section.cleaned.validate.log"

echo "== 16. Brand expression evaluator creates review scaffold =="
$PY "$SKILL/scripts/evaluate_brand_expression.py" "$GOOD_RESOLVED" \
  --profile "$SKILL/references/template-profile.json" \
  --rubric "$SKILL/references/brand-expression-rubric.json" \
  --generation-report "$DECK_REPORT" \
  --out "$BRAND_EVAL" > "$TMP/brand-expression-eval.log"
$PY - "$BRAND_EVAL" <<'PY'
import json, sys
data = json.load(open(sys.argv[1], encoding="utf-8"))
assert data["contract_type"] == "brand-expression-evaluation", data
assert data["status"] == "NEEDS_REVIEW", data
assert data["scoring"]["scale"] == {"min": 1, "max": 5}, data
dimension_ids = [d["id"] for d in data["dimensions"]]
assert dimension_ids == [
    "brand_consistency",
    "brand_distinctiveness",
    "language_design",
    "image_text_relationship",
    "information_rhythm",
    "editability_reuse",
], dimension_ids
assert len(data["slides"]) == 2, data
cover, content = data["slides"]
assert cover["layout_role"] in {"content", "image_text", "content"}, cover
assert content["layout"] == "Title and Content", content
assert content["field_stats"]["body"]["lines"] == 2, content
assert content["review_prompts"], content
assert data["summary"]["slides_by_layout_role"], data
print("ok")
PY

echo "== 17. Brand expression evaluator can agent-score the scaffold =="
$PY "$SKILL/scripts/evaluate_brand_expression.py" "$GOOD_RESOLVED" \
  --profile "$SKILL/references/template-profile.json" \
  --rubric "$SKILL/references/brand-expression-rubric.json" \
  --generation-report "$DECK_REPORT" \
  --agent-score \
  --out "$BRAND_EVAL" > "$TMP/brand-expression-agent-score.log"
$PY - "$BRAND_EVAL" <<'PY'
import json, sys
data = json.load(open(sys.argv[1], encoding="utf-8"))
assert data["status"] == "AGENT_SCORED", data
assert data["summary"]["overall_score"] >= 1, data
assert data["summary"]["overall_score"] <= 5, data
assert data["agent_scoring"]["method"] == "heuristic-v0.4", data
assert data["agent_scoring"]["warnings"], data
for dim in data["dimensions"]:
    assert isinstance(dim["score"], int), dim
    assert 1 <= dim["score"] <= 5, dim
    assert dim["evidence"], dim
assert data["recommendations"], data
assert data["slides"][0]["agent_observations"], data["slides"][0]
print("ok")
PY

echo "== 18. Agent scoring does not treat internal purpose notes as slide titles =="
cat > "$BRAND_PURPOSE_SPEC" <<'JSON'
{
  "slides": [
    {
      "layout": "Title and Content",
      "purpose": "agenda with side image",
      "fields": {
        "title": "Five choices shape the next finance cycle",
        "body": "Respond to operating pressure\nStandardise the data foundation"
      }
    }
  ]
}
JSON
$PY "$SKILL/scripts/evaluate_brand_expression.py" "$BRAND_PURPOSE_SPEC" \
  --profile "$SKILL/references/template-profile.json" \
  --rubric "$SKILL/references/brand-expression-rubric.json" \
  --agent-score \
  --out "$BRAND_EVAL" > "$TMP/brand-expression-purpose.log"
$PY - "$BRAND_EVAL" <<'PY'
import json, sys
data = json.load(open(sys.argv[1], encoding="utf-8"))
language = next(d for d in data["dimensions"] if d["id"] == "language_design")
assert "generic_or_meta_title_slides=[]" in language["evidence"], language
print("ok")
PY

echo "== 19. Brand expression evaluator extracts rendered slide visual features =="
mkdir "$BRAND_RENDER_DIR"
$PY - "$BRAND_RENDER_DIR" <<'PY'
import sys
from pathlib import Path
from PIL import Image

render_dir = Path(sys.argv[1])
Image.new("RGB", (20, 10), "#202020").save(render_dir / "slide-1.png")
Image.new("RGB", (20, 10), "#f7f7f7").save(render_dir / "slide-2.png")
PY
$PY "$SKILL/scripts/evaluate_brand_expression.py" "$GOOD_RESOLVED" \
  --profile "$SKILL/references/template-profile.json" \
  --rubric "$SKILL/references/brand-expression-rubric.json" \
  --generation-report "$DECK_REPORT" \
  --render-dir "$BRAND_RENDER_DIR" \
  --agent-score \
  --out "$BRAND_EVAL" > "$TMP/brand-expression-visual.log"
$PY - "$BRAND_EVAL" <<'PY'
import json, sys
data = json.load(open(sys.argv[1], encoding="utf-8"))
assert data["source"]["visual_features"] is True, data["source"]
visual = data["summary"]["visual"]
assert visual["feature_count"] == 2, visual
assert visual["average_luminance"] > 0, visual
assert visual["average_contrast"] >= 0, visual
slide = data["slides"][0]
features = slide["visual_features"]
assert features["width"] == 20 and features["height"] == 10, features
assert features["dark_pixel_ratio"] > 0.9, features
image_text = next(d for d in data["dimensions"] if d["id"] == "image_text_relationship")
assert any("visual_feature_count=2" in item for item in image_text["evidence"]), image_text
print("ok")
PY

echo
echo "ALL COMPILER TESTS PASSED"
