#!/usr/bin/env bash
# End-to-end regression test for the v0.3 design compiler layer.
#
# Run from the repo root:
#
#   bash tests/compiler_test.sh
#
# Requires python-pptx for the copied generate_deck.py self-containment check.
set -euo pipefail

ROOT="$(cd "$(dirname "$0")/.." && pwd)"
cd "$ROOT"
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
PIC_BAD="$TMP/picture-field.deck-spec.json"
PIC_BAD_REPORT="$TMP/picture-field.preflight-report.json"
PIC_DIAG="$TMP/repair-picture/diagnosis.json"
DECK="$TMP/self-contained.pptx"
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
  compile_contracts.py
do
  [ -f "$SKILL/scripts/$script" ] || { echo "FAIL: missing copied script $script"; exit 1; }
done
for ref in layout-contracts.json archetypes.json qa-rubric.md qa-rubric.json design-compiler.md
do
  [ -f "$SKILL/references/$ref" ] || { echo "FAIL: missing reference $ref"; exit 1; }
done
echo "ok"

echo "== 2. contracts contain capacities =="
$PY - "$SKILL/references/layout-contracts.json" <<'PY'
import json, sys
path = sys.argv[1]
data = json.load(open(path, encoding="utf-8"))
assert data.get("layouts"), "no layouts"
for lname, layout in data["layouts"].items():
    for ph in layout.get("placeholders", []):
        cap = ph.get("capacity", {})
        assert isinstance(cap.get("chars"), int) and cap["chars"] > 0, (lname, ph)
        assert isinstance(cap.get("lines"), int) and cap["lines"] > 0, (lname, ph)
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
    {"archetype": "cover", "fields": {"ctrTitle": "Compiler Cover", "subTitle": "v0.3 test"}},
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
    --work-dir "$TMP/repair-good" \
    --diagnosis "$GOOD_DIAG" > "$TMP/repair-good.log" 2>&1
)
$PY - "$GOOD_DIAG" <<'PY'
import json, sys
data = json.load(open(sys.argv[1], encoding="utf-8"))
assert data["status"] == "PASS", data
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
assert data["iterations_run"] == 1, data
assert "single-pass" in data.get("note", ""), data
hits = [
    d for d in data.get("diagnosis", [])
    if d.get("code") == "capacity-overflow" and d.get("suggested_edit")
]
assert hits, data
print("ok")
PY

echo "== 10. Picture with Caption fields.pic fails preflight and repair =="
cat > "$PIC_BAD" <<'JSON'
{
  "slides": [
    {
      "layout": "Picture with Caption",
      "fields": {
        "title": "Picture slot",
        "pic": "image-placeholder.jpg",
        "body": "Caption text"
      }
    }
  ]
}
JSON
if $PY "$SKILL/scripts/preflight.py" "$PIC_BAD" \
  --contracts "$SKILL/references/layout-contracts.json" \
  --archetypes "$SKILL/references/archetypes.json" \
  --report "$PIC_BAD_REPORT" \
  --out-resolved "$TMP/picture-field.resolved.json" > "$TMP/picture-field.preflight.log" 2>&1
then
  echo "FAIL: Picture with Caption fields.pic preflight unexpectedly passed"
  cat "$TMP/picture-field.preflight.log"
  exit 1
fi
$PY - "$PIC_BAD_REPORT" <<'PY'
import json, sys
report = json.load(open(sys.argv[1], encoding="utf-8"))
assert report["status"] == "FAIL"
hits = [
    f for f in report.get("findings", [])
    if f.get("code") == "non-fillable-field" and f.get("field") == "pic"
]
assert hits, report
assert hits[0].get("suggested_edit"), hits
print("ok")
PY
if (
  cd "$SKILL"
  $PY scripts/repair_loop.py "$PIC_BAD" \
    --template templates/sample.pptx \
    --contracts references/layout-contracts.json \
    --archetypes references/archetypes.json \
    --work-dir "$TMP/repair-picture" \
    --diagnosis "$PIC_DIAG" > "$TMP/repair-picture.log" 2>&1
)
then
  echo "FAIL: repair_loop unexpectedly passed Picture with Caption fields.pic spec"
  cat "$TMP/repair-picture.log"
  exit 1
fi
$PY - "$PIC_DIAG" <<'PY'
import json, sys
data = json.load(open(sys.argv[1], encoding="utf-8"))
assert data["status"] == "FAIL", data
hits = [
    d for d in data.get("diagnosis", [])
    if d.get("severity") == "FAIL" and d.get("code") == "non-fillable-field" and d.get("field") == "pic"
]
assert hits, data
print("ok")
PY

echo
echo "ALL COMPILER TESTS PASSED"
