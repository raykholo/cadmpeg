#!/usr/bin/env bash
# Positive and negative controls use exactly the same public gate scripts.
set -euo pipefail
cd "$(dirname "$0")/../.."
: "${TMPDIR:=/tmp}"
mkdir -p "$TMPDIR"
work=$(mktemp -d "$TMPDIR/fixture-proof.XXXXXX")
trap 'rm -rf "$work"' EXIT
bash builders/ci/grammar.sh
bash builders/ci/libreoffice.sh
/usr/bin/python3 - "$work" <<'PY'
from pathlib import Path
import sys
out = Path(sys.argv[1])
sw = Path('builders/dist/solidworks/FixtureBuilder.bas').read_text()
assert 'Dim closeFlag As Variant' in sw
# Restore both old declarations and every reference; do not edit the checkout.
import re
(out/'close.bas').write_text(re.sub(r'\bcloseFlag\b', 'close', sw))
# Independent malformed VBA control exercises the grammar, beyond the name rule.
(out/'syntax.bas').write_text(sw + '\nPublic Sub Broken(\nEnd Sub\n')
# Put an error at EOF to prove Roslyn consumes all of the rule body.
vb = Path('builders/dist/inventor/build_inventor.vb').read_text()
(out/'broken.vb').write_text(vb + '\nSub Broken(\nEnd Sub\n')
se = Path('builders/dist/solidedge/build_solidedge.ps1').read_text()
(out/'se-broken.ps1').write_text(se.replace('End Module', 'Sub Broken(\nEnd Sub\nEnd Module'))
(out/'se-vb14.ps1').write_text(se.replace('End Module', 'Public Function NewSyntax() As String\nReturn $"VB14"\nEnd Function\nEnd Module'))
PY
expect_failure() {
  local label=$1
  shift
  set +e
  "$@" > "$work/failure.log" 2>&1
  local status=$?
  set -e
  cat "$work/failure.log"
  [[ $status == 1 ]] || { echo "FAIL negative control $label: expected compiler rejection (1), got $status" >&2; exit 1; }
  echo "PASS negative control $label: gate rejected input (exit $status)"
}
expect_failure 'VBA Dim close' bash builders/ci/grammar.sh "$work/close.bas"
grep -q 'reserved declaration identifier: close' "$work/failure.log"
expect_failure 'LibreOffice Dim close' bash builders/ci/libreoffice.sh "$work/close.bas"
grep -q 'Basic compilation/probe failed' "$work/failure.log"
expect_failure 'VBA malformed procedure' bash builders/ci/grammar.sh "$work/syntax.bas"
expect_failure 'LibreOffice malformed procedure' bash builders/ci/libreoffice.sh "$work/syntax.bas"
expect_failure 'Roslyn malformed procedure' bash builders/ci/grammar.sh builders/dist/solidworks/FixtureBuilder.bas "$work/broken.vb"
grep -q 'error BC' "$work/failure.log"
expect_failure 'Solid Edge malformed procedure' bash builders/ci/grammar.sh builders/dist/solidworks/FixtureBuilder.bas builders/dist/inventor/build_inventor.vb "$work/se-broken.ps1"
grep -q 'error BC' "$work/failure.log"
expect_failure 'Solid Edge VB14 syntax under VB10' bash builders/ci/grammar.sh builders/dist/solidworks/FixtureBuilder.bas builders/dist/inventor/build_inventor.vb "$work/se-vb14.ps1"
grep -q 'error BC' "$work/failure.log"
echo 'PASS all compile gates and negative controls'
