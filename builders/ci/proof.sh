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
# The optional drawings macro gets the same two controls: a reserved word as a declared name, and a malformed procedure.
dr = Path('builders/dist/solidworks/FixtureDrawings.bas').read_text()
assert 'wasResolved As Boolean' in dr
(out/'drawings-close.bas').write_text(re.sub(r'\bwasResolved\b', 'close', dr))
(out/'drawings-syntax.bas').write_text(dr + '\nPublic Sub Broken(\nEnd Sub\n')
# Put an error at EOF to prove Roslyn consumes all of the rule body.
vb = Path('builders/dist/inventor/build_inventor.vb').read_text()
(out/'broken.vb').write_text(vb + '\nSub Broken(\nEnd Sub\n')
# Inventor 2016's iLogic has no System.Linq import: an extension call on an array (2026.12.01.1 shipped one) must fail.
(out/'linq.vb').write_text(vb + '\nFunction LinqOnArray(value As String) As Boolean\nReturn New String() {"a"}.Contains(value)\nEnd Function\n')
# The 2026.12.01.1 start-up crash: an unset variable read through CStr stays Nothing, and .Trim() throws NullReferenceException.
good = 'If(System.Environment.GetEnvironmentVariable("FIXTURE_PART_SIZE"), "")'
assert good in vb
(out/'nullenv.vb').write_text(vb.replace(good, 'CStr(System.Environment.GetEnvironmentVariable("FIXTURE_PART_SIZE"))', 1))
# Inventor 2025 wraps the rule's class from Sub Main on: a member above it, or a bare Path (Inventor.Path hides System.IO.Path), fails.
assert vb.count('Sub Main()\n') == 1 and 'System.IO.Path.' in vb
(out/'above-main.vb').write_text(vb.replace('Sub Main()\n', 'Private earlyField As Object\nSub Main()\n', 1))
(out/'bare-path.vb').write_text(vb.replace('System.IO.Path.', 'Path.', 1))
se = Path('builders/dist/solidedge/build_solidedge.ps1').read_text()
(out/'se-broken.ps1').write_text(se.replace('End Module', 'Sub Broken(\nEnd Sub\nEnd Module'))
(out/'se-vb14.ps1').write_text(se.replace('End Module', 'Public Function NewSyntax() As String\nReturn $"VB14"\nEnd Function\nEnd Module'))
# The program Solid Edge starts (Tools > Macros > Run Macro) is compiled too: an error after its entry module must fail.
exe = Path('builders/dist/solidedge/FixtureBuilder-SolidEdge.vb').read_text()
(out/'FixtureBuilder-SolidEdge.vb').write_text(exe + '\nModule Broken\nSub Broken(\nEnd Sub\nEnd Module\n')
# The Solid Edge repro generator carries a VB module and a C# 5 helper; each gets a control.
rp = Path('builders/solidedge/repro/build_repro.ps1').read_text()
(out/'repro-broken-vb.ps1').write_text(rp.replace('End Module', 'Sub Broken(\nEnd Sub\nEnd Module', 1))
(out/'repro-broken-cs.ps1').write_text(rp.replace('public static class StepNeutral', 'public static class Broken { void M( }\npublic static class StepNeutral', 1))
(out/'repro-cs6.ps1').write_text(rp.replace('public static class StepNeutral', 'public static class Newer { static string F = $"c#6"; }\npublic static class StepNeutral', 1))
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
expect_failure 'Drawings VBA Dim close' bash builders/ci/grammar.sh "$work/drawings-close.bas"
grep -q 'reserved declaration identifier: close' "$work/failure.log"
expect_failure 'Drawings LibreOffice Dim close' bash builders/ci/libreoffice.sh "$work/drawings-close.bas"
grep -q 'Basic compilation/probe failed' "$work/failure.log"
expect_failure 'Drawings VBA malformed procedure' bash builders/ci/grammar.sh "$work/drawings-syntax.bas"
expect_failure 'Drawings LibreOffice malformed procedure' bash builders/ci/libreoffice.sh "$work/drawings-syntax.bas"
expect_failure 'Roslyn malformed procedure' bash builders/ci/grammar.sh builders/dist/solidworks/FixtureBuilder.bas "$work/broken.vb"
expect_failure 'iLogic LINQ call without System.Linq (Inventor 2016)' bash builders/ci/grammar.sh builders/dist/solidworks/FixtureBuilder.bas "$work/linq.vb"
grep -q 'error BC' "$work/failure.log"
expect_failure 'iLogic smoke run: unset FIXTURE_PART_SIZE read through CStr (2026.12.01.1 crash)' bash builders/ci/grammar.sh builders/dist/solidworks/FixtureBuilder.bas "$work/nullenv.vb"
grep -q 'NullReferenceException' "$work/failure.log"
expect_failure 'Inventor 2025 iLogic: a member declared above Sub Main' bash builders/ci/grammar.sh builders/dist/solidworks/FixtureBuilder.bas "$work/above-main.vb"
grep -q 'BC30001' "$work/failure.log"
expect_failure 'Inventor 2025 iLogic: bare Path, ambiguous with Inventor.Path' bash builders/ci/grammar.sh builders/dist/solidworks/FixtureBuilder.bas "$work/bare-path.vb"
grep -q 'BC30561' "$work/failure.log"
expect_failure 'Solid Edge malformed procedure' bash builders/ci/grammar.sh builders/dist/solidworks/FixtureBuilder.bas builders/dist/inventor/build_inventor.vb "$work/se-broken.ps1"
grep -q 'error BC' "$work/failure.log"
expect_failure 'Solid Edge VB14 syntax under VB10' bash builders/ci/grammar.sh builders/dist/solidworks/FixtureBuilder.bas builders/dist/inventor/build_inventor.vb "$work/se-vb14.ps1"
grep -q 'error BC' "$work/failure.log"
expect_failure 'Solid Edge program malformed procedure' bash builders/ci/grammar.sh builders/dist/solidworks/FixtureBuilder.bas builders/dist/inventor/build_inventor.vb builders/dist/solidedge/build_solidedge.ps1 builders/solidedge/repro/build_repro.ps1 "$work/FixtureBuilder-SolidEdge.vb"
grep -q 'error BC' "$work/failure.log"
repro_args=(builders/dist/solidworks/FixtureBuilder.bas builders/dist/inventor/build_inventor.vb builders/dist/solidedge/build_solidedge.ps1)
expect_failure 'Solid Edge repro malformed VB procedure' bash builders/ci/grammar.sh "${repro_args[@]}" "$work/repro-broken-vb.ps1"
grep -q 'error BC' "$work/failure.log"
expect_failure 'Solid Edge repro malformed C# class' bash builders/ci/grammar.sh "${repro_args[@]}" "$work/repro-broken-cs.ps1"
grep -q 'error CS' "$work/failure.log"
expect_failure 'Solid Edge repro C# 6 syntax under C# 5' bash builders/ci/grammar.sh "${repro_args[@]}" "$work/repro-cs6.ps1"
grep -q 'error CS' "$work/failure.log"
echo 'PASS all compile gates and negative controls'
