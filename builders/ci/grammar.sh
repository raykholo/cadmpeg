#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")/../.."
: "${TMPDIR:=/tmp}"
: "${BUILDERS_CI_CACHE:=$PWD/.cache/builders-compile}"
export DOTNET_CLI_TELEMETRY_OPTOUT=1 DOTNET_SKIP_FIRST_TIME_EXPERIENCE=1
[[ $(dotnet --version) == 8.0.408 ]] || { echo 'Requires .NET SDK 8.0.408' >&2; exit 1; }
mkdir -p "$TMPDIR" "$BUILDERS_CI_CACHE/grammar"
cache=$(realpath "$BUILDERS_CI_CACHE/grammar")
fetch() {
  local name=$1 url=$2 checksum=$3
  if [[ ! -f $cache/$name ]]; then
    curl --fail --location --retry 3 "$url" -o "$cache/$name.part"
    mv "$cache/$name.part" "$cache/$name"
  fi
  echo "$checksum  $cache/$name" | sha256sum --check --status
}
revision=fae50adab188126a5e7d2a1cefc3328cc18af482
fetch antlr-4.9.3.jar https://www.antlr.org/download/antlr-4.9.3-complete.jar afcd40946d3de4d81e28d7c88d467289e0587285d27adb172aecc5494a17df36
fetch VBALexer.g4 "https://raw.githubusercontent.com/rubberduck-vba/Rubberduck/$revision/Rubberduck.Parsing/Grammar/VBALexer.g4" a0a024411354a5b45bd5d7a830f525bbc067682ec8374864bc8c4059632d04e1
fetch VBAParser.g4 "https://raw.githubusercontent.com/rubberduck-vba/Rubberduck/$revision/Rubberduck.Parsing/Grammar/VBAParser.g4" 5b89ac87a044c48f512d1d56c8a669a463707341c3f0ecb77745c47af1231d25
# Inventor 2016 compiles iLogic rules against .NET Framework 4.5, not .NET 8: the rule is compiled against the 4.5 reference
# assemblies, so a method that only newer .NET has fails here as it fails in Inventor 2016.
fetch net45-ref-1.0.3.nupkg https://www.nuget.org/api/v2/package/Microsoft.NETFramework.ReferenceAssemblies.net45/1.0.3 23a9f94ea3e2cb88cd8341af75b811c6fb5cb82516fc696e95ed4620279128e3
net45="$cache/net45-ref-1.0.3"
if [[ ! -f $net45/mscorlib.dll ]]; then
  rm -rf "$net45.part"; mkdir -p "$net45.part"
  python3 - "$cache/net45-ref-1.0.3.nupkg" "$net45.part" <<'PY'
import sys, zipfile, os
z = zipfile.ZipFile(sys.argv[1])
for n in z.namelist():
    if n.startswith('build/.NETFramework/v4.5/') and n.endswith('.dll'):
        with open(os.path.join(sys.argv[2], os.path.basename(n)), 'wb') as f: f.write(z.read(n))
PY
  mv "$net45.part" "$net45"
fi
export NETFX45_REFS=$net45
work=$(mktemp -d "$TMPDIR/fixture-grammar.XXXXXX")
trap 'rm -rf "$work"' EXIT
# Cache compiler artifacts by all inputs, independently of the macro being checked.
key=$(cat "$cache/"*.g4 builders/ci/*.java builders/ci/grammar.sh | sha256sum | cut -d' ' -f1)
classes="$cache/classes-$key"
if [[ ! -d $classes ]]; then
  cp "$cache/"*.g4 builders/ci/*.java "$work/"
  # C# context hooks only; retain every grammar rule and semantic predicate.
  sed -i '/contextSuperClass = /d' "$work/"*.g4
  (cd "$work"; java -Xmx768m -Dfile.encoding=UTF-8 -jar "$cache/antlr-4.9.3.jar" -Dlanguage=Java VBALexer.g4 VBAParser.g4
    javac -J-Xmx768m -encoding UTF-8 -cp "$cache/antlr-4.9.3.jar" *.java)
  mkdir -p "$classes"
  cp "$work/"*.class "$classes/"
fi
# No argument: check the builder, the launcher and the optional drawings package; an argument checks that one file.
if [[ $# -gt 0 ]]; then files=("$1"); else files=(builders/dist/solidworks/FixtureBuilder.bas builders/dist/solidworks/FixtureLauncher.bas builders/dist/solidworks/FixtureDrawings.bas); fi
for f in "${files[@]}"; do
  # 300 s: one parse took 41 s on a quiet runner and passed 90 s on a busy one; the job's 60-minute limit still caps the step.
  timeout --kill-after=5s 300s java -Xmx768m -cp "$classes:$cache/antlr-4.9.3.jar" ParseVba "$f"
done
key=$(cat builders/ci/roslyn/* builders/ci/NuGet.Config | sha256sum | cut -d' ' -f1)
roslyn="$cache/roslyn-8.0.408-$key"
if [[ ! -d $roslyn ]]; then
  cp -r builders/ci/roslyn "$work/roslyn"
  cp builders/ci/NuGet.Config "$work/roslyn/"
  dotnet build "$work/roslyn/Compile.csproj" -o "$work/roslyn-out" --nologo --verbosity quiet -p:NuGetAudit=false -p:UseSharedCompilation=false
  mv "$work/roslyn-out" "$roslyn"
fi
dotnet "$roslyn/Compile.dll" "${2:-builders/dist/inventor/build_inventor.vb}"
# Smoke run: Main() of the same rule executes on .NET 8 against a stub Inventor, every FIXTURE_* variable unset.
dotnet "$roslyn/Compile.dll" --smoke "${2:-builders/dist/inventor/build_inventor.vb}"
# Inventor 2025: the same rule compiled the way its iLogic wraps it (class from Sub Main on, the Inventor namespace imported).
dotnet "$roslyn/Compile.dll" --ilogic2025 "${2:-builders/dist/inventor/build_inventor.vb}"

dotnet "$roslyn/Compile.dll" "${3:-builders/dist/solidedge/build_solidedge.ps1}"
dotnet "$roslyn/Compile.dll" "${4:-builders/solidedge/repro/build_repro.ps1}"
dotnet "$roslyn/Compile.dll" "${5:-builders/dist/solidedge/FixtureBuilder-SolidEdge.vb}"
