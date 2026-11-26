#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")/../.."
[[ $(soffice --version) == 'LibreOffice 7.4.7.2 40(Build:2)' ]] || { echo 'Requires pinned LibreOffice 7.4.7.2 (Debian 4:7.4.7-1+deb12u7)' >&2; exit 1; }
# A compiler dialog, stalled UNO call, or crashed office must fail closed.
if [[ $# -gt 0 ]]; then files=("$1"); else files=(builders/dist/solidworks/FixtureBuilder.bas builders/dist/solidworks/FixtureLauncher.bas builders/dist/solidworks/FixtureDrawings.bas); fi
for f in "${files[@]}"; do
  timeout --kill-after=5s 200s /usr/bin/python3 builders/ci/libreoffice.py "$f"
done
