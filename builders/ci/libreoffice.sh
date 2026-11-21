#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")/../.."
[[ $(soffice --version) == 'LibreOffice 7.4.7.2 40(Build:2)' ]] || { echo 'Requires pinned LibreOffice 7.4.7.2 (Debian 4:7.4.7-1+deb12u7)' >&2; exit 1; }
# A compiler dialog, stalled UNO call, or crashed office must fail closed.
timeout --kill-after=5s 60s /usr/bin/python3 builders/ci/libreoffice.py "${1:-builders/dist/solidworks/FixtureBuilder.bas}"
