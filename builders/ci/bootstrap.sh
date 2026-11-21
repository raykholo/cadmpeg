#!/usr/bin/env bash
# Debian 12 amd64, root. Frozen signed Debian metadata pins all transitive packages.
set -euo pipefail
: "${TMPDIR:=/tmp}"
: "${BUILDERS_CI_CACHE:=$PWD/.cache/builders-compile}"
mkdir -p "$TMPDIR" "$BUILDERS_CI_CACHE/debs/partial"
sources="$TMPDIR/builders-ci.sources.list"
printf '%s\n' 'deb [check-valid-until=no] https://snapshot.debian.org/archive/debian/20250326T000000Z bookworm main' > "$sources"
apt_options=(-o "Dir::Etc::sourcelist=$sources" -o Dir::Etc::sourceparts=- -o APT::Get::List-Cleanup=0)
apt-get "${apt_options[@]}" update -qq
if [[ ${1:-all} == node ]]; then
  apt-get "${apt_options[@]}" install -y --no-install-recommends nodejs=18.19.0+dfsg-6~deb12u2
  exit
fi
# Keep downloads for actions/cache; apt verifies hashes against the signed snapshot.
apt-get "${apt_options[@]}" -o "Dir::Cache::archives=$(realpath "$BUILDERS_CI_CACHE/debs")" \
  -o Binary::apt::APT::Keep-Downloaded-Packages=true install -y --no-install-recommends \
  openjdk-17-jdk-headless=17.0.14+7-1~deb12u1 python3=3.11.2-1+b1 \
  python3-uno=4:7.4.7-1+deb12u7 libreoffice-writer=4:7.4.7-1+deb12u7 \
  nodejs=18.19.0+dfsg-6~deb12u2
