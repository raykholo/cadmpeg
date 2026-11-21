#!/usr/bin/env bash
# Single-command local entry point; requires Docker, no host CAD/.NET/Java/Rust.
set -euo pipefail
cd "$(dirname "$0")/../.."
gate=${1:-proof}
shift || true
case "$gate" in grammar|libreoffice|proof) ;; *) echo 'Usage: builders/ci/run.sh [grammar|libreoffice|proof] [gate arguments...]' >&2; exit 2;; esac
: "${TMPDIR:=/tmp}"
mkdir -p "$TMPDIR"
: "${BUILDERS_CI_CACHE:=$TMPDIR/fixture-compile-cache}"
mkdir -p "$BUILDERS_CI_CACHE"
export TMPDIR BUILDERS_CI_CACHE
docker build --platform linux/amd64 -t fixture-builder-compile:8.0.408-lo7.4.7 -f builders/ci/Dockerfile builders/ci
# Mount at the same absolute paths so optional input paths work unchanged.
docker run --rm --platform linux/amd64 \
  -v "$PWD:$PWD:ro" -w "$PWD" \
  -v "$TMPDIR:$TMPDIR" -e TMPDIR \
  -v "$BUILDERS_CI_CACHE:$BUILDERS_CI_CACHE" -e BUILDERS_CI_CACHE \
  fixture-builder-compile:8.0.408-lo7.4.7 bash "builders/ci/$gate.sh" "$@"
