#!/bin/bash
# changed.sh <area> <extended-regex of relevant paths>
# Decides whether a CI job has work to do, so cheap no-op jobs still report success (the merge
# scripts wait for every check) without installing toolchains. Prints "run=true|false" to
# $GITHUB_OUTPUT. Pushes (main) always run; pull requests run when a changed file matches the
# regex or a workflow/CI script changed. Any doubt (no base, diff fails) runs the job.
area="$1"; re="$2"
out="${GITHUB_OUTPUT:-/dev/stdout}"
run() { echo "run=$1" >> "$out"; exit 0; }
[ "${EVENT_NAME:-}" = "pull_request" ] || { echo "$area: not a pull request, running"; run true; }
base="${BASE_REF:-main}"
git -c http.extraHeader="Authorization: token ${CI_TOKEN:-}" fetch -q --depth 200 \
  "${SERVER_URL}/${REPO}.git" "+refs/heads/${base}:refs/remotes/ci/base" 2>/dev/null \
  || { echo "$area: cannot fetch base, running"; run true; }
files=$(git diff --name-only refs/remotes/ci/base...HEAD 2>/dev/null) \
  || files=$(git diff --name-only refs/remotes/ci/base HEAD 2>/dev/null) \
  || { echo "$area: cannot diff, running"; run true; }
[ -n "$files" ] || { echo "$area: empty diff, running"; run true; }
if echo "$files" | grep -Eq "^(\.forgejo/|\.github/)|$re"; then
  echo "$area: relevant changes, running"; run true
fi
echo "skipped: no $area changes"; run false
