#!/bin/bash
# Install only after the portal's exact cadmpeg argument forms pass in scratch:
# cadmpeg --version
# cadmpeg check input.{ext}
# cadmpeg convert input.{ext} -o out.step
# cadmpeg dump input.sldprt -o dump.json --limits service
# cadmpeg measure --json input.sldprt --limits service
# cadmpeg inspect --json INPUT
# cadmpeg convert INPUT -o preview.step
# cadmpeg check --json INPUT
# cadmpeg convert INPUT -o measure.step
# cadmpeg convert INPUT.step -o measure.step --to step:ap214
# cadmpeg measure --json --limits service INPUT
# INPUT is an absolute path for intake inspect and a scratch-relative name for the worker.
# commands.json is the executable list; check-commands.py guards it against Rust source drift.
set -euo pipefail
HERE=$(cd -- "$(dirname -- "$0")" && pwd)
BIN=${CADMPEG_BIN_DIR:-/opt/fixture-portal/bin}
STATE=${STATE_DIRECTORY:-/var/lib/cadmpeg-update}
REFS=${CADMPEG_REF_DIR:-$STATE/refs}
SMOKE=${CADMPEG_SMOKE_DIR:-$HERE/cadmpeg-smoke}
export CADMPEG_TIMEOUT=${CADMPEG_TIMEOUT:-300}
mkdir -p "$STATE"
STATE=$(realpath -- "$STATE")
exec 9>"$STATE/lock"
flock -n 9 || { echo 'another cadmpeg update is running' >&2; exit 1; }
candidate=unknown
say() { printf '%s %s\n' "$(date -u +%FT%TZ)" "$*" >"$STATE/status"; echo "$*"; }
refuse() { say "refused $candidate: $*"; exit 1; }
trap 'refuse "updater failed at line $LINENO"' ERR
mode=compare
if [[ ${1:-} == --write-baseline ]]; then mode=write; shift; fi
[[ $# == 1 ]] || refuse 'usage: cadmpeg-update.sh [--write-baseline] CANDIDATE_BINARY'
source_binary=$(realpath -- "$1")
[[ -f $source_binary && -x $source_binary ]] || refuse 'candidate is not executable'
work=$(mktemp -d "$STATE/work.XXXXXX")
trap 'rm -rf "$work"' EXIT
# Test a private copy, then install that same copy; the caller may rebuild the source meanwhile.
install -m 755 "$source_binary" "$work/cadmpeg"
if ! version=$(cd "$work" && HOME="$work" TMPDIR="$work" timeout -k 5 10 "$work/cadmpeg" --version 2>"$work/version.err"); then
    refuse 'candidate --version failed or timed out'
fi
[[ ! -s $work/version.err ]] || {
    if grep -qiE 'unexpected argument|Usage:' "$work/version.err"; then refuse 'candidate --version usage error'; fi
}
version=${version%%$'\n'*}
[[ $version =~ ^cadmpeg\ ([a-zA-Z0-9.+_-]+)(\ .*)?$ ]] || refuse 'invalid candidate version'
candidate=${BASH_REMATCH[1]}
# The commit the candidate was built from, from CANDIDATE.rev (7-40 hex digits) written by whoever staged it. A release
# binary's --version names no commit, and the portal's public check builds cadmpeg at the commit it reads from the
# installed note's "at <commit>" (pairs.rs build_rev); without it that check stops with "version mismatch".
rev=
if [[ -f $source_binary.rev ]]; then
    rev=$(tr -d '[:space:]' <"$source_binary.rev")
    [[ $rev =~ ^[0-9a-fA-F]{7,40}$ ]] || refuse 'candidate .rev is not a 7-40 digit hex commit'
    rev=${rev,,}
fi
if ! result=$(python3 "$SMOKE/run.py" "$mode" "$work/cadmpeg" "$REFS" "$SMOKE" "$work/results" 2>&1); then
    refuse "$result"
fi
if [[ $mode == write ]]; then
    say "baseline recorded from $candidate; no binary installed${result:+; $result}"
    exit 0
fi
mkdir -p "$BIN"
old=none
if [[ -e $BIN/cadmpeg ]]; then
    old=$(timeout -k 5 10 "$BIN/cadmpeg" --version 2>/dev/null | awk 'NR == 1 {print $2}') || old=unknown
    [[ $old =~ ^[a-zA-Z0-9.+_-]+$ ]] || old=unknown
    # Never overwrite an earlier backup with a different build of the same version.
    backup="$BIN/cadmpeg-$old"
    if [[ -e $backup ]] && ! cmp -s "$BIN/cadmpeg" "$backup"; then
        backup="$backup-$(sha256sum "$BIN/cadmpeg" | cut -c1-12)"
    fi
    [[ -e $backup ]] || cp -p -- "$BIN/cadmpeg" "$backup"
fi
staged=$(mktemp "$BIN/.cadmpeg.XXXXXX")
trap 'rm -rf "$work"; rm -f "${staged:-}" "${note:-}"' EXIT
install -m 755 "$work/cadmpeg" "$staged"
note=$(mktemp "$BIN/.cadmpeg.VERSION.XXXXXX")
printf '%s%s; sha256 %s; portal reference commands match%s; installed by cadmpeg-update; previous %s\n' \
    "$version" "${rev:+ at $rev (from CANDIDATE.rev)}" "$(sha256sum "$work/cadmpeg" | cut -d' ' -f1)" "${result:+ ($result)}" "$old" >"$note"
chmod 644 "$note"
mv -f -- "$staged" "$BIN/cadmpeg"
mv -f -- "$note" "$BIN/cadmpeg.VERSION"
touch "$STATE/recheck"
say "installed $candidate (was $old)"
