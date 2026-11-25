#!/bin/bash
# Offline tests for large-follow-vm.sh and solidcraft-cli-update.sh --version (no network, no VM).
set -euo pipefail
HERE=$(cd -- "$(dirname -- "$0")/.." && pwd)
T=$(mktemp -d); trap 'rm -rf "$T"' EXIT
fail() { echo "FAIL: $*" >&2; exit 1; }
mkbin() { printf '#!/bin/sh\necho "%s"\n' "$2" >"$1"; chmod +x "$1"; }   # a fake CLI printing a version line
list() { printf '{"versions":{"cadmpeg":"cadmpeg 0.6.12","cadmpeg_rev":"f25e81dd66fc","solidcraft_cli":"solidcraft-cli %s"}}' "$1" >"$T/list.json"; }
export FOLLOW_LIST_JSON=$T/list.json SC_BIN_DIR=$T/bin CADMPEG_BIN_DIR=$T/bin STATE_DIRECTORY=$T/state
mkdir -p "$T/bin" "$T/state"
mkbin "$T/bin/solidcraft-cli" "solidcraft-cli 0.49.0"
mkbin "$T/bin/solidcraft-cli.0.48.1" "solidcraft-cli 0.48.1"

# Local ahead of the VM, kept copy exists: dry-run says switch, the real run switches back.
list 0.48.1
out=$("$HERE/large-follow-vm.sh" --dry-run cli); grep -q 'kept copy solidcraft-cli.0.48.1' <<<"$out" || fail "dry-run: $out"
"$HERE/large-follow-vm.sh" cli >/dev/null
[[ $("$T/bin/solidcraft-cli" --version) == "solidcraft-cli 0.48.1" ]] || fail 'did not follow the VM down'
[[ -x $T/bin/solidcraft-cli.0.49.0 ]] || fail 'did not keep the version it left'
# Already matching: nothing to do.
out=$("$HERE/large-follow-vm.sh" cli); grep -q 'up to date' <<<"$out" || fail "match: $out"
# Forward again from the kept copy.
list 0.49.0
"$HERE/large-follow-vm.sh" cli >/dev/null
[[ $("$T/bin/solidcraft-cli" --version) == "solidcraft-cli 0.49.0" ]] || fail 'did not follow the VM up'
# The updater refuses a bad version argument and extra arguments.
"$HERE/solidcraft-cli-update.sh" --version latest 2>/dev/null && fail 'accepted a bad version'
"$HERE/solidcraft-cli-update.sh" bogus 2>/dev/null && fail 'accepted a stray argument'
# cadmpeg: a version no local copy has is reported, never installed.
mkbin "$T/bin/cadmpeg" "cadmpeg 0.6.13"
out=$("$HERE/large-follow-vm.sh" --dry-run cadmpeg 2>&1) && fail 'cadmpeg: installed without a matching copy'
grep -q "no local cadmpeg reports 'cadmpeg 0.6.12'" <<<"$out" || fail "cadmpeg: $out"
mkbin "$T/bin/cadmpeg-0.6.12" "cadmpeg 0.6.12"
out=$("$HERE/large-follow-vm.sh" --dry-run cadmpeg); grep -q 'would run cadmpeg-update.sh .*cadmpeg-0.6.12' <<<"$out" || fail "cadmpeg copy: $out"
echo ok
