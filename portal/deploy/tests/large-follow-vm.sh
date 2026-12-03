#!/bin/bash
# Offline tests for large-follow-vm.sh and solidcraft-cli-update.sh --version (no network, no VM).
set -euo pipefail
HERE=$(cd -- "$(dirname -- "$0")/.." && pwd)
T=$(mktemp -d); trap 'rm -rf "$T"' EXIT
fail() { echo "FAIL: $*" >&2; exit 1; }
mkbin() { printf '#!/bin/sh\necho "%s"\n' "$2" >"$1"; chmod +x "$1"; }   # a fake CLI printing a version line
list() { printf '{"versions":{"cadmpeg":"cadmpeg 0.6.12","cadmpeg_rev":"f25e81dd66fc","solidcraft_cli":"solidcraft-cli %s"}}' "$1" >"$T/list.json"; }
export FOLLOW_LOCK=$T/check-lock SC_SMOKE_DIR=$HERE/cli-smoke FOLLOW_LIST_JSON=$T/list.json SC_BIN_DIR=$T/bin CADMPEG_BIN_DIR=$T/bin STATE_DIRECTORY=$T/state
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
# A 0.53+ release lives in releases/<version>/ with the solidcraft program beside its launcher; the kept
# copy is a symlink into it. Switching to it keeps the launcher next to its program, and the version it
# leaves is kept again.
mkdir -p "$T/bin/releases/0.54.1"
printf '#!/bin/sh\nd=$(dirname "$(readlink -f "$0")")\n[ -x "$d/solidcraft" ] || { echo "SolidCraft is not beside this program" >&2; exit 1; }\necho "solidcraft-cli 0.54.1"\n' >"$T/bin/releases/0.54.1/solidcraft-cli"
printf '#!/bin/sh\n' >"$T/bin/releases/0.54.1/solidcraft"
chmod +x "$T/bin/releases/0.54.1/solidcraft-cli" "$T/bin/releases/0.54.1/solidcraft"
ln -s releases/0.54.1/solidcraft-cli "$T/bin/solidcraft-cli.0.54.1"
list 0.54.1
"$HERE/large-follow-vm.sh" cli >/dev/null
[[ $("$T/bin/solidcraft-cli" --version) == "solidcraft-cli 0.54.1" ]] || fail 'the launcher did not find its program after the switch'
[[ $(readlink "$T/bin/solidcraft-cli") == releases/0.54.1/solidcraft-cli ]] || fail 'the current CLI is not a symlink into its release'
[[ $("$T/bin/solidcraft-cli.0.49.0" --version) == "solidcraft-cli 0.49.0" ]] || fail 'lost the single-file version it left'
list 0.49.0
"$HERE/large-follow-vm.sh" cli >/dev/null
[[ $("$T/bin/solidcraft-cli" --version) == "solidcraft-cli 0.49.0" ]] || fail 'did not switch back to the single-file CLI'
[[ $("$T/bin/solidcraft-cli.0.54.1" --version) == "solidcraft-cli 0.54.1" ]] || fail 'the kept 0.54.1 no longer starts'
# The updater refuses a bad version argument and extra arguments.
"$HERE/solidcraft-cli-update.sh" --version latest 2>/dev/null && fail 'accepted a bad version'
"$HERE/solidcraft-cli-update.sh" bogus 2>/dev/null && fail 'accepted a stray argument'
# cadmpeg: a version no local copy has is reported, never installed.
mkbin "$T/bin/cadmpeg" "cadmpeg 0.6.13"
out=$("$HERE/large-follow-vm.sh" --dry-run cadmpeg 2>&1) && fail 'cadmpeg: installed without a matching copy'
grep -q "no local cadmpeg reports 'cadmpeg 0.6.12'" <<<"$out" || fail "cadmpeg: $out"
mkbin "$T/bin/cadmpeg-0.6.12" "cadmpeg 0.6.12"
out=$("$HERE/large-follow-vm.sh" --dry-run cadmpeg); grep -q 'would run cadmpeg-update.sh .*cadmpeg-0.6.12' <<<"$out" || fail "cadmpeg copy: $out"

# Hostile or missing versions in the API reply are refused, nothing changes.
before=$("$T/bin/solidcraft-cli" --version)
for bad in 'solidcraft-cli 0.49.0/../x' $'solidcraft-cli 0.49.0\nx' 'solidcraft-cli latest' ''; do
	jq -n --arg v "$bad" '{versions:{solidcraft_cli:$v}}' >"$T/list.json"
	"$HERE/large-follow-vm.sh" cli 2>/dev/null && fail "accepted version '$bad'"
done
echo '{"versions":{}}' >"$T/list.json"; "$HERE/large-follow-vm.sh" cli 2>/dev/null && fail 'accepted a missing solidcraft_cli'
echo 'not json' >"$T/list.json"; "$HERE/large-follow-vm.sh" cli 2>/dev/null && fail 'accepted garbled JSON'
for bad in '0.49.0/../x' $'0.49.0\nx'; do
	"$HERE/solidcraft-cli-update.sh" --version "$bad" 2>/dev/null && fail 'updater accepted a hostile version'
done
[[ $("$T/bin/solidcraft-cli" --version) == "$before" ]] || fail 'a refused version changed the CLI'

# A missing token file is a clear failure.
out=$(env -u FOLLOW_LIST_JSON FIXTURE_CHECK_URL=http://127.0.0.1:9 FIXTURE_LARGE_CHECK_TOKEN_FILE=$T/none "$HERE/large-follow-vm.sh" cli 2>&1) && fail 'ran without a token file'
grep -q 'token file is missing' <<<"$out" || fail "token: $out"

# The check's lock held: skip with exit 0 and change nothing.
list 0.48.1
flock "$FOLLOW_LOCK" sleep 4 & sleep 1
out=$("$HERE/large-follow-vm.sh" cli) || fail 'a held lock must exit 0'
grep -q 'large check running; will follow after it' <<<"$out" || fail "lock: $out"
[[ $("$T/bin/solidcraft-cli" --version) == "$before" ]] || fail 'swapped under a running check'
wait

# Target mode fails (exit 1) where the bare VM mode exits 0. curl is stubbed to serve $RELEASE.
mkdir "$T/stub"; cat >"$T/stub/curl" <<'STUB'
#!/bin/bash
while [[ $# -gt 0 ]]; do [[ $1 == -o ]] && { out=$2; shift; }; [[ $1 == -D ]] && { : >"$2"; shift; }; shift; done
cp "$RELEASE" "$out"; printf '200'
STUB
chmod +x "$T/stub/curl"
export PATH=$T/stub:$PATH
rm -f "$T/bin/solidcraft-cli.0.48.1"      # no kept copy: the updater must ask the API
rel() { printf '{"tag_name":"v%s","draft":false,"prerelease":%s,"assets":%s}' "$1" "$2" "$3" >"$T/rel.json"; }
export RELEASE=$T/rel.json
UPD=$HERE/solidcraft-cli-update.sh
rel 0.48.1 true '[]';  "$UPD" --version 0.48.1 >/dev/null && fail 'target: prerelease exited 0'
rel 0.48.1 false '[]'; "$UPD" --version 0.48.1 >/dev/null && fail 'target: missing assets exited 0'
key="v0.48.1 $(sha256sum "$HERE/cli-smoke/baseline.json" | cut -d' ' -f1)"
echo "$key" >"$T/state/rejected"
"$UPD" --version 0.48.1 >/dev/null && fail 'target: stale rejected exited 0'
rm -f "$T/state/rejected"
# Bare runs keep their behaviour: skip with exit 0, no flag.
rel 0.50.0 true '[]';  "$UPD" >/dev/null || fail 'bare: prerelease must exit 0'
rel 0.50.0 false '[]'; "$UPD" >/dev/null || fail 'bare: missing assets must exit 0'
echo "v0.50.0 $(sha256sum "$HERE/cli-smoke/baseline.json" | cut -d' ' -f1)" >"$T/state/rejected"
"$UPD" >/dev/null || fail 'bare: stale rejected must exit 0'
echo ok
