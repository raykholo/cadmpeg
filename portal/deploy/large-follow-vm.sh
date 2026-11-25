#!/bin/bash
# The large-file worker FOLLOWS the portal VM's tool versions; it never runs ahead of them.
# fixture-check refuses to run when its solidcraft-cli or cadmpeg differs from the VM's, and the
# VM's own updater lags a new release by up to an hour, so "latest" on the worker is a race.
# This reads the VM's versions from the portal's checker list API (pairs.versions) and installs
# exactly those:
#   large-follow-vm.sh [--dry-run] cli       solidcraft-cli: solidcraft-cli-update.sh --version X.Y.Z
#   large-follow-vm.sh [--dry-run] cadmpeg   cadmpeg: cadmpeg-update.sh CANDIDATE, where CANDIDATE is
#                                            the first binary whose `--version` first line equals the
#                                            VM's (the staged candidate, then kept cadmpeg-* copies)
# cadmpeg is built from source, so a version no local copy has is reported, not downloaded: stage a
# build of the VM's commit as the candidate. --dry-run prints what would run and changes nothing.
# Environment: FIXTURE_CHECK_URL and FIXTURE_LARGE_CHECK_TOKEN_FILE (the worker's env, never printed);
# SC_BIN_DIR / CADMPEG_BIN_DIR / STATE_DIRECTORY as for the updaters; FOLLOW_LIST_JSON (a file, for
# tests) replaces the API call.
set -euo pipefail
HERE=$(cd -- "$(dirname -- "$0")" && pwd)
dry=0
[[ ${1:-} == --dry-run ]] && { dry=1; shift; }
what=${1:-}
[[ $# == 1 && ( $what == cli || $what == cadmpeg ) ]] || { echo 'usage: large-follow-vm.sh [--dry-run] cli|cadmpeg' >&2; exit 2; }

# Swap only while no check is running: take the check's own lock (the one fixtures-once holds) and
# keep it on fd 8 across the exec. A held lock means a check is running; the next timer run retries.
take_lock() {
	local lock=${FOLLOW_LOCK:-${XDG_RUNTIME_DIR:-/run/user/$(id -u)}/fixtures-large-check/lock}
	mkdir -p -- "$(dirname -- "$lock")"
	exec 8>>"$lock"
	flock -n 8 || { echo 'follow: large check running; will follow after it'; exit 0; }
}
if [[ -n ${FOLLOW_LIST_JSON:-} ]]; then
	list=$(cat "$FOLLOW_LIST_JSON")
else
	: "${FIXTURE_CHECK_URL:?FIXTURE_CHECK_URL is not set}" "${FIXTURE_LARGE_CHECK_TOKEN_FILE:?FIXTURE_LARGE_CHECK_TOKEN_FILE is not set}"
	[[ -r $FIXTURE_LARGE_CHECK_TOKEN_FILE ]] || { echo 'follow: the token file is missing or unreadable' >&2; exit 1; }
	# The token goes through a header file descriptor, never argv.
	list=$(curl -fsS -m 60 -H @<(printf 'Authorization: Bearer %s\n' "$(cat "$FIXTURE_LARGE_CHECK_TOKEN_FILE")") \
		"$FIXTURE_CHECK_URL/api/check/pairs?status=large") || { echo 'follow: the portal list API did not answer' >&2; exit 1; }
fi

if [[ $what == cli ]]; then
	line=$(jq -r '.versions.solidcraft_cli // ""' <<<"$list")
	[[ $line =~ ^solidcraft-cli\ ([0-9]+\.[0-9]+\.[0-9]+)$ ]] || { echo "follow: the VM reports no usable solidcraft-cli version ('$line')" >&2; exit 1; }
	ver=${BASH_REMATCH[1]}
	echo "follow: VM solidcraft-cli $ver"
	if ((dry)); then
		BIN=${SC_BIN_DIR:-/opt/fixture-portal/bin}
		cur=$("$BIN/solidcraft-cli" --version 2>/dev/null | awk 'NR == 1 { print $2 }') || cur=none
		if [[ $cur == "$ver" ]]; then echo "dry-run: local $cur already matches; nothing to do"
		elif [[ -x $BIN/solidcraft-cli.$ver ]]; then echo "dry-run: would switch local $cur to the kept copy solidcraft-cli.$ver"
		else echo "dry-run: would download release v$ver and install it (local is $cur)"; fi
		exit 0
	fi
	take_lock
	exec /bin/bash "$HERE/solidcraft-cli-update.sh" --version "$ver"
fi

vm=$(jq -r '.versions.cadmpeg // ""' <<<"$list")
rev=$(jq -r '.versions.cadmpeg_rev // ""' <<<"$list")
[[ -n $vm ]] || { echo 'follow: the VM reports no cadmpeg version' >&2; exit 1; }
echo "follow: VM $vm${rev:+ (commit $rev)}"
BIN=${CADMPEG_BIN_DIR:-/opt/fixture-portal/bin}
STATE=${STATE_DIRECTORY:-/var/lib/cadmpeg-update}
first() { timeout -k 5 10 "$1" --version 2>/dev/null | head -1 || true; }
if [[ -x $BIN/cadmpeg && $(first "$BIN/cadmpeg") == "$vm" ]]; then
	echo "follow: local cadmpeg already matches ($vm)"
	rm -f "$STATE/recheck"
	exit 0
fi
cand=
for c in "$STATE/candidate" "$BIN"/cadmpeg-*; do
	[[ -f $c && -x $c ]] || continue
	if [[ $(first "$c") == "$vm" ]]; then cand=$c; break; fi
done
if [[ -z $cand ]]; then
	echo "follow: no local cadmpeg reports '$vm'; stage a build of ${rev:-the VM commit} as $STATE/candidate (not installing a different version)" >&2
	exit 1
fi
if ((dry)); then echo "dry-run: would run cadmpeg-update.sh $cand"; exit 0; fi
take_lock
exec /bin/bash "$HERE/cadmpeg-update.sh" "$cand"
