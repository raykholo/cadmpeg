#!/bin/bash
# Runs on aurora when the portal lives on its own tailnet (shared into the main one): the portal
# can't reach aurora, so aurora asks it for new intercom wake lines every 15 seconds and passes
# each to intercom-wake.sh. Lines only name a volunteer and a thread, never what they wrote.
#   intercom-wake-pull.sh          # loop (the systemd unit runs this)
#   intercom-wake-pull.sh --once   # one pass
# The admin page address (https://fixtures.<tailnet>.ts.net:8443/admin/<token>) is read from
# $FIXTURES_ADMIN_URL_FILE (default ~/.config/fixture-portal/admin-url, mode 600); it is never
# printed. The last line handed on is kept in ~/.local/state/fixture-portal/wake-last-id and only
# advances when the wake succeeded, so a failed one is tried again next pass.
set -uo pipefail

here=$(cd "$(dirname "$0")" && pwd)
url_file=${FIXTURES_ADMIN_URL_FILE:-$HOME/.config/fixture-portal/admin-url}
state_dir=${FIXTURES_STATE_DIR:-$HOME/.local/state/fixture-portal}
last_file=$state_dir/wake-last-id
every=${FIXTURES_WAKE_EVERY:-15}
shape='^(intercom: [A-Za-z0-9_-]+ sent a message \(thread [0-9]+\)|upload: [A-Za-z0-9_-]+ sent [a-z]+(-[0-9]{4})?:[A-Z][0-9]{2}[a-z] \(upload [0-9]+\))$'

log() { echo "intercom-wake-pull: $*" >&2; }

pass() {
	[[ -r $url_file ]] || { log "no admin URL file ($url_file)"; return 1; }
	local admin last json
	admin=$(head -n1 "$url_file" | tr -d '[:space:]')
	[[ $admin =~ ^https?://[^/]+/admin/[0-9a-f]{64}$ ]] || { log "the admin URL file doesn't hold an admin page address"; return 1; }
	mkdir -p "$state_dir"
	last=$(cat "$last_file" 2>/dev/null || echo 0)
	[[ $last =~ ^[0-9]+$ ]] || last=0
	# The address goes to curl on stdin, not the command line, so it never shows in ps.
	json=$(printf 'url = "%s/intercom/wakes?after=%s"\n' "$admin" "$last" | curl -fsS --max-time 20 -K -) || { log "couldn't reach the portal"; return 1; }
	# One "id<TAB>line" per wake, oldest first.
	local rows
	rows=$(printf '%s' "$json" | python3 -c 'import json, sys
for r in json.load(sys.stdin):
    print(str(int(r["id"])) + "\t" + str(r["line"]).replace("\n", " "))') || { log "the portal's answer wasn't a list of wakes"; return 1; }
	while IFS=$'\t' read -r id line; do
		[[ $id =~ ^[0-9]+$ ]] || continue
		if [[ ! $line =~ $shape ]]; then
			log "skipped wake $id: not the expected shape"
			echo "$id" >"$last_file"
			continue
		fi
		if "$here/intercom-wake.sh" "$line"; then
			echo "$id" >"$last_file"
		else
			log "wake $id didn't go through; will try again"
			stuck "$id"
			return 1
		fi
	done <<<"$rows"
}

# A wake that keeps failing is said out loud once (to ALERT_TO, default solidcraft), after 30
# minutes, so a broken path can't go quiet for days again.
stuck() {
	local id=$1 since_file=$state_dir/wake-stuck-since told_file=$state_dir/wake-stuck-told since
	if [[ $(cut -d' ' -f1 "$since_file" 2>/dev/null) != "$id" ]]; then echo "$id $(date +%s)" >"$since_file"; return; fi
	since=$(cut -d' ' -f2 "$since_file")
	(( $(date +%s) - since >= 1800 )) || return 0
	[[ $(cat "$told_file" 2>/dev/null) == "$id" ]] && return 0
	"${FLEET:-$HOME/.local/bin/fleet}" say "${ALERT_TO:-solidcraft}" "fixtures wake puller: wake $id has failed for 30 minutes; volunteer uploads and portal chat messages aren't reaching the fixtures lead. Check: journalctl --user -u fixtures-wake-pull.service" && echo "$id" >"$told_file"
}

if [[ ${1:-} == --once ]]; then
	pass
	exit
fi
while true; do
	pass
	sleep "$every"
done
