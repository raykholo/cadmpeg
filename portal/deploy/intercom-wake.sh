#!/bin/bash
# FH_WAKE_CMD for the portal: wakes the Claude session that answers the intercom by pushing one
# line onto its cross-session socket. The line only names the volunteer and thread; the session
# then reads the thread with `fixture-portal intercom show`.
#   intercom-wake.sh "intercom: CamVPro sent a message (thread 3)"
# Exit 1 (the portal then queues the line) if the session isn't running or the push fails.
set -euo pipefail

line=${1:?usage: intercom-wake.sh LINE}
# Only the shape the portal sends, so nothing else can be pushed through here.
intercom='^intercom: [A-Za-z0-9_-]+ sent a message \(thread [0-9]+\)$'
upload='^upload: [A-Za-z0-9_-]+ sent [a-z]+(-[0-9]{4})?:[A-Z][0-9]{2}[a-z] \(upload [0-9]+\)$'
[[ $line =~ $intercom || $line =~ $upload ]] || exit 2

session=${FIXTURES_AGENT_SESSION:-solidcraft parts}
push=${WAKE_PUSH:-$HOME/.local/share/sc-watch/vendor/wake-push.mjs}

# `aurora-fleet-account.sh status` rows: NAME (may have spaces) ACCT RC PID LIVE BRIDGE POINTERS.
pid=$(aurora-fleet-account.sh status 2>/dev/null | awk -v n="$session" '
	NF >= 7 { name = $1; for (i = 2; i <= NF - 6; i++) name = name " " $i; if (name == n) print $(NF - 3) }')
[[ $pid =~ ^[0-9]+$ ]] || exit 1
sock=/run/user/$(id -u)/cc-socks/$pid.sock
[[ -S $sock ]] || exit 1

WAKE_FROM_NAME=fixtures-intercom exec node "$push" --to "uds:$sock" "$line"
