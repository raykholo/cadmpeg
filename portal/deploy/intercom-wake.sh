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

session=${FIXTURES_AGENT_SESSION:-fixtures lead}

# fleet say finds the session on either host and account and delivers it as a cross-session message.
# (A socket lookup by pid used to stand here; it stopped matching on 2026-11-15 and every wake after
# that failed silently for four days.)
WAKE_FROM_NAME=fixtures-intercom exec "${FLEET:-$HOME/.local/bin/fleet}" say "$session" "$line"
