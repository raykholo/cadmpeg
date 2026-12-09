#!/bin/bash
# Session-host check, independent of the wake puller. No volunteer data is read.
set -euo pipefail
state_dir=${FIXTURES_STATE_DIR:-$HOME/.local/state/fixture-portal}
msg_cli=${MSG_CLI:-$HOME/.local/bin/msg-cli}
mkdir -p "$state_dir"
exec 9>"$state_dir/canary-check.lock"
flock -n 9 || exit 0
now=${FIXTURES_NOW:-$(date +%s)}

alert() {
    local id=$1 step=$2
    [[ -e $state_dir/canary-alerted-$id ]] && return 0
    "$msg_cli" say "${ALERT_TO:-solidcraft}" "fixtures canary $id: $step. Check VM fixture-portal-canary.timer and session-host fixtures-wake-pull.service; stamps: $state_dir/canary-*"
    touch "$state_dir/canary-alerted-$id"
}

# Fixed command, no admin token needed. sudo uses the same data directory as the VM unit.
if ! newest=$("${SSH:-ssh}" -o BatchMode=yes -o ConnectTimeout=10 fixtures-vm \
    'sudo -n -u fixtures env FH_DATA=/var/lib/fixture-portal /opt/fixture-portal/current/fixture-portal canary-status'); then
    alert status "can't read the VM canary status (SSH or portal CLI failed)"
    exit 1
fi
[[ $newest =~ ^[0-9]{1,12}$ ]] || { alert status 'invalid VM canary status'; exit 1; }
# A recovered status read allows another SSH outage to alert.
rm -f "$state_dir/canary-alerted-status"
if (( newest == 0 || now - newest > 4500 )); then
    alert "$newest" "the VM didn't create a canary (timer)"
    exit 0
fi
# Give the path 15 minutes to finish before diagnosing its first missing step.
(( now - newest >= 900 )) || exit 0
for step in fetched validated delivered; do
    stamp=$(cat "$state_dir/canary-$step" 2>/dev/null || true)
    if [[ $stamp != "$newest" ]]; then
        case $step in
            fetched) reason="the puller didn't fetch it (portal unreachable or puller down)" ;;
            validated) reason='intercom-wake.sh refused the line' ;;
            delivered) reason="the fixtures lead session can't be reached" ;;
        esac
        alert "$newest" "$reason"
        exit 0
    fi
done
