#!/bin/bash
# Only portal wake shapes reach the fixtures lead. Canaries resolve the target quietly.
set -euo pipefail

line=${1:?usage: intercom-wake.sh LINE}
intercom='^intercom: [A-Za-z0-9_-]+ sent a message \(thread [0-9]+\)$'
upload='^upload: [A-Za-z0-9_-]+ sent [a-z]+(-[0-9]{4})?:[A-Z][0-9]{2}[a-z] \(upload [0-9]+\)$'
batch='^upload: [A-Za-z0-9_-]+ sent a batch of [0-9]+ files \(batch [0-9]+\)$'
canary='^canary: [0-9]{1,12}$'
[[ $line =~ $intercom || $line =~ $upload || $line =~ $batch || $line =~ $canary ]] || {
    echo 'validation: refused wake shape' >&2; exit 2;
}

session=${FIXTURES_AGENT_SESSION:-fixtures lead}
msg_cli=${MSG_CLI:-$HOME/.local/bin/msg-cli}
state_dir=${FIXTURES_STATE_DIR:-$HOME/.local/state/fixture-portal}
if [[ $line =~ $canary ]]; then
    mkdir -p "$state_dir"
    time=${line#canary: }
    printf '%s\n' "$time" >"$state_dir/canary-validated"
    command -v "$msg_cli" >/dev/null || { echo 'preflight: the messaging CLI is missing' >&2; exit 1; }
    # Uses the messaging CLI's own resolver on this host and its peers; sends no message.
    "$msg_cli" say --exists "$session" >/dev/null 2>&1 || {
        echo "preflight: the fixtures lead session can't be reached" >&2; exit 1;
    }
    printf '%s\n' "$time" >"$state_dir/canary-delivered"
else
    if error=$(WAKE_FROM_NAME=fixtures-intercom "$msg_cli" say "$session" "$line" 2>&1); then
        exit 0
    else
        rc=$?
        # Preserve the last error while removing any echoed wake metadata or handle.
        handle=${line#*: }
        handle=${handle%% *}
        error=${error//"$line"/[wake line]}
        error=${error//"$handle"/[handle]}
        error=${error##*$'\n'}
        error=${error:0:500}
        echo "delivery: msg-cli say failed (exit $rc)${error:+: $error}" >&2
        exit "$rc"
    fi
fi
