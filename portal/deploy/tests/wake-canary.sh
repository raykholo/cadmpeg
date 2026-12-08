#!/bin/bash
# Deterministic forced failures. All delivery, HTTP and SSH commands are stubs.
set -euo pipefail
here=$(cd "$(dirname "$0")/.." && pwd)
tmp=$(mktemp -d)
trap 'rm -rf "$tmp"' EXIT
mkdir -p "$tmp/bin"
export PATH="$tmp/bin:$PATH"
export MSG_CLI="$tmp/bin/msg-cli" SSH="$tmp/bin/ssh"
export CALLS="$tmp/calls" ALERTS="$tmp/alerts" RESPONSE="$tmp/response"
export FIXTURES_ADMIN_URL_FILE="$tmp/url" FIXTURES_NOW=2000000000
printf 'https://example.invalid/admin/%064d\n' 0 >"$tmp/url"
cat >"$MSG_CLI" <<'STUB'
#!/bin/bash
printf '%s\n' "$*" >>"$CALLS"
[[ $1 == say ]] || exit 2
if [[ $2 == --exists ]]; then exit "${PREFLIGHT_RC:-0}"; fi
if [[ $2 == solidcraft ]]; then
    [[ ${ALERT_RC:-0} == 0 ]] || exit "$ALERT_RC"
    printf '%s\n' "$3" >>"$ALERTS"
    exit 0
fi
if [[ ${DELIVERY_RC:-0} != 0 ]]; then
    printf 'forced delivery error for %s\n' "$3" >&2
fi
exit "${DELIVERY_RC:-0}"
STUB
cat >"$SSH" <<'STUB'
#!/bin/bash
[[ ${SSH_RC:-0} == 0 ]] || exit "$SSH_RC"
printf '%s\n' "$NEWEST"
STUB
cat >"$tmp/bin/curl" <<'STUB'
#!/bin/bash
cat >/dev/null
cat "$RESPONSE"
STUB
chmod +x "$tmp/bin/"*
reset_case() {
    export FIXTURES_STATE_DIR="$tmp/state-$1"
    mkdir -p "$FIXTURES_STATE_DIR"
    : >"$ALERTS"
    : >"$CALLS"
    export DELIVERY_RC=0 PREFLIGHT_RC=0 SSH_RC=0 ALERT_RC=0
}
count() { [[ $(wc -l <"$ALERTS") == "$1" ]]; }
check() { "$here/fixtures-canary-check.sh"; }
pull() { "$here/intercom-wake-pull.sh" --once; }
for kind in upload intercom; do
    reset_case "retry-$kind"
    export DELIVERY_RC=1
    if [[ $kind == upload ]]; then line='upload: test sent fusion:F01a (upload 1)';
    else line='intercom: test sent a message (thread 1)'; fi
    printf '[{"id":42,"line":"%s"}]\n' "$line" >"$RESPONSE"
    for attempt in 1 2 3; do if pull; then exit 1; fi; done
    count 0
    if pull; then exit 1; fi
    count 1
    if pull; then exit 1; fi
    count 1
    grep -q "wake 42 ($kind).*last error: delivery: msg-cli say failed (exit 1): forced delivery error for \[wake line\]" "$ALERTS"
    ! grep -q 'test sent' "$ALERTS"
    [[ ! -f $FIXTURES_STATE_DIR/wake-last-id ]]
    echo "PASS (a, $kind): five failed attempts, exactly one alert: $(cat "$ALERTS")"
    export DELIVERY_RC=0
    pull
    [[ $(cat "$FIXTURES_STATE_DIR/wake-last-id") == 42 ]]
    [[ ! -e $FIXTURES_STATE_DIR/wake-failures ]]
done

reset_case batch
line='upload: test sent a batch of 30 files (batch 1)'
printf '[{"id":44,"line":"%s"}]\n' "$line" >"$RESPONSE"
pull
[[ $(cat "$FIXTURES_STATE_DIR/wake-last-id") == 44 ]]
[[ $(cat "$CALLS") == "say fixtures lead $line" ]]
count 0
echo 'PASS: batch upload wake passes the puller and handler exactly once'

reset_case never-fetched
export NEWEST=1999999000
check; check
count 1
grep -q "the puller didn't fetch it" "$ALERTS"
echo "PASS (b): $(cat "$ALERTS")"

reset_case delivered
printf '[{"id":43,"line":"canary: %s"}]\n' "$NEWEST" >"$RESPONSE"
pull
for step in fetched validated delivered; do
    [[ $(cat "$FIXTURES_STATE_DIR/canary-$step") == "$NEWEST" ]]
done
check
count 0
[[ $(cat "$CALLS") == 'say --exists fixtures lead' ]]
echo 'PASS (c): real pull and handler wrote all three stamps; no alert and no session message'

reset_case unreachable
export PREFLIGHT_RC=1
if pull; then exit 1; fi
[[ $(cat "$FIXTURES_STATE_DIR/canary-validated") == "$NEWEST" ]]
[[ ! -e $FIXTURES_STATE_DIR/canary-delivered ]]
check; check
count 1
grep -q "the fixtures lead session can't be reached" "$ALERTS"
echo "PASS (d): $(cat "$ALERTS")"

reset_case timer
export NEWEST=1999995000
check; check
count 1
grep -q "the VM didn't create a canary (timer)" "$ALERTS"
echo 'PASS: stale VM canary alerts once about the timer'

reset_case validation
export NEWEST=1999999000
printf '%s\n' "$NEWEST" >"$FIXTURES_STATE_DIR/canary-fetched"
check
count 1
grep -q 'intercom-wake.sh refused the line' "$ALERTS"
echo 'PASS: fetched but unvalidated names the validation step'

reset_case grace
export NEWEST=1999999999
check
count 0
echo 'PASS: new canary has 15 minutes to finish'

reset_case shape
for line in 'canary: 123 extra' 'canary: -1' 'canary: 1234567890123' 'unrelated'; do
    if "$here/intercom-wake.sh" "$line" 2>/dev/null; then exit 1; fi
done
[[ ! -s $CALLS ]]
echo 'PASS: malformed canaries never call the messaging CLI'

reset_case ssh-outage
export SSH_RC=1
if check; then exit 1; fi
if check; then exit 1; fi
count 1
grep -q "can't read the VM canary status" "$ALERTS"
echo 'PASS: VM status failures alert once per outage'

reset_case failed-alert
export NEWEST=1999999000 ALERT_RC=1
if check; then exit 1; fi
[[ ! -e $FIXTURES_STATE_DIR/canary-alerted-$NEWEST ]]
export ALERT_RC=0
check; check
count 1
echo 'PASS: failed alert delivery retries without marking the canary alerted'
