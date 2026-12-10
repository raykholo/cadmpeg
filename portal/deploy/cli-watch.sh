#!/bin/bash
# cli-watch.sh (fixtures-cli-watch.timer, on the session host): makes a stuck checker CLI loud.
#
# solidcraft-cli-update refuses a release that measures the reference files differently from
# cli-smoke/baseline.json, and keeps the current CLI. That is right, but it used to be silent:
# releases 0.31 to 0.44 were refused for two days and nobody knew. This script reads both
# updaters (the portal VM's and the session host's large-file worker's) and tells the fixtures channel:
#   - a refused release, with the version and the rows that differ, once per host and version;
#   - a CLI more than one minor version behind SolidCraft's latest release, once per host and
#     latest version. Not for a host whose updater is following a requested version (its status
#     says so): that one is behind on purpose.
# It changes nothing on either host. Alerts go through ALERT_CMD (default: $MSG_CLI say server-setup).
# cadmpeg-update refusals on both hosts are also reported once per candidate version.
set -uo pipefail

API=${SC_RELEASES_API:-https://api.github.com/repos/tangency-labs/solidcraft/releases/latest}
STATE=${STATE_DIRECTORY:-$HOME/.local/state/fixtures-cli-watch}
VM_HOST=${CLI_WATCH_VM:-fixtures-vm}
LARGE_BIN=${CLI_WATCH_LARGE_BIN:-$HOME/.local/lib/fixtures-large/solidcraft-cli}
LARGE_STATUS=${CLI_WATCH_LARGE_STATUS:-$HOME/.local/state/solidcraft-cli-update-large/status}
read -r -a ALERT <<<"${ALERT_CMD:-${MSG_CLI:-$HOME/.local/bin/msg-cli} say server-setup}"
mkdir -p "$STATE"

# Sends one alert per key; the key file remembers what was already said.
alert() {
	local key=$1 text=$2 file
	file="$STATE/sent"
	grep -qxF -- "$key" "$file" 2>/dev/null && return 0
	if "${ALERT[@]}" "$text"; then printf '%s\n' "$key" >>"$file"; fi
}

minor() { awk -F. '{ print $1 * 1000 + $2 }' <<<"$1"; }

latest=$(curl -sS -m 60 -H 'Accept: application/vnd.github+json' "$API" | jq -r '.tag_name // ""' 2>/dev/null)
latest=${latest#v}
[[ $latest =~ ^[0-9]+\.[0-9]+\.[0-9]+$ ]] || latest=""

check() {
	local host=$1 version=$2 status=$3 refused rows
	version=$(awk 'NR == 1 { print $2 }' <<<"$version")
	# A refusal reads "kept X: Y measures the reference files differently: row;row;..." (or
	# another "kept" reason). The rows are what to look at first.
	if [[ $status =~ kept\ ([0-9.]+):\ ([0-9]+\.[0-9]+\.[0-9]+)\ (.*)$ ]]; then
		refused=${BASH_REMATCH[2]}
		rows=$(sed -E 's/^[^:]*: //' <<<"${BASH_REMATCH[3]}" | tr ';' '\n' | head -3 | paste -sd ';' -)
		alert "refused $host $refused" "fixtures cli-watch: $host refused SolidCraft $refused and kept ${version:-its CLI}. First rows that differ: $rows. If the new numbers are right (check one by hand), regenerate portal/deploy/cli-smoke/baseline.json from that release."
	fi
	if [[ -n $latest && -n $version && $status != *"following the requested "* ]] && ((minor_latest - $(minor "$version") > 1)); then
		alert "behind $host $latest" "fixtures cli-watch: $host's solidcraft-cli is $version, more than one minor version behind SolidCraft's latest release $latest. Its updater says: $(cut -c1-160 <<<"${status:-nothing yet}")."
	fi
}

minor_latest=0
[[ -n $latest ]] && minor_latest=$(minor "$latest")

vm=$(ssh -o BatchMode=yes -o ConnectTimeout=15 "$VM_HOST" \
	'/opt/fixture-portal/bin/solidcraft-cli --version 2>/dev/null | head -1; echo ---; sudo -n cat /var/lib/solidcraft-cli-update/status 2>/dev/null' 2>/dev/null)
if [[ -n $vm ]]; then
	check "the portal VM" "$(sed -n '1p' <<<"$vm")" "$(sed '1,/^---$/d' <<<"$vm")"
else
	alert "unreachable $(date -u +%F)" "fixtures cli-watch: could not reach $VM_HOST to read its solidcraft-cli version."
fi
check "the session host's large-file worker" "$("$LARGE_BIN" --version 2>/dev/null | head -1)" "$(cat "$LARGE_STATUS" 2>/dev/null)"

# cadmpeg candidates are supplied by operators; the session host reports refusals from both hosts.
check_cadmpeg() {
    local host=$1 status=$2 candidate reason
    if [[ $status =~ refused\ ([a-zA-Z0-9.+_-]+):\ (.*)$ ]]; then
        candidate=${BASH_REMATCH[1]}
        reason=${BASH_REMATCH[2]}
        alert "cadmpeg refused $host $candidate" "fixtures cli-watch: $host refused cadmpeg $candidate. $reason. The current binary was kept; review the reference checks before retrying."
    fi
}
vm_cadmpeg=$(ssh -o BatchMode=yes -o ConnectTimeout=15 "$VM_HOST" \
    'sudo -n cat /var/lib/cadmpeg-update/status 2>/dev/null' 2>/dev/null)
check_cadmpeg "the portal VM" "$vm_cadmpeg"
check_cadmpeg "the session host's large-file worker" "$(cat "${CLI_WATCH_LARGE_CADMPEG_STATUS:-$HOME/.local/state/cadmpeg-update-large/status}" 2>/dev/null)"
