#!/bin/bash
# Refreshes the public static mirror right after a deploy and waits until fixtures.dutchmancad.xyz serves what was deployed.
# fixtures.dutchmancad.xyz/builders/* (and the other static pages) are answered by the dutchman-portal Worker from the GitHub
# Pages mirror dutchman-cad/fixtures-site, which fixtures-static-refresh.service (a user unit on the build host, timer every 15 min) rebuilds. A deploy
# without this left the public builders stale for up to 15 min plus the Pages build (12-12: build_repro.ps1 2026.11.22.1 served
# after 2026.12.12.1 was deployed). deploy.sh runs it last, for a full and an --assets deploy; run it alone any time:
#   portal/deploy/refresh-static.sh
# Then every deployed builder file (not .html/.md, which the mirror renders) is fetched from the public URL until its bytes equal
# the checkout's. Stale after FIXTURES_STATIC_WAIT seconds (600): exit 1, naming the files. A file the mirror does not carry at all
# (404) is listed as a warning: the mirror's crawler does not reach it.
# Env (tests): FIXTURES_PUBLIC (base URL), FIXTURES_STATIC_START (command that runs one refresh and returns when it is done),
# FIXTURES_STATIC_WAIT, FIXTURES_STATIC_POLL (seconds between rounds, 15).
set -uo pipefail
repo=$(cd "$(dirname "$0")/../.." && pwd)
base=${FIXTURES_PUBLIC:-https://fixtures.dutchmancad.xyz}
wait_s=${FIXTURES_STATIC_WAIT:-600}; poll=${FIXTURES_STATIC_POLL:-15}
unit=fixtures-static-refresh.service
start_refresh() {
	if [[ -n ${FIXTURES_STATIC_START:-} ]]; then $FIXTURES_STATIC_START; return; fi
	# A oneshot: `start` returns when the run is done. Here when this is the build host, else over ssh to FIXTURES_STATIC_HOST.
	if systemctl --user cat "$unit" >/dev/null 2>&1; then systemctl --user start "$unit"
	elif [[ -n ${FIXTURES_STATIC_HOST:-} ]]; then ssh -o BatchMode=yes -o ConnectTimeout=10 "$FIXTURES_STATIC_HOST" "systemctl --user start $unit"
	else echo "refresh-static: no $unit here and FIXTURES_STATIC_HOST is unset: nothing to start" >&2; return 1; fi
}
files=()
while IFS= read -r f; do files+=("$f"); done < <(
	cd "$repo" && { (cd builders/dist && find . -type f ! -name '*.html' ! -name '*.md' | sed 's#^\./##'); \
		(cd builders/solidedge/repro && find . -type f ! -name '*.html' ! -name '*.md' | sed 's#^\./#solidedge/repro/#'); } | sort -u)
src() { [[ $1 == solidedge/repro/* ]] && echo "$repo/builders/$1" || echo "$repo/builders/dist/$1"; }
round() { # sets stale[] and missing[]
	stale=(); missing=()
	local f code tmp; tmp=$(mktemp)
	for f in "${files[@]}"; do
		code=$(curl -s -o "$tmp" -w '%{http_code}' --max-time 30 "$base/builders/$f?static-check=$RANDOM$RANDOM") || code=000
		if [[ $code == 404 ]]; then missing+=("$f")
		elif [[ $code != 200 ]] || ! cmp -s "$tmp" "$(src "$f")"; then stale+=("$f"); fi
	done
	rm -f "$tmp"
}
echo "refresh-static: refreshing the public mirror (${#files[@]} builder files to check)"
start_refresh || echo "refresh-static: the refresh run failed; checking what is public anyway"
round
# A refresh already running when the deploy ended may have read the old files: one more run if anything is stale.
if (( ${#stale[@]} )); then echo "refresh-static: ${#stale[@]} stale after the first run; one more refresh"; start_refresh || true; fi
deadline=$((SECONDS + wait_s))
while round; (( ${#stale[@]} )) && (( SECONDS < deadline )); do sleep "$poll"; done
(( ${#missing[@]} )) && echo "refresh-static: WARNING: not in the public mirror at all (404): ${missing[*]}"
if (( ${#stale[@]} )); then
	echo "refresh-static: STALE after ${wait_s}s, the public copy differs from this deploy: ${stale[*]}" >&2
	exit 1
fi
echo "refresh-static: the public builders match this deploy"
