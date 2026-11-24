#!/bin/bash
# Fetches every public path of the portal from outside (Cloudflare -> Funnel -> Caddy -> portal) and
# fails if any is not served. deploy.sh runs it last; run it alone any time:
#   portal/deploy/smoke-public.sh [https://fixtures.dutchmancad.xyz]
# A path added to the Caddyfile's @public line belongs here too.
set -uo pipefail
base=${1:-https://fixtures.dutchmancad.xyz}
fail=0
check() { # path, expected status(es, separated by |), optional text the body must contain
	local path=$1 want=$2 text=${3:-} body code
	body=$(mktemp)
	code=$(curl -s -o "$body" -w '%{http_code}' --max-time 30 "$base$path") || code=000
	if [[ ! "|$want|" == *"|$code|"* ]]; then
		echo "smoke: $path returned $code, expected $want"; fail=1
	elif [[ -n $text ]] && ! grep -q -- "$text" "$body"; then
		echo "smoke: $path is missing \"$text\""; fail=1
	else
		echo "smoke: $path $code"
	fi
	rm -f "$body"
}
check / 200
check /booklet.pdf 200 "%PDF"
check /agents.txt 200 "cam-recipes.json"
check /cam-recipes.json 200 '"recipes"'
check /og.png 200
check /assets/fonts/OFL-IBM-Plex.txt 200 "SIL OPEN FONT LICENSE"
# The public fixture history scoreboard (published since 2026-11-20).
check /scoreboard 200 "fixture history scoreboard"
check /scoreboard/score.json 200 '"rows"'
# Fixture Builder downloads (generated into builders/dist, synced by deploy.sh).
check /builders/ 200 "SolidWorks"
check /builders/solidworks/ 200 "Download"
check /builders/inventor/README.md 301
check /builders/solidworks/FixtureBuilder.bas 200 "Sub "
check /builders/solidedge/repro/ 200 "Please use a licensed copy."
check /builders/solidedge/repro/build_repro.ps1 200 "param("
exit $fail
