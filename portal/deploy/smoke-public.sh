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
# A big download: status and size from the headers, and the zip magic from the first bytes (no need to pull it all through).
check_zip() { # path, minimum Content-Length in bytes
	local path=$1 min=$2 head code size magic
	head=$(curl -s -I --max-time 30 "$base$path") || head=""
	code=$(printf '%s' "$head" | awk 'NR==1 {print $2}')
	size=$(printf '%s' "$head" | tr -d '\r' | awk 'tolower($1)=="content-length:" {print $2}')
	magic=$(curl -s --max-time 60 "$base$path" | head -c 2)
	if [[ $code != 200 ]]; then echo "smoke: $path returned ${code:-000}, expected 200"; fail=1
	elif [[ ${size:-0} -lt $min ]]; then echo "smoke: $path is ${size:-0} bytes, expected at least $min"; fail=1
	elif [[ $magic != PK ]]; then echo "smoke: $path is not a zip"; fail=1
	else echo "smoke: $path $code ($size bytes)"; fi
}
check / 200
check /upload 200 "stay private"
check /booklet.pdf 200 "%PDF"
check /recipes 200 "Recipes"
check /recipes/P01 200 "What to make"
check /agents.txt 200 "cam-recipes.json"
check /cam-recipes.json 200 '"recipes"'
check /og.png 200
check /assets/fonts/OFL-IBM-Plex.txt 200 "SIL OPEN FONT LICENSE"
# The public fixture history scoreboard (published since 2026-11-20).
check /scoreboard "200|301"   # the static mirror (since #446) redirects to /scoreboard/
check /scoreboard/ 200 "fixture history scoreboard"
check /scoreboard/score.json 200 '"rows"'
# Fixture Builder downloads (generated into builders/dist, synced by deploy.sh).
check /builders/ 200 "SolidWorks"
check /builders/solidworks/ 200 "Download"
check /builders/inventor/README.md 301
check /builders/solidworks/FixtureBuilder.bas 200 "Sub "
# The Inventor one-zip builder (assembled on the deploy host, not stored in git): served, a real zip, big enough to hold Python.
check_zip /builders/inventor/Inventor-builder-latest.zip 10000000
check /builders/solidedge/repro/ 200 "Please use a licensed copy."
check /builders/solidedge/repro/build_repro.ps1 200 "param("
exit $fail
