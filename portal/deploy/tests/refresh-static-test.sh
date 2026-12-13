#!/bin/bash
# refresh-static.sh against a local web server standing in for the public site: it starts a refresh, waits for the public builders
# to equal the checkout, runs one more refresh when the first one left files stale, fails naming a file that stays stale, and only
# warns about a file the mirror does not carry. No network, no systemd, no ssh.
set -uo pipefail
here=$(cd "$(dirname "$0")/.." && pwd); T=$(mktemp -d); fail=0
trap 'kill $srv 2>/dev/null; rm -rf "$T"' EXIT
ok() { if eval "$2"; then echo "ok   $1"; else echo "FAIL $1"; fail=1; fi; }
R=$T/repo; mkdir -p "$R/portal/deploy" "$R/builders/dist/alibre" "$R/builders/solidedge/repro" "$T/www/builders"
cp "$here/refresh-static.sh" "$R/portal/deploy/"
echo new-alibre > "$R/builders/dist/alibre/build_alibre.py"; echo new-repro > "$R/builders/solidedge/repro/build_repro.ps1"
echo '<html>rendered</html>' > "$R/builders/dist/index.html"
port=$(python3 -c 'import socket; s=socket.socket(); s.bind(("127.0.0.1",0)); print(s.getsockname()[1])')
python3 -m http.server "$port" --bind 127.0.0.1 --directory "$T/www" >/dev/null 2>&1 & srv=$!
for _ in $(seq 50); do curl -s -o /dev/null "http://127.0.0.1:$port/" && break; sleep 0.1; done
publish() { mkdir -p "$T/www/builders/alibre" "$T/www/builders/solidedge/repro"; echo "$1-alibre" > "$T/www/builders/alibre/build_alibre.py"; echo "$1-repro" > "$T/www/builders/solidedge/repro/build_repro.ps1"; }
cat > "$T/refresh" <<S
#!/bin/bash
n=\$(( \$(cat $T/runs 2>/dev/null || echo 0) + 1 )); echo \$n > $T/runs
[ "\$n" -ge "\${PUBLISH_ON:-1}" ] && { mkdir -p $T/www/builders/alibre $T/www/builders/solidedge/repro; echo new-alibre > $T/www/builders/alibre/build_alibre.py; echo new-repro > $T/www/builders/solidedge/repro/build_repro.ps1; }
exit 0
S
chmod +x "$T/refresh"
export FIXTURES_PUBLIC="http://127.0.0.1:$port" FIXTURES_STATIC_START="$T/refresh" FIXTURES_STATIC_POLL=0.2 FIXTURES_STATIC_WAIT=3
run() { rm -f "$T/runs"; "$R/portal/deploy/refresh-static.sh" > "$T/out" 2>&1; echo $? > "$T/rc"; }
publish old; PUBLISH_ON=1 run
ok "a refresh that publishes the deploy: exit 0, one run" '[ "$(cat "$T/rc")" = 0 ] && [ "$(cat "$T/runs")" = 1 ] && grep -q "match this deploy" "$T/out"'
ok "rendered .html is not compared" '! grep -q index.html "$T/out"'
publish old; PUBLISH_ON=2 run
ok "a first run that read the old files: one more refresh, then exit 0" '[ "$(cat "$T/rc")" = 0 ] && [ "$(cat "$T/runs")" = 2 ] && grep -q "one more refresh" "$T/out"'
publish old; PUBLISH_ON=9 run
ok "still stale at the deadline: exit 1 naming the file" '[ "$(cat "$T/rc")" = 1 ] && grep -q "STALE after 3s.*build_repro.ps1" "$T/out"'
publish old; echo extra > "$R/builders/dist/alibre/only-local.bin"; PUBLISH_ON=1 run
ok "a file the mirror lacks (404) is a warning, not a failure" '[ "$(cat "$T/rc")" = 0 ] && grep -q "WARNING: not in the public mirror at all (404): alibre/only-local.bin" "$T/out"'
grep -q 'refresh-static.sh" || die' "$here/deploy.sh" && [ "$(grep -c 'refresh-static.sh" || die' "$here/deploy.sh")" = 2 ]; ok "deploy.sh waits for it after a full and an --assets deploy, and fails if it fails" '[ $? = 0 ]'
[ $fail = 0 ] && echo "ALL OK" || echo FAILED; exit $fail
