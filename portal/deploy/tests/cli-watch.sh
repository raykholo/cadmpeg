#!/bin/bash
# cli-watch.sh with a fake VM (ssh), a fake release API (curl) and a fake alert command. Nothing real is contacted.
set -u
HERE=$(cd "$(dirname "$0")" && pwd); T=$(mktemp -d); trap 'rm -rf "$T"' EXIT; fail=0
ok(){ echo "ok   $1"; }; bad(){ echo "FAIL $1"; fail=1; }
mkdir -p "$T/bin"; echo '#!/bin/sh
echo "{\"tag_name\":\"v0.54.1\"}"' > "$T/bin/curl"
cat > "$T/bin/ssh" <<'S'
#!/bin/sh
case "$*" in *solidcraft-cli*) printf 'solidcraft-cli 0.54.1\n---\nup to date\n' ;; esac
S
echo '#!/bin/sh
echo "solidcraft-cli 0.52.0"' > "$T/large"
printf '#!/bin/sh\necho "$*" >> %s/said\n' "$T" > "$T/bin/alert"; chmod +x "$T/bin/"* "$T/large"
run(){ rm -rf "$T/state"; : > "$T/said"; echo "$1" > "$T/status"; PATH="$T/bin:$PATH" STATE_DIRECTORY="$T/state" CLI_WATCH_LARGE_BIN="$T/large" CLI_WATCH_LARGE_STATUS="$T/status" CLI_WATCH_LARGE_CADMPEG_STATUS=/dev/null ALERT_CMD="$T/bin/alert" bash "$HERE/../cli-watch.sh"; }
run "2026-12-03T03:02:46Z up to date: 0.52.0 (following the requested 0.52.0)"; [ ! -s "$T/said" ] && ok "a host following a requested version is not 'behind'" || bad "$(cat "$T/said")"
run "2026-12-03T03:02:46Z up to date: 0.52.0"; grep -q "more than one minor version behind" "$T/said" && ok "an unpinned host that lags still alerts" || bad "no alert"
[ $fail = 0 ] && echo "ALL OK"; exit $fail
