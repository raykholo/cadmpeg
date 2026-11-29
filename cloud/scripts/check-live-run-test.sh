#!/usr/bin/env bash
# check-live-run / deploy-checked: exit codes, loud failure, order of steps. Stubs only: no browser, no ssh, no wrangler.
set -uo pipefail
here=$(cd "$(dirname "$0")" && pwd); t=$(mktemp -d); trap 'rm -rf "$t"' EXIT; fail=0
ck(){ [ "$2" = "$3" ] || { echo "FAIL: $1 (got '$2', want '$3')"; fail=1; }; }
# a stub "python" that pretends to have playwright and runs check-live as a recorder
cat > "$t/py" <<'S'
#!/bin/bash
[ "$1" = "-c" ] && exit 0
echo "py $*" >> "$LOG"; [ -n "${PYFAIL:-}" ] && exit 1; [ "$2" = save ] && echo '{}' > "$3"; exit 0
S
chmod +x "$t/py"; touch "$t/chrome"; export LOG="$t/log" CHROME="$t/chrome" CHECK_LIVE_SSH=none; : > "$LOG"
CHECK_LIVE_PY="$t/py" "$here/check-live-run" save "$t/b.json" >/dev/null 2>&1; ck "runs locally when playwright is there (save)" "$?" 0
CHECK_LIVE_PY="$t/py" "$here/check-live-run" compare "$t/b.json" >/dev/null 2>&1; ck "compare passes" "$?" 0
CHECK_LIVE_PY="$t/py" PYFAIL=1 "$here/check-live-run" compare "$t/b.json" >/dev/null 2>&1; ck "a failing check is exit 1 (roll back)" "$?" 1
out=$(CHECK_LIVE_PY="$t/none" "$here/check-live-run" save "$t/c.json" 2>&1); ck "cannot run anywhere: exit 2" "$?" 2
grep -q "CHECK-LIVE COULD NOT RUN" <<<"$out" || { echo "FAIL: not loud ($out)"; fail=1; }
"$here/check-live-run" bogus x >/dev/null 2>&1; ck "bad usage is 64" "$?" 64
# deploy-checked: no deploy without the before-check; order save, deploy, compare
cat > "$t/wr" <<'S'
#!/bin/bash
echo "wrangler $*" >> "$LOG"; exit "${WRFAIL:-0}"
S
cat > "$t/run" <<'S'
#!/bin/bash
echo "run $1" >> "$LOG"; [ "$1" = save ] && [ -n "${SAVEFAIL:-}" ] && exit 2; [ "$1" = compare ] && [ -n "${CMPFAIL:-}" ] && exit "$CMPFAIL"; exit 0
S
chmod +x "$t/wr" "$t/run"; export CHECK_LIVE_RUN="$t/run" WRANGLER="$t/wr"
: > "$LOG"; SAVEFAIL=1 "$here/deploy-checked" >/dev/null 2>&1; ck "deploy-checked refuses when the before-check cannot run" "$?" 2
grep -q wrangler "$LOG" && { echo "FAIL: deployed without the before-check"; fail=1; }
: > "$LOG"; "$here/deploy-checked" >/dev/null 2>&1; ck "deploy-checked ok" "$?" 0
[ "$(tr '\n' ',' < "$LOG")" = "run save,wrangler deploy,run compare," ] || { echo "FAIL: order: $(tr '\n' ',' < "$LOG")"; fail=1; }
: > "$LOG"; CMPFAIL=1 "$here/deploy-checked" >"$t/o" 2>&1; ck "a failed after-check is exit 1" "$?" 1; grep -q "rollback" "$t/o" || { echo "FAIL: no rollback hint"; fail=1; }
: > "$LOG"; CMPFAIL=2 "$here/deploy-checked" >"$t/o" 2>&1; ck "an after-check that cannot run is exit 1 and loud" "$?" 1; grep -q "COULD NOT RUN" "$t/o" || { echo "FAIL: not loud"; fail=1; }
[ $fail = 0 ] && echo "ok: check-live-run and deploy-checked"
exit $fail
