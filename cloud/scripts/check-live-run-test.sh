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
# deploy-checked: plan gate first, then no deploy without the before-check; order save, deploy, compare.
# It runs from a copy in a throwaway git repo, so the uncommitted-changes refusal sees a known tree.
cat > "$t/wr" <<'S'
#!/bin/bash
echo "wrangler $*" >> "$LOG"; exit "${WRFAIL:-0}"
S
cat > "$t/run" <<'S'
#!/bin/bash
echo "run $1" >> "$LOG"; [ "$1" = save ] && [ -n "${SAVEFAIL:-}" ] && exit 2; [ "$1" = compare ] && [ -n "${CMPFAIL:-}" ] && exit "$CMPFAIL"; exit 0
S
cat > "$t/plan" <<'S'
#!/bin/bash
echo "plan" >> "$LOG"; [ -n "${PLANFAIL:-}" ] && exit 2; printf 'Worker x\n  + route %s\n' "${PLANROUTE:-a/*}"
S
chmod +x "$t/wr" "$t/run" "$t/plan"; export PORTAL_ORIGIN=https://origin.example CHECK_LIVE_RUN="$t/run" WRANGLER="$t/wr" DEPLOY_PLAN="$t/plan"
r="$t/repo"; mkdir -p "$r/cloud/scripts"; cp "$here/deploy-checked" "$r/cloud/scripts/"; echo x > "$r/cloud/f"
git -C "$r" init -q && git -C "$r" add -A && git -C "$r" -c user.name=t -c user.email=t@t commit -qm t
dc="$r/cloud/scripts/deploy-checked"
tok=$(printf 'Worker x\n  + route a/*' | sha256sum | cut -c1-12)
: > "$LOG"; out=$("$dc" 2>&1); ck "no --go: prints the plan, deploys nothing (3)" "$?" 3
grep -q -- "--go $tok" <<<"$out" || { echo "FAIL: no token line ($out)"; fail=1; }
grep -q "+ route a/\*" <<<"$out" || { echo "FAIL: plan not printed"; fail=1; }
[ "$(tr '\n' ',' < "$LOG")" = "plan," ] || { echo "FAIL: ran more than the plan: $(tr '\n' ',' < "$LOG")"; fail=1; }
: > "$LOG"; "$dc" --go 000000000000 >/dev/null 2>&1; ck "wrong token: 3" "$?" 3
grep -q -e wrangler -e "run save" "$LOG" && { echo "FAIL: deployed on a wrong token"; fail=1; }
: > "$LOG"; PLANROUTE='b/*' "$dc" --go "$tok" >/dev/null 2>&1; ck "plan changed since the token: 3" "$?" 3
: > "$LOG"; PLANFAIL=1 "$dc" --go "$tok" >/dev/null 2>&1; ck "plan cannot be made: 2" "$?" 2
grep -q wrangler "$LOG" && { echo "FAIL: deployed without a plan"; fail=1; }
echo y > "$r/cloud/f"; : > "$LOG"; "$dc" --go "$tok" >/dev/null 2>&1; ck "uncommitted changes under cloud/: 2" "$?" 2
grep -q wrangler "$LOG" && { echo "FAIL: deployed a dirty tree"; fail=1; }; git -C "$r" checkout -q -- cloud/f
: > "$LOG"; SAVEFAIL=1 "$dc" --go "$tok" >/dev/null 2>&1; ck "deploy-checked refuses when the before-check cannot run" "$?" 2
grep -q wrangler "$LOG" && { echo "FAIL: deployed without the before-check"; fail=1; }
sha=$(git -C "$r" rev-parse --short=12 HEAD)
: > "$LOG"; PORTAL_ORIGIN= "$dc" --go "$tok" >/dev/null 2>&1; ck "no PORTAL_ORIGIN: 2" "$?" 2
grep -q wrangler "$LOG" && { echo "FAIL: deployed without PORTAL_ORIGIN"; fail=1; }
: > "$LOG"; "$dc" --go "$tok" --env x >/dev/null 2>&1; ck "deploy-checked ok" "$?" 0
[ "$(tr '\n' ',' < "$LOG")" = "plan,run save,wrangler deploy --message deploy-checked $sha --var PORTAL_ORIGIN:https://origin.example --env x,run compare," ] || { echo "FAIL: order: $(tr '\n' ',' < "$LOG")"; fail=1; }
: > "$LOG"; CMPFAIL=1 "$dc" --go "$tok" >"$t/o" 2>&1; ck "a failed after-check is exit 1" "$?" 1; grep -q "rollback" "$t/o" || { echo "FAIL: no rollback hint"; fail=1; }
: > "$LOG"; CMPFAIL=2 "$dc" --go "$tok" >"$t/o" 2>&1; ck "an after-check that cannot run is exit 1 and loud" "$?" 1; grep -q "COULD NOT RUN" "$t/o" || { echo "FAIL: not loud"; fail=1; }
python3 "$here/deploy-plan-test.py" >/dev/null || { python3 "$here/deploy-plan-test.py"; fail=1; }
[ $fail = 0 ] && echo "ok: check-live-run, deploy-checked and deploy-plan"
exit $fail
