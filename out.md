The hourly VM timer runs `fixture-portal canary-wake` as fixtures. It calls the same
`db::wake_add` insert that upload and chat notifications use, so its `canary: <Unix time>`
row travels through the normal admin wake endpoint, puller, and handler. The CLI's
`canary-status` prints the newest canary time, or 0 when none exists.

The puller records `canary-fetched` when its response contains the canary. The handler
records `canary-validated` after accepting its shape and `canary-delivered` after the
preflight succeeds. These files hold the canary time under
`~/.local/state/fixture-portal` (or `FIXTURES_STATE_DIR`).

The preflight command is `fleet say --exists "fixtures lead"`, after checking the fleet
executable exists. I read `fleet --help`, ran `fleet-state --help`, and inspected the
installed command implementations. Fleet say's `--exists` uses its own target resolver
across hosts without sending a message. It succeeded on this machine. Fleet-state would
require extra checking because a missing target still exits successfully. Canaries send
no hourly session message. This preflight proves resolution; it does not exercise message
socket delivery, which real wakes continue to use.

The independent fleet checker runs every 15 minutes, reads canary-status over SSH to
fixtures-vm, and compares the VM time to the three local stamps. Older than 75 minutes
names the VM timer; after a 15-minute delivery grace period, the first missing stamp
names fetch, validation, or session resolution. Successful alerts are remembered once
per canary timestamp. Failed status reads also alert, and failed alert sends retry.
Both hosts' timers and the fleet alert transport must be running for alerts to arrive.

The fourth consecutive delivery failure now alerts solidcraft immediately, replacing
PR #190's 30-minute rule. The counter survives puller restarts and clears on delivery.
Each id alerts once. Alerts contain the id, kind, exit code and last error, with echoed
wake lines and handles removed. The cursor still advances only on successful delivery
or the existing skip for an invalid shape. No push or live installation was performed.

Forced-failure output from `portal/deploy/tests/wake-canary.sh` (HTTP, SSH and fleet are
isolated stubs; the real puller, handler and checker are exercised):

```text
PASS (a, upload): five failed attempts, exactly one alert: fixtures wake puller: wake 42 (upload) failed 4 consecutive times; last error: delivery: fleet say failed (exit 1): forced delivery error for [wake line]. Check: journalctl --user -u fixtures-wake-pull.service
PASS (a, intercom): five failed attempts, exactly one alert: fixtures wake puller: wake 42 (intercom) failed 4 consecutive times; last error: delivery: fleet say failed (exit 1): forced delivery error for [wake line]. Check: journalctl --user -u fixtures-wake-pull.service
PASS (b): fixtures canary 1999999000: the puller didn't fetch it (portal unreachable or puller down). Check VM fixture-portal-canary.timer and fleet fixtures-wake-pull.service; stamps: /tmp/tmp.DzKIM7LdlL/state-never-fetched/canary-*
PASS (c): real pull and handler wrote all three stamps; no alert and no session message
PASS (d): fixtures canary 1999999000: the fixtures lead session can't be reached. Check VM fixture-portal-canary.timer and fleet fixtures-wake-pull.service; stamps: /tmp/tmp.DzKIM7LdlL/state-unreachable/canary-*
PASS: stale VM canary alerts once about the timer
PASS: fetched but unvalidated names the validation step
PASS: new canary has 15 minutes to finish
PASS: malformed canaries never call fleet
PASS: VM status failures alert once per outage
PASS: failed alert delivery retries without marking the canary alerted
```

Shell syntax checks and `git diff --check` passed.

Rust tests use only:

```sh
buildq run fixtures /var/home/ray/Documents/GitHub/fixtures-canary --cwd portal -- cargo test --no-fail-fast
```

Rust summary lines (266 passed, 0 failed):

```text
test result: ok. 60 passed; 0 failed; 0 ignored; 0 measured; 0 filtered out; finished in 0.47s
test result: ok. 202 passed; 0 failed; 0 ignored; 0 measured; 0 filtered out; finished in 29.89s
test result: ok. 1 passed; 0 failed; 0 ignored; 0 measured; 0 filtered out; finished in 0.08s
test result: ok. 3 passed; 0 failed; 0 ignored; 0 measured; 0 filtered out; finished in 12.75s
buildq: fixtures job 1795126506.510935-4fd9273b exit 0 in 84s
```
