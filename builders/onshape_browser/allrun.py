#!/usr/bin/env python3
"""Build every Onshape fixture recipe, in daily browser batches until none is left.

Every recipe is built in Onshape through the signed-in
browser (no API keys), with a rolling 24-hour request budget; on a 429 wait as long as Onshape says, then go on.

Each sitting is the app (fixture_app.py via "Onshape Fixture Builder.app") with next-run.json naming
up to 10 recipes that have no bundle yet. Between sittings it pauses PAUSE_S (about 700 requests in
1.5 h drew a 429 on 2026-11-26). State files in OUT, read by the local watcher:
  allrun.log       one line per event
  allrun.state     JSON: phase, built, total, remaining, skipped, last sitting, until
  NEEDS-SIGNIN     present while a sitting waits for an Onshape sign-in
  smoke.json      version, recipe, status, error, at for the live assembly smoke gate
  allrun-skip.tsv  recipes whose last attempt failed on the recipe itself (id, error); edit to retry

Before normal sittings on each new BUILDER_VERSION, a dedicated sitting rebuilds SMOKE_RECIPE
(default A11a: two P01a blocks placed with occurrence transforms), even if built or skipped.
A failed or missing build blocks that version, including after restart; only a new version
retries it. Rate-limit deferrals wait and retry. OUT/smoke.json records the gate result.
ONSHAPE_DAILY_REQUESTS defaults to 480, including the smoke sitting. The final sitting
uses the remaining budget (minimum 60 requests for the assembly smoke); otherwise wait
until counted sittings expire. allrun.state includes daily_budget, requests_24h,
batch_day (UTC), and next_batch_at while waiting.
ONSHAPE_BUILDER_DIR overrides the deployed folder (default ~/OnshapeFixtureBuilder).
"""
import glob
import importlib
import json
import os
import re
import subprocess
import sys
import time
from datetime import datetime, timezone
from pathlib import Path

D = Path(os.environ.get("ONSHAPE_BUILDER_DIR", str(Path.home() / "OnshapeFixtureBuilder")))
OUT = Path("/Users/Shared/OnshapeFixtureBuilder/out")
OLD_OUT = D / "out"
PLAN = D / "next-run.json"
THROTTLED = OUT / "throttled-until"
SKIP = OUT / "allrun-skip.tsv"
STATE = OUT / "allrun.state"
LOG = OUT / "allrun.log"
NEEDS_SIGNIN = OUT / "NEEDS-SIGNIN"
PAUSE_S = 300
PER_SITTING = 10
POLL_S = 30
SITTING_MAX_S = 16 * 3600
DAY_S = 24 * 3600
DAILY_BUDGET = int(os.environ.get("ONSHAPE_DAILY_REQUESTS", "480"))
SITTING_REQUESTS = 240
# Conservative allowance for A11a: two source blocks, assembly, verification and exports.
SMOKE_REQUESTS = 60
RATE_FILE = OUT / "ratelimit.json"
NO_RESET_WAIT_S = 3600
MAX_WAIT_S = 12 * 3600
BACKOFF = OUT / "allrun-backoff.json"
STEP_QUEUE = OUT / "step-backfill.jsonl"
SMOKE_RECIPE = os.environ.get("SMOKE_RECIPE", "A11a")
SMOKE = OUT / "smoke.json"
TRANSIENT = ("throttled", "rate limit", "drawing reserve", "not signed in", "budget", "Retry-After", "timed out", "Timeout", "Target page",
             "Target closed", "Connection", "net::")


def now():
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def log(message):
    with LOG.open("a") as f:
        f.write("%s %s\n" % (now(), message))


def recipe_ids():
    sys.path.insert(0, str(D))
    import build_onshape
    importlib.reload(build_onshape)
    return [d["id"] for d in build_onshape.DESIGNS], getattr(build_onshape, "BUILDER_VERSION", "")


def drawing_ids():
    """Drawing companions: a design with a model of its own (build_onshape builds its Part Studio, then the drawing)."""
    sys.path.insert(0, str(D))
    import build_onshape
    return {d["id"] for d in build_onshape.DESIGNS if d.get("model")}


def drawing_requests():
    """Reserve includes the model; session identity and document setup precede it."""
    sys.path.insert(0, str(D))
    import build_onshape
    return build_onshape.DRAWING_CALL_RESERVE + 2


def built_ids():
    """Recipes with a bundle, plus recipes a sitting reported ok: a drawing companion writes no bundle."""
    found = set()
    for root in (OUT, OLD_OUT):
        for path in glob.glob(str(root / "**" / "*.onshape-bundle"), recursive=True):
            found.add(Path(path).name[:-len(".onshape-bundle")])
    for path in glob.glob(str(OUT / "sitting-*" / "proof.json")):
        try:
            rows = json.loads(Path(path).read_text()).get("results") or []
        except (OSError, ValueError):
            continue
        found.update(row["id"] for row in rows if row.get("status") == "ok" and row.get("id"))
    return found


def skipped():
    if not SKIP.is_file():
        return {}
    rows = [line.split("\t", 1) for line in SKIP.read_text().splitlines() if line.strip()]
    return {row[0]: (row[1] if len(row) > 1 else "") for row in rows}


def record_failures(results):
    skip = skipped()
    for row in results or []:
        error = row.get("error") or ""
        if (row.get("status") == "not_scripted" and "drawing reserve" not in error) or (
                row.get("status") == "failed" and not any(t in error for t in TRANSIENT)):
            skip[row["id"]] = ("%s: %s" % (row.get("status"), error)).replace("\t", " ").replace("\n", " ")[:300]
    SKIP.write_text("".join("%s\t%s\n" % kv for kv in sorted(skip.items())))


def rate_wait(export=False, by_bucket=False):
    """Seconds to wait while any Onshape rate bucket (onshape_browser.rate_bucket) of this kind is at its margin.

    Onshape sends x-rate-limit-remaining alone (no limit, no reset). A bucket at its margin waits
    NO_RESET_WAIT_S after its reading; when the next reading has not risen, the wait doubles (up to MAX_WAIT_S),
    so probing never walks a bucket down to 0. A risen reading resets the wait. export=True looks at the
    export and translation buckets (STEP backfill), False at the rest (sittings).
    """
    sys.path.insert(0, str(D))
    from onshape_browser import is_export_bucket, rate_margin
    try:
        buckets = json.loads(RATE_FILE.read_text())
    except (OSError, ValueError):
        return {} if by_bucket else 0
    try:
        backoff = json.loads(BACKOFF.read_text())
    except (OSError, ValueError):
        backoff = {}
    longest = 0
    waits = {}
    for name, state in buckets.items():
        if name.endswith("/featurescript") or not isinstance(state, dict) or is_export_bucket(name) != export:
            continue
        if state.get("spent_until", 0) > time.time():
            waits[name] = state["spent_until"] - time.time()
            longest = max(longest, waits[name])
            continue
        remaining, at = state.get("remaining"), state.get("at", time.time())
        if remaining is None or remaining > rate_margin(state):
            backoff.pop(name, None)
            continue
        if state.get("reset"):
            waits[name] = max(0, int(state["reset"] - time.time()) + 60)
            longest = max(longest, waits[name])
            continue
        seen = backoff.get(name)
        if seen is None:
            seen = {"wait": NO_RESET_WAIT_S, "at": at, "remaining": remaining}
        elif at > seen["at"]:  # a new reading since the last wait
            wait = NO_RESET_WAIT_S if remaining > seen["remaining"] else min(MAX_WAIT_S, seen["wait"] * 2)
            seen = {"wait": wait, "at": at, "remaining": remaining}
        backoff[name] = seen
        waits[name] = max(0, int(seen["at"] + seen["wait"] - time.time()))
        longest = max(longest, waits[name])
    BACKOFF.write_text(json.dumps(backoff, indent=1))
    return waits if by_bucket else max(0, longest)


def step_queue():
    try:
        return [l for l in STEP_QUEUE.read_text().splitlines() if l.strip()]
    except OSError:
        return []


def backfill_steps():
    """Run the deferred STEP exports between sittings, when the export bucket's backoff has passed."""
    if not step_queue() or rate_wait(export=True) > 0:
        return
    log("STEP backfill: %d queued" % len(step_queue()))
    out = subprocess.run([str(D / ".venv" / "bin" / "python"), "-u", str(D / "onshape_browser.py"), "--backfill-step",
                          "--max-requests", "120"], cwd=str(D), capture_output=True, text=True, timeout=3 * 3600)
    line = (" | ".join(out.stdout.strip().splitlines()[-8:]) or "no output") + (
        " " + out.stderr.strip()[-200:] if out.returncode else "")
    log("STEP backfill: %s" % re.sub(r"[0-9A-Za-z]{20,}", "<id>", line))  # document and version ids stay off the log


def daily_sittings():
    rows = []
    cutoff = time.time() - DAY_S
    for path in glob.glob(str(OUT / "sitting-*" / "proof.json")):
        try:
            at = os.path.getmtime(path)
            if at > cutoff:
                requests = int(json.loads(Path(path).read_text()).get("requests") or 0)
                if requests > 0:
                    rows.append((at, requests))
        except (OSError, ValueError):
            pass
    return sorted(rows)


def requests_last_day():
    return sum(requests for _, requests in daily_sittings())


def next_batch_time(minimum=SMOKE_REQUESTS):
    """First expiry that leaves room for the minimum useful sitting."""
    rows = daily_sittings()
    used = sum(requests for _, requests in rows)
    for at, requests in rows:
        used -= requests
        if DAILY_BUDGET - used >= minimum:
            return at + DAY_S
    return time.time() + DAY_S


def write_state(**fields):
    STATE.write_text(json.dumps(dict(fields, at=now()), indent=1))


def latest():
    """The newest sitting folder (fixture_app writes LATEST only when a sitting ends)."""
    names = sorted(Path(p).name for p in glob.glob(str(OUT / "sitting-*")))
    return names[-1] if names else ""


def run_sitting(ids, max_requests=SITTING_REQUESTS):
    PLAN.write_text(json.dumps({"only": ids, "check_counter": True, "allow_public_account": {"name": "RR DC"},
                                "max_requests": max_requests}) + "\n")
    # A sitting already running (e.g. waiting for sign-in when this driver restarted) is adopted.
    running = subprocess.run(["pgrep", "-f", str(D / "fixture_app.py")], capture_output=True).returncode == 0
    before = "" if running else latest()
    if not running:
        subprocess.run(["open", "-a", "Onshape Fixture Builder"], check=False)
    started = time.time()
    while time.time() - started < SITTING_MAX_S:
        time.sleep(POLL_S)
        name = latest()
        if name == before:
            continue
        try:
            proof = json.loads((OUT / name / "proof.json").read_text())
        except (OSError, ValueError):
            continue
        status = proof.get("status")
        if status == "waiting for sign-in":
            if not NEEDS_SIGNIN.is_file():
                NEEDS_SIGNIN.write_text(now() + "\n")
                log("waiting for an Onshape sign-in in the builder window (%s)" % name)
        elif NEEDS_SIGNIN.is_file() and status != "waiting for sign-in":
            NEEDS_SIGNIN.unlink()
            log("signed in; sitting %s goes on" % name)
        if status in ("done", "failed", "throttled"):
            return name, proof
    return before, {"status": "failed", "error": "the sitting did not finish within %d h" % (SITTING_MAX_S // 3600)}



def smoke_result(version):
    try:
        result = json.loads(SMOKE.read_text())
    except (OSError, ValueError):
        return None
    if result.get("version") == version:
        return result
    return None


def run_smoke(version, max_requests=SITTING_REQUESTS):
    """Return a terminal result, or None when pacing requires a retry."""
    name, proof = run_sitting([SMOKE_RECIPE], max_requests=max_requests)
    rows = proof.get("results") or []
    row = next((r for r in rows if r.get("id") == SMOKE_RECIPE), {})
    error = row.get("error") or proof.get("error") or ""
    # begin_recipe can defer a spent bucket without emitting a result row.
    from onshape_browser import recipe_wait
    bucket_deferred = not row and recipe_wait(SMOKE_RECIPE, rate_wait(by_bucket=True)) > 0
    if bucket_deferred or proof.get("status") == "throttled" or any(
            token in error.lower() for token in ("throttl", "rate limit", "retry-after", "drawing reserve", "budget")):
        log("smoke deferred (%s): %s" % (name, error))
        time.sleep(PAUSE_S)
        return None
    passed = row.get("status") == "ok"
    result = dict(version=version, recipe=SMOKE_RECIPE, status="passed" if passed else "failed",
                  error="" if passed else (error or "smoke recipe was not built"), at=now())
    SMOKE.write_text(json.dumps(result, indent=1) + "\n")
    log("smoke %s (%s): %s" % (result["status"], name, result["error"]))
    return result


def main():
    if DAILY_BUDGET < SMOKE_REQUESTS:
        raise ValueError("ONSHAPE_DAILY_REQUESTS must be at least %d" % SMOKE_REQUESTS)
    counted = daily_sittings()
    batch_start = counted[0][0] if counted else time.time()
    batch_day = datetime.fromtimestamp(batch_start, timezone.utc).date().isoformat()
    OUT.mkdir(parents=True, exist_ok=True)
    log("allrun started (pid %d)" % os.getpid())
    failures_in_a_row = 0
    drawing_last = False
    while True:
        ids, version = recipe_ids()
        drawing = drawing_ids()
        built, skip = built_ids(), skipped()
        remaining = [i for i in ids if i not in built and i not in skip]
        state = dict(daily_budget=DAILY_BUDGET, batch_day=batch_day, requests_24h=requests_last_day(), awaiting_step=len(step_queue()), built=len([i for i in ids if i in built]), total=len(ids), remaining=len(remaining),
                     skipped=sorted(skip), version=version)
        smoke = smoke_result(version)
        if smoke and smoke.get("status") == "failed":
            write_state(phase="smoke failed", error=smoke["error"], **state)
            # Stay blocked, but notice a newly deployed builder version.
            time.sleep(POLL_S)
            continue
        needs_smoke = not smoke or smoke.get("status") != "passed"
        if not needs_smoke and not remaining and step_queue():
            write_state(phase="backfilling STEP", **state)
            backfill_steps()
            time.sleep(max(600, min(rate_wait(export=True), 3600)))
            continue
        if not needs_smoke and not remaining:
            write_state(phase="finished", **state)
            log("nothing left to build: %d/%d built, %d skipped" % (state["built"], len(ids), len(skip)))
            return 0
        max_requests = min(SITTING_REQUESTS, DAILY_BUDGET - state["requests_24h"])
        if max_requests < SMOKE_REQUESTS:
            pending_drawings = [i for i in remaining if i in drawing]
            if pending_drawings and not needs_smoke:
                log("sitting: none; drawing deferred to next day: %s (needs %d requests, %d available)" % (
                    " ".join(pending_drawings), drawing_requests(), DAILY_BUDGET - state["requests_24h"]))
            wake = next_batch_time()
            next_at = datetime.fromtimestamp(wake, timezone.utc).isoformat()
            write_state(phase="daily batch done", next_batch_at=next_at, **state)
            log("daily batch done: %d requests in 24 h; next batch at %s" %
                (state["requests_24h"], next_at))
            time.sleep(max(0, wake - time.time()))
            batch_day = datetime.fromtimestamp(wake, timezone.utc).date().isoformat()
            continue
        if THROTTLED.is_file():
            until = float(THROTTLED.read_text().split()[0])
            if time.time() < until:
                write_state(phase="throttled", until=datetime.fromtimestamp(until, timezone.utc).isoformat(), **state)
                log("throttled until %s; waiting" % datetime.fromtimestamp(until, timezone.utc).isoformat())
                time.sleep(until - time.time() + 60)
                continue
        if not needs_smoke:
            backfill_steps()
        from onshape_browser import recipe_wait
        waits = rate_wait(by_bucket=True)
        candidates = [SMOKE_RECIPE] if needs_smoke else remaining
        ready = [i for i in candidates if not recipe_wait(i, waits)]
        wait = min((recipe_wait(i, waits) for i in candidates), default=0) if not ready else 0
        if wait > 0:
            write_state(phase="pacing", until=datetime.fromtimestamp(time.time() + wait, timezone.utc).isoformat(),
                        **state)
            log("pacing: an Onshape rate bucket is low (%s); next sitting in %d min" % (RATE_FILE.read_text().replace("\n", " ")[:300], wait // 60))
            time.sleep(wait)
            continue
        if needs_smoke:
            write_state(phase="smoke", sitting=[SMOKE_RECIPE], **state)
            run_smoke(version, max_requests=max_requests)
            continue
        drawings = [i for i in ready if i in drawing]
        others = [i for i in ready if i not in drawing]
        required = drawing_requests() if drawings else 0
        available = DAILY_BUDGET - state["requests_24h"]
        deferred = ""
        if drawings and available < required:
            deferred = "; drawing deferred to next day: %s (needs %d requests, %d available)" % (
                " ".join(drawings), required, available)
        if drawings and available >= required and not (drawing_last and others):
            # Keep a large reserve in one sitting rather than splitting it away.
            # A drawing-only sitting avoids spending the other recipes' allowance.
            max_requests = max(max_requests, required)
            batch = drawings[:1] if required > min(SITTING_REQUESTS, available) else (drawings[:1] + others)[:PER_SITTING]
        else:
            batch = others[:PER_SITTING]
        log("sitting: %s%s" % (" ".join(batch) or "none", deferred))
        if not batch:
            wake = next_batch_time(required)
            write_state(phase="daily batch done", next_batch_at=datetime.fromtimestamp(wake, timezone.utc).isoformat(), **state)
            time.sleep(max(0, wake - time.time()))
            continue
        drawing_last = batch[0] in drawing
        write_state(phase="building", sitting=batch, **state)
        name, proof = run_sitting(batch, max_requests=max_requests)
        results = proof.get("results") or []
        record_failures(results)
        ok = [r["id"] for r in results if r.get("status") == "ok"]
        log("sitting %s %s: %d built (%s) %s" % (name, proof.get("status"), len(ok), " ".join(ok),
                                                 (proof.get("error") or "")[:200]))
        if proof.get("status") == "failed" and not results:
            failures_in_a_row += 1
            if failures_in_a_row >= 3:
                write_state(phase="stopped", error=proof.get("error"), **state)
                log("stopped: three sittings in a row failed before building anything")
                return 1
            time.sleep(600)
            continue
        failures_in_a_row = 0
        if proof.get("status") != "throttled":
            write_state(phase="pausing", **state)
            time.sleep(PAUSE_S)


if __name__ == "__main__":
    sys.exit(main())
