#!/usr/bin/env python3
"""deploy-plan.py against the real wrangler.toml with a stubbed live Worker (no network). Run by check-live-run-test.sh."""
import json, os, subprocess, sys, tempfile, runpy
from pathlib import Path

here = Path(__file__).resolve().parent
m = runpy.run_path(str(here / "deploy-plan.py"))
want = m["desired"]()
fail = 0


def check(name, ok, detail=""):
    global fail
    if not ok:
        print(f"FAIL: {name} {detail}")
        fail = 1


def run(live):
    with tempfile.NamedTemporaryFile("w", suffix=".json", delete=False) as f:
        json.dump(live, f)
    try:
        return subprocess.run([sys.executable, str(here / "deploy-plan.py")], capture_output=True, text=True,
                              env={**os.environ, "DEPLOY_PLAN_LIVE": f.name})
    finally:
        os.unlink(f.name)


same = {"commit": None, "routes": sorted(want["routes"]), "bindings": want["bindings"], "crons": sorted(want["crons"]),
        "secrets": sorted(want["reads"] - set(want["bindings"])), "unapplied": {}}
r = run(same)
check("same config: exit 0", r.returncode == 0, r.stderr)
check("same config: no change", "  no change" in r.stdout, r.stdout)
check("unknown live commit is said", "UNKNOWN" in r.stdout, r.stdout)
check("no missing secrets", "NOT set: none" in r.stdout, r.stdout)

# The 2026-12-01 case: the live Worker had no telemetry route or D1 binding; main had both.
before = dict(same, routes=[x for x in same["routes"] if "telemetry" not in x[1]],
              bindings={k: v for k, v in same["bindings"].items() if k != "TELEMETRY_DB"},
              secrets=[s for s in same["secrets"] if s != "GITHUB_TOKEN"],
              unapplied={"dutchman-telemetry": ["0001_init.sql"]})
r = run(before)
check("new route shown", "  + route dutchmancad.xyz/telemetry/*" in r.stdout, r.stdout)
check("new D1 binding shown", "  + binding TELEMETRY_DB: D1 dutchman-telemetry" in r.stdout, r.stdout)
check("missing secret shown", "NOT set: GITHUB_TOKEN" in r.stdout, r.stdout)
check("pending migration shown", "  dutchman-telemetry: 0001_init.sql" in r.stdout, r.stdout)

changed = dict(same, bindings={**same["bindings"], "STATIC_PAGES": 'var = "off"'}, crons=["0 0 * * *"],
               routes=same["routes"] + [["route", "old.example/*"]])
r = run(changed)
check("changed var shown", '  ~ binding STATIC_PAGES: var = "off" -> var = "on"' in r.stdout, r.stdout)
check("cron change shown", "  + cron 17 3 * * *" in r.stdout and "  - cron 0 0 * * *" in r.stdout, r.stdout)
check("removed route shown", "  - route old.example/*" in r.stdout, r.stdout)

r = run({"unreadable": "no token"})
check("unreadable live side: exit 2", r.returncode == 2, str(r.returncode))

if not fail:
    print("ok: deploy-plan")
sys.exit(fail)
