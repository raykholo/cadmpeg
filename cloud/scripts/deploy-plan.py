#!/usr/bin/env python3
"""deploy-plan: what a deploy of this checkout would put live, compared with the live Worker.

  cloud/scripts/deploy-plan.py            prints the plan (stdout); exit 0, or 2 when the live side cannot be read

deploy-checked prints this before it deploys and only deploys with --go <token>, where the token is a hash of this
exact text. The plan is what the operator checks against the OWNER go: a route, binding, cron, migration or secret
that the go did not name must not go live with it (2026-12-01: a "deploy 489" go also switched on the telemetry
route and D1 binding, which were already in main but had no go of their own).

Sections:
  live / to deploy   the deployed commit (from the deployment message deploy-checked writes) and this checkout's HEAD
  commits            every commit under cloud/ between the two (unknown live commit: says so; the go must cover all)
  routes, crons, bindings (D1, rate limits, plain vars)   added / removed / changed against the live Worker
  secrets            names the new code reads that the live Worker does not hold (the feature stays off or 503s)
  migrations         D1 migration files not yet applied remotely (deploy-checked never applies them)

Live side: the Cloudflare API (token in $CLOUDFLARE_API_TOKEN, as for wrangler) and `wrangler d1 migrations list`.
Tests: DEPLOY_PLAN_LIVE=<json> replaces every live read (see deploy-plan-test.sh).
"""
import json
import os
import re
import subprocess
import sys
import tomllib
import urllib.request
from pathlib import Path

CLOUD = Path(__file__).resolve().parent.parent
API = "https://api.cloudflare.com/client/v4"
MESSAGE_PREFIX = "deploy-checked "
# Names the code reads that look like secrets: env.X_TOKEN, env["X_SECRET"], or a quoted "X_KEY" (worker.js maps routes to
# secret names). Optional knobs such as env.LINKED_ROLES_BATCH are vars with defaults, not secrets.
SECRET_NAME = re.compile(r"""(?:env(?:\.|\[["'])|["'])([A-Z][A-Z0-9_]*_(?:SECRET|TOKEN|KEY))\b""")


class LiveUnreadable(Exception):
    pass


def git(*args):
    return subprocess.run(["git", "-C", str(CLOUD), *args], capture_output=True, text=True, check=False).stdout.strip()


def desired(config_path=CLOUD / "wrangler.toml", src=CLOUD / "src"):
    with open(config_path, "rb") as f:
        cfg = tomllib.load(f)
    routes = set()
    for r in cfg.get("routes", []):
        if isinstance(r, str):
            routes.add(("route", r))
        else:
            routes.add(("domain" if r.get("custom_domain") else "route", r["pattern"]))
    bindings = {}
    for name, value in cfg.get("vars", {}).items():
        bindings[name] = f"var = {json.dumps(str(value))}"
    # The portal origin is deployment configuration kept out of the repo: deploy-checked passes it as --var.
    if os.environ.get("PORTAL_ORIGIN"):
        bindings["PORTAL_ORIGIN"] = f"var = {json.dumps(os.environ['PORTAL_ORIGIN'].rstrip('/'))}"
    for d in cfg.get("d1_databases", []):
        bindings[d["binding"]] = f"D1 {d['database_name']} ({d['database_id']})"
    for r in cfg.get("ratelimits", []):
        s = r.get("simple", {})
        bindings[r["name"]] = f"rate limit {s.get('limit')}/{s.get('period')}s (namespace {r.get('namespace_id')})"
    crons = set(cfg.get("triggers", {}).get("crons", []))
    reads = set()
    for f in sorted(Path(src).glob("*.js")):
        reads.update(SECRET_NAME.findall(f.read_text(encoding="utf-8")))
    migrations = {d["database_name"]: sorted(p.name for p in (CLOUD / d["migrations_dir"]).glob("*.sql"))
                  for d in cfg.get("d1_databases", []) if d.get("migrations_dir")}
    return {"name": cfg["name"], "routes": routes, "bindings": bindings, "crons": crons, "reads": reads,
            "migrations": migrations}


def cf(path):
    token = os.environ.get("CLOUDFLARE_API_TOKEN")
    if not token:
        raise LiveUnreadable("CLOUDFLARE_API_TOKEN is not set")
    req = urllib.request.Request(API + path, headers={"Authorization": f"Bearer {token}"})
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            body = json.load(r)
    except Exception as e:  # network, HTTP or JSON failure: the plan cannot be trusted
        raise LiveUnreadable(f"{path}: {e}") from e
    if not body.get("success"):
        raise LiveUnreadable(f"{path}: {body.get('errors')}")
    return body["result"]


def live_binding_text(b, d1_names):
    t = b.get("type")
    if t == "plain_text":
        return f"var = {json.dumps(b.get('text', ''))}"
    if t == "json":
        return f"var = {json.dumps(json.dumps(b.get('json')))}"
    if t == "d1":
        db = b.get("database_id") or b.get("id")
        return f"D1 {b.get('database_name') or d1_names.get(db, '?')} ({db})"
    if t == "ratelimit":
        s = b.get("simple", {})
        return f"rate limit {s.get('limit')}/{s.get('period')}s (namespace {b.get('namespace_id')})"
    return t


def unapplied(database):
    wr = os.environ.get("WRANGLER", "npx --yes wrangler@4").split()
    out = subprocess.run([*wr, "d1", "migrations", "list", database, "--remote"], cwd=CLOUD, capture_output=True,
                         text=True, timeout=120, check=False)
    text = out.stdout + out.stderr
    if out.returncode != 0:
        raise LiveUnreadable(f"wrangler d1 migrations list {database}: exit {out.returncode}")
    if "No migrations to apply" in text:
        return []
    return sorted(set(re.findall(r"\b([0-9]{4}_[A-Za-z0-9_\-]+\.sql)\b", text)))


def live(want):
    fixture = os.environ.get("DEPLOY_PLAN_LIVE")
    if fixture:
        d = json.loads(Path(fixture).read_text())
        if d.get("unreadable"):
            raise LiveUnreadable(d["unreadable"])
        return {"commit": d.get("commit"), "routes": {tuple(r) for r in d["routes"]},
                "bindings": d["bindings"], "secrets": set(d["secrets"]), "crons": set(d["crons"]),
                "unapplied": d.get("unapplied", {})}
    name = want["name"]
    account = cf("/accounts")[0]["id"]
    deployments = cf(f"/accounts/{account}/workers/scripts/{name}/deployments")["deployments"]
    if not deployments:
        raise LiveUnreadable(f"{name} has no deployment")
    current = deployments[0]
    message = current.get("annotations", {}).get("workers/message", "")
    commit = message[len(MESSAGE_PREFIX):].split()[0] if message.startswith(MESSAGE_PREFIX) else None
    version = max(current["versions"], key=lambda v: v.get("percentage", 0))["version_id"]
    bindings_raw = cf(f"/accounts/{account}/workers/scripts/{name}/versions/{version}")["resources"]["bindings"]
    d1_names = {v.split(" (")[1].rstrip(")"): v.split(" ")[1] for v in want["bindings"].values() if v.startswith("D1 ")}
    bindings, secrets = {}, set()
    for b in bindings_raw:
        if b.get("type") == "secret_text":
            secrets.add(b["name"])
        else:
            bindings[b["name"]] = live_binding_text(b, d1_names)
    routes = {("domain", d["hostname"]) for d in cf(f"/accounts/{account}/workers/domains?service={name}")}
    for zone in {p.split("/")[0].split("*.")[-1] for kind, p in want["routes"] if kind == "route"}:
        zones = cf(f"/zones?name={zone}")
        if zones:
            routes |= {("route", r["pattern"]) for r in cf(f"/zones/{zones[0]['id']}/workers/routes")
                       if r.get("script") == name}
    crons = {s["cron"] for s in cf(f"/accounts/{account}/workers/scripts/{name}/schedules")["schedules"]}
    return {"commit": commit, "routes": routes, "bindings": bindings, "secrets": secrets, "crons": crons,
            "unapplied": {db: unapplied(db) for db in want["migrations"]}}


def plan(want, have, head, commits):
    out = [f"Worker {want['name']}",
           f"  live commit: {have['commit'] or 'UNKNOWN (deployed without a deploy-checked message)'}",
           f"  to deploy:   {head}"]
    out.append("commits under cloud/ since the live commit:")
    if have["commit"] is None:
        out.append("  UNKNOWN: the live commit is not recorded, so the go must cover every change below")
    elif not commits:
        out.append("  none")
    else:
        out += [f"  {c}" for c in commits]
    changes = []
    for kind, p in sorted(want["routes"] - have["routes"]):
        changes.append(f"  + {kind} {p}")
    for kind, p in sorted(have["routes"] - want["routes"]):
        changes.append(f"  - {kind} {p}")
    for c in sorted(want["crons"] - have["crons"]):
        changes.append(f"  + cron {c}")
    for c in sorted(have["crons"] - want["crons"]):
        changes.append(f"  - cron {c}")
    for n in sorted(set(want["bindings"]) | set(have["bindings"])):
        a, b = have["bindings"].get(n), want["bindings"].get(n)
        if a is None:
            changes.append(f"  + binding {n}: {b}")
        elif b is None:
            changes.append(f"  - binding {n}: {a}")
        elif a != b:
            changes.append(f"  ~ binding {n}: {a} -> {b}")
    out.append("goes live (routes, crons, bindings, vars) compared with the live Worker:")
    out += changes or ["  no change"]
    missing = sorted(want["reads"] - set(want["bindings"]) - have["secrets"])
    out.append(f"secrets held live: {', '.join(sorted(have['secrets'])) or 'none'}")
    out.append(f"secrets the new code reads that are NOT set: {', '.join(missing) or 'none'}")
    pending = [f"{db}: {', '.join(files)}" for db, files in sorted(have["unapplied"].items()) if files]
    out.append("D1 migrations not applied remotely (deploy-checked never applies them; each needs its own go):")
    out += [f"  {p}" for p in pending] or ["  none"]
    return "\n".join(out) + "\n"


def main():
    want = desired()
    head = git("rev-parse", "--short=12", "HEAD") or "unknown"
    try:
        have = live(want)
    except LiveUnreadable as e:
        print(f"deploy-plan: cannot read the live Worker: {e}", file=sys.stderr)
        return 2
    commits = []
    if have["commit"] and subprocess.run(["git", "-C", str(CLOUD), "cat-file", "-e", f"{have['commit']}^{{commit}}"],
                                         capture_output=True, check=False).returncode != 0:
        have["commit"] = None  # recorded but not in this checkout's history: treat as unknown
    if have["commit"]:
        commits = git("log", "--format=%h %s", f"{have['commit']}..HEAD", "--", ".").splitlines()
    sys.stdout.write(plan(want, have, head, commits))
    return 0


if __name__ == "__main__":
    sys.exit(main())
