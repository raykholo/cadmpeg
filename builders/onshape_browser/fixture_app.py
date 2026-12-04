#!/usr/bin/env python3
"""Onshape Fixture Builder app entry: one sitting, self-checking.

Double-clicking the app runs this. It attaches to the builder's long-lived Chromium window (starting
it if needed, never closing it), waits for you to be signed in, reads the API call counter on https://cad.onshape.com/user/developer, builds the recipes
of the sitting (P01a unless next-run.json names others, at most 10), reads the counter again
(at once and 2 minutes later), writes proof.json next to the run folder and shows a summary page.
"""
import json
import re
import sys
import time
import traceback
from datetime import datetime, timezone
from pathlib import Path

import onshape_browser as ob

HOME = Path(__file__).resolve().parent
OUT = Path("/Users/Shared/OnshapeFixtureBuilder/out")
PLAN = HOME / "next-run.json"
DEVELOPER = ob.ORIGIN + "/user/developer"
SETTLE_S = 120


def read_counter(page, shots, label):
    """The developer page's text, any 'API calls' style numbers in it, and a screenshot."""
    print("reading %s (%s)" % (DEVELOPER, label), flush=True)
    page.goto(DEVELOPER, wait_until="domcontentloaded")
    time.sleep(10)  # the page is a single-page app; it never goes network-idle
    text = page.inner_text("body")
    page.screenshot(path=str(shots / ("developer-%s.png" % label)), full_page=True)
    (shots / ("developer-%s.txt" % label)).write_text(text, encoding="utf-8")
    return dict(parse_counter(text), at=datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"), url=page.url)


def parse_counter(text):
    """The yearly request count from the developer page. The page shows it under a 'Requests' column
    header as '<used> / <limit> (<percent>)', on a line of its own."""
    lines = [l.strip() for l in text.splitlines() if re.search(r"\bAPI\b|\bcalls?\b|\brequests?\b", l, re.I)]
    used = None
    match = re.search(r"Annual API limits.*?\bRequests\b.*?\n\s*([\d,]+)\s*/\s*([\d,]+)", text, re.S | re.I)
    if match:
        used = {"used": int(match.group(1).replace(",", "")), "limit": int(match.group(2).replace(",", ""))}
    return {"api_lines": lines[:40], "count_lines": [match.group(0).splitlines()[-1].strip()] if match else [],
            "requests": used, "no_api_access": used is None}


def summary_html(proof):
    rows = "".join("<tr><td>%s</td><td>%s</td><td>%s</td></tr>" % (r["id"], r["status"], r.get("error", ""))
                   for r in proof.get("results", []))
    same = proof.get("counter_unchanged")
    verdict = {True: "API counter did not move.", False: "API counter changed: see proof.json.",
               None: "Counter not compared (not found on the developer page)."}[same]
    return ("<html><body style='font:16px -apple-system,sans-serif;margin:40px'>"
            "<h1>Onshape Fixture Builder</h1><p><b>%s</b></p><p>%d requests through the browser session, no API keys.</p>"
            "<table border=1 cellpadding=6>%s</table><p>%s</p><p>Leave this window open: the next run reuses it and its sign-in.</p></body></html>"
            % (verdict, proof.get("requests", 0), rows, proof.get("error", "")))


THROTTLED = OUT / "throttled-until"


def throttle_until(results, now):
    """When a result says Onshape answered 429, the epoch second its Retry-After ends (at least an hour)."""
    waits = [int(m.group(1)) if m.group(1) else 0
             for r in results for m in [re.search(r"Onshape throttled .*?Retry-After (\d+)?", r.get("error") or "")] if m]
    if not waits:
        return None
    return int(now) + max(3600, max(waits))


def main():
    OUT.mkdir(exist_ok=True)
    if THROTTLED.is_file() and time.time() < float(THROTTLED.read_text().split()[0]):
        until = datetime.fromtimestamp(float(THROTTLED.read_text().split()[0]), timezone.utc)
        print("Onshape throttled this account; no requests before %s (Retry-After)." % until.isoformat(), flush=True)
        return 2
    plan = json.loads(PLAN.read_text()) if PLAN.is_file() else {"only": ["P01a"], "check_counter": True}
    designs = ob.select(plan["only"])
    OUT.mkdir(exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    proof_dir = OUT / ("sitting-" + stamp)
    proof_dir.mkdir()
    proof = {"plan": {k: v for k, v in plan.items() if k != "allow_public_account"}, "started": stamp, "status": "running"}
    (proof_dir / "proof.json").write_text(json.dumps(proof, indent=2))
    from playwright.sync_api import sync_playwright
    import browser_keeper
    with sync_playwright() as pw:
        # Attach to the one long-lived Chromium (started by its LaunchAgent if it is not running).
        # Nothing below closes it: the window and the sign-in stay for the next run.
        _browser, context = browser_keeper.attach(pw, log=lambda m: print(m, flush=True))
        page = browser_keeper.builder_page(context)
        try:
            proof["status"] = "waiting for sign-in"
            (proof_dir / "proof.json").write_text(json.dumps(proof, indent=2))
            ob.wait_signed_in(page, timeout=int(plan.get("sign_in_wait_s", 12 * 3600)))
            browser_keeper.save_session(context)
            user = ob.session_user(page) or {}
            allowed = plan.get("allow_public_account") or {}
            allow_public = bool(allowed) and (
                (allowed.get("id") and allowed["id"] == user.get("id"))
                or (not allowed.get("id") and allowed.get("name") and allowed["name"] == user.get("name")))
            if allowed and not allow_public:
                raise RuntimeError("signed-in account is not allowed to publish; nothing built")
            proof["public_documents_allowed"] = allow_public
            proof["status"] = "building"
            (proof_dir / "proof.json").write_text(json.dumps(proof, indent=2, default=str))
            print("signed in; building %s" % plan["only"], flush=True)
            if plan.get("check_counter", True):
                proof["counter_before"] = read_counter(page, proof_dir, "before")
            page.goto(ob.ORIGIN + "/documents", wait_until="domcontentloaded")
            client_box = {}
            original = ob.BrowserClient.__init__

            def init(self, *a, **k):
                original(self, *a, **k)
                client_box["c"] = self
            ob.BrowserClient.__init__ = init
            try:
                results = ob.build(page, str(proof_dir), designs, int(plan.get("max_requests", 150)), True,
                                   allow_public=allow_public)
            finally:
                ob.BrowserClient.__init__ = original
            proof["results"] = results
            proof["requests"] = client_box["c"].calls if "c" in client_box else 0
            proof["public_documents"] = len(client_box["c"].public_documents) if "c" in client_box else 0
            if plan.get("check_counter", True):
                proof["counter_after"] = read_counter(page, proof_dir, "after")
                time.sleep(SETTLE_S)
                proof["counter_after_2min"] = read_counter(page, proof_dir, "after-2min")
                b = proof["counter_before"]["requests"]
                proof["counter_unchanged"] = (None if b is None else
                                              b == proof["counter_after"]["requests"]
                                              == proof["counter_after_2min"]["requests"])
            until = throttle_until(results, time.time())
            if until:
                # A 429 stops the whole run, not just this sitting: no new sitting before Retry-After ends.
                THROTTLED.write_text("%d\n" % until)
                proof["status"] = "throttled"
                proof["throttled_until"] = datetime.fromtimestamp(until, timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
            else:
                proof["status"] = "done"
        except Exception as exc:
            proof["status"] = "failed"
            proof["error"] = "%s: %s" % (type(exc).__name__, exc)
            proof["traceback"] = traceback.format_exc()
        finally:
            (proof_dir / "proof.json").write_text(json.dumps(proof, indent=2, default=str))
            (OUT / "LATEST").write_text(proof_dir.name + "\n")
            try:
                page.set_content(summary_html(proof))
            except Exception:
                pass
    if PLAN.is_file() and proof["status"] == "done":
        PLAN.rename(proof_dir / "next-run.json")
    return 0 if proof["status"] == "done" else 1


if __name__ == "__main__":
    sys.exit(main())
