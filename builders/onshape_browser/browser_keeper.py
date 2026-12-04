"""One long-lived Chromium for the Onshape Fixture Builder.

The builder never launches or closes its own browser. A single Chrome for Testing runs with the
builder's profile folder and a local DevTools port; every run attaches to it, works in its own tab
and leaves the window open. The LaunchAgent starts it at login, so the sign-in survives builder
restarts. Onshape's sign-in cookies are session cookies; the profile is set to restore the last
session, which keeps them across a Chrome restart or a Mac reboot, and the builder also keeps a
copy (profile/onshape-session.json) that it adds back if the browser comes up signed out.
"""
import glob
import json
import os
import subprocess
import time
import urllib.request
from pathlib import Path

HERE = Path(__file__).resolve().parent
PROFILE = HERE / "profile"
PORT = 9333
CDP = "http://127.0.0.1:%d" % PORT
AGENT = "xyz.dutchmancad.onshape-browser"
ORIGIN = "https://cad.onshape.com"
SAVED = "onshape-session.json"


def chrome_binary(browsers=None):
    """The newest Playwright-installed Chrome for Testing."""
    root = browsers or os.environ.get("PLAYWRIGHT_BROWSERS_PATH") or str(Path.home() / "Library/Caches/ms-playwright")
    found = sorted(glob.glob(os.path.join(
        root, "chromium-*", "chrome-mac*", "Google Chrome for Testing.app", "Contents", "MacOS",
        "Google Chrome for Testing")), key=lambda p: int(p.split("chromium-")[1].split(os.sep)[0]))
    if not found:
        raise RuntimeError("Chrome for Testing is not installed under %s; run: playwright install chromium" % root)
    return found[-1]


def chrome_args(binary, profile=PROFILE):
    # --use-mock-keychain keeps the cookie encryption the profile was created with by Playwright.
    return [binary, "--user-data-dir=%s" % profile, "--remote-debugging-port=%d" % PORT,
            "--remote-debugging-address=127.0.0.1", "--use-mock-keychain", "--no-first-run",
            "--no-default-browser-check", ORIGIN + "/documents"]


def keep_session_cookies(profile=PROFILE):
    """Sets 'Continue where you left off', under which Chrome keeps session cookies on restart.
    Only call while this profile's Chrome is not running: Chrome rewrites the file on exit."""
    prefs = Path(profile) / "Default" / "Preferences"
    data = json.loads(prefs.read_text()) if prefs.is_file() else {}
    session = data.setdefault("session", {})
    if session.get("restore_on_startup") == 1:
        return False
    session["restore_on_startup"] = 1
    prefs.parent.mkdir(parents=True, exist_ok=True)
    prefs.write_text(json.dumps(data))
    return True


def alive(timeout=2.0):
    try:
        with urllib.request.urlopen(CDP + "/json/version", timeout=timeout) as reply:
            return reply.status == 200
    except OSError:
        return False


def agent_plist(binary, profile=PROFILE, log=None):
    log = log or str(HERE / "out" / "browser.log")
    args = "".join("    <string>%s</string>\n" % a for a in chrome_args(binary, profile))
    return ("<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n"
            "<!DOCTYPE plist PUBLIC \"-//Apple//DTD PLIST 1.0//EN\" \"http://www.apple.com/DTDs/PropertyList-1.0.dtd\">\n"
            "<plist version=\"1.0\">\n<dict>\n"
            "  <key>Label</key><string>%s</string>\n"
            "  <key>ProgramArguments</key>\n  <array>\n%s  </array>\n"
            "  <key>RunAtLoad</key><true/>\n"
            "  <key>KeepAlive</key><dict><key>SuccessfulExit</key><false/></dict>\n"
            "  <key>StandardOutPath</key><string>%s</string>\n"
            "  <key>StandardErrorPath</key><string>%s</string>\n"
            "</dict>\n</plist>\n") % (AGENT, args, log, log)


def ensure_running(profile=PROFILE, wait_s=60, run=subprocess.run, sleep=time.sleep, check=alive):
    """Starts the browser through its LaunchAgent unless it already answers on the port."""
    if check():
        return False
    keep_session_cookies(profile)
    uid = os.getuid()
    plist = Path.home() / "Library/LaunchAgents" / (AGENT + ".plist")
    if run(["launchctl", "print", "gui/%d/%s" % (uid, AGENT)], capture_output=True).returncode != 0:
        run(["launchctl", "bootstrap", "gui/%d" % uid, str(plist)], capture_output=True)
    run(["launchctl", "kickstart", "gui/%d/%s" % (uid, AGENT)], capture_output=True)
    for _ in range(int(wait_s)):
        if check():
            return True
        sleep(1)
    raise RuntimeError("the builder's Chromium did not start (see out/browser.log)")


def attach(pw, profile=PROFILE, log=print):
    """The running browser's context, signed in again from the saved copy when it came up signed out.
    Nothing here closes the browser; the caller only drops its connection."""
    ensure_running(profile)
    browser = pw.chromium.connect_over_cdp(CDP)
    context = browser.contexts[0]
    saved = Path(profile) / SAVED
    if saved.is_file() and not any(c.get("name") == "on-session-id" for c in context.cookies(ORIGIN)):
        try:
            context.add_cookies(json.loads(saved.read_text()))
            log("restored the saved Onshape session")
        except Exception as exc:
            log("saved session not restored: %s" % exc)
    return browser, context


def save_session(context, profile=PROFILE):
    saved = Path(profile) / SAVED
    saved.write_text(json.dumps([c for c in context.cookies() if "onshape.com" in c.get("domain", "")]))
    saved.chmod(0o600)


def builder_page(context):
    """The builder's own tab: reused from the last run when it is still open, else a new one."""
    for page in context.pages:
        try:
            if page.evaluate("() => window.name") == "fixture-builder":
                return page
        except Exception:
            continue
    page = context.new_page()
    page.goto(ORIGIN + "/documents", wait_until="domcontentloaded")
    page.evaluate("() => { window.name = 'fixture-builder'; }")
    return page


KEEPALIVE_AGENT = "xyz.dutchmancad.onshape-keepalive"
KEEPALIVE_S = 900
SESSION_PING_JS = """
async () => {
  const r = await fetch("/api/v10/users/sessioninfo", {credentials: "same-origin",
                                                       headers: {Accept: "application/json;charset=UTF-8; qs=0.09"}});
  return r.status;
}
"""


def keepalive(pw, profile=PROFILE, check=alive, log=print):
    """One session request from an open Onshape tab, so the sign-in does not lapse while the
    builder waits out a long hold. It never opens, navigates or closes a page, and it does nothing
    when the browser is down. A signed-in answer refreshes the saved session copy."""
    if not check():
        log("keepalive: browser not running")
        return None
    browser = pw.chromium.connect_over_cdp(CDP)
    context = browser.contexts[0]
    for page in context.pages:
        if not page.url.startswith(ORIGIN):
            continue
        try:
            status = page.evaluate(SESSION_PING_JS)
        except Exception:
            continue  # the page navigated mid-request
        if status == 200:
            save_session(context, profile)
        log("keepalive: sessioninfo %s from %s" % (status, ORIGIN))
        return status
    log("keepalive: no Onshape tab open")
    return None


def keepalive_plist(python, log=None):
    log = log or str(HERE / "out" / "keepalive.log")
    return ("<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n"
            "<!DOCTYPE plist PUBLIC \"-//Apple//DTD PLIST 1.0//EN\" \"http://www.apple.com/DTDs/PropertyList-1.0.dtd\">\n"
            "<plist version=\"1.0\">\n<dict>\n"
            "  <key>Label</key><string>%s</string>\n"
            "  <key>ProgramArguments</key>\n  <array>\n"
            "    <string>%s</string>\n    <string>%s</string>\n    <string>keepalive</string>\n  </array>\n"
            "  <key>StartInterval</key><integer>%d</integer>\n"
            "  <key>StandardOutPath</key><string>%s</string>\n"
            "  <key>StandardErrorPath</key><string>%s</string>\n"
            "</dict>\n</plist>\n") % (KEEPALIVE_AGENT, python, HERE / "browser_keeper.py", KEEPALIVE_S, log, log)


if __name__ == "__main__":
    import sys
    if sys.argv[1:] == ["keepalive"]:
        from playwright.sync_api import sync_playwright
        with sync_playwright() as pw:
            keepalive(pw, log=lambda m: print(time.strftime("%Y-%m-%dT%H:%M:%S ") + m, flush=True))
    elif sys.argv[1:] == ["keepalive-plist"]:
        sys.stdout.write(keepalive_plist(sys.executable))
    else:
        sys.exit("usage: browser_keeper.py keepalive | keepalive-plist")
