#!/usr/bin/env python3
"""Turn `cargo audit --json` output into the one open "Dependency advisories" issue.

usage: advisories.py audit.json     (env: FORGEJO_API, FORGEJO_TOKEN)
Exits 1 when there are vulnerabilities, so the workflow run goes red.
"""
import datetime
import json
import os
import sys
import urllib.request

TITLE = "Dependency advisories"


def findings(report):
    rows = []
    for v in (report.get("vulnerabilities") or {}).get("list") or []:
        adv, pkg = v.get("advisory") or {}, v.get("package") or {}
        fixed = ", ".join((v.get("versions") or {}).get("patched") or []) or "none yet"
        rows.append((pkg.get("name", "?"), pkg.get("version", "?"), adv.get("id", "?"),
                     adv.get("cvss") or "unrated", fixed))
    return rows


def table(rows):
    lines = ["| Package | Installed | Advisory | Severity | Fixed in |", "|---|---|---|---|---|"]
    lines += ["| " + " | ".join(r) + " |" for r in rows]
    return "\n".join(lines)


def api(method, path, body=None):
    req = urllib.request.Request(
        os.environ["FORGEJO_API"] + path, method=method,
        data=None if body is None else json.dumps(body).encode(),
        headers={"Authorization": "token " + os.environ["FORGEJO_TOKEN"],
                 "Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=30) as r:
        return json.load(r)


def open_issue():
    for page in range(1, 11):
        batch = api("GET", f"/issues?state=open&type=issues&limit=50&page={page}")
        for i in batch:
            if i.get("title") == TITLE:
                return i
        if len(batch) < 50:
            return None
    return None


def label_ids():
    try:
        return [l["id"] for l in api("GET", "/labels?limit=100") if l.get("name") == "security"]
    except Exception:
        return []


def main():
    with open(sys.argv[1]) as f:
        text = f.read()
    if not text.strip():
        # cargo-audit printed nothing on stdout: it broke before auditing (its database, its install).
        try:
            code = open("audit.exit").read().strip()
        except OSError:
            code = "?"
        sys.exit(f"cargo-audit produced no report (exit {code})")
    report = json.loads(text)
    # A failed audit (no advisory database, unreadable lock file) is not a clean result.
    if not isinstance(report.get("vulnerabilities"), dict):
        sys.exit("cargo audit gave no result")
    rows = findings(report)
    today = datetime.date.today().isoformat()
    issue = open_issue()
    if rows:
        body = f"Checked {today}. Vulnerabilities in the locked dependencies:\n\n{table(rows)}\n"
        if issue:
            api("PATCH", f"/issues/{issue['number']}", {"body": body})
        else:
            api("POST", "/issues", {"title": TITLE, "body": body, "labels": label_ids()})
        print(table(rows))
        return 1
    if issue:
        api("POST", f"/issues/{issue['number']}/comments", {"body": f"No advisories as of {today}."})
        api("PATCH", f"/issues/{issue['number']}", {"state": "closed"})
    print("no advisories")
    return 0


if __name__ == "__main__":
    sys.exit(main())
