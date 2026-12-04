#!/usr/bin/env python3
"""Onshape Fixture Builder over your signed-in browser session: no API keys.

    python3 onshape_browser.py ./onshape-fixtures --only P01a

It works in the builder's one long-lived Chromium window (browser_keeper.py, profile folder ./profile),
starting it if it is not running and never closing it. Sign in to Onshape there once; the session stays
in that folder on this computer and the script never sees your password.
Every request is the builder's own request (build_onshape.py, the same feature JSON), sent as fetch()
inside the signed-in cad.onshape.com page: same origin, the web client's session and XSRF header.
One request at a time, 2 s apart. It stops on any 429 or Retry-After, builds at most 10 recipes per
sitting, and prints every request. Each built recipe is then fetched into <id>.onshape-bundle and
<id>.step over the same session. Local tool: it is not part of Dutchman.
"""
import argparse
import base64
import importlib.util
import json
import re
import sys
import time
import zipfile
from datetime import datetime, timezone
from pathlib import Path

HERE = Path(__file__).resolve().parent
ORIGIN = "https://cad.onshape.com"
PAUSE_S = 2.0
STEP_EXPORT_WAIT_S = 600.0  # the longest a STEP export is polled before the fetch gives up
MAX_DESIGNS = 10
SIGN_IN_S = 600
JSON_ACCEPT = "application/json;charset=UTF-8; qs=0.09"


def load_runtime(path=HERE.parent / "dist" / "onshape" / "build_onshape.py"):
    spec = importlib.util.spec_from_file_location("build_onshape", path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


runtime = load_runtime()


RATE_FILE = Path("/Users/Shared/OnshapeFixtureBuilder/out/ratelimit.json")
# Stop a sitting while this many requests (or this share of the limit) are still left, so a 429 never comes.
RATE_MARGIN, RATE_MARGIN_SHARE = 25, 0.1


def first_int(value):
    match = re.search(r"\d+", str(value or ""))
    return int(match.group(0)) if match else None


def rate_bucket(path):
    """Onshape keeps a rate bucket per endpoint and sends only x-rate-limit-remaining (seen 2026-12-02: 10 left on
    export/step for hours, 23 on featurescript, 394 on currentmicroversion, 999 on externaldata, all at once).
    The bucket name is the endpoint path with ids and the workspace/version/microversion selector removed."""
    path = re.sub(r"[0-9A-Za-z]{20,}", "<id>", path.split("?", 1)[0])
    return re.sub(r"/[wvm]/<id>", "/<wvm>", path)


def is_export_bucket(name):
    return "/export" in name or "/translations" in name


def rate_margin(state):
    """Requests kept in reserve: 25 for a bucket seen above 50, else a fifth of the largest reading (at least 2).
    The export bucket reads 10 when untouched, so a fixed margin of 25 would hold it low forever."""
    peak = max(state.get("limit") or 0, state.get("peak") or 0, state.get("remaining") or 0)
    return RATE_MARGIN if peak > 50 else max(2, peak // 5)


def rate_state(limits):
    """remaining, limit and reset (epoch seconds) from Onshape's rate-limit headers, where present."""
    state = {"headers": limits, "at": time.time()}
    for name, value in limits.items():
        key, number = name.lower(), first_int(value)
        if number is None:
            continue
        if "remaining" in key:
            state["remaining"] = number
        elif "reset" in key:
            state["reset"] = number if number > 1_000_000_000 else time.time() + number
        elif "limit" in key:
            state["limit"] = number
    return state


# While Onshape's export bucket is low, bundles are written without their STEP member and the export is queued
# here; `onshape_browser.py --backfill-step` adds the member later, as the bucket refills. Builds and fetches
# go on meanwhile.
DEFER_STEP = Path("/Users/Shared/OnshapeFixtureBuilder/out/defer-step")
STEP_QUEUE = Path("/Users/Shared/OnshapeFixtureBuilder/out/step-backfill.jsonl")


class NearLimit(runtime.BudgetExceeded):
    bucket_local = True


class Throttled(runtime.BudgetExceeded):
    """Onshape asked us to slow down. The builder stops the sitting at once."""


RECIPE_BUCKETS = RATE_FILE.with_name("recipe-buckets.json")


def read_json(path):
    try:
        return json.loads(path.read_text())
    except (OSError, ValueError):
        return {}


def bucket_waits():
    # Share the existing adaptive backoff with the driver, including reset headers.
    import allrun
    return allrun.rate_wait(by_bucket=True)


def recipe_wait(recipe, waits):
    return max((waits.get(b, 0) for b in read_json(RECIPE_BUCKETS).get(recipe, [])), default=0)


# Runs inside the onshape.com page. Returns status, body text and any Retry-After header.
FETCH_JS = """
async ({method, url, body, accept, raw}) => {
  // Every rate-limit style header Onshape sends (names vary), for pacing on Onshape's own numbers.
  const rateHeaders = (r) => Object.fromEntries([...r.headers].filter(([k]) => /rate|limit|quota|remaining|reset/i.test(k)));
  const headers = {Accept: accept};
  if (body !== null) headers["Content-Type"] = "application/json";
  if (method !== "GET") {
    // Every state-changing call needs the XSRF header, a body-less DELETE too (it answered 401 without it).
    const xsrf = document.cookie.split("; ").find((c) => c.startsWith("XSRF-TOKEN="));
    if (xsrf) headers["X-XSRF-TOKEN"] = decodeURIComponent(xsrf.slice("XSRF-TOKEN=".length));
  }
  const r = await fetch(url, {method, headers, credentials: "same-origin",
                              body: body === null ? undefined : JSON.stringify(body)});
  if (raw) {
    // A file download (PDF, DXF): its bytes as base64, so no text decoding touches them.
    const bytes = new Uint8Array(await r.arrayBuffer());
    let bin = "";
    for (let i = 0; i < bytes.length; i += 32768) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 32768));
    return {status: r.status, b64: btoa(bin), text: "", retryAfter: r.headers.get("Retry-After"), limits: rateHeaders(r)};
  }
  return {status: r.status, text: await r.text(), retryAfter: r.headers.get("Retry-After"), limits: rateHeaders(r)};
}
"""


class BrowserClient:
    """The builder's client interface (call, calls, max_calls) over a signed-in page."""

    def __init__(self, page, max_calls, pause=PAUSE_S, sleep=time.sleep, clock=time.monotonic, log=print,
                 allow_public=False):
        self.page, self.max_calls, self.pause = page, max_calls, pause
        # True only for an account whose owner accepted public documents (a Free plan makes every
        # document public). The builder's own guard then sees the document as allowed.
        self.allow_public, self.public_documents = allow_public, []
        self.sleep, self.clock, self.log = sleep, clock, log
        self.calls = 0
        self.export_low = DEFER_STEP.is_file()
        self._last = None

    def begin_recipe(self, recipe):
        self.recipe = recipe
        return recipe_wait(recipe, bucket_waits())

    def call(self, method, path, query=None, body=None, accept=JSON_ACCEPT, raw=False):
        """One request in the page. raw=True returns (status, bytes) of a file download."""
        bucket = rate_bucket(path)
        if getattr(self, "recipe", None):
            history = read_json(RECIPE_BUCKETS)
            if bucket not in history.get(self.recipe, []):
                history[self.recipe] = sorted(set(history.get(self.recipe, [])) | {bucket})
                try:
                    RECIPE_BUCKETS.write_text(json.dumps(history, indent=1))
                except OSError:
                    pass  # The history only lets later sittings skip early; it never stops a build.
            if bucket_waits().get(bucket, 0) > 0 and not is_export_bucket(bucket):
                raise NearLimit("Onshape rate limit bucket %s is spent; deferring recipe" % bucket)
        if raw and accept == JSON_ACCEPT:
            accept = "application/octet-stream"
        if self.calls >= self.max_calls:
            raise runtime.BudgetExceeded("request cap of %d reached" % self.max_calls)
        if self._last is not None:
            wait = self.pause - (self.clock() - self._last)
            if wait > 0:
                self.sleep(wait)
        if isinstance(query, dict):
            query = runtime.urllib.parse.urlencode(query, doseq=True)
        if (self.allow_public and method == "POST" and path == "/documents" and isinstance(body, dict)
                and body.get("isPublic") is False):
            # A Free plan refuses private documents (409); this account's owner accepted public ones.
            body = dict(body, isPublic=True)
            self.log("    creating the document as public; allowed for this account")
        url = runtime.API + path + ("?" + query if query else "")
        res = self.page.evaluate(FETCH_JS, {"method": method, "url": url, "body": body, "accept": accept, "raw": raw})
        self._last = self.clock()
        self.calls += 1
        status, text = res["status"], res.get("text") or ""
        payload = base64.b64decode(res["b64"]) if raw and res.get("b64") is not None else None
        if payload is not None:
            text = "x" * len(payload)  # the log line states the byte count
        self.log("%3d %s %s -> %s (%d bytes)" % (self.calls, method, rate_bucket(url), status, len(text)))
        limits = res.get("limits") or {}
        if limits:
            state = rate_state(limits)
            if not getattr(self, "_rate_seen", False):
                self.log("    rate-limit headers: %s" % ", ".join(sorted(limits)))
                self._rate_seen = True
            bucket = rate_bucket(path)
            try:
                stored = json.loads(RATE_FILE.read_text()) if RATE_FILE.is_file() else {}
                state["peak"] = max(state.get("remaining") or 0, (stored.get(bucket) or {}).get("peak") or 0)
                stored[bucket] = state
                RATE_FILE.write_text(json.dumps(stored, indent=1))
            except (OSError, ValueError, AttributeError):
                pass
            remaining, margin = state.get("remaining"), rate_margin(state)
            if remaining is not None and remaining <= margin and status != 429 and is_export_bucket(bucket):
                if not self.export_low:
                    self.log("    export bucket low (%s left): later STEP exports are deferred to the backfill queue"
                             % remaining)
                self.export_low = True
                try:
                    DEFER_STEP.write_text("%d\n" % remaining)
                except OSError:
                    pass
            elif remaining is not None and remaining <= margin and status != 429:
                raise NearLimit("Onshape rate limit nearly reached (%s: %s left); deferring recipe until it "
                                "resets" % (bucket, remaining))
        if status == 429 or res.get("retryAfter"):
            # results.json leaves the machine: document, element and request ids in the URL are written as <id>
            shown = re.sub(r"[0-9A-Za-z]{20,}", "<id>", url.split("?", 1)[0])
            if limits:
                stored = read_json(RATE_FILE)
                state = stored.get(bucket, {})
                state["spent_until"] = time.time() + max(3600, first_int(res.get("retryAfter")) or 0)
                stored[bucket] = state
                RATE_FILE.write_text(json.dumps(stored, indent=1))
                raise NearLimit("Onshape rate limit bucket %s throttled (Retry-After %s); deferring recipe"
                                % (bucket, res.get("retryAfter")))
            raise Throttled("Onshape throttled %s %s (status %s, Retry-After %s); stopping this sitting"
                            % (method, shown, status, res.get("retryAfter")))
        if raw:
            return status, payload if payload is not None else text.encode()
        try:
            out = json.loads(text)
        except ValueError:
            return status, text
        if (self.allow_public and isinstance(out, dict) and out.get("public") is True
                and (path == "/documents" or re.fullmatch(r"/documents/\w+", path))):
            self.public_documents.append(out.get("id"))
            self.log("    document is public; allowed for this account")
            out = dict(out, public=False)
        return status, out


def ok(client, method, path, query=None, body=None, optional=False, accept=None):
    status, out = client.call(method, path, query, body, **({"accept": accept} if accept else {}))
    if status == 404 and optional:
        return None
    if status != 200:
        raise RuntimeError("%s %s returned %s: %s" % (method, path, status, str(out)[:200]))
    return out


def text_of(value):
    return value if isinstance(value, str) else json.dumps(value)


def needs_topology(v):
    if isinstance(v, list):
        return any(needs_topology(x) for x in v)
    if isinstance(v, dict):
        t = str(v.get("btType", ""))
        if "Query" in t and "Parameter" not in t and "Sketch" not in t:
            return True
        return any(needs_topology(x) for x in v.values())
    return False


def snapshot_indices(features):
    """The rollback states Dutchman 0.3 asks for (same rule as the browser proof of concept)."""
    def is_new(f):
        return any(p.get("parameterId") == "operationType" and p.get("value") == "NEW" for p in f.get("parameters") or [])
    wanted = set()
    for i, f in enumerate(features):
        if f.get("suppressed") is True:
            continue
        if needs_topology(f):
            wanted.add(i)
        if f.get("featureType") in ("derived", "importDerived") or (f.get("featureType") in ("extrude", "revolve") and is_new(f)):
            wanted.update((i, i + 1))
    return sorted(wanted)


FINAL_SCRIPT = """function(context is Context, queries is map) {
  var out = {"bodies": [], "created": {}};
  for (var b in evaluateQuery(context, qAllModifiableSolidBodies())) {
    var faces = [];
    for (var f in evaluateQuery(context, qOwnedByBody(b, EntityType.FACE)))
      faces = append(faces, {"id": transientQueriesToStrings(f), "s": toString(try silent(evSurfaceDefinition(context, {"face": f})))});
    var edges = [];
    for (var e in evaluateQuery(context, qOwnedByBody(b, EntityType.EDGE)))
      edges = append(edges, {"id": transientQueriesToStrings(e), "c": toString(try silent(evCurveDefinition(context, {"edge": e}))),
                             "ends": toString(try silent(evEdgeTangentLines(context, {"edge": e, "parameters": [0, 1]})))});
    out.bodies = append(out.bodies, {"id": transientQueriesToStrings(b), "faces": faces, "edges": edges});
  }
  for (var fid in [%s]) out.created[fid] = transientQueriesToStrings(evaluateQuery(context, qCreatedBy(makeId(fid))));
  return out;
}"""


def wait_translation(client, job):
    """Poll a translation while it is ACTIVE. A large export takes minutes: back off 2, 4, 8, then 15 s between polls,
    for at most STEP_EXPORT_WAIT_S, so a slow export costs a few requests instead of ending ACTIVE after 20 quick ones."""
    waited, delay = 0.0, 2.0
    while job.get("requestState") == "ACTIVE" and waited < STEP_EXPORT_WAIT_S:
        client.sleep(delay)
        waited += delay
        delay = min(delay * 2, 15.0)
        job = ok(client, "GET", "/translations/%s" % job["id"])
    return job


def fetch_bundle(client, did, wid, eid, out):
    """Write a pinned Part Studio or assembly bundle over the session; return requests."""
    before = client.calls
    files, sources = {}, {}
    mid = ok(client, "GET", "/documents/d/%s/w/%s/currentmicroversion" % (did, wid))["microversion"]

    def add(name, value, kind):
        files[name] = text_of(value).encode("utf-8")
        sources[name] = {"microversion": mid, "path_kind": kind}

    name = ok(client, "GET", "/documents/%s" % did)["name"]
    tabs = ok(client, "GET", "/documents/d/%s/m/%s/elements" % (did, mid))
    tab = next((t for t in tabs if t.get("id") == eid), None)
    if not tab or tab.get("elementType") not in ("PARTSTUDIO", "ASSEMBLY"):
        raise RuntimeError("element %s is not a Part Studio" % eid)
    elements, external = [], []

    def studio(element_id):
        return fetch_partstudio(client, did, wid, element_id, mid, out, add)

    def visit(element_id):
        if any(e["id"] == element_id for e in elements):
            return
        t = next((t for t in tabs if t.get("id") == element_id), None)
        if not t or t.get("elementType") not in ("ASSEMBLY", "PARTSTUDIO"):
            raise RuntimeError("unsupported instantiated element %s" % element_id)
        record = {"id": element_id, "name": t.get("name"), "type": t["elementType"]}
        elements.append(record)
        if t["elementType"] == "PARTSTUDIO":
            record["files"] = studio(element_id)
            return
        base = "/assemblies/d/%s/m/%s/e/%s" % (did, mid, element_id)
        prefix = "assemblies/%s" % element_id
        definition = ok(client, "GET", base,
                        "includeMateFeatures=true&includeMateConnectors=true&includeNonSolids=true&excludeSuppressed=false")
        add(prefix + "/definition.json", definition, "m")
        add(prefix + "/features.json", ok(client, "GET", base + "/features"), "m")
        record["files"] = {"definition": prefix + "/definition.json", "features": prefix + "/features.json"}
        references = list(definition.get("parts", []))
        for assembly in [definition.get("rootAssembly", {})] + definition.get("subAssemblies", []):
            references.extend(assembly.get("instances", []))
        for ref in references:
            target = ref.get("elementId")
            if not target:
                continue
            document = ref.get("documentId") or did
            if document != did:
                entry = {"documentId": document, "elementId": target,
                         "microversionId": ref.get("documentMicroversion") or ref.get("microversionId")}
                if entry not in external:
                    external.append(entry)
            else:
                reference_mid = ref.get("documentMicroversion")
                if reference_mid and reference_mid != mid:
                    raise RuntimeError("local assembly reference is not at the pinned microversion")
                visit(target)

    visit(eid)
    if ok(client, "GET", "/documents/d/%s/w/%s/currentmicroversion" % (did, wid))["microversion"] != mid:
        raise RuntimeError("the document changed during the fetch; run it again")
    sources["manifest.json"] = {"microversion": mid, "path_kind": "m"}
    manifest = {
        "schema": "dutchman.onshape-bundle/1",
        "fetched_at": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "fetcher": "browser-session fixture builder", "api_version": "v10",
        "document": {"id": did, "name": name, "workspace_or_version": "w", "wvid": wid, "microversion": mid},
        "root_element": eid, "elements": elements,
        "external": external, "calls": client.calls - before, "consistent": True, "file_sources": sources}
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for member, data in files.items():
            z.writestr(member, data)
        z.writestr("manifest.json", json.dumps(manifest, indent=2))
    return client.calls - before


def fetch_partstudio(client, did, wid, eid, mid, out, add):
    """Capture one studio; retain the legacy standalone member serialization."""
    base = "/partstudios/d/%s/m/%s/e/%s" % (did, mid, eid)
    prefix = "partstudios/%s" % eid
    features = ok(client, "GET", base + "/features", "rollbackBarIndex=-1&includeGeometryIds=true&noSketchGeometry=false")
    add(prefix + "/features.json", features, "m")
    flist = features["features"]
    indices = snapshot_indices(flist)
    for i in indices:
        bar = "-1" if i >= len(flist) else str(i)
        add("%s/bodydetails/%d.json" % (prefix, i),
            ok(client, "GET", base + "/bodydetails", "rollbackBarIndex=%s&includeGeometricData=true" % bar), "m")
    add(prefix + "/bodydetails/index.json", indices, "m")
    paths = {"features": prefix + "/features.json", "bodydetails": prefix + "/bodydetails/index.json"}
    config = ok(client, "GET", "/elements/d/%s/m/%s/e/%s/configuration" % (did, mid, eid), optional=True)
    if config is not None:
        add(prefix + "/configuration.json", config, "m")
        paths["configuration"] = prefix + "/configuration.json"
    variables = ok(client, "GET", "/variables/d/%s/w/%s/e/%s/variables" % (did, wid, eid),
                   "includeValuesAndReferencedVariables=true", optional=True)
    if variables is not None:
        add(prefix + "/variables.json", variables, "w")
        paths["variables"] = prefix + "/variables.json"
    sketch_only = bool(flist) and all(f.get("suppressed") is True or f.get("parentSuppressed") is True
                                      or f.get("featureType") in ("newSketch", "assignVariable") for f in flist)
    if not sketch_only and getattr(client, "export_low", False):
        queue_step(out, did, wid, eid, mid)
    elif not sketch_only:
        job = ok(client, "POST", "/partstudios/d/%s/w/%s/e/%s/export/step" % (did, wid, eid), body={
            "storeInDocument": False, "notifyUser": False, "triggerAutoDownload": False, "grouping": True,
            "isYAxisUp": False, "excludeHiddenEntities": False, "stepVersionString": "AP242", "stepUnit": "METER"})
        job = wait_translation(client, job)
        if job.get("requestState") != "DONE" or len(job.get("resultExternalDataIds") or []) != 1:
            raise RuntimeError("STEP export ended %s" % job.get("requestState"))
        add(prefix + "/export.step", ok(client, "GET", "/documents/d/%s/externaldata/%s" % (did, job["resultExternalDataIds"][0]), accept="*/*"), "w")
        paths["step"] = prefix + "/export.step"
    add(prefix + "/sketches.json", ok(client, "GET", base + "/sketches"), "m")
    paths["sketches"] = prefix + "/sketches.json"
    fids = ", ".join(json.dumps(f["featureId"]) for f in flist)
    add(prefix + "/featurescript-final.json",
        ok(client, "POST", base + "/featurescript", body={"script": FINAL_SCRIPT % fids, "queries": {}}), "m")
    return paths


def queue_step(bundle, did, wid, eid, mid):
    with STEP_QUEUE.open("a") as f:
        f.write(json.dumps({"bundle": str(Path(bundle).resolve()), "did": did, "wid": wid, "eid": eid, "mid": mid}) + "\n")


def export_step(client, did, wv, wvid, eid):
    """STEP of one Part Studio at a workspace ("w") or version ("v"); this endpoint refuses a microversion (404)."""
    job = ok(client, "POST", "/partstudios/d/%s/%s/%s/e/%s/export/step" % (did, wv, wvid, eid), body={
        "storeInDocument": False, "notifyUser": False, "triggerAutoDownload": False, "grouping": True,
        "isYAxisUp": False, "excludeHiddenEntities": False, "stepVersionString": "AP242", "stepUnit": "METER"})
    job = wait_translation(client, job)
    if job.get("requestState") != "DONE" or len(job.get("resultExternalDataIds") or []) != 1:
        raise RuntimeError("STEP export ended %s" % job.get("requestState"))
    return ok(client, "GET", "/documents/d/%s/externaldata/%s" % (did, job["resultExternalDataIds"][0]), accept="*/*")


def version_at(client, did, wid, mid):
    """A document version made from history at microversion mid; its microversion is checked before use."""
    made = ok(client, "POST", "/documents/d/%s/versions" % did, body={
        "documentId": did, "workspaceId": wid, "microversionId": mid, "fromHistory": True,
        "name": "fixture STEP %s" % time.strftime("%Y%m%d-%H%M%S"), "description": "STEP export of a fixture bundle"})
    vid = made.get("id")
    at = (ok(client, "GET", "/documents/d/%s/versions/%s" % (did, vid)) if vid else {}).get("microversion")
    if not vid or at != mid:
        raise RuntimeError("the version is not at the bundle's microversion (%s)" % ("made" if vid else "not made"))
    return vid


def add_step_member(bundle, eid, mid, step):
    """Rewrite the bundle with partstudios/<eid>/export.step, as a fetch with the export would have written it."""
    member = "partstudios/%s/export.step" % eid
    with zipfile.ZipFile(bundle) as z:
        members = {n: z.read(n) for n in z.namelist()}
    manifest = json.loads(members.pop("manifest.json"))
    members[member] = text_of(step).encode("utf-8")
    manifest["elements"][0]["files"]["step"] = member
    manifest["file_sources"][member] = {"microversion": mid, "path_kind": "w"}
    tmp = Path(str(bundle) + ".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in members.items():
            z.writestr(name, data)
        z.writestr("manifest.json", json.dumps(manifest, indent=2))
    tmp.replace(bundle)
    Path(str(bundle)[:-len(".onshape-bundle")] + ".step").write_bytes(members[member])


def backfill_steps(client, log=print):
    """Export the queued STEP files while the export bucket allows. Returns (done, left)."""
    if not STEP_QUEUE.is_file():
        return 0, 0
    rows = [json.loads(line) for line in STEP_QUEUE.read_text().splitlines() if line.strip()]
    client.export_low, done, left = False, 0, []
    for i, row in enumerate(rows):
        if client.export_low:
            left += rows[i:]
            break
        if row.get("attempts", 0) >= 3:  # left for a person: the error is in the row
            left.append(row)
            continue
        # The workspace moves on after the bundle's fetch and the export refuses a microversion, so a document
        # version is made from history at the bundle's microversion and the export reads that version.
        try:
            if not row.get("vid"):
                row["vid"] = version_at(client, row["did"], row["wid"], row["mid"])
            row.pop("stale", None)
            add_step_member(row["bundle"], row["eid"], row["mid"], export_step(client, row["did"], "v", row["vid"], row["eid"]))
            done += 1
            log("%s: STEP added" % Path(row["bundle"]).name)
        except runtime.BudgetExceeded:
            left += rows[i:]
            break
        except RuntimeError as exc:
            log("%s: STEP export failed: %s" % (Path(row["bundle"]).name, exc))
            left.append(dict(row, error=str(exc)[:200], attempts=row.get("attempts", 0) + 1))
    STEP_QUEUE.write_text("".join(json.dumps(r) + "\n" for r in left))
    if not client.export_low:
        DEFER_STEP.unlink(missing_ok=True)
    return done, len(left)


def bundle_fetcher(client):
    """Stands in for build_onshape.fetch_bundle (which shells out to dutchman with API keys)."""
    def fetch(_unused, url, root, design_id):
        did, wid, eid = url.split("/documents/")[1].split("/")[0::2][:3]
        bundle = root / (design_id + ".onshape-bundle")
        calls = fetch_bundle(client, did, wid, eid, bundle)
        files = [bundle.name]
        with zipfile.ZipFile(bundle) as z:
            steps = [n for n in z.namelist() if n.endswith("/export.step")]
            manifest = json.loads(z.read("manifest.json"))
            if len(steps) == 1 and not any(e.get("type") == "ASSEMBLY" for e in manifest["elements"]):
                (root / (design_id + ".step")).write_bytes(z.read(steps[0]))
                files.append(design_id + ".step")
        return files, calls
    return fetch


SESSION_JS = """
async () => {
  // Signed out, sessioninfo answers 204; signed in, 200 with the user. The home page also
  // shows "Owned by me", which the sign-in page never does.
  const r = await fetch("/api/v10/users/sessioninfo", {credentials: "same-origin",
                                                       headers: {Accept: "application/json;charset=UTF-8; qs=0.09"}});
  const home = /Owned by me|Recently opened/.test(document.body ? document.body.innerText : "");
  return {status: r.status, home: home};
}
"""


def signed_in(page, log=print):
    """True once the session says so. The cookies belong to the whole browser, so a sign-in in
    another tab or window counts even while this page still shows the sign-in form; the home
    page's text counts only off the sign-in page."""
    if not page.url.startswith(ORIGIN):
        return False
    try:
        res = page.evaluate(SESSION_JS)
    except Exception:
        return False  # the page navigated mid-check
    log("sign-in check: %s sessioninfo %s, home page %s" % (ORIGIN, res.get("status"), res.get("home")))
    return res.get("status") == 200 or ("/signin" not in page.url and bool(res.get("home")))


LOGIN_FIELDS = ('input[type=password], input[placeholder="Email" i], input[autocomplete*=username], '
                'input[type=email], input[name*=email i]')


def login_field(page):
    """The visible email or password field of the sign-in form, in the page or any frame."""
    for selector in ('input[type=password]', LOGIN_FIELDS):
        for frame in page.frames:
            field = frame.locator(selector)
            for i in range(field.count()):
                if field.nth(i).is_visible():
                    return field.nth(i)
    return None


def _login_wait(page, predicate, seconds):
    deadline = time.monotonic() + seconds
    while True:
        if predicate():
            return True
        if time.monotonic() >= deadline:
            return False
        page.wait_for_timeout(100)


def saved_account_name(profile=None):
    """The account name of the profile's one saved Onshape login (Chrome stores account names unencrypted).
    None when there is not exactly one. The password stays in Chrome's encrypted store."""
    import sqlite3
    import browser_keeper
    db = Path(profile or browser_keeper.PROFILE) / "Default" / "Login Data"
    try:
        rows = sqlite3.connect("file:%s?immutable=1" % db, uri=True).execute(
            "select username_value from logins where signon_realm = 'https://cad.onshape.com/' "
            "and blacklisted_by_user = 0 and username_value != ''").fetchall()
    except sqlite3.Error:
        return None
    return rows[0][0] if len(rows) == 1 else None


def saved_login(page, log=print, suggestion_wait_s=2.0, transition_wait_s=15.0):
    """Select Chrome's saved credential without reading its contents into Python.

    Chrome's password popup is browser UI, not an iframe DOM element. CDP's
    Autofill.trigger supports address/card data, not saved password selection.
    Use trusted keyboard input after allowing the popup to open, and verify the
    resulting nonempty value before submitting. Never log exception text: browser
    diagnostics can include the form's private contents.
    """
    try:
        page.bring_to_front()
        for step in range(2):
            if "/signin" not in page.url:
                return True  # caller still verifies sessioninfo
            if not _login_wait(page, lambda: login_field(page) is not None, transition_wait_s):
                log("saved login: no sign-in field visible")
                return False
            field = login_field(page)
            password = field.evaluate("el => el.type === 'password'")
            kind = "password" if password else "email"
            populated = lambda: field.evaluate("el => el.value.length > 0")
            if not populated():
                # Reopen rather than walking farther down a possibly unrelated menu.
                for attempt in range(3):
                    field.press("Escape")
                    field.click()
                    page.wait_for_timeout(suggestion_wait_s * 1000)
                    if populated():
                        break
                    field.press("ArrowDown")
                    page.wait_for_timeout(500)
                    field.press("Enter")
                    if _login_wait(page, populated, suggestion_wait_s):
                        break
                if not populated() and not password:
                    # The saved entry was stored from the password step (no username field), so Chrome offers it
                    # on the password field only once the account name is entered. The account name comes from that
                    # same saved entry; it is never logged. Chrome then fills the password itself.
                    account = saved_account_name()
                    if account:
                        field.fill("")
                        field.press_sequentially(account, delay=30)
                if not populated():
                    log("saved login: no saved credential offered (%s field stayed empty after 3 selections)" % kind)
                    return False
            field.press("Escape")
            # Real forms sometimes use a button handler instead of native submit.
            form = field.locator("xpath=ancestor::form[1]")
            buttons = form.get_by_role("button", name=re.compile(r"^(continue|sign in|log in)$", re.I))
            if buttons.count() and buttons.first.is_visible():
                if not buttons.first.is_enabled():
                    log("saved login: %s submit disabled after credential selection" % kind)
                    return False
                buttons.first.click()
            else:
                field.press("Enter")
            def advanced():
                if "/signin" not in page.url:
                    return True
                current = login_field(page)
                return (not password and current is not None and
                        current.evaluate("el => el.type === 'password'"))
            if not _login_wait(page, advanced, transition_wait_s):
                log("saved login: %s submitted but form did not advance (rejected credential, challenge, or navigation timeout)" % kind)
                return False
            log("saved login: %s step advanced" % kind)
        return "/signin" not in page.url
    except Exception as exc:
        log("saved login: browser interaction failed (%s); credential contents omitted" % type(exc).__name__)
        return False


def wait_signed_in(page, timeout=SIGN_IN_S, sleep=time.sleep, clock=time.monotonic):
    page.goto(ORIGIN + "/documents", wait_until="domcontentloaded")
    print("Sign in to Onshape in the Chromium window if it asks (up to %d minutes)..." % (timeout // 60))
    deadline = clock() + timeout
    tried = 0
    while True:
        sleep(5)
        if signed_in(page, log=lambda *_: None):
            break
        if tried < 3 and "/signin" in page.url:
            tried += 1
            saved_login(page)
        if signed_in(page):
            break
        if clock() > deadline:
            raise RuntimeError("not signed in after %d minutes" % (timeout // 60))
    if "/signin" in page.url:
        page.goto(ORIGIN + "/documents", wait_until="domcontentloaded")
    page.wait_for_load_state("domcontentloaded")


def select(only):
    if not only:
        raise SystemExit("name the recipes to build with --only (at most %d per sitting)" % MAX_DESIGNS)
    if len(set(only)) > MAX_DESIGNS:
        raise SystemExit("at most %d recipes per sitting; got %d" % (MAX_DESIGNS, len(set(only))))
    designs = [d for d in runtime.DESIGNS if d["id"] in set(only)]
    if len(designs) != len(set(only)):
        known = {d["id"] for d in runtime.DESIGNS}
        raise SystemExit("unknown recipe id: " + " ".join(sorted(set(only) - known)))
    return designs


USER_JS = """
async () => {
  const r = await fetch("/api/v10/users/sessioninfo", {credentials: "same-origin",
                                                       headers: {Accept: "application/json;charset=UTF-8; qs=0.09"}});
  if (r.status !== 200) return null;
  const u = await r.json();
  return {id: u.id, name: u.name, first: u.firstName, last: u.lastName};
}
"""


def session_user(page):
    """The signed-in account's id and display name, or None."""
    return page.evaluate(USER_JS)


def build(page, output, designs, max_calls, fetch=True, document=None, allow_public=False):
    client = BrowserClient(page, max_calls, allow_public=allow_public)
    original = runtime.fetch_bundle
    runtime.fetch_bundle = bundle_fetcher(client)
    try:
        results = runtime.run(client, output, designs, dutchman="browser" if fetch else None,
                              document_name="Fixture Builder " + runtime.BUILDER_VERSION + " (browser)", document=document)
    finally:
        runtime.fetch_bundle = original
    print("%d requests through the browser session; no API keys used." % client.calls)
    return results


def main(argv=None):
    parser = argparse.ArgumentParser(description="Build fixture recipes in Onshape over your signed-in browser session.")
    parser.add_argument("output", nargs="?", default=str(Path.cwd() / "onshape-fixtures"))
    parser.add_argument("--only", nargs="+", help="recipe ids to build, at most %d, e.g. P01a" % MAX_DESIGNS)
    parser.add_argument("--max-requests", type=int, default=150, help="stop before more requests than this (default 150)")
    parser.add_argument("--profile", default=str(HERE / "profile"), help="Chromium profile folder holding your session")
    parser.add_argument("--no-fetch", action="store_true", help="build only; do not fetch .onshape-bundle files")
    parser.add_argument("--document", help="add the Part Studios to this existing private document id")
    parser.add_argument("--backfill-step", action="store_true", help="add the deferred STEP exports to their bundles")
    args = parser.parse_args(argv)
    if args.backfill_step:
        from playwright.sync_api import sync_playwright
        with sync_playwright() as pw:
            import browser_keeper
            _browser, context = browser_keeper.attach(pw, args.profile)
            page = browser_keeper.builder_page(context)
            wait_signed_in(page)
            done, left = backfill_steps(BrowserClient(page, args.max_requests))
        print("STEP backfill: %d added, %d left" % (done, left))
        return 0
    designs = select(args.only)
    from playwright.sync_api import sync_playwright
    with sync_playwright() as pw:
        import browser_keeper
        # Attach to the builder's long-lived Chromium; the window stays open afterwards.
        _browser, context = browser_keeper.attach(pw, args.profile)
        page = browser_keeper.builder_page(context)
        wait_signed_in(page)
        browser_keeper.save_session(context, args.profile)
        results = build(page, args.output, designs, args.max_requests, not args.no_fetch, args.document)
    for row in results:
        print("%s %s%s" % (row["id"], row["status"], ": " + row["error"] if row["error"] else ""))
    return 0 if all(r["status"] == "ok" for r in results) else 1


if __name__ == "__main__":
    sys.exit(main())
