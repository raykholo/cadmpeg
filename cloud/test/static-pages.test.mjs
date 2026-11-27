import { test } from "node:test";
import assert from "node:assert/strict";
import worker from "../src/worker.js";
import { PAGES_ORIGIN, resetManifestCache, isStaticPath } from "../src/static-pages.js";

const ORIGIN = "https://fixtures.tailb5574c.ts.net";
const ON = { STATIC_PAGES: "on" };
const manifest = {
  headers: {
    "/builders/onshape/build_onshape.py": { "content-type": "text/plain; charset=utf-8", "content-disposition": 'attachment; filename="build_onshape.py"' },
    "/booklet.pdf": { "content-type": "application/pdf", "content-disposition": 'attachment; filename="cad-fixture-recipes-v1.83.pdf"' },
    "/": { "content-type": "text/html; charset=utf-8" },
  },
  redirects: { "/builders/onshape/README.md": { status: 301, location: "/builders/onshape/" } },
};
// A fake network: the Pages mirror holds `pages` (path under /fixtures-site -> body); folders answer a 301 to their
// slash form like GitHub Pages does. The home origin answers with `origin(path, init)`.
function network(t, { pages = {}, origin = () => new Response("origin"), pagesDown = false } = {}) {
  resetManifestCache();
  const calls = [];
  t.mock.method(globalThis, "fetch", async (url, init = {}) => {
    calls.push({ url: String(url), init });
    const u = new URL(String(url));
    if (String(url).startsWith(PAGES_ORIGIN)) {
      if (pagesDown) throw Error("pages offline");
      const path = decodeURIComponent(u.pathname.slice(new URL(PAGES_ORIGIN).pathname.length)) || "/";
      if (path === "/_static/headers.json") return Response.json(manifest);
      if (path in pages) return new Response(pages[path], { headers: { "Content-Type": "application/octet-stream" } });
      if (path + "/" in pages) return new Response(null, { status: 301, headers: { Location: `${PAGES_ORIGIN}${path}/` } });
      return new Response("404", { status: 404 });
    }
    if (String(url).startsWith(ORIGIN)) return origin(u.pathname, init);
    throw Error("unexpected fetch " + url);
  });
  return calls;
}
const get = (path, env = ON, init = {}, host = "fixtures.dutchmancad.xyz") => worker.fetch(new Request(`https://${host}${path}`, init), env);
const pagesCalls = (calls) => calls.filter((c) => c.url.startsWith(PAGES_ORIGIN) && !c.url.endsWith("/_static/headers.json"));
const originCalls = (calls) => calls.filter((c) => c.url.startsWith(ORIGIN));

test("phase-1 paths are static; dynamic paths are not", () => {
  for (const p of ["/", "/booklet.pdf", "/agents.txt", "/cam-recipes.json", "/og.png", "/drawings/A01a.png", "/drawings/volunteer/P01a-cvl.pdf",
    "/scoreboard", "/scoreboard/", "/scoreboard/why/", "/builders", "/builders/", "/builders/onshape/build_onshape.py", "/assets/fonts/x.woff2"])
    assert.equal(isStaticPath(p), true, p);
  for (const p of ["/v/abc", "/me/x", "/u/x", "/s/x", "/api/bot/roster", "/admin/x", "/healthz", "/robots.txt", "/scoreboard-other", "/buildersx", "/drawings"])
    assert.equal(isStaticPath(p), false, p);
});

test("static pages come from the mirror with the origin's headers; the origin is not asked", async (t) => {
  const calls = network(t, { pages: { "/": "front", "/builders/onshape/build_onshape.py": "script", "/booklet.pdf": "pdf", "/builders/": "builders" } });
  const front = await get("/");
  assert.equal(front.status, 200);
  assert.equal(await front.text(), "front");
  assert.equal(front.headers.get("Content-Type"), "text/html; charset=utf-8");
  assert.equal(pagesCalls(calls).at(-1).url, `${PAGES_ORIGIN}/`);
  const script = await get("/builders/onshape/build_onshape.py");
  assert.equal(await script.text(), "script");
  assert.equal(script.headers.get("Content-Disposition"), 'attachment; filename="build_onshape.py"');
  assert.equal(script.headers.get("Content-Type"), "text/plain; charset=utf-8");
  assert.equal(script.headers.get("X-Content-Type-Options"), "nosniff");
  const pdf = await get("/booklet.pdf", ON, { method: "HEAD" });
  assert.equal(pdf.status, 200);
  assert.equal(await pdf.text(), "");
  assert.match(pdf.headers.get("Content-Disposition"), /cad-fixture-recipes-v1\.83\.pdf/);
  // /builders without the slash is the same page, as on the origin; no redirect.
  const b = await get("/builders");
  assert.equal(b.status, 200);
  assert.equal(await b.text(), "builders");
  assert.equal(originCalls(calls).length, 0);
});

test("folders: the origin's no-slash pages answer 200, other folders redirect to the slash; recorded redirects replay", async (t) => {
  network(t, { pages: { "/scoreboard/": "board", "/scoreboard/why/": "why", "/builders/onshape/": "guide" } });
  for (const [path, body] of [["/scoreboard", "board"], ["/builders/onshape", "guide"]]) {
    const r = await get(path);
    assert.equal(r.status, 200, path);
    assert.equal(await r.text(), body);
  }
  const why = await get("/scoreboard/why");
  assert.equal(why.status, 308);
  assert.equal(why.headers.get("Location"), "/scoreboard/why/");
  const readme = await get("/builders/onshape/README.md");
  assert.equal(readme.status, 301);
  assert.equal(readme.headers.get("Location"), "/builders/onshape/");
});

test("a file the mirror lacks (a native CAD download, a new file) comes from the origin", async (t) => {
  const calls = network(t, { origin: (path) => new Response(`origin ${path}`) });
  const r = await get("/scoreboard/files/A01a-solidworks.sldprt");
  assert.equal(await r.text(), "origin /scoreboard/files/A01a-solidworks.sldprt");
  assert.equal(originCalls(calls).length, 1);
});

test("dynamic paths and uploads always go to the home origin, never the mirror", async (t) => {
  const calls = network(t, { pages: { "/": "front" } });
  for (const [path, method] of [["/v/token123", "GET"], ["/v/token123/step/1/upload", "POST"], ["/me/x", "GET"], ["/u/x", "GET"], ["/api/bot/roster", "GET"]]) {
    const r = await get(path, ON, method === "POST" ? { method, body: "x" } : { method });
    assert.equal(await r.text(), "origin", path);
  }
  // A POST to a static path is the origin's business too.
  assert.equal(await (await get("/", ON, { method: "POST", body: "x" })).text(), "origin");
  assert.equal(pagesCalls(calls).length, 0);
});

test("home origin down: a 503 'Uploads are paused' page with Retry-After; JSON for API callers; a 500 passes", async (t) => {
  network(t, { origin: () => { throw Error("funnel offline"); } });
  const page = await get("/v/token123");
  assert.equal(page.status, 503);
  assert.equal(page.headers.get("Retry-After"), "300");
  assert.equal(page.headers.get("Content-Type"), "text/html; charset=utf-8");
  const html = await page.text();
  assert.match(html, /Uploads are paused, back soon/);
  assert.match(html, /prefers-color-scheme:dark/);
  assert.match(html, /--accent:#1f6f5c/);
  assert.doesNotMatch(html, /token123/);
  const api = await get("/api/bot/roster");
  assert.equal(api.status, 503);
  assert.match((await api.json()).error, /Uploads are paused/);
  const upload = await get("/v/x/step/1/upload", ON, { method: "POST", body: "x", headers: { Accept: "application/json" } });
  assert.equal(upload.status, 503);
  assert.equal(upload.headers.get("Retry-After"), "300");
  for (const status of [502, 503, 504, 522, 530]) {
    network(t, { origin: () => new Response("bad gateway", { status }) });
    assert.equal((await get("/v/x")).status, 503, String(status));
  }
  network(t, { origin: () => new Response("portal error", { status: 500 }) });
  const own = await get("/v/x");
  assert.equal(own.status, 500);
  assert.equal(await own.text(), "portal error");
});

test("a GET the origin leaves unanswered for 30 s gets the paused page", async (t) => {
  network(t, { origin: () => new Promise(() => {}) });
  t.mock.timers.enable({ apis: ["setTimeout"] });
  const pending = get("/v/slow");
  await new Promise((r) => setImmediate(r));
  t.mock.timers.tick(30000);
  const r = await pending;
  assert.equal(r.status, 503);
});

test("mirror down: static pages come from the origin; both down gives the paused page", async (t) => {
  network(t, { pagesDown: true, origin: () => new Response("origin front") });
  assert.equal(await (await get("/")).text(), "origin front");
  network(t, { pagesDown: true, origin: () => { throw Error("offline"); } });
  assert.equal((await get("/")).status, 503);
});

test("STATIC_PAGES off (or unset) is the old routing: everything to the origin, its errors unchanged", async (t) => {
  for (const env of [{ STATIC_PAGES: "off" }, {}]) {
    const calls = network(t, { pages: { "/": "front" }, origin: () => new Response("down", { status: 502 }) });
    const r = await get("/", env);
    assert.equal(r.status, 502);
    assert.equal(await r.text(), "down");
    assert.equal(pagesCalls(calls).length, 0);
  }
});

test("progress host: /scoreboard from the mirror, its own pages unchanged, other hosts still redirect", async (t) => {
  const calls = network(t, { pages: { "/scoreboard/": "board" } });
  const r = await get("/scoreboard/", ON, {}, "progress.dutchmancad.xyz");
  assert.equal(await r.text(), "board");
  assert.equal(originCalls(calls).length, 0);
  const legacy = await get("/booklet.pdf", ON, {}, "portal.dutchmancad.xyz");
  assert.equal(legacy.status, 301);
  assert.equal(legacy.headers.get("Location"), "https://fixtures.dutchmancad.xyz/booklet.pdf");
  const moved = await get("/booklet.pdf", ON, {}, "progress.dutchmancad.xyz");
  assert.equal(moved.status, 301);
});
