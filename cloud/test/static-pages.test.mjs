import { test } from "node:test";
import assert from "node:assert/strict";
import worker from "../src/worker.js";
import { PAGES_ORIGIN, resetManifestCache, isStaticPath, scoreboardFile } from "../src/static-pages.js";
import { setOrigin } from "../worker.js";
setOrigin({ PORTAL_ORIGIN: "https://origin.example" });

const ORIGIN = "https://origin.example";
const ON = { STATIC_PAGES: "on" };
const manifest = {
  headers: {
    "/builders/onshape/build_onshape.py": { "content-type": "text/plain; charset=utf-8", "content-disposition": 'attachment; filename="build_onshape.py"', "cache-control": "no-cache", "x-content-type-options": "nosniff" },
    "/scoreboard/designs/My Model.png": { "cache-control": "public, max-age=14400", "access-control-allow-origin": "*" },
    "/scoreboard/designs/A&B.png": { "cache-control": "public, max-age=14400" },
    "/scoreboard/score.json": { "cache-control": "public, max-age=300" },
    "/scoreboard/index.html": { "cache-control": "public, max-age=300" },
    "/scoreboard/why/index.html": { "cache-control": "public, max-age=300" },
    "/booklet.pdf": { "content-type": "application/pdf", "content-disposition": 'attachment; filename="cad-fixture-recipes-v1.83.pdf"' },
    "/": { "content-type": "text/html; charset=utf-8" },
  },
  redirects: { "/builders/onshape/README.md": { status: 301, location: "/builders/onshape/" } },
};
// A fake network: the Pages mirror holds `pages` (path under /fixtures-site -> body); folders answer a 301 to their
// slash form like GitHub Pages does. The home origin answers with `origin(path, init)`.
function network(t, { pages = {}, origin = () => new Response("origin"), pagesDown = false, manifestStatus = 200, pageInit } = {}) {
  resetManifestCache();
  const calls = [];
  t.mock.method(globalThis, "fetch", async (url, init = {}) => {
    calls.push({ url: String(url), init });
    const u = new URL(String(url));
    if (String(url).startsWith(PAGES_ORIGIN)) {
      if (pagesDown) throw Error("pages offline");
      const path = decodeURIComponent(u.pathname.slice(new URL(PAGES_ORIGIN).pathname.length)) || "/";
      if (path === "/_static/headers.json") return manifestStatus === 200 ? Response.json(manifest) : new Response("x", { status: manifestStatus });
      if (init.headers?.Range && path in pages) return new Response(pages[path].slice(0, 3), { status: 206, headers: { "Content-Range": `bytes 0-2/${pages[path].length}` } });
      if (path in pages) return new Response(pages[path], { headers: { "Content-Type": "application/octet-stream", "Content-Length": "999" } });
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
  for (const p of ["/", "/booklet.pdf", "/agents.txt", "/cam-recipes.json", "/og.png", "/drawings/A01a.png", "/drawings/volunteer/P01a-a volunteer.pdf",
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
  assert.equal(script.headers.get("Cache-Control"), "no-cache");
  assert.equal(script.headers.get("Content-Length"), null);
  // The front page: the origin sends no Cache-Control or nosniff there, so the mirror sends none.
  assert.equal(front.headers.get("Cache-Control"), null);
  assert.equal(front.headers.get("X-Content-Type-Options"), null);
  const pdf = await get("/booklet.pdf", ON, { method: "HEAD" });
  assert.equal(pdf.status, 200);
  assert.equal(await pdf.text(), "");
  assert.match(pdf.headers.get("Content-Disposition"), /cad-fixture-recipes-v1\.83\.pdf/);
  // A HEAD carries the mirror's Content-Length (the smoke check reads it); a GET leaves it to the runtime.
  assert.equal(pdf.headers.get("Content-Length"), "999");
  // /builders without the slash: the mirror's relative links need the slash, so 301 to it; the slash form is served.
  const nb = await get("/builders");
  assert.equal(nb.status, 301);
  assert.equal(nb.headers.get("Location"), "/builders/");
  const b = await get("/builders/");
  assert.equal(b.status, 200);
  assert.equal(await b.text(), "builders");
  assert.equal(originCalls(calls).length, 0);
});

test("folders: no-slash folder pages 301 to the slash form (relative links), the slash forms are served; recorded redirects replay", async (t) => {
  network(t, { pages: { "/scoreboard/": "board", "/scoreboard/why/": "why", "/builders/onshape/": "guide", "/builders/inventor/": "inv" } });
  for (const [path, body] of [["/scoreboard/", "board"], ["/builders/onshape/", "guide"]]) {
    const r = await get(path);
    assert.equal(r.status, 200, path);
    assert.equal(await r.text(), body);
  }
  for (const [path, to] of [["/scoreboard", "/scoreboard/"], ["/builders/onshape", "/builders/onshape/"]]) {
    for (const method of ["GET", "HEAD"]) {
      const r = await get(path, ON, { method });
      assert.equal(r.status, 301, path);
      assert.equal(r.headers.get("Location"), to);
    }
  }
  const q = await get("/scoreboard?x=1");
  assert.equal(q.status, 301);
  assert.equal(q.headers.get("Location"), "/scoreboard/?x=1");
  const inv = await get("/builders/inventor");
  assert.equal(inv.status, 301);
  assert.equal(inv.headers.get("Location"), "/builders/inventor/");
  assert.equal(await (await get("/builders/inventor/")).text(), "inv");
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
  for (const status of [502, 504, 520, 522, 527]) {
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

test("a percent-encoded path is decoded once and encoded once for the mirror, and found in the manifest", async (t) => {
  const calls = network(t, { pages: { "/scoreboard/designs/My Model.png": "png1", "/scoreboard/designs/A&B.png": "png2" } });
  const r = await get("/scoreboard/designs/My%20Model.png");
  assert.equal(await r.text(), "png1");
  assert.equal(r.headers.get("Cache-Control"), "public, max-age=14400");
  assert.equal(r.headers.get("Access-Control-Allow-Origin"), "*");
  assert.equal(pagesCalls(calls).at(-1).url, `${PAGES_ORIGIN}/scoreboard/designs/My%20Model.png`);
  const amp = await get("/scoreboard/designs/A%26B.png");
  assert.equal(await amp.text(), "png2");
  assert.equal(pagesCalls(calls).at(-1).url, `${PAGES_ORIGIN}/scoreboard/designs/A%26B.png`);
  assert.equal(originCalls(calls).length, 0);
  // Bad escapes and an encoded slash are the origin's business.
  const odd = await get("/scoreboard/designs/a%2Fb.png");
  assert.equal(await odd.text(), "origin");
  assert.equal(await (await get("/scoreboard/designs/%E0%A4.png")).text(), "origin");
});

test("a manifest that cannot be had is not cached as empty: the request goes to the origin, and the next one retries", async (t) => {
  for (const manifestStatus of [404, 500]) {
    const calls = network(t, { manifestStatus, pages: { "/booklet.pdf": "pdf" }, origin: (path) => new Response(`origin ${path}`) });
    assert.equal(await (await get("/booklet.pdf")).text(), "origin /booklet.pdf");
    assert.equal(pagesCalls(calls).length, 0);
    assert.equal(await (await get("/booklet.pdf")).text(), "origin /booklet.pdf");
    assert.equal(calls.filter((c) => c.url.endsWith("/_static/headers.json")).length, 2);
  }
  // A thrown manifest fetch (network) too.
  network(t, { pagesDown: true, origin: () => new Response("origin") });
  assert.equal(await (await get("/booklet.pdf")).text(), "origin");
  // Once a good manifest was read, a later failure uses it for a while.
  network(t, { pages: { "/booklet.pdf": "pdf" } });
  assert.equal(await (await get("/booklet.pdf")).text(), "pdf");
  t.mock.method(globalThis, "fetch", async (url) => {
    if (String(url).endsWith("/_static/headers.json")) throw Error("offline");
    return new Response("pdf2");
  });
  const later = await get("/booklet.pdf");
  assert.equal(await later.text(), "pdf2");
  assert.match(later.headers.get("Content-Disposition"), /attachment/);
});

test("every mirror fetch carries a timeout signal; a mirror that hangs falls back to the origin", async (t) => {
  const calls = network(t, { pages: { "/": "front" } });
  await get("/");
  for (const c of calls.filter((c) => c.url.startsWith(PAGES_ORIGIN))) assert.ok(c.init.signal instanceof AbortSignal, c.url);
  resetManifestCache();
  t.mock.method(globalThis, "fetch", (url, init = {}) => {
    if (String(url).startsWith(ORIGIN)) return Promise.resolve(new Response("origin"));
    return new Promise((_, reject) => init.signal.addEventListener("abort", () => reject(init.signal.reason)));
  });
  t.mock.timers.enable({ apis: ["setTimeout"] });
  const pending = get("/");
  await new Promise((r) => setImmediate(r));
  t.mock.timers.reset();
  const r = await Promise.race([pending, new Promise((res) => setTimeout(() => res("slow"), 7000))]);
  assert.notEqual(r, "slow");
  assert.equal(await r.text(), "origin");
});

test("a Range request is forwarded to the mirror and its 206 passes through", async (t) => {
  const calls = network(t, { pages: { "/booklet.pdf": "0123456789" } });
  const r = await get("/booklet.pdf", ON, { headers: { Range: "bytes=0-2" } });
  assert.equal(r.status, 206);
  assert.equal(r.headers.get("Content-Range"), "bytes 0-2/10");
  assert.equal(await r.text(), "012");
  assert.equal(pagesCalls(calls).at(-1).init.headers.Range, "bytes=0-2");
  assert.match(r.headers.get("Content-Disposition"), /attachment/);
});

test("an origin 503 passes through unchanged with its body; 502, 504 and 520-527 are 'down'", async (t) => {
  network(t, { origin: () => new Response("portal says: maintenance", { status: 503, headers: { "Retry-After": "60" } }) });
  const r = await get("/v/x");
  assert.equal(r.status, 503);
  assert.equal(await r.text(), "portal says: maintenance");
  assert.equal(r.headers.get("Retry-After"), "60");
  network(t, { origin: () => new Response("cf", { status: 530 }) });
  assert.equal(await (await get("/v/x")).text(), "cf");
});

test("a recorded redirect keeps the query string", async (t) => {
  network(t, {});
  const r = await get("/builders/onshape/README.md?utm=x&a=1");
  assert.equal(r.status, 301);
  assert.equal(r.headers.get("Location"), "/builders/onshape/?utm=x&a=1");
});

test("slash handling matches the origin: only /scoreboard, /builders and /builders/<app> serve without the slash", async (t) => {
  network(t, { pages: { "/builders/solidedge/repro/": "repro", "/builders/solidedge/": "se", "/scoreboard/": "board", "/scoreboard/why/": "why" } });
  const repro = await get("/builders/solidedge/repro?x=1");
  assert.equal(repro.status, 301);
  assert.equal(repro.headers.get("Location"), "/builders/solidedge/repro/?x=1");
  const se = await get("/builders/solidedge");
  assert.equal(se.status, 301);
  assert.equal(se.headers.get("Location"), "/builders/solidedge/");
  assert.equal((await get("/builders/solidedge/")).status, 200);
  const why = await get("/scoreboard/why");
  assert.equal(why.status, 308);
  assert.equal(why.headers.get("Location"), "/scoreboard/why/");
});

test("progress files: the origin first (cached 60 s, 5 s limit); the mirror only when the origin is down or slow", async (t) => {
  const calls = network(t, { pages: { "/scoreboard/score.json": '{"rows":[1],"from":"mirror"}' }, origin: () => Response.json({ rows: [], from: "origin" }) });
  assert.equal((await scoreboardFile("/scoreboard/score.json", ON).then((r) => r.json())).from, "origin");
  assert.equal(calls.filter((c) => c.url.startsWith(PAGES_ORIGIN)).length, 0);
  assert.equal(calls.find((c) => c.url.startsWith(ORIGIN)).init.cf.cacheTtl, 60);
  // A 404 from the origin is its answer.
  network(t, { pages: { "/scoreboard/score.json": "{}" }, origin: () => new Response("no", { status: 404 }) });
  assert.equal((await scoreboardFile("/scoreboard/score.json", ON)).status, 404);
  for (const down of [() => { throw Error("offline"); }, () => new Response("x", { status: 502 })]) {
    const c = network(t, { pages: { "/scoreboard/score.json": '{"from":"mirror"}' }, origin: down });
    const r = await scoreboardFile("/scoreboard/score.json", ON);
    assert.equal((await r.json()).from, "mirror");
    assert.ok(c.find((x) => x.url.startsWith(PAGES_ORIGIN)).init.signal instanceof AbortSignal);
  }
  // Off: the origin only.
  const off = network(t, { pages: { "/scoreboard/score.json": "{}" } });
  await scoreboardFile("/scoreboard/score.json", {});
  assert.equal(off.filter((c) => c.url.startsWith(PAGES_ORIGIN)).length, 0);
  // A slow origin (5 s) lets the mirror answer.
  network(t, { pages: { "/scoreboard/score.json": '{"from":"mirror"}' }, origin: () => new Promise(() => {}) });
  t.mock.timers.enable({ apis: ["setTimeout"] });
  const pending = scoreboardFile("/scoreboard/score.json", ON);
  await new Promise((r) => setImmediate(r));
  t.mock.timers.tick(5000);
  assert.equal((await (await pending).json()).from, "mirror");
});

test("a scoreboard page (asked for as a folder) carries the origin's Cache-Control; /builders pages keep no-cache", async (t) => {
  network(t, { pages: { "/scoreboard/": "board", "/scoreboard/why/": "why", "/scoreboard/score.json": "{}", "/builders/onshape/": "guide", "/builders/onshape/build_onshape.py": "script" } });
  for (const p of ["/scoreboard/", "/scoreboard/why/", "/scoreboard/score.json"])
    assert.equal((await get(p)).headers.get("Cache-Control"), "public, max-age=300", p);
  assert.equal((await get("/builders/onshape/build_onshape.py")).headers.get("Cache-Control"), "no-cache");
  const slash = await get("/builders/onshape");
  assert.equal(slash.headers.get("Cache-Control"), "no-cache");
});
