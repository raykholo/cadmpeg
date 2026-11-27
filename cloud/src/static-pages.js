// The static pages of fixtures.dutchmancad.xyz come from a GitHub Pages mirror (repo dutchman-cad/fixtures-site),
// so they stay up while the home origin is down. The mirror is rebuilt from the public pages every 15 minutes and after
// each scoreboard publish. Everything dynamic (/v/, /me/, /u/, /s/, uploads, the API) stays on the home origin.
// Only STATIC_PAGES = "on" in the Worker's vars turns this on; "off" (or no value) is the old routing: every path to the
// home origin, no paused page.
import proxy from "../worker.js";
import { themeCss } from "./header.js";

export const PAGES_ORIGIN = "https://dutchman-cad.github.io/fixtures-site";
// The origin's own headers (Content-Type, Content-Disposition) and redirects, written by the mirror's build.
const MANIFEST = "/_static/headers.json";
const ORIGIN_TIMEOUT_MS = 30000;
const FIXED = new Set(["/", "/booklet.pdf", "/agents.txt", "/cam-recipes.json", "/og.png", "/scoreboard", "/builders"]);

export const staticPagesOn = (env) => String(env?.STATIC_PAGES ?? "").toLowerCase() === "on";

// Phase 1: the front page, the booklet, the agent guide, the CAM recipe list, the preview card, drawings, the scoreboard
// and the Fixture Builders (pages and downloads). Fonts are files the pages load.
export function isStaticPath(path) {
  return FIXED.has(path) || path.startsWith("/drawings/") || path.startsWith("/scoreboard/") ||
    path.startsWith("/builders/") || path.startsWith("/assets/fonts/");
}

const encodePath = (path) => path.split("/").map((p) => encodeURIComponent(p)).join("/");

let manifestCache = { at: 0, value: null };
async function manifest() {
  if (manifestCache.value && Date.now() - manifestCache.at < 60000) return manifestCache.value;
  try {
    const r = await fetch(PAGES_ORIGIN + MANIFEST, { cf: { cacheTtl: 120, cacheEverything: true } });
    const v = r.ok ? await r.json() : null;
    const value = v && typeof v === "object" ? { headers: v.headers ?? {}, redirects: v.redirects ?? {} } : { headers: {}, redirects: {} };
    manifestCache = { at: Date.now(), value };
    return value;
  } catch {
    return manifestCache.value ?? { headers: {}, redirects: {} };
  }
}
export function resetManifestCache() { manifestCache = { at: 0, value: null }; }

// A path the mirror stores as a folder's index page; the origin serves /scoreboard, /builders and /builders/<app>
// without the slash too, so those are answered with the slash page, as before.
const servesWithoutSlash = (path) => path === "/scoreboard" || path === "/builders" || /^\/builders\/[^/]+(\/[^/]+)?$/.test(path);

async function fromPages(path, method) {
  const r = await fetch(PAGES_ORIGIN + encodePath(path), { method, redirect: "manual", cf: { cacheTtl: 60, cacheEverything: true } });
  return r;
}

// The static path from the mirror, with the origin's headers; null when the mirror does not have it (then the home
// origin answers: a file published since the last refresh, or one the mirror holds back, such as native CAD files).
export async function staticResponse(req) {
  const u = new URL(req.url);
  const path = u.pathname;
  const m = await manifest();
  const redirect = m.redirects[path];
  if (redirect && typeof redirect.location === "string" && redirect.location.startsWith("/") && !redirect.location.startsWith("//"))
    return new Response(null, { status: [301, 302, 307, 308].includes(redirect.status) ? redirect.status : 301, headers: { Location: redirect.location } });
  let served = path;
  let r;
  try {
    r = await fromPages(path, req.method);
    if ([301, 302, 307, 308].includes(r.status) && !path.endsWith("/")) {
      const to = new URL(r.headers.get("Location") ?? "", PAGES_ORIGIN + path);
      if (to.pathname === new URL(PAGES_ORIGIN).pathname + encodePath(path) + "/") {
        if (!servesWithoutSlash(path))
          return new Response(null, { status: 308, headers: { Location: path + "/" + u.search } });
        served = path + "/";
        r = await fromPages(served, req.method);
      }
    }
  } catch {
    return null;
  }
  if (r.status !== 200) return null;
  const headers = new Headers();
  const known = m.headers[served] ?? m.headers[path] ?? {};
  headers.set("Content-Type", known["content-type"] ?? r.headers.get("Content-Type") ?? "application/octet-stream");
  if (known["content-disposition"]) headers.set("Content-Disposition", known["content-disposition"]);
  for (const k of ["Last-Modified", "ETag", "Content-Length"]) if (r.headers.get(k)) headers.set(k, r.headers.get(k));
  headers.set("Cache-Control", served.endsWith("/") || /\.html$/.test(served) ? "no-cache" : "public, max-age=300");
  headers.set("X-Content-Type-Options", "nosniff");
  return new Response(req.method === "HEAD" ? null : r.body, { status: 200, headers });
}

export const RETRY_AFTER = "300";
// The page shown while the home origin is down: plain, in the site's colors, light and dark.
export function pausedPage(req) {
  const wantsJson = new URL(req.url).pathname.startsWith("/api/") || /application\/json/.test(req.headers.get("Accept") ?? "");
  const headers = { "Retry-After": RETRY_AFTER, "Cache-Control": "no-store" };
  if (wantsJson)
    return Response.json({ error: "Uploads are paused for a short while. Please try again in a few minutes." }, { status: 503, headers });
  const html = `<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta name="robots" content="noindex"><title>Uploads are paused · CAD Fixture Recipes</title><style>
${themeCss("--bg:#f6f7f5;--panel:#fff;--fg:#1d2321;--muted:#56615d;--line:#d9dfdb;--accent:#1f6f5c", "--bg:#141816;--panel:#1d2321;--fg:#e8ecea;--muted:#a3ada9;--line:#323a37;--accent:#5fbf9f")}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);font:16px/1.55 system-ui,sans-serif}main{max-width:640px;margin:10vh auto;padding:24px 16px}.panel{background:var(--panel);border:1px solid var(--line);border-radius:12px;padding:24px}h1{margin:0 0 8px;font-size:26px}p{margin:8px 0}.muted{color:var(--muted)}a{color:var(--accent);text-underline-offset:3px}a.link{display:inline-flex;align-items:center;min-height:44px}
</style></head><body><main><div class="panel"><h1>Uploads are paused, back soon</h1><p>Our upload server is taking a short break. Your files are safe; nothing you sent before is lost.</p><p>Please try again in a few minutes. The rest of the site still works:</p><p><a class="link" href="/">Fixture Builders and the recipe booklet</a> · <a class="link" href="/scoreboard">Progress scoreboard</a></p><p class="muted">Your private link still works; open it again once uploads are back.</p></div></main></body></html>`;
  return new Response(req.method === "HEAD" ? null : html, { status: 503, headers: { ...headers, "Content-Type": "text/html; charset=utf-8" } });
}

// The home origin is down: no answer, an answer only Tailscale Funnel or Cloudflare gives for a dead origin, or no
// headers within 30 s for a GET. A 500 or 501 is the portal's own answer and is passed on.
const ORIGIN_DOWN = (status) => status === 502 || status === 503 || status === 504 || (status >= 520 && status <= 530);
export async function originOrPaused(req, options = {}) {
  const quick = req.method === "GET" || req.method === "HEAD";
  let timer;
  try {
    const call = proxy.fetch(req, options);
    const r = quick
      ? await Promise.race([call, new Promise((_, reject) => { timer = setTimeout(() => reject(new Error("timeout")), ORIGIN_TIMEOUT_MS); })])
      : await call;
    if (ORIGIN_DOWN(r.status)) return pausedPage(req);
    return r;
  } catch {
    return pausedPage(req);
  } finally {
    clearTimeout(timer);
  }
}

// The route for every request the Worker sends to the home portal.
export async function portalRoute(req, env) {
  if (!staticPagesOn(env)) return proxy.fetch(req);
  const u = new URL(req.url), path = u.pathname;
  // fixtures.* serves every phase-1 path from the mirror; progress.* reaches this route only for /scoreboard and
  // unknown /s/ links, and its scoreboard is the same files.
  const host = u.hostname === "fixtures.dutchmancad.xyz" || (u.hostname === "progress.dutchmancad.xyz" &&
    (path === "/scoreboard" || path.startsWith("/scoreboard/")));
  if ((req.method === "GET" || req.method === "HEAD") && host && isStaticPath(path)) {
    const r = await staticResponse(req);
    if (r) return r;
  }
  return originOrPaused(req);
}

// A public scoreboard file (score.json, designs/index.json) for the progress pages: the mirror first, then the origin.
export async function scoreboardFile(path, env) {
  if (staticPagesOn(env)) {
    try {
      const r = await fetch(PAGES_ORIGIN + path, { cf: { cacheTtl: 60, cacheEverything: true } });
      if (r.ok) return r;
    } catch {}
  }
  return proxy.fetch(new Request("https://progress.dutchmancad.xyz" + path), { cacheTtl: 60 });
}
