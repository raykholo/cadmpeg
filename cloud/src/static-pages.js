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
const PAGES_TIMEOUT_MS = 5000;
const PROGRESS_ORIGIN_TIMEOUT_MS = 5000;
const FIXED = new Set(["/", "/booklet.pdf", "/agents.txt", "/cam-recipes.json", "/og.png", "/scoreboard", "/builders"]);

export const staticPagesOn = (env) => String(env?.STATIC_PAGES ?? "").toLowerCase() === "on";

// Phase 1: the front page, the booklet, the agent guide, the CAM recipe list, the preview card, drawings, the scoreboard
// and the Fixture Builders (pages and downloads). Fonts are files the pages load.
export function isStaticPath(path) {
  return FIXED.has(path) || path.startsWith("/drawings/") || path.startsWith("/scoreboard/") ||
    path.startsWith("/builders/") || path.startsWith("/assets/fonts/");
}

// The request's pathname is percent-encoded already. Decode each segment once (the manifest stores decoded paths) and
// encode it once for the Pages URL. null for a path that does not survive that (bad escapes, an encoded slash or dot
// segment): the home origin answers those.
function decodePath(pathname) {
  try {
    const segs = pathname.split("/").map(decodeURIComponent);
    return segs.some((s) => s.includes("/") || s === "." || s === "..") ? null : segs.join("/");
  } catch {
    return null;
  }
}
const encodePath = (decoded) => decoded.split("/").map((p) => encodeURIComponent(p)).join("/");
const pagesUrl = (decoded) => PAGES_ORIGIN + encodePath(decoded);
const timeout = () => AbortSignal.timeout(PAGES_TIMEOUT_MS);

let manifestCache = { at: 0, value: null };
// The origin's headers and redirects; null when the mirror's manifest cannot be had (a failure is never cached as an
// empty manifest: the last good one is used for up to 10 minutes, then the request goes to the home origin).
async function manifest() {
  if (manifestCache.value && Date.now() - manifestCache.at < 60000) return manifestCache.value;
  try {
    const r = await fetch(PAGES_ORIGIN + MANIFEST, { cf: { cacheTtl: 120, cacheEverything: true }, signal: timeout() });
    const v = r.ok ? await r.json() : null;
    if (v && typeof v === "object" && v.headers && typeof v.headers === "object") {
      const value = { headers: v.headers, redirects: v.redirects && typeof v.redirects === "object" ? v.redirects : {} };
      manifestCache = { at: Date.now(), value };
      return value;
    }
  } catch {}
  return manifestCache.value && Date.now() - manifestCache.at < 600000 ? manifestCache.value : null;
}
export function resetManifestCache() { manifestCache = { at: 0, value: null }; }

// The origin serves /scoreboard, /builders and /builders/<app> without the slash too (200, no redirect), but the mirror's relative links need the slash, so they get a 301 here; every other
// folder (/scoreboard/why, /builders/<app>/<sub>) redirects to its slash form, 308 under /scoreboard and 301 under /builders.
const servesWithoutSlash = (path) => path === "/scoreboard" || path === "/builders" || /^\/builders\/[^/]+$/.test(path);

function fromPages(decoded, req) {
  const init = { method: req.method, redirect: "manual", signal: timeout() };
  const range = req.headers.get("Range");
  if (range) init.headers = { Range: range };
  else init.cf = { cacheTtl: 60, cacheEverything: true };
  return fetch(pagesUrl(decoded), init);
}

// The static path from the mirror, with the origin's headers; null when the mirror does not have it (then the home
// origin answers: a file published since the last refresh, one the mirror holds back such as native CAD files, a
// mirror that is down or slow, or a manifest that cannot be read: the headers are not known then).
export async function staticResponse(req) {
  const u = new URL(req.url);
  const path = decodePath(u.pathname);
  if (path === null) return null;
  const m = await manifest();
  if (!m) return null;
  const redirect = m.redirects[path];
  if (redirect && typeof redirect.location === "string" && redirect.location.startsWith("/") && !redirect.location.startsWith("//")) {
    const location = redirect.location.includes("?") ? redirect.location : redirect.location + u.search;
    return new Response(null, { status: [301, 302, 307, 308].includes(redirect.status) ? redirect.status : 301, headers: { Location: location } });
  }
  let served = path;
  let r;
  try {
    r = await fromPages(path, req);
    if ([301, 302, 307, 308].includes(r.status) && !path.endsWith("/")) {
      const to = new URL(r.headers.get("Location") ?? "", PAGES_ORIGIN + encodePath(path));
      if (to.pathname === new URL(PAGES_ORIGIN).pathname + encodePath(path) + "/") {
        if (!servesWithoutSlash(path)) {
          const headers = { Location: u.pathname + "/" + u.search };
          if (path.startsWith("/builders/")) headers["Cache-Control"] = "no-cache";
          return new Response(null, { status: path.startsWith("/builders/") ? 301 : 308, headers });
        }
        // Mirrored pages use page-relative links, which resolve one level too high on a no-slash URL: send the slash form.
        return new Response(null, { status: 301, headers: { Location: u.pathname + "/" + u.search, "Cache-Control": "no-cache" } });
      }
    }
  } catch {
    return null;
  }
  if (r.status !== 200 && r.status !== 206) return null;
  const headers = new Headers();
  // The scoreboard's entries are recorded by file name (/scoreboard/index.html, /scoreboard/why/index.html) while the
  // page is asked for as the folder, so a folder path falls back to its index.html entry.
  const known = m.headers[served] ?? m.headers[path] ?? (path.endsWith("/") ? m.headers[path + "index.html"] : undefined) ?? {};
  headers.set("Content-Type", known["content-type"] ?? r.headers.get("Content-Type") ?? "application/octet-stream");
  // Only the headers the origin sends for this path (the mirror's build records them). Content-Length is the runtime's for a GET; a HEAD has no body to count, so it carries the mirror's.
  for (const [k, v] of Object.entries(known))
    if (typeof v === "string" && (k === "content-disposition" || k === "cache-control" || k === "x-content-type-options" || k.startsWith("access-control-")))
      headers.set(k, v);
  for (const k of ["Last-Modified", "ETag", "Accept-Ranges", "Content-Range"]) if (r.headers.get(k)) headers.set(k, r.headers.get(k));
  if (req.method === "HEAD") {
    const length = r.headers.get("Content-Length");
    if (length) headers.set("Content-Length", length);
    return new Response(null, { status: r.status, headers });
  }
  return new Response(r.body, { status: r.status, headers });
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

// The home origin is down: no answer, an answer only Tailscale Funnel or Cloudflare gives for a dead origin (502, 504,
// 520-527), or no headers within 30 s for a GET. A 503 is the portal's own (it sends its own messages) and, like a 500
// or 501, is passed on unchanged with its body.
const ORIGIN_DOWN = (status) => status === 502 || status === 504 || (status >= 520 && status <= 527);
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

// A public scoreboard file (score.json, designs/index.json) for the progress pages. These are live progress data, so
// the home origin answers first (5 s, cached 60 s); the mirror (up to 15 minutes old) only when the origin is down or
// too slow.
export async function scoreboardFile(path, env) {
  if (!staticPagesOn(env)) return proxy.fetch(new Request("https://progress.dutchmancad.xyz" + path), { cacheTtl: 60 });
  let timer, fromOrigin;
  try {
    const call = proxy.fetch(new Request("https://progress.dutchmancad.xyz" + path), { cacheTtl: 60 });
    const r = await Promise.race([call, new Promise((_, reject) => { timer = setTimeout(() => reject(new Error("timeout")), PROGRESS_ORIGIN_TIMEOUT_MS); })]);
    if (!ORIGIN_DOWN(r.status)) return r;
    fromOrigin = r;
  } catch {} finally {
    clearTimeout(timer);
  }
  try {
    const r = await fetch(PAGES_ORIGIN + path, { cf: { cacheTtl: 60, cacheEverything: true }, signal: timeout() });
    if (r.ok) return r;
  } catch {}
  return fromOrigin ?? new Response("unavailable", { status: 503 });
}
