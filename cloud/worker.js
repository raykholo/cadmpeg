// fixtures.dutchmancad.xyz (and progress.* misses; portal.* is the old name, 301 to the same path) → the fixtures portal (its private Funnel origin). Users only ever see the .xyz name.
// The origin is deployment configuration, not source: the PORTAL_ORIGIN variable (https://host, no path), set at
// deploy time (see README, "Deploy"). src/worker.js hands it over with setOrigin(env) on every request.
let ORIGIN = "";
export function setOrigin(env) {
  const value = String((env && env.PORTAL_ORIGIN) || "").replace(/\/+$/, "");
  if (value) ORIGIN = value;
}
export default {
  async fetch(req, options = {}) {
    if (!ORIGIN) throw new Error("PORTAL_ORIGIN is not set");
    const u = new URL(req.url);
    const target = ORIGIN + u.pathname + u.search;
    const headers = new Headers(req.headers);
    headers.set("X-Forwarded-Host", u.host);
    headers.set("X-Forwarded-Proto", "https");
    const init = { ...(options.cacheTtl ? { cf: { cacheTtl: options.cacheTtl, cacheEverything: true } } : {}), method: req.method, headers, redirect: "manual" };
    if (!["GET", "HEAD"].includes(req.method)) init.body = req.body;
    const res = await fetch(target, init);
    const out = new Response(res.body, res);
    const loc = out.headers.get("Location");
    if (loc && loc.startsWith(ORIGIN)) out.headers.set("Location", loc.replace(ORIGIN, "https://" + u.host));
    return out;
  },
};
