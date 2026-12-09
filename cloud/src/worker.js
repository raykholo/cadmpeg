import { telemetry, scheduled } from "./telemetry.js";
import { setOrigin } from "../worker.js";
import { publicScoreboard, publicDesigns, fixtureCards } from "./scoreboard.js";
import { bounded, iso, validateSnapshot, validateLinks, publicSettings } from "./validation.js";
import { card, crossings } from "./progress.js";
import { render, renderDetail, galleryCards } from "./render.js";
import { renderHome, renderShowcase, renderFixtures } from "./pages.js";
import { publicDemo } from "./showcase.js";
import { iconResponse } from "./icons.js";
import { portalRoute } from "./static-pages.js";
import { linkedRole, isLinkedRolePath, refreshAll as refreshLinkedRoles } from "./linked-roles.js";
// Progress pages live on their own host; the volunteer portal is fixtures.* (the name we announce; Ray 11-21).
// portal.* was its name for a while, so its GET links are moved permanently to the same path on the right host.
const PROGRESS_HOST = "progress.dutchmancad.xyz";
const PORTAL_HOST = "fixtures.dutchmancad.xyz";
const LEGACY_HOST = "portal.dutchmancad.xyz";
const BASE = `https://${PROGRESS_HOST}`;
// A GET or HEAD for a page on the wrong host: where it belongs now, or null to serve it here.
function moved(u, method) {
  if (method !== "GET" && method !== "HEAD") return null;
  if (u.hostname === PROGRESS_HOST &&
      (["/", "/tracker", "/gallery", "/fixtures", "/scoreboard"].includes(u.pathname) || u.pathname.startsWith("/scoreboard/") || u.pathname.startsWith("/d/"))) return null;
  const progress = u.pathname.startsWith("/s/") || u.pathname.startsWith("/d/");
  if (u.pathname.startsWith("/api/")) return null;
  const want = progress ? PROGRESS_HOST : PORTAL_HOST;
  if (u.hostname === want) return null;
  if (u.hostname !== LEGACY_HOST && u.hostname !== PROGRESS_HOST && u.hostname !== PORTAL_HOST)
    return null;
  return `https://${want}${u.pathname}${u.search}`;
}
const privacy = {
  "X-Robots-Tag": "noindex, nofollow",
  "Cache-Control": "private, no-store",
  "Referrer-Policy": "no-referrer",
};
const json = (v, status = 200) =>
  Response.json(v, { status, headers: { "Cache-Control": "no-store" } });
const error = (message, status = 400) => json({ error: message }, status);
// Compare fixed-length digests, including when the supplied credential has a different length.
export async function equal(a, b) {
  const digest = async (s) =>
    new Uint8Array(
      await crypto.subtle.digest("SHA-256", new TextEncoder().encode(s)),
    );
  const [x, y] = await Promise.all([digest(a), digest(b)]);
  let diff = 0;
  for (let i = 0; i < x.length; i++) diff |= x[i] ^ y[i];
  return diff === 0;
}
const token = () =>
  btoa(String.fromCharCode(...crypto.getRandomValues(new Uint8Array(32))))
    .replace(/\+/g, "-")
    .replace(/\//g, "_")
    .replace(/=+$/, "");
function identity(v) {
  if (v.kind === "pair" && Number.isSafeInteger(v.pair) && v.pair > 0)
    return String(v.pair);
  if (
    v.kind === "project" &&
    typeof v.slug === "string" &&
    /^[a-z0-9-]{1,40}$/.test(v.slug)
  )
    return v.slug;
  throw Error("kind/pair/slug: invalid card identity");
}
async function body(req, max) {
  const reader = req.body?.getReader();
  if (!reader) throw Error("body: required");
  let size = 0;
  const chunks = [];
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    size += value.length;
    if (size > max) {
      await reader.cancel();
      throw Error("body: exceeds size limit");
    }
    chunks.push(value);
  }
  const bytes = new Uint8Array(size);
  let at = 0;
  for (const c of chunks) {
    bytes.set(c, at);
    at += c.length;
  }
  try {
    return JSON.parse(new TextDecoder().decode(bytes));
  } catch {
    throw Error("body: invalid JSON");
  }
}
// Stable object ordering makes whitespace/key-order-only repeats identical.
function canonical(v) {
  return JSON.stringify(v, (_, x) =>
    x && typeof x === "object" && !Array.isArray(x)
      ? Object.fromEntries(
          Object.entries(x).sort(([a], [b]) => a.localeCompare(b)),
        )
      : x,
  );
}
const rows = async (stmt) => (await stmt.all()).results;
const history = async (db, c) =>
  (
    await rows(
      db.prepare("SELECT json FROM snapshots WHERE card=? ORDER BY id").bind(c),
    )
  ).map((r) => JSON.parse(r.json));
export default {
  // One daily cron: telemetry retention and the Contributor linked-role refresh run independently.
  async scheduled(event, env) {
    setOrigin(env);
    const [telemetryRun, roles] = await Promise.allSettled([scheduled(event, env), refreshLinkedRoles(env)]);
    if (roles.status === "rejected") console.log("[linked-roles] Daily refresh failed.");
    if (telemetryRun.status === "rejected") throw telemetryRun.reason;
    return telemetryRun.value;
  },
  async fetch(req, env) {
    setOrigin(env);
    const u = new URL(req.url),
      path = u.pathname;
    if (u.hostname === "dutchmancad.xyz") return telemetry(req, env);
    if (isLinkedRolePath(path)) return linkedRole(req, env);
    const icon = iconResponse(path, req.method);
    if (icon) return icon;
    const to = moved(u, req.method);
    if (to) return Response.redirect(to, 301);
    if (u.hostname === PROGRESS_HOST && (["/", "/tracker", "/gallery", "/fixtures"].includes(path) || path.startsWith("/d/")) &&
        (req.method === "GET" || req.method === "HEAD")) {
      const regs = await rows(env.DB.prepare(
        "SELECT kind,key,title,public,public_title,show_name,public_name,has_step,file_name FROM registrations WHERE public=1 OR kind='project' ORDER BY kind,key,created,token",
      ));
      const recent = new Map();
      for (const s of await rows(env.DB.prepare(
        // Each card's last two snapshots through the (card,id) index: about two rows read per card, where the old
        // window over the table read every snapshot ever stored on every page view.
        "SELECT s.card,s.json FROM registrations r JOIN snapshots s ON s.id IN (SELECT id FROM snapshots WHERE card = r.kind || ':' || r.key ORDER BY id DESC LIMIT 2) WHERE r.public=1 OR r.kind='project' GROUP BY s.id ORDER BY s.card,s.id",
      ))) {
        if (!recent.has(s.card)) recent.set(s.card, []);
        recent.get(s.card).push(JSON.parse(s.json));
      }
      const seen = new Set();
      const cards = regs.filter((r) => {
        const identity = `${r.kind}:${r.key}`;
        if (seen.has(identity)) return false;
        seen.add(identity);
        return true;
      }).map((reg) => ({ reg, history: recent.get(`${reg.kind}:${reg.key}`) ?? [] }));
      cards.sort((a, b) => (Date.parse(b.history.at(-1)?.measured_at) || 0) -
        (Date.parse(a.history.at(-1)?.measured_at) || 0));
      const [score, designs, demo] = await Promise.all([publicScoreboard(env), publicDesigns(env), publicDemo()]);
      let html;
      if (path.startsWith("/d/")) {
        const item = [...galleryCards(cards, designs), ...fixtureCards(score)].find((c) => c.url === path);
        if (!item) return new Response(req.method === "HEAD" ? null : "Design not found", {
          status: 404, headers: { "Cache-Control": "no-store" },
        });
        const links = Object.fromEntries((await rows(env.DB.prepare("SELECT * FROM loss_links"))).map((l) => [l.code, l]));
        html = renderDetail(item, links);
      } else if (path === "/gallery") html = renderShowcase(cards, u.searchParams.get("program") ?? "", designs, demo);
      else if (path === "/fixtures") html = renderFixtures(score, designs, u.searchParams.get("program") ?? "");
      else html = renderHome(cards, u.searchParams.get("program") ?? "", score, designs, demo);
      return new Response(req.method === "HEAD" ? null : html, {
        headers: { "Cache-Control": "no-store", "Content-Type": "text/html; charset=utf-8" },
      });
    }
    if (path.startsWith("/s/")) {
      // Tokens the cloud does not hold go to the home portal unchanged: it
      // still serves cards issued before the move, and 404s everything else.
      const missing = () => portalRoute(req, env);
      const match = /^\/s\/([A-Za-z0-9_-]{43})(\/public)?$/.exec(path);
      const t = match?.[1];
      const settings = match?.[2] && req.method === "POST";
      if (!match || (!settings && (req.method !== "GET" || match[2])))
        return missing();
      const r = await env.DB.prepare(
        "SELECT * FROM registrations WHERE token=?",
      )
        .bind(t)
        .first();
      if (!r || !(await equal(t, r.token))) return missing();
      if (settings) {
        const origin = req.headers.get("Origin");
        const fetchSite = req.headers.get("Sec-Fetch-Site");
        // no-referrer pages can submit with Origin: null and no Referer.
        let sameOrigin = fetchSite === "same-origin" || origin === BASE;
        if (!sameOrigin && (origin === null || origin === "null")) {
          try { sameOrigin = new URL(req.headers.get("Referer")).origin === BASE; } catch {}
        }
        if (fetchSite === "cross-site" || fetchSite === "same-site") sameOrigin = false;
        const formError = (message, status = 400) => Response.json({ error: message }, {
          status, headers: privacy,
        });
        if (u.origin !== BASE || !sameOrigin) return formError("cross-origin form refused", 403);
        if (r.kind !== "pair") return formError("pair settings only", 400);
        if (req.headers.get("Content-Type")?.split(";")[0] !== "application/x-www-form-urlencoded")
          return formError("expected form", 400);
        try {
          const v = publicSettings(await req.formData());
          await env.DB.prepare(
            "UPDATE registrations SET public=?,public_title=?,show_name=?,public_name=?,public_since=CASE WHEN ?=0 THEN NULL ELSE COALESCE(public_since,?) END WHERE token=?",
          ).bind(Number(v.public), v.title, Number(v.show_name), v.name,
            Number(v.public), new Date().toISOString(), t).run();
          return new Response(null, { status: 303, headers: { ...privacy, Location: `/s/${t}` } });
        } catch (e) { return formError(e.message); }
      }
      const links = Object.fromEntries(
        (await rows(env.DB.prepare("SELECT * FROM loss_links"))).map((l) => [
          l.code,
          l,
        ]),
      );
      return new Response(
        render(r, await history(env.DB, `${r.kind}:${r.key}`), links),
        { headers: { ...privacy, "Content-Type": "text/html; charset=utf-8" } },
      );
    }
    const routes = {
      "/api/progress/register": ["POST", "READ_SECRET"],
      "/api/progress/snapshot": ["POST", "PUSH_SECRET"],
      "/api/progress/cards": ["GET", "READ_SECRET"],
      "/api/progress/ack": ["POST", "READ_SECRET"],
      "/api/progress/loss-links": ["PUT", "PUSH_SECRET"],
    };
    if (!routes[path]) return portalRoute(req, env);
    const [method, secret] = routes[path];
    const auth = req.headers.get("Authorization") || "";
    if (!env[secret] || !(await equal(auth, `Bearer ${env[secret]}`)))
      return error("unauthorized", 401);
    if (req.method !== method) return error("method not allowed", 405);
    const db = env.DB;
    try {
      if (path.endsWith("/cards")) {
        const regs = await rows(
          db.prepare(
            "SELECT * FROM registrations ORDER BY kind,key,discord_user_id",
          ),
        );
        // One query for every card's last two snapshots (all a card needs: latest and the one
        // before it), instead of one query per card loading its whole history.
        const recent = new Map();
        for (const s of await rows(
          db.prepare(
            // Through the (card,id) index, about two rows per registered card (see the tracker query above).
            "SELECT s.card,s.json FROM (SELECT DISTINCT kind || ':' || key AS card FROM registrations) r JOIN snapshots s ON s.id IN (SELECT id FROM snapshots WHERE card = r.card ORDER BY id DESC LIMIT 2) ORDER BY s.card,s.id",
          ),
        )) {
          if (!recent.has(s.card)) recent.set(s.card, []);
          recent.get(s.card).push(JSON.parse(s.json));
        }
        const cards = [],
          projects = [];
        for (const r of regs)
          (r.kind === "pair" ? cards : projects).push(
            card(r, recent.get(`${r.kind}:${r.key}`) ?? []),
          );
        const events = (
          await rows(
            db.prepare(
              "SELECT * FROM events WHERE delivered_at IS NULL ORDER BY id",
            ),
          )
        ).map((e) => ({
          id: e.id,
          card: e.card,
          discord_user_id: e.discord_user_id,
          milestone: e.milestone,
          text_numbers: JSON.parse(e.numbers),
          at: e.at,
        }));
        return json({ cards, projects, events });
      }
      const v = await body(req, 9 * 1024 * 1024);
      const now = new Date().toISOString();
      if (path.endsWith("/register")) {
        bounded(v, "registration");
        const key = identity(v);
        if (typeof v.discord_user_id !== "string" || !v.discord_user_id)
          throw Error("discord_user_id: required string");
        if (v.kind === "pair") {
          for (const k of ["file_name", "received"])
            if (typeof v[k] !== "string" || !v[k])
              throw Error(`${k}: required string`);
          if (typeof v.has_step !== "boolean")
            throw Error("has_step: required boolean");
          if (v.step_name !== null && typeof v.step_name !== "string")
            throw Error("step_name: expected string or null");
          iso(v.received, "received");
          const existing = await rows(
            db
              .prepare(
                "SELECT has_step FROM registrations WHERE kind='pair' AND key=?",
              )
              .bind(key),
          );
          if (existing.some((r) => !!r.has_step !== v.has_step))
            return error("has_step: disagrees with registration", 409);
          const latest = await history(db, `pair:${key}`);
          if (
            latest.length &&
            latest.at(-1).steps.step_match.has_step !== v.has_step
          )
            return error("has_step: disagrees with snapshot", 409);
        } else if (typeof v.title !== "string" || !v.title)
          throw Error("title: required string");
        await db
          .prepare(
            "INSERT OR IGNORE INTO registrations (kind,key,discord_user_id,token,file_name,step_name,title,received,has_step,created) VALUES (?,?,?,?,?,?,?,?,?,?)",
          )
          .bind(
            v.kind,
            key,
            v.discord_user_id,
            token(),
            v.file_name ?? null,
            v.step_name ?? null,
            v.title ?? null,
            v.received ?? null,
            v.kind === "pair" ? Number(v.has_step) : null,
            now,
          )
          .run();
        const r = await db
          .prepare(
            "SELECT token FROM registrations WHERE kind=? AND key=? AND discord_user_id=?",
          )
          .bind(v.kind, key, v.discord_user_id)
          .first();
        return json({ token: r.token, url: `${BASE}/s/${r.token}` });
      }
      if (path.endsWith("/snapshot")) {
        const key = identity(v),
          c = `${v.kind}:${key}`,
          s = validateSnapshot(v.kind, v.snapshot);
        if (v.kind === "pair" && String(s.submission) !== key)
          throw Error("submission: differs from pair");
        const regs = await rows(
          db
            .prepare("SELECT * FROM registrations WHERE kind=? AND key=?")
            .bind(v.kind, key),
        );
        if (
          v.kind === "pair" &&
          regs.some((r) => !!r.has_step !== s.steps.step_match.has_step)
        )
          return error("has_step: disagrees with registration", 409);
        const text = canonical(s);
        const hash = Array.from(
          new Uint8Array(
            await crypto.subtle.digest(
              "SHA-256",
              new TextEncoder().encode(text),
            ),
          ),
          (b) => b.toString(16).padStart(2, "0"),
        ).join("");
        // Optimistic retry: batch is transactional; insert succeeds only against the version diffed.
        for (let attempt = 0; attempt < 5; attempt++) {
          const previous = await db
            .prepare(
              "SELECT id,json,hash FROM snapshots WHERE card=? ORDER BY id DESC LIMIT 1",
            )
            .bind(c)
            .first();
          if (previous?.hash === hash)
            return new Response(null, { status: 204 });
          const write = crypto.randomUUID();
          const stmts = [
            db
              .prepare(
                "INSERT INTO snapshots (card,stored_at,json,hash,write_id) SELECT ?,?,?,?,? WHERE COALESCE((SELECT id FROM snapshots WHERE card=? ORDER BY id DESC LIMIT 1),0)=?",
              )
              .bind(c, now, text, hash, write, c, previous?.id ?? 0),
          ];
          for (const e of crossings(
            v.kind,
            previous ? JSON.parse(previous.json) : null,
            s,
          ))
            for (const r of regs)
              stmts.push(
                db
                  .prepare(
                    "INSERT INTO events (card,discord_user_id,milestone,numbers,at) SELECT ?,?,?,?,? WHERE EXISTS (SELECT 1 FROM snapshots WHERE write_id=?)",
                  )
                  .bind(
                    c,
                    r.discord_user_id,
                    e.milestone,
                    JSON.stringify(e.text_numbers),
                    s.measured_at,
                    write,
                  ),
              );
          const result = await db.batch(stmts);
          if (result[0].meta.changes)
            return new Response(null, { status: 204 });
        }
        return error("snapshot: concurrent update, retry", 409);
      }
      if (path.endsWith("/ack")) {
        if (
          !Array.isArray(v.events) ||
          v.events.length > 5000 ||
          v.events.some((id) => !Number.isSafeInteger(id) || id <= 0)
        )
          throw Error("events: expected list of positive ids");
        if (v.events.length)
          await db.batch(
            v.events.map((id) =>
              db
                .prepare(
                  "UPDATE events SET delivered_at=COALESCE(delivered_at,?) WHERE id=?",
                )
                .bind(now, id),
            ),
          );
        return new Response(null, { status: 204 });
      }
      const links = validateLinks(v);
      await db.batch([
        db.prepare("DELETE FROM loss_links"),
        ...Object.entries(links).map(([k, l]) =>
          db
            .prepare("INSERT INTO loss_links (code,title,url) VALUES (?,?,?)")
            .bind(k, l.title, l.url),
        ),
      ]);
      return new Response(null, { status: 204 });
    } catch (e) {
      return error(e.message);
    }
  },
};
