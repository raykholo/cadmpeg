import { test } from "node:test";
import assert from "node:assert/strict";
import worker from "../src/worker.js";
import { database } from "../test-support/d1.mjs";
import { encryptToken, decryptToken, refreshAll } from "../src/linked-roles.js";

const ok = (body) => ({ ok: true, status: 200, json: async () => body });
const bad = (status) => ({ ok: false, status, json: async () => ({}) });
const KEY = Buffer.alloc(32, 7).toString("base64");

function setup(t, { connections = [{ type: "github", name: "octo", verified: true }], merged = 2, refresh = null, secrets = true } = {}) {
  const DB = database();
  t.after(() => DB.close());
  const env = { DB, DISCORD_CLIENT_ID: "999", ...(secrets ? { DISCORD_CLIENT_SECRET: "shh", GITHUB_TOKEN: "ghp-test", LINKED_ROLES_KEY: KEY } : {}) };
  const calls = [];
  const fetchImpl = async (url, init = {}) => {
    const u = String(url); calls.push({ url: u, init });
    if (u.endsWith("/oauth2/token")) {
      const grant = new URLSearchParams(init.body).get("grant_type");
      return grant === "refresh_token" && refresh ? refresh() : ok({ access_token: "at", refresh_token: "rt2" });
    }
    if (u.endsWith("/users/@me")) return ok({ id: "42" });
    if (u.endsWith("/users/@me/connections")) return ok(connections);
    if (u.startsWith("https://api.github.com/search/issues")) return ok({ total_count: merged });
    if (init.method === "PUT") return ok({});
    return bad(404);
  };
  return { DB, env, calls, fetchImpl };
}
const logs = (t) => { const out = []; const real = console.log; console.log = (...a) => out.push(a.join(" ")); t.after(() => { console.log = real; }); return out; };
const callback = (env, fetchImpl, { state = "STATE1", cookie = "linked_role_state=STATE1", host = "portal.dutchmancad.xyz" } = {}) =>
  import("../src/linked-roles.js").then((m) => m.linkedRole(new Request(`https://${host}/linked-role/callback?code=abc&state=${state}`, { headers: cookie ? { Cookie: cookie } : {} }), env, { fetchImpl }));
const putBody = (calls) => JSON.parse(calls.find((c) => c.url.endsWith("/role-connection")).init.body);
const hasPut = (calls) => calls.some((c) => c.url.endsWith("/role-connection"));
const stored = async (DB, enc = false) => (await DB.prepare("SELECT * FROM linked_roles").all()).results;
const seed = async (DB, env, token = "old", id = "42", at = 1) =>
  DB.prepare("INSERT INTO linked_roles VALUES (?,?,?,?)").bind(id, "octo", await encryptToken(env.LINKED_ROLES_KEY, id, token), at).run();

test("/linked-role on the portal host redirects to Discord with a state cookie", async (t) => {
  const { env } = setup(t);
  const res = await worker.fetch(new Request("https://portal.dutchmancad.xyz/linked-role"), env);
  assert.equal(res.status, 302);
  const loc = new URL(res.headers.get("Location"));
  assert.equal(loc.origin + loc.pathname, "https://discord.com/oauth2/authorize");
  assert.equal(loc.searchParams.get("client_id"), "999");
  assert.equal(loc.searchParams.get("response_type"), "code");
  assert.equal(loc.searchParams.get("redirect_uri"), "https://portal.dutchmancad.xyz/linked-role/callback");
  assert.equal(loc.searchParams.get("scope"), "identify connections role_connections.write");
  assert.equal(loc.searchParams.get("prompt"), "consent");
  const state = loc.searchParams.get("state");
  assert.ok(state.length >= 20);
  assert.equal(res.headers.get("Set-Cookie"), `linked_role_state=${state}; HttpOnly; Secure; SameSite=Lax; Path=/linked-role; Max-Age=600`);
});

test("a non-portal host answers 404, and the rest of the portal still redirects", async (t) => {
  const { env } = setup(t);
  for (const host of ["fixtures.dutchmancad.xyz", "progress.dutchmancad.xyz", "evil.example.com"])
    for (const p of ["/linked-role", "/linked-role/callback"])
      assert.equal((await worker.fetch(new Request(`https://${host}${p}`), env)).status, 404, host + p);
  const other = await worker.fetch(new Request("https://portal.dutchmancad.xyz/"), env);
  assert.equal(other.status, 301);
});

test("a missing secret answers 503 not set up yet; the cron skips without touching anything", async (t) => {
  for (const missing of ["DISCORD_CLIENT_SECRET", "GITHUB_TOKEN", "LINKED_ROLES_KEY", "DISCORD_CLIENT_ID"]) {
    const { env, calls, fetchImpl } = setup(t); delete env[missing];
    for (const p of ["/linked-role", "/linked-role/callback?code=a&state=b"]) {
      const res = await worker.fetch(new Request(`https://portal.dutchmancad.xyz${p}`), env);
      assert.equal(res.status, 503, missing); assert.match(await res.text(), /not set up yet/i);
    }
    assert.equal((await refreshAll(env, { fetchImpl })).skipped, true);
    assert.equal(calls.length, 0);
  }
});

test("a verified GitHub connection with merged PRs is linked; the token is stored encrypted; logs carry no identity", async (t) => {
  const out = logs(t);
  const { env, calls, fetchImpl, DB } = setup(t, { merged: 3 });
  const res = await callback(env, fetchImpl);
  assert.equal(res.status, 200);
  assert.match(res.headers.get("Set-Cookie"), /Max-Age=0/);
  assert.deepEqual(putBody(calls), { platform_name: "GitHub", platform_username: "octo", metadata: { merged_prs: 3 } });
  const search = calls.find((c) => c.url.startsWith("https://api.github.com/search/issues"));
  assert.equal(new URL(search.url).searchParams.get("q"), "is:pr is:merged author:octo org:dutchman-cad");
  assert.equal(search.init.headers.Authorization, "Bearer ghp-test");
  assert.ok(search.init.headers["User-Agent"]);
  const rows = await stored(DB);
  assert.equal(rows.length, 1);
  assert.equal(rows[0].discord_id, "42"); assert.equal(rows[0].github_login, "octo");
  assert.ok(!rows[0].refresh_token_enc.includes("rt2"));
  assert.equal(await decryptToken(KEY, "42", rows[0].refresh_token_enc), "rt2");
  const log = out.join("\n");
  for (const secret of ["octo", "42", "rt2", "at", "ghp-test", "shh"]) assert.ok(!new RegExp(`\\b${secret}\\b`).test(log), secret);
});

test("zero merged PRs report merged_prs 0; one or more report the count", async (t) => {
  const zero = setup(t, { merged: 0 });
  assert.equal((await callback(zero.env, zero.fetchImpl)).status, 200);
  assert.equal(putBody(zero.calls).metadata.merged_prs, 0);
  const some = setup(t, { merged: 1 });
  assert.equal((await callback(some.env, some.fetchImpl)).status, 200);
  assert.equal(putBody(some.calls).metadata.merged_prs, 1);
});

test("an unverified GitHub connection is refused and nothing is stored", async (t) => {
  const { env, calls, fetchImpl, DB } = setup(t, { connections: [{ type: "github", name: "octo", verified: false }] });
  const res = await callback(env, fetchImpl);
  assert.equal(res.status, 400); assert.match(await res.text(), /verified/i);
  assert.equal(hasPut(calls), false); assert.deepEqual(await stored(DB), []);
});

test("no GitHub connection is refused", async (t) => {
  const { env, calls, fetchImpl, DB } = setup(t, { connections: [{ type: "steam", name: "x", verified: true }] });
  assert.equal((await callback(env, fetchImpl)).status, 400);
  assert.equal(hasPut(calls), false); assert.deepEqual(await stored(DB), []);
});

test("a state that does not match the cookie is rejected before any exchange", async (t) => {
  const { env, calls, fetchImpl } = setup(t);
  for (const opts of [{ cookie: "linked_role_state=OTHER" }, { cookie: "" }, { state: "OTHER" }]) {
    assert.equal((await callback(env, fetchImpl, opts)).status, 400);
  }
  const twice = await import("../src/linked-roles.js").then((m) => m.linkedRole(new Request("https://portal.dutchmancad.xyz/linked-role/callback?code=a&state=STATE1&state=STATE1", { headers: { Cookie: "linked_role_state=STATE1" } }), env, { fetchImpl }));
  assert.equal(twice.status, 400);
  assert.equal(calls.length, 0);
});

test("refresh: a rejected grant drops the record; a good one stores the new token", async (t) => {
  logs(t);
  const failing = setup(t, { refresh: () => bad(400) });
  await seed(failing.DB, failing.env);
  assert.deepEqual(await refreshAll(failing.env, { fetchImpl: failing.fetchImpl }), { updated: 0, dropped: 1, kept: 0, skipped: false });
  assert.deepEqual(await stored(failing.DB), []);

  const good = setup(t, { merged: 5 });
  await seed(good.DB, good.env);
  assert.deepEqual(await refreshAll(good.env, { fetchImpl: good.fetchImpl }), { updated: 1, dropped: 0, kept: 0, skipped: false });
  const rows = await stored(good.DB);
  assert.equal(await decryptToken(KEY, "42", rows[0].refresh_token_enc), "rt2");
  assert.equal(putBody(good.calls).metadata.merged_prs, 5);
  const grant = new URLSearchParams(good.calls[0].init.body);
  assert.equal(grant.get("grant_type"), "refresh_token"); assert.equal(grant.get("refresh_token"), "old");

  const gone = setup(t, { connections: [] });
  await seed(gone.DB, gone.env);
  assert.equal((await refreshAll(gone.env, { fetchImpl: gone.fetchImpl })).dropped, 1);
  assert.deepEqual(await stored(gone.DB), []);
});

test("refresh: network errors, 5xx and 429 keep the record; a GitHub error never drops it", async (t) => {
  logs(t);
  for (const refresh of [() => { throw new TypeError("network"); }, () => bad(503), () => bad(429)]) {
    const s = setup(t, { refresh });
    await seed(s.DB, s.env);
    assert.deepEqual(await refreshAll(s.env, { fetchImpl: s.fetchImpl }), { updated: 0, dropped: 0, kept: 1, skipped: false });
    const rows = await stored(s.DB);
    assert.equal(rows.length, 1);
    assert.equal(await decryptToken(KEY, "42", rows[0].refresh_token_enc), "old");
  }
  const s = setup(t);
  await seed(s.DB, s.env);
  const inner = s.fetchImpl;
  const rateLimited = async (url, init) => (String(url).startsWith("https://api.github.com") ? bad(403) : inner(url, init));
  assert.equal((await refreshAll(s.env, { fetchImpl: rateLimited })).kept, 1);
  const rows = await stored(s.DB);
  assert.equal(rows.length, 1);
  assert.equal(await decryptToken(KEY, "42", rows[0].refresh_token_enc), "rt2"); // the spent token is replaced
});

test("refresh handles only a bounded batch per run, oldest first", async (t) => {
  logs(t);
  const s = setup(t); s.env.LINKED_ROLES_BATCH = "2";
  for (const [id, at] of [["a", 3], ["b", 1], ["c", 2]]) await seed(s.DB, s.env, "old", id, at);
  assert.equal((await refreshAll(s.env, { fetchImpl: s.fetchImpl, now: 100 })).updated, 2);
  const left = await s.DB.prepare("SELECT discord_id FROM linked_roles WHERE updated_at < 100").all();
  assert.deepEqual(left.results.map((r) => r.discord_id), ["a"]);
});

test("worker scheduled runs the refresh and survives a telemetry-less env", async (t) => {
  logs(t);
  const s = setup(t);
  await seed(s.DB, s.env);
  const real = globalThis.fetch; globalThis.fetch = s.fetchImpl; t.after(() => { globalThis.fetch = real; });
  await worker.scheduled({}, s.env);
  assert.equal(putBody(s.calls).metadata.merged_prs, 2);
  await worker.scheduled({}, { DB: s.DB }); // no secrets: skips quietly
});

test("encryption round-trip: random IV per write, bound to the Discord id, wrong key or id fails", async () => {
  const a = await encryptToken(KEY, "42", "refresh-token");
  const b = await encryptToken(KEY, "42", "refresh-token");
  assert.notEqual(a, b);
  assert.ok(!a.includes("refresh"));
  assert.equal(await decryptToken(KEY, "42", a), "refresh-token");
  await assert.rejects(decryptToken(KEY, "43", a));
  await assert.rejects(decryptToken(Buffer.alloc(32, 8).toString("base64"), "42", a));
  await assert.rejects(encryptToken(Buffer.alloc(16).toString("base64"), "42", "x"));
});
