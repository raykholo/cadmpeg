import { themeCss } from "./header.js";

// Contributor linked role: Discord Linked Roles, proven by a verified GitHub connection.
// Ported from Dutchy's src/linked-roles.mjs. Nothing here logs a login, a Discord id or a token.
const API = "https://discord.com/api/v10";
const GITHUB_SEARCH = "https://api.github.com/search/issues";
const ORG = "dutchman-cad";
export const LINKED_HOST = "portal.dutchmancad.xyz";
export const REDIRECT_URI = `https://${LINKED_HOST}/linked-role/callback`;
const STATE_TTL_SECONDS = 600;
const COOKIE = "linked_role_state";
const LOGIN = /^[A-Za-z0-9](?:[A-Za-z0-9-]{0,38})$/;
// Records refreshed per cron run, oldest first. The Workers free plan allows 50 subrequests per invocation and a
// record costs 4 (token, connections, GitHub, role connection); LINKED_ROLES_BATCH raises it (up to 200) on a paid plan.
export const DEFAULT_BATCH = 10;
const MAX_BATCH = 200;

const bytesToB64 = (bytes) => btoa(String.fromCharCode(...bytes));
const b64ToBytes = (s) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));
const b64url = (bytes) => bytesToB64(bytes).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");

// ---- encryption: AES-GCM, random 12-byte IV per write, the Discord id as associated data ----
async function importKey(secret) {
  let raw;
  try { raw = b64ToBytes(String(secret)); } catch { throw new Error("LINKED_ROLES_KEY: not base64"); }
  if (raw.length !== 32) throw new Error("LINKED_ROLES_KEY: must be 32 bytes");
  return crypto.subtle.importKey("raw", raw, "AES-GCM", false, ["encrypt", "decrypt"]);
}
export async function encryptToken(secret, discordId, token) {
  const key = await importKey(secret);
  const iv = crypto.getRandomValues(new Uint8Array(12));
  const body = new Uint8Array(await crypto.subtle.encrypt(
    { name: "AES-GCM", iv, additionalData: new TextEncoder().encode(discordId) }, key, new TextEncoder().encode(token)));
  const out = new Uint8Array(12 + body.length);
  out.set(iv); out.set(body, 12);
  return bytesToB64(out);
}
export async function decryptToken(secret, discordId, stored) {
  const key = await importKey(secret);
  const bytes = b64ToBytes(stored);
  const plain = await crypto.subtle.decrypt(
    { name: "AES-GCM", iv: bytes.slice(0, 12), additionalData: new TextEncoder().encode(discordId) }, key, bytes.slice(12));
  return new TextDecoder().decode(plain);
}

// ---- pages ----
const page = (title, body) => `<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta name="robots" content="noindex"><title>${title} · Dutchman</title><style>
${themeCss("--bg:#f6f7f5;--panel:#fff;--fg:#1d2321;--muted:#56615d;--line:#d9dfdb;--accent:#1f6f5c", "--bg:#141816;--panel:#1d2321;--fg:#e8ecea;--muted:#a3ada9;--line:#323a37;--accent:#5fbf9f")}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);font:16px/1.55 system-ui,sans-serif}main{max-width:640px;margin:10vh auto;padding:24px 16px}.panel{background:var(--panel);border:1px solid var(--line);border-radius:12px;padding:24px}h1{margin:0 0 8px;font-size:26px}p{margin:8px 0}
</style></head><body><main><div class="panel"><h1>${title}</h1><p>${body}</p></div></main></body></html>`;
const PAGES = {
  unset: ["Not set up yet", "The Contributor role is not set up yet. Please try again later."],
  ok: ["Contributor role linked", "Your GitHub account is linked. Return to Discord: the Contributor role is granted when you have at least one merged pull request in dutchman-cad. You can close this page."],
  noGithub: ["GitHub not verified", "No verified GitHub account was found. In Discord, open User Settings, then Connections, add GitHub and verify it, then try again."],
  expired: ["Link expired", "This sign-in link expired or did not match your browser. Start again from the role in Discord."],
  denied: ["Not linked", "Nothing was linked. You can close this page."],
  failed: ["Could not link", "Something went wrong while linking. Please try again in a few minutes."],
};
function html(status, key, headers = {}) {
  return new Response(page(...PAGES[key]), { status, headers: {
    "Content-Type": "text/html; charset=utf-8", "Cache-Control": "no-store", "Referrer-Policy": "no-referrer",
    "X-Robots-Tag": "noindex, nofollow", "Content-Security-Policy": "default-src 'none'; style-src 'unsafe-inline'", ...headers } });
}

// ---- Discord / GitHub calls ----
const configured = (env) => !!(env.DISCORD_CLIENT_ID && env.DISCORD_CLIENT_SECRET && env.GITHUB_TOKEN && env.LINKED_ROLES_KEY);
async function call(source, fetchImpl, url, init) {
  const res = await fetchImpl(url, init);
  if (!res.ok) throw Object.assign(new Error(`HTTP ${res.status}`), { status: res.status, source });
  return res;
}
const discordJson = async (f, url, init) => (await call("discord", f, url, init)).json();
const tokenCall = (env, f, params) => discordJson(f, `${API}/oauth2/token`, { method: "POST",
  headers: { "Content-Type": "application/x-www-form-urlencoded" },
  body: new URLSearchParams({ client_id: env.DISCORD_CLIENT_ID, client_secret: env.DISCORD_CLIENT_SECRET, ...params }).toString() });
const bearer = (accessToken) => ({ Authorization: `Bearer ${accessToken}` });
async function verifiedGithub(f, accessToken) {
  const list = await discordJson(f, `${API}/users/@me/connections`, { headers: bearer(accessToken) });
  const hit = Array.isArray(list) ? list.find((c) => c?.type === "github" && c.verified === true && typeof c.name === "string" && LOGIN.test(c.name)) : null;
  return hit ? hit.name : null;
}
async function mergedPrs(f, login, token) {
  const q = `is:pr is:merged author:${login} org:${ORG}`;
  const res = await call("github", f, `${GITHUB_SEARCH}?q=${encodeURIComponent(q)}&per_page=1`, { headers: {
    Authorization: `Bearer ${token}`, Accept: "application/vnd.github+json", "X-GitHub-Api-Version": "2022-11-28", "User-Agent": "dutchman-portal" } });
  const data = await res.json();
  if (!Number.isInteger(data?.total_count) || data.total_count < 0) throw Object.assign(new Error("bad count"), { source: "github" });
  return data.total_count;
}
const putConnection = (env, f, accessToken, login, count) => call("discord", f, `${API}/users/@me/applications/${env.DISCORD_CLIENT_ID}/role-connection`, {
  method: "PUT", headers: { ...bearer(accessToken), "Content-Type": "application/json" },
  body: JSON.stringify({ platform_name: "GitHub", platform_username: login, metadata: { merged_prs: count } }) });

async function remember(env, discordId, login, refreshToken, now) {
  const enc = await encryptToken(env.LINKED_ROLES_KEY, discordId, refreshToken);
  await env.DB.prepare(
    "INSERT INTO linked_roles (discord_id, github_login, refresh_token_enc, updated_at) VALUES (?,?,?,?) " +
    "ON CONFLICT(discord_id) DO UPDATE SET github_login=excluded.github_login, refresh_token_enc=excluded.refresh_token_enc, updated_at=excluded.updated_at",
  ).bind(discordId, login, enc, now).run();
}

// ---- web routes (portal.dutchmancad.xyz only) ----
function sameState(a, b) {
  if (!a || !b || a.length !== b.length) return false;
  const x = new TextEncoder().encode(a), y = new TextEncoder().encode(b);
  let diff = 0;
  for (let i = 0; i < x.length; i++) diff |= x[i] ^ y[i];
  return diff === 0;
}
export const isLinkedRolePath = (path) => path === "/linked-role" || path === "/linked-role/callback";

export async function linkedRole(req, env, { fetchImpl = fetch, now = Date.now(), random = () => b64url(crypto.getRandomValues(new Uint8Array(24))) } = {}) {
  const u = new URL(req.url);
  if (u.hostname !== LINKED_HOST) return new Response("Not found", { status: 404, headers: { "Cache-Control": "no-store" } });
  if (req.method !== "GET") return html(405, "failed", { Allow: "GET" });
  if (!configured(env)) return html(503, "unset");
  if (u.pathname === "/linked-role") {
    const state = random();
    const query = new URLSearchParams({ client_id: env.DISCORD_CLIENT_ID, response_type: "code", redirect_uri: REDIRECT_URI,
      scope: "identify connections role_connections.write", prompt: "consent", state });
    return new Response(null, { status: 302, headers: { Location: `https://discord.com/oauth2/authorize?${query}`, "Cache-Control": "no-store",
      "Set-Cookie": `${COOKIE}=${state}; HttpOnly; Secure; SameSite=Lax; Path=/linked-role; Max-Age=${STATE_TTL_SECONDS}` } });
  }
  const clear = { "Set-Cookie": `${COOKIE}=; HttpOnly; Secure; SameSite=Lax; Path=/linked-role; Max-Age=0` };
  const state = u.searchParams.get("state");
  const cookie = /(?:^|;\s*)linked_role_state=([^;]*)/.exec(req.headers.get("Cookie") ?? "")?.[1];
  if (!sameState(state, cookie) || u.searchParams.getAll("state").length !== 1) return html(400, "expired", clear);
  if (u.searchParams.has("error")) return html(400, "denied", clear);
  const code = u.searchParams.get("code");
  if (!code || code.length > 4096 || u.searchParams.getAll("code").length !== 1) return html(400, "failed", clear);
  try {
    const tokens = await tokenCall(env, fetchImpl, { grant_type: "authorization_code", code, redirect_uri: REDIRECT_URI });
    if (!tokens?.access_token || !tokens.refresh_token) throw new Error("bad grant");
    const user = await discordJson(fetchImpl, `${API}/users/@me`, { headers: bearer(tokens.access_token) });
    if (!user?.id) throw new Error("no user");
    const login = await verifiedGithub(fetchImpl, tokens.access_token);
    if (!login) { console.log("[linked-roles] Link refused: no verified GitHub connection."); return html(400, "noGithub", clear); }
    const count = await mergedPrs(fetchImpl, login, env.GITHUB_TOKEN);
    await putConnection(env, fetchImpl, tokens.access_token, login, count);
    await remember(env, String(user.id), login, tokens.refresh_token, now);
    console.log(`[linked-roles] Linked a user (${count > 0 ? "has merged PRs" : "no merged PRs yet"}).`);
    return html(200, "ok", clear);
  } catch {
    console.log("[linked-roles] Link failed.");
    return html(502, "failed", clear);
  }
}

// ---- daily refresh (called from scheduled) ----
export async function refreshAll(env, { fetchImpl = fetch, now = Date.now() } = {}) {
  const out = { updated: 0, dropped: 0, kept: 0, skipped: false };
  if (!env.DB || !configured(env)) { out.skipped = true; return out; }
  const batch = Math.min(MAX_BATCH, Math.max(1, Number.parseInt(env.LINKED_ROLES_BATCH, 10) || DEFAULT_BATCH));
  const { results } = await env.DB.prepare(
    "SELECT discord_id, github_login, refresh_token_enc FROM linked_roles ORDER BY updated_at ASC, discord_id ASC LIMIT ?").bind(batch).all();
  for (const row of results) {
    let drop = false, newToken = null;
    try {
      const old = await decryptToken(env.LINKED_ROLES_KEY, row.discord_id, row.refresh_token_enc);
      const tokens = await tokenCall(env, fetchImpl, { grant_type: "refresh_token", refresh_token: old });
      if (!tokens?.access_token || !tokens.refresh_token) throw Object.assign(new Error("bad grant"), { status: 400, source: "discord" });
      newToken = tokens.refresh_token;
      const login = await verifiedGithub(fetchImpl, tokens.access_token);
      if (!login) drop = true;
      else {
        await putConnection(env, fetchImpl, tokens.access_token, login, await mergedPrs(fetchImpl, login, env.GITHUB_TOKEN));
        await env.DB.prepare("UPDATE linked_roles SET github_login=?, refresh_token_enc=?, updated_at=? WHERE discord_id=?")
          .bind(login, await encryptToken(env.LINKED_ROLES_KEY, row.discord_id, newToken), now, row.discord_id).run();
        out.updated++;
        continue;
      }
    } catch (error) {
      // A Discord 4xx (but not 429) is final. Network errors, 5xx, 429 and every GitHub error keep the record for tomorrow.
      if (error.source === "discord" && error.status >= 400 && error.status < 500 && error.status !== 429) drop = true;
      else if (error.name === "OperationError") drop = true; // stored token cannot be decrypted (key rotated): unusable
      else out.kept++;
    }
    if (drop) {
      await env.DB.prepare("DELETE FROM linked_roles WHERE discord_id=?").bind(row.discord_id).run();
      out.dropped++;
    } else {
      // Keep the record; store a rotated refresh token if we got one (the old one is spent) and move it to the back of the queue.
      const enc = newToken ? await encryptToken(env.LINKED_ROLES_KEY, row.discord_id, newToken) : row.refresh_token_enc;
      await env.DB.prepare("UPDATE linked_roles SET refresh_token_enc=?, updated_at=? WHERE discord_id=?").bind(enc, now, row.discord_id).run();
    }
  }
  console.log(`[linked-roles] Refresh: ${out.updated} updated, ${out.dropped} dropped, ${out.kept} kept.`);
  return out;
}
