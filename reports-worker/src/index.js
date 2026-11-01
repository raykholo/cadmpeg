const MAX = 25 * 1024 * 1024;
const DAILY_BYTES = 900 * 1024 ** 2;
const ID = /^[a-f0-9]{16,64}$/;
const json = (status, body, retry) => new Response(JSON.stringify(body), {
  status, headers: { 'Content-Type': 'application/json', 'Cache-Control': 'no-store',
    ...(retry ? { 'Retry-After': String(retry) } : {}) },
});
const error = (status, message, retry) => json(status, { error: message }, retry);
const missing = () => error(404, 'Not found');
function receipt(status, row) {
  return json(status, { report_id: row.report_id, received: row.received });
}
function canonical(value) {
  if (value && typeof value === 'object') return Object.fromEntries(Object.keys(value).sort().map(k => [k, canonical(value[k])]));
  return value;
}
const printable = (s, max) => typeof s === 'string' && [...s].length <= max && /^[^\p{C}\p{Zl}\p{Zp}]*$/u.test(s);
const exact = (obj, keys) => obj && typeof obj === 'object' && !Array.isArray(obj)
  && Object.keys(obj).length === keys.length && keys.every(k => Object.hasOwn(obj, k));

function valid(r, bundled) {
  const keys = ['schema', 'report_id', 'dutchman_version', 'os', 'source_format', 'source_app', 'signature', 'consent', 'claim_hash'];
  if (bundled) keys.push('bundle_size', 'bundle_sha256');
  return exact(r, keys) && typeof r.claim_hash === 'string' && /^[a-f0-9]{64}$/.test(r.claim_hash) && r.schema === 1 && typeof r.report_id === 'string' && ID.test(r.report_id)
    && printable(r.dutchman_version, 40) && !r.dutchman_version.includes(' ')
    && ['windows', 'macos', 'linux'].includes(r.os)
    && typeof r.source_format === 'string' && /^[a-z0-9._-]{1,20}$/.test(r.source_format)
    && printable(r.source_app, 40) && printable(r.signature, 300)
    && exact(r.consent, ['choice', 'text_version', 'public_test'])
    && (bundled ? r.consent.choice === 'bundle' : r.consent.choice === 'summary')
    && Number.isSafeInteger(r.consent.text_version) && typeof r.consent.public_test === 'boolean'
    && (!bundled || (Number.isSafeInteger(r.bundle_size) && r.bundle_size > 0 && r.bundle_size <= MAX
      && typeof r.bundle_sha256 === 'string' && /^[a-f0-9]{64}$/.test(r.bundle_sha256)));
}

async function authorized(request, env) {
  const hash = async s => new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(s)));
  const [a, b] = await Promise.all([hash(request.headers.get('Authorization') || ''), hash(`Bearer ${env.PULL_TOKEN || ''}`)]);
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a[i] ^ b[i];
  return Boolean(env.PULL_TOKEN) && diff === 0;
}

async function refusal(env, ctx, message) {
  if (env.ALERT_WEBHOOK_URL) {
    const now = Math.floor(Date.now() / 1000);
    const claimed = await env.DB.prepare('INSERT INTO alerts VALUES (1, ?) ON CONFLICT(id) DO UPDATE SET sent = excluded.sent WHERE sent <= ? RETURNING sent').bind(now, now - 3600).all();
    if (claimed.results.length) ctx.waitUntil(fetch(env.ALERT_WEBHOOK_URL, {
      method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ content: `Report intake paused: ${message}.` }),
    }).then(r => r.body?.cancel()).catch(() => {}));
  }
  return error(503, message, 3600);
}

async function internal(request, env, url) {
  if (!await authorized(request, env)) return missing();
  const followup = await internalFollowup(request, env, url);
  if (followup) return followup;
  if (request.method === 'GET' && url.pathname === '/internal/reports') {
    const raw = url.searchParams.get('limit') ?? '50';
    if (!/^[0-9]+$/.test(raw) || Number(raw) < 1 || Number(raw) > 200) return error(400, 'Invalid limit');
    const rows = await env.DB.prepare('SELECT * FROM reports ORDER BY received, report_id LIMIT ?').bind(Number(raw)).all();
    return json(200, rows.results.map(r => ({ ...JSON.parse(r.report_json), received: r.received,
      stored_size: r.stored_size, stored_sha256: r.stored_sha256 })));
  }
  const match = /^\/internal\/reports\/([a-f0-9]{16,64})(\/bundle)?$/.exec(url.pathname);
  if (!match || !((request.method === 'GET' && match[2]) || (request.method === 'DELETE' && !match[2]))) return missing();
  const row = await env.DB.prepare('SELECT * FROM reports WHERE report_id = ?').bind(match[1]).first();
  if (!row) return missing();
  if (request.method === 'DELETE') {
    if (row.stored_size) await env.BUNDLES_KV.delete(row.report_id);
    await env.DB.prepare('DELETE FROM reports WHERE report_id = ?').bind(row.report_id).run();
    return json(200, { report_id: row.report_id, deleted: true });
  }
  if (!row.stored_size) return missing();
  const object = await env.BUNDLES_KV.get(row.report_id, 'arrayBuffer');
  if (!object) return missing();
  return new Response(object, { headers: { 'Content-Type': 'application/octet-stream',
    'Content-Disposition': 'attachment; filename="bundle"', 'Cache-Control': 'no-store' } });
}

async function upload(request, env, ctx) {
  if (env.REPORTS_ENABLED !== '1') return error(503, 'Reports unavailable', 3600);
  if (!(await env.RATE_LIMITER.limit({ key: request.headers.get('CF-Connecting-IP') || 'unknown' })).success)
    return error(429, 'Too many reports', 3600);
  const hour = Math.floor(Date.now() / 3600000);
  const ipHash = [...new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(
    `${hour}:${request.headers.get('CF-Connecting-IP') || 'unknown'}`)))].map(b => b.toString(16).padStart(2, '0')).join('');
  const allowed = await env.DB.prepare(`INSERT INTO ip_limits VALUES (?, ?, 1)
    ON CONFLICT(key) DO UPDATE SET count = count + 1 WHERE count < 5 RETURNING count`).bind(ipHash, hour).all();
  await env.DB.prepare('DELETE FROM ip_limits WHERE hour < ?').bind(hour).run();
  if (!allowed.results.length) return error(429, 'Too many reports', 3600);
  const length = request.headers.get('Content-Length');
  if (length !== null && (!/^\d+$/.test(length) || !Number.isSafeInteger(Number(length)))) return error(400, 'Invalid length');
  if (Number(length) > MAX) return error(413, 'Report too large');
  if (!/^multipart\/form-data\s*;(?:[^;]*;)*\s*boundary=/i.test(request.headers.get('Content-Type') || '')) return error(400, 'Invalid multipart body');
  // Bound all bytes before invoking the multipart parser, including chunked requests.
  const chunks = [];
  let size = 0;
  if (!request.body) return error(400, 'Missing body');
  const reader = request.body.getReader();
  while (true) {
    const { done, value } = await reader.read();
    if (done) break;
    size += value.byteLength;
    if (size > MAX) { await reader.cancel(); return error(413, 'Report too large'); }
    chunks.push(value);
  }
  let form, report;
  try {
    form = await new Response(new Blob(chunks), { headers: { 'Content-Type': request.headers.get('Content-Type') } }).formData();
    const entries = [...form.entries()];
    if (entries.length < 1 || entries.length > 2 || entries[0][0] !== 'report'
      || (entries.length === 2 && entries[1][0] !== 'bundle')) return error(400, 'Invalid parts');
    const part = form.get('report');
    if (typeof part !== 'string' && part.size > 16 * 1024) return error(413, 'Report too large');
    const text = typeof part === 'string' ? part : await part.text();
    if (new TextEncoder().encode(text).byteLength > 16 * 1024) return error(413, 'Report too large');
    report = JSON.parse(text);
  } catch { return error(400, 'Invalid report'); }
  const bundle = form.get('bundle');
  if (!valid(report, bundle !== null)) return error(400, 'Invalid report');
  let bytes = null;
  if (bundle !== null) {
    if (typeof bundle === 'string' || !['application/zip', 'application/gzip'].includes(bundle.type)) return error(400, 'Invalid bundle');
    if (bundle.size > MAX) return error(413, 'Report too large');
    bytes = new Uint8Array(await bundle.arrayBuffer());
    const zip = bytes[0] === 0x50 && bytes[1] === 0x4b && ((bytes[2] === 3 && bytes[3] === 4) || (bytes[2] === 5 && bytes[3] === 6) || (bytes[2] === 7 && bytes[3] === 8));
    const gzip = bytes[0] === 0x1f && bytes[1] === 0x8b && bytes[2] === 8;
    if (!(bundle.type === 'application/zip' ? zip : gzip) || bytes.length !== report.bundle_size) return error(400, 'Invalid bundle');
    const digest = [...new Uint8Array(await crypto.subtle.digest('SHA-256', bytes))].map(b => b.toString(16).padStart(2, '0')).join('');
    if (digest !== report.bundle_sha256) return error(400, 'Invalid checksum');
  }
  const reportHash = await sha(JSON.stringify(canonical(report)));
  const previous = await env.DB.prepare('SELECT * FROM receipts WHERE report_id = ?').bind(report.report_id).first();
  const same = row => row.report_hash === reportHash;
  if (previous) return same(previous) ? receipt(200, previous) : error(409, 'Report already exists');
  const now = Math.floor(Date.now() / 1000);
  const storedSize = bytes?.length ?? 0;
  const limit = Number(env.STORAGE_LIMIT_BYTES ?? 943718400);
  if (!Number.isSafeInteger(limit) || limit <= 0) return error(503, 'Reports unavailable', 3600);
  const intake = env.DB.prepare(`INSERT OR IGNORE INTO reports
    SELECT ?, ?, ?, ?, ? WHERE
    NOT EXISTS (SELECT 1 FROM receipts WHERE report_id = ?) AND
    (SELECT total FROM storage WHERE id = 1) < ? AND
    (SELECT total FROM storage WHERE id = 1) + ? <= ? AND
    COALESCE((SELECT reports FROM daily WHERE day = date(?, 'unixepoch')), 0) < 200 AND
    COALESCE((SELECT bytes FROM daily WHERE day = date(?, 'unixepoch')), 0) + ? <= ?
    RETURNING *`).bind(report.report_id, JSON.stringify(report), now, storedSize, report.bundle_sha256 ?? null,
      report.report_id, limit * 0.9, storedSize, limit * 0.9, now, now, storedSize, DAILY_BYTES);
  const batch = await env.DB.batch([
    intake,
    env.DB.prepare(`INSERT OR IGNORE INTO claims (report_id, claim_hash, received)
      SELECT report_id, json_extract(report_json, '$.claim_hash'), received FROM reports
      WHERE report_id = ? AND NOT EXISTS (SELECT 1 FROM receipts WHERE report_id = ?)`)
      .bind(report.report_id, report.report_id),
    env.DB.prepare(`INSERT OR IGNORE INTO receipts SELECT report_id, ?, received FROM reports WHERE report_id = ?`)
      .bind(reportHash, report.report_id),
    env.DB.prepare("UPDATE reports SET report_json = json_remove(report_json, '$.claim_hash') WHERE report_id = ?").bind(report.report_id),
  ]);
  const result = batch[0];
  if (result.results.length) {
    try {
      if (bytes) await env.BUNDLES_KV.put(report.report_id, bytes, { expirationTtl: 604800 });
    } catch (e) {
      await env.DB.batch([
        env.DB.prepare('DELETE FROM reports WHERE report_id = ?').bind(report.report_id),
        env.DB.prepare('DELETE FROM claims WHERE report_id = ?').bind(report.report_id),
        env.DB.prepare('DELETE FROM receipts WHERE report_id = ?').bind(report.report_id),
        env.DB.prepare("UPDATE daily SET reports = reports - 1, bytes = bytes - ? WHERE day = date(?, 'unixepoch')").bind(storedSize, now),
      ]);
      throw e;
    }
    return receipt(201, result.results[0]);
  }
  const raced = await env.DB.prepare('SELECT * FROM receipts WHERE report_id = ?').bind(report.report_id).first();
  if (raced) return same(raced) ? receipt(200, raced) : error(409, 'Report already exists');
  return refusal(env, ctx, 'Storage or daily limit reached');
}

const nowSeconds = () => Math.floor(Date.now() / 1000);
const sha = async text => [...new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(text)))].map(b => b.toString(16).padStart(2, '0')).join('');
async function constantEqual(a, b) {
  const x = await sha(a), y = await sha(b);
  let diff = 0;
  for (let i = 0; i < x.length; i++) diff |= x.charCodeAt(i) ^ y.charCodeAt(i);
  return diff === 0;
}
async function shortCode(hash) {
  const bytes = new Uint8Array(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(`claim-code:${hash}`)));
  const alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ234567';
  let bits = 0, value = 0, result = '';
  for (const byte of bytes) {
    value = (value << 8) | byte; bits += 8;
    while (bits >= 5) { bits -= 5; result += alphabet[(value >>> bits) & 31]; }
    if (result.length >= 10) return result.slice(0, 10);
  }
}
async function boundedBytes(request, max) {
  const length = request.headers.get('Content-Length');
  if (length !== null && (!/^\d+$/.test(length) || Number(length) > max)) return null;
  const chunks = []; let total = 0;
  if (!request.body) return null;
  const reader = request.body.getReader();
  while (true) {
    const { value, done } = await reader.read();
    if (done) break;
    total += value.length;
    if (total > max) { await reader.cancel(); return null; }
    chunks.push(value);
  }
  return new Blob(chunks);
}
async function smallJson(request) {
  const body = await boundedBytes(request, 16 * 1024);
  if (!body) return null;
  try { return JSON.parse(await body.text()); } catch { return null; }
}
async function internalFollowup(request, env, url) {
  const match = /^\/internal\/reports\/([a-f0-9]{16,64})\/(claim|all)$/.exec(url.pathname);
  if (!match) return null;
  const [id, action] = [match[1], match[2]];
  const row = await env.DB.prepare('SELECT * FROM claims WHERE report_id = ?').bind(id).first();
  if (!row && action !== 'all') return missing();
  if (action === 'all' && request.method === 'DELETE') {
    if (!row && !await env.DB.prepare('SELECT report_id FROM receipts WHERE report_id = ?').bind(id).first()) return missing();
    await env.BUNDLES_KV.delete(id);
    await env.DB.batch([
      env.DB.prepare('DELETE FROM reports WHERE report_id = ?').bind(id),
      env.DB.prepare('DELETE FROM claims WHERE report_id = ?').bind(id),
      env.DB.prepare('DELETE FROM receipts WHERE report_id = ?').bind(id),
    ]);
    return json(200, { deleted: true });
  }
  if (action !== 'claim' || request.method !== 'POST') return missing();
  const body = await smallJson(request);
  if (action === 'claim') {
    const validCode = exact(body, ['code']) && typeof body.code === 'string'
      && await constantEqual(body.code, await shortCode(row.claim_hash));
    if (validCode) {
      const used = await env.DB.prepare('DELETE FROM claims WHERE report_id = ? AND code_used = 0 AND code_tries < 5 RETURNING report_id').bind(id).all();
      if (!used.results.length) return missing();
      return json(200, { claimed: true });
    }
    await env.DB.prepare('UPDATE claims SET code_tries = MIN(code_tries + 1, 5) WHERE report_id = ?').bind(id).run();
    return missing();
  }
  return missing();
}

async function expireReports(env) {
  const now = nowSeconds();
  await env.DB.batch([
    // KV expires values itself; deleting the row releases its accounted bytes.
    env.DB.prepare('DELETE FROM reports WHERE received <= ?').bind(now - 7 * 86400),
    env.DB.prepare('DELETE FROM claims WHERE received <= ?').bind(now - 90 * 86400),
    env.DB.prepare('DELETE FROM receipts WHERE received <= ? AND NOT EXISTS (SELECT 1 FROM reports WHERE reports.report_id = receipts.report_id)').bind(now - 90 * 86400),
  ]);
}

export default {
  async scheduled(_event, env, ctx) {
    ctx.waitUntil(expireReports(env));
  },
  async fetch(request, env, ctx) {
    try {
      const url = new URL(request.url);
      if (url.pathname.startsWith('/internal/')) return await internal(request, env, url);
      if (request.method !== 'POST' || url.pathname !== '/api/reports') return missing();
      return await upload(request, env, ctx);
    } catch { return error(503, 'Reports unavailable', 3600); }
  },
};
